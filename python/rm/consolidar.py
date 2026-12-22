"""
consolidar.py — Consolidador de Trazabilidad RM (versión refactorizada)
Ambipar Group — Proyecto TRZ-APP-001, Etapa 1

QUÉ CAMBIÓ respecto de 03_consolidar_rm.py:

    1. Las rutas ya no están escritas dentro del código: la función principal
       recibe un diccionario 'rutas' (igual que en control_calidad.py) más la
       ruta de HOMOLOGACION y la ruta de salida.

    2. El log de auditoría ya no se abre automáticamente al importar el
       archivo (antes lo hacía 'logging.basicConfig' apenas se cargaba el
       script). Ahora se abre solo cuando se llama a consolidar(), y solo si
       se le indica un archivo de log. Esto es necesario para que la app
       pueda importar este módulo sin que abra un archivo de inmediato.

    3. Cada función que antes leía RUTAS[...] del entorno global ahora la
       recibe como argumento. Esto es lo que permite consolidar RM tanto con
       los archivos de OneDrive como con archivos subidos por la operadora.

QUÉ NO CAMBIÓ:

    Todas las reglas de negocio son exactamente las mismas, línea por línea:
    los filtros, las exclusiones de plantas propias, los cálculos de
    movimiento interempresa, la inferencia de destino en Tradicionales, los
    joins con SINADER y Destinatarios, y el modo acumulativo. Nada de eso fue
    tocado.

    Diciembre 2026, a pedido de la dueña del proceso: las plantas propias y
    el movimiento interempresa pasan a regla NACIONAL (mismo bloque en rm/,
    sur/ y norte/). Las exclusiones originales de procesar_giri() y
    procesar_ecofibras() se mantienen; después de combinar las fuentes se
    descartan además los traslados hacia plantas propias de otras zonas y se
    marca interempresa todo Ingreso a planta propia que viene de otra planta
    del grupo (versión v6: solo entre plantas; el cliente intercompany no
    se marca).

Se puede usar de dos formas:

    Desde otro programa:
        from consolidar import consolidar, rutas_desde_config
        rutas = rutas_desde_config()
        resultado = consolidar(rutas, modo_prueba=True)

    Desde la terminal, igual que antes:
        python consolidar.py --prueba
        python consolidar.py --reset
"""

import sys
import time
from datetime import datetime
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill


# ══════════════════════════════════════════════════════════════════
# CONSTANTES DE LA ZONA RM — reglas de negocio, no rutas
# ══════════════════════════════════════════════════════════════════
HOJA_DESTINO      = "TRAZABILIDAD"
AÑO_DESDE         = 2026
REGION_RM         = "Región Metropolitana"
REGION_VALPARAISO = "Región de Valparaíso"

# Hoja del archivo BBDD_DESTINATARIO.xlsx (antes se llamaba "RM Y ZONA SUR")
HOJA_DESTINATARIOS = "NACIONAL"

# ══════════════════════════════════════════════════════════════════
# PLANTAS PROPIAS E INTEREMPRESA A NIVEL NACIONAL (diciembre 2026)
#
# Este bloque es IGUAL en rm/, sur/ y norte/: las zonas no son
# compartimentos. Una BO de cualquier zona puede llevar residuos a una
# planta propia de otra zona, y una planta puede recibir de otra planta
# del grupo. Si se cambia aquí, se cambia en los tres archivos.
# ══════════════════════════════════════════════════════════════════
import re as _re_grupo
import unicodedata as _ud_grupo

# Plantas propias activas de TODO el grupo. Un traslado hacia cualquiera de
# ellas, venga de la zona que venga, se descarta del lado de quien despacha:
# la planta ya lo registra como Ingreso con su propio ticket.
PLANTAS_PROPIAS_ACTIVAS = {
    # RM
    "GIRI",
    "ECOFIBRAS SAN BERNARDO",
    # Sur
    "ECOFIBRAS CORONEL",
    "ECOFIBRAS PLANTA TRAPÉN",
    "ECOFIBRAS SAN JOAQUÍN",
    "ECOFIBRAS PUERTO MONTT",
    "ECOFIBRAS TRAPÉN",
    # Norte
    "RECYNOR",
    "RECYNOR ARICA",
    "IRAR ARICA",          # nombre operativo de Recynor Arica
}

# Plantas que pasan a ser activas DESDE una fecha. Los traslados anteriores
# a esa fecha se conservan, porque la planta no los registró como Ingreso.
PLANTAS_PROPIAS_ACTIVAS_DESDE = {
    "IRAR LOS ÁNGELES": "2026-12-01",
}

# Empresas del grupo. Sirven para reconocer movimientos entre plantas
# (Movimiento interempresa = Sí, ver marcar_interempresa) y no deben
# confundirse con el cliente intercompany (empresa del grupo que factura a
# un cliente externo, con el cliente real en Generador).
EMPRESAS_GRUPO_RUT = {
    "99545960-4": "ECOFIBRAS S.A",
    "78874640-7": "AMBIPAR SERVICIOS DE VALORIZACIÓN (GIRI)",
    "96824110-9": "AMBIPAR ENVIRONMENT CHILE",
    "76738813-6": "RECYNOR SPA",
}
EMPRESAS_GRUPO_PALABRAS = ("ECOFIBRAS", "GIRI", "AMBIPAR", "RECYNOR")


def _txt_grupo(x):
    """Texto comparable: mayúsculas, sin tildes, sin puntos ni signos."""
    if x is None:
        return ""
    try:
        if pd.isna(x):
            return ""
    except (TypeError, ValueError):
        pass
    s = _ud_grupo.normalize("NFKD", str(x).upper()).encode("ascii", "ignore").decode("ascii")
    s = s.replace(".", "")
    s = _re_grupo.sub(r"[^A-Z0-9 ]", " ", s)
    return _re_grupo.sub(r"\s+", " ", s).strip()


def _rut_grupo(x):
    """RUT comparable: solo dígitos y K (sin puntos, guion ni espacios)."""
    return _re_grupo.sub(r"[^0-9K]", "", str(x if x is not None else "").upper())


_PLANTAS_ACTIVAS_NORM = {_txt_grupo(n) for n in PLANTAS_PROPIAS_ACTIVAS}
_PLANTAS_DESDE_NORM = {_txt_grupo(n): pd.Timestamp(f) for n, f in PLANTAS_PROPIAS_ACTIVAS_DESDE.items()}
_RUTS_GRUPO = {_rut_grupo(r) for r in EMPRESAS_GRUPO_RUT}


def mascara_traslado_a_planta_propia(destino, movimiento, fecha):
    """True en las filas que son un traslado (o traslado externo) hacia una
    planta propia activa del grupo, de cualquier zona."""
    dest = pd.Series(destino).apply(_txt_grupo)
    mov = pd.Series(movimiento).astype(str).str.strip().str.lower()
    es_traslado = mov.ne("ingreso") & mov.ne("") & mov.ne("nan") & mov.ne("none")
    activa = dest.isin(_PLANTAS_ACTIVAS_NORM)
    if _PLANTAS_DESDE_NORM:
        f = pd.to_datetime(pd.Series(fecha), errors="coerce")
        desde = dest.map(_PLANTAS_DESDE_NORM)
        activa = activa | (desde.notna() & f.notna() & (f >= desde))
    return (es_traslado & activa).fillna(False).astype(bool)


def es_empresa_grupo(cliente, rut):
    """True si el cliente es una empresa del grupo (por RUT o por nombre)."""
    if _rut_grupo(rut) in _RUTS_GRUPO:
        return True
    palabras = set(_txt_grupo(cliente).split())
    return any(p in palabras for p in EMPRESAS_GRUPO_PALABRAS)


def _planta_de(x):
    """Planta del grupo a la que se refiere un texto (destino, cliente o
    generador), o None si no nombra una planta del grupo. Sirve para saber si
    dos textos hablan de la misma planta: "ECOFIBRAS SAN BERNARDO" y
    "ECOFIBRAS (SAN BERNARDO)" dan lo mismo."""
    t = _txt_grupo(x)
    if not t:
        return None
    palabras = t.split()
    if "GIRI" in palabras or "VALORIZACION" in palabras:
        return "GIRI"
    if "IRAR" in palabras and "ARICA" in palabras:
        return "RECYNOR ARICA"          # IRAR Arica = nombre operativo de Recynor Arica
    if "ECOFIBRAS" in palabras and ("TRAPEN" in palabras or "JOAQUIN" in palabras
                                    or ("PUERTO" in palabras and "MONTT" in palabras)):
        return "ECOFIBRAS PUERTO MONTT"  # Planta Trapén y San Joaquín = Ecofibras Puerto Montt
    for marca in ("ECOFIBRAS", "RECYNOR", "IRAR"):
        if marca in palabras:
            resto = [w for w in palabras if w not in _RELLENO_PLANTA and w != marca]
            return " ".join([marca] + resto)
    return None


_RELLENO_PLANTA = {"S", "A", "SA", "LTDA", "LIMITADA", "SPA", "PLANTA", "SUC", "SUCURSAL"}
_PLANTAS_TODAS = {_planta_de(n) for n in list(PLANTAS_PROPIAS_ACTIVAS) + list(PLANTAS_PROPIAS_ACTIVAS_DESDE)}


def marcar_interempresa(df, p, col_cliente="Cliente", col_rut="RUT", col_mov="Movimiento",
                        col_generador="Generador", col_destino="Destino"):
    """Movimiento interempresa = Sí solo en los movimientos ENTRE PLANTAS del
    grupo: un Ingreso a una planta propia que viene de OTRA planta del grupo.

    Se reconoce que viene de otra planta cuando:
      a) el Cliente es GIRI (Ambipar Servicios de Valorización) y la planta
         que recibe no es GIRI (ej. GIRI -> Ecofibras San Bernardo), o
      b) el Cliente es una empresa del grupo y el Generador es otra planta
         del grupo (ej. Cliente ECOFIBRAS S.A, Generador ECOFIBRAS (PUERTO
         MONTT), Destino GIRI).

    NO es interempresa el cliente intercompany: una empresa del grupo que
    factura a un cliente externo, con el cliente real en Generador (ej.
    Cliente AMBIPAR ENVIRONMENT, Generador MALL PLAZA NORTE; o Cliente
    ECOFIBRAS S.A, Generador ARCOPRIME, Destino RECYNOR). Esos quedan en No.

    La columna se recalcula completa: todo lo que no cumple la regla queda No."""
    if df.empty or col_cliente not in df.columns:
        return df
    n = len(df)
    vacio = pd.Series([None] * n, index=df.index)
    cliente = df[col_cliente]
    rut = df[col_rut] if col_rut in df.columns else vacio
    gen = df[col_generador] if col_generador in df.columns else vacio
    dest = df[col_destino] if col_destino in df.columns else vacio

    es_ingreso = df[col_mov].astype(str).str.strip().str.lower().eq("ingreso")
    planta_dest = dest.apply(_planta_de)
    a_planta_propia = planta_dest.isin(_PLANTAS_TODAS)
    planta_cli = cliente.apply(_planta_de)
    planta_gen = gen.apply(_planta_de)
    grupo = pd.Series([es_empresa_grupo(c, r) for c, r in zip(cliente, rut)], index=df.index)

    desde_giri = planta_cli.eq("GIRI") & planta_dest.ne("GIRI")
    desde_otra_planta = grupo & planta_gen.notna() & planta_gen.ne(planta_dest)
    mask = (es_ingreso & a_planta_propia & (desde_giri | desde_otra_planta)).fillna(False).astype(bool)

    df["Movimiento interempresa"] = mask.map({True: "Sí", False: "No"})
    p(f"  • Movimientos interempresa (entre plantas del grupo): {int(mask.sum())}")
    if mask.any():
        sub = df.loc[mask]
        detalle = sub.groupby([planta_gen.loc[mask].fillna("GIRI"), sub[col_destino].astype(str)]).size()
        for (origen, destino), cnt in detalle.sort_values(ascending=False).head(10).items():
            p(f"     → {origen} → {destino}: {cnt}")
    return df

def excluir_traslados_grupo(df, p, nombre_fuente, col_fecha="Fecha"):
    """Descarta los traslados hacia plantas propias activas del grupo."""
    if df.empty or "Destino" not in df.columns or "Movimiento" not in df.columns:
        return df
    fecha = df[col_fecha] if col_fecha in df.columns else pd.Series([None] * len(df), index=df.index)
    mask = mascara_traslado_a_planta_propia(df["Destino"], df["Movimiento"], fecha)
    mask.index = df.index
    n = int(mask.sum())
    if n > 0:
        detalle = df.loc[mask].groupby("Destino").size().to_dict()
        p(f"  • Traslados a planta propia descartados en {nombre_fuente}: {n}")
        for destino, cnt in detalle.items():
            p(f"     → {destino}: {cnt} viajes (los registra la planta como Ingreso)")
        p(f"     Si la planta no los registró, esos {n} viajes NO quedan trazados.")
    return df.loc[~mask].copy()


COLUMNAS_FINALES = [
    "Fecha", "Mes", "Cliente", "RUT", "Gestor", "Contrato", "Generador",
    "Transportista", "Rut transportista", "Patente de Camión", "ID", "Origen ID",
    "Peso neto (kg)", "Destino", "Comuna Destino", "RUT DESTINATARIO",
    "TIPO", "CÓDIGOS SINADER", "Movimiento", "Movimiento interempresa",
    "CÓDIGO ESTABLECIMIENTO SINADER", "CÓDIGO DE TRATAMIENTO SINADER",
    "Región", "Destino inferido",
]

# El ticket sale del archivo, así que la clave pasa a usar ID. Se suma
# "Peso neto (kg)" porque una guía puede amparar varios movimientos con
# distinto peso: sin el peso, esas filas legítimas se leerían como
# duplicadas. Medido sobre las bases actuales, esta clave marca MENOS
# duplicados que la anterior en todas las fuentes.
CLAVE_DEDUP = ["Fecha", "Cliente", "ID", "TIPO", "Destino", "Peso neto (kg)"]

MAX_REINTENTOS   = 5
ESPERA_REINTENTO = 30

MESES_ES = {
    1: "enero", 2: "febrero", 3: "marzo", 4: "abril", 5: "mayo", 6: "junio",
    7: "julio", 8: "agosto", 9: "septiembre", 10: "octubre", 11: "noviembre", 12: "diciembre",
}


class ArchivoFaltante(Exception):
    """Se lanza cuando falta algún archivo fuente necesario para consolidar."""


# ══════════════════════════════════════════════════════════════════
# REGISTRO DE MENSAJES — reemplaza al logging.basicConfig de nivel de módulo
# ══════════════════════════════════════════════════════════════════
class Registro:
    """Guarda los mensajes, los muestra, y opcionalmente los agrega a un log.

    El script original abría el archivo de log ni bien se importaba
    (logging.basicConfig se ejecutaba al cargar el módulo). Eso es un
    problema para una aplicación: importar el módulo no debería tener el
    efecto secundario de crear un archivo. Ahora el log solo se abre cuando
    se llama a consolidar() y se le indica dónde escribirlo, igual que hacía
    el script original (agregando líneas, sin borrar las anteriores).
    """

    def __init__(self, mostrar=True, ruta_log=None):
        self.lineas = []
        self.mostrar = mostrar
        self.ruta_log = Path(ruta_log) if ruta_log else None

    def __call__(self, msg=""):
        msg = str(msg)
        self.lineas.append(msg)
        if self.mostrar:
            print(msg)
        if self.ruta_log:
            marca = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            with open(self.ruta_log, "a", encoding="utf-8") as f:
                f.write(f"{marca}  {msg}\n")

    def texto(self):
        return "\n".join(self.lineas)


# ══════════════════════════════════════════════════════════════════
# CÓMO ENCONTRAR LOS ARCHIVOS
# ══════════════════════════════════════════════════════════════════
def rutas_desde_config(base=None):
    """Arma las rutas de las fuentes y de las tablas auxiliares desde OneDrive.

    Devuelve un diccionario con dos partes:
      - las rutas de las 6 fuentes + destinatarios/sinader/transportistas
      - 'homologacion' y 'destino_real', que se usan aparte
    """
    sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
    from config import carpetas

    c = carpetas(base)
    zona = c["zona_centro"]
    info = c["info_base"]
    giri = c["giri"]

    return {
        "bo":             zona / "BBDD BO SAN BERNARDO.xlsx",
        "bo_valparaiso":  zona / "BBDD BO VALPARAÍSO.xlsx",
        "bo_la_calera": zona / "BBDD BO LA CALERA.xlsx",
        "bo_san_antonio": zona / "BBDD BO SAN ANTONIO.xlsx",
        "ecofibras":      zona / "BBDD ECOFIBRAS SAN BERNARDO.xlsx",
        "proveedores":    zona / "BBDD PROVEEDORES.xlsx",
        "tradicionales":  zona / "BBDD TRADICIONALES.xlsx",
        "giri":           giri / "OPERACIONES GIRI (INGRESOS Y EGRESOS).xlsx",
        "destinatarios":  info / "BBDD DESTINATARIO.xlsx",
        "sinader":        info / "Clasificación_Residuos SINADER.xlsx",
        "transportistas": info / "Transportistas.xlsx",
        "homologacion":   info / "HOMOLOGACION.xlsx",
        "destino_real":   c["bbdd"] / "BBDD_TRAZABILIDAD_RM.xlsx",
    }


def verificar_rutas(rutas):
    """Comprueba que las fuentes obligatorias existan antes de empezar a leer.

    HOMOLOGACION no es obligatoria: el script original sigue sin ella,
    avisando que continúa sin correcciones. destino_real tampoco, porque en
    modo prueba nunca se usa.
    """
    obligatorias = [
        "bo", "bo_valparaiso", "ecofibras", "proveedores", "tradicionales",
        "giri", "destinatarios", "sinader", "transportistas",
    ]
    faltan = [f"{k}: {rutas[k]}" for k in obligatorias if not Path(rutas[k]).exists()]
    if faltan:
        detalle = "\n".join(f"    · {f}" for f in faltan)
        raise ArchivoFaltante(f"No se encontraron estos archivos:\n{detalle}")


# ══════════════════════════════════════════════════════════════════
# HELPERS
# ══════════════════════════════════════════════════════════════════
def leer_excel(path, p, **kwargs):
    for intento in range(1, MAX_REINTENTOS + 1):
        try:
            return pd.read_excel(path, **kwargs)
        except PermissionError:
            p(f"  ⚠ Bloqueado: {path.name} — intento {intento}/{MAX_REINTENTOS}")
            if intento < MAX_REINTENTOS:
                time.sleep(ESPERA_REINTENTO)
    raise PermissionError(f"No se pudo abrir {path.name}")


def leer_tabla_nombrada(path, nombre_tabla, p):
    for intento in range(1, MAX_REINTENTOS + 1):
        try:
            wb = load_workbook(path, data_only=True)
            for sheet in wb.worksheets:
                for tabla in sheet.tables.values():
                    if tabla.name == nombre_tabla:
                        filas = [[c.value for c in fila] for fila in sheet[tabla.ref]]
                        headers = filas[0]
                        df = pd.DataFrame(filas[1:], columns=headers)
                        wb.close()
                        return df.dropna(how="all").reset_index(drop=True)
            wb.close()
            raise ValueError(f"Tabla '{nombre_tabla}' no encontrada en {path.name}")
        except PermissionError:
            p(f"  ⚠ Bloqueado: {path.name} — intento {intento}/{MAX_REINTENTOS}")
            if intento < MAX_REINTENTOS:
                time.sleep(ESPERA_REINTENTO)
    raise PermissionError(f"No se pudo abrir {path.name}")


def nombre_mes(fecha):
    try:
        return MESES_ES[pd.Timestamp(fecha).month]
    except Exception:
        return ""


def normalizar_nombre_para_buscar(texto):
    if pd.isna(texto):
        return ""
    return (
        str(texto).strip().upper()
        .replace(".", "")
        .replace("  ", " ")
        .strip()
    )


def limpiar_texto_serie(serie: pd.Series) -> pd.Series:
    return (
        serie.astype(str)
        .str.strip()
        .replace({"nan": None, "None": None, "": None})
    )


def limpiar_filas_invalidas(df: pd.DataFrame, p) -> pd.DataFrame:
    """Elimina filas completamente inválidas que vienen como totales o arrastres.

    Criterio conservador: solo elimina filas donde faltan simultáneamente
    Fecha, Cliente, Destino y TIPO. No elimina filas por patente, ticket o
    comuna vacía, porque esas deben mantenerse y alertarse.
    """
    requeridas = ["Fecha", "Cliente", "Destino", "TIPO"]
    existentes = [c for c in requeridas if c in df.columns]
    if not existentes:
        return df

    temp = df[existentes].copy()
    for c in existentes:
        temp[c] = temp[c].astype(str).str.strip().str.lower()
    vacia = temp.isin(["", "nan", "none", "nat"]).all(axis=1)

    n = int(vacia.sum())
    if n > 0:
        p(f"  ⚠ Filas inválidas eliminadas al final: {n} (sin Fecha, Cliente, Destino ni TIPO)")
    return df.loc[~vacia].copy()


def cargar_homologacion(ruta_homologacion, p):
    p("\n── Cargando tabla de homologación ──")

    homolog_clientes = {}
    homolog_generadores = {}

    if not Path(ruta_homologacion).exists():
        p("  ⚠ No se encontró HOMOLOGACION.xlsx — continuando sin correcciones")
        return homolog_clientes, homolog_generadores

    try:
        df_cli = leer_excel(ruta_homologacion, p, sheet_name="clientes")
        df_cli = df_cli.dropna(subset=["NOMBRE_VARIANTE"])
        for _, row in df_cli.iterrows():
            variante = normalizar_nombre_para_buscar(row["NOMBRE_VARIANTE"])
            nombre_correcto = str(row["NOMBRE_CORRECTO"]).strip() if pd.notna(row["NOMBRE_CORRECTO"]) else None
            rut_correcto = str(row["RUT_CORRECTO"]).strip() if pd.notna(row["RUT_CORRECTO"]) else None
            if variante and nombre_correcto:
                homolog_clientes[variante] = {
                    "nombre": nombre_correcto,
                    "rut": rut_correcto,
                }
        p(f"  Clientes homologados:    {len(homolog_clientes)} entradas")
    except Exception as e:
        p(f"  ⚠ Error al leer hoja 'clientes': {e}")

    try:
        df_gen = leer_excel(ruta_homologacion, p, sheet_name="generadores")
        df_gen = df_gen.dropna(subset=["NOMBRE_VARIANTE"])
        for _, row in df_gen.iterrows():
            variante = normalizar_nombre_para_buscar(row["NOMBRE_VARIANTE"])
            nombre_correcto = str(row["NOMBRE_CORRECTO"]).strip() if pd.notna(row["NOMBRE_CORRECTO"]) else None
            if variante and nombre_correcto:
                homolog_generadores[variante] = nombre_correcto
        p(f"  Generadores homologados: {len(homolog_generadores)} entradas")
    except Exception as e:
        p(f"  ⚠ Error al leer hoja 'generadores': {e}")

    return homolog_clientes, homolog_generadores


def aplicar_homologacion_cliente(df, col_nombre, col_rut, homolog_clientes):
    if not homolog_clientes:
        return df

    def corregir(row):
        variante = normalizar_nombre_para_buscar(row[col_nombre])
        if variante in homolog_clientes:
            correccion = homolog_clientes[variante]
            nuevo_nombre = correccion["nombre"]
            nuevo_rut = correccion["rut"] if correccion["rut"] else row[col_rut]
            return pd.Series([nuevo_nombre, nuevo_rut])
        return pd.Series([row[col_nombre], row[col_rut]])

    df[[col_nombre, col_rut]] = df.apply(corregir, axis=1)
    return df


def aplicar_homologacion_generador(df, col_generador, homolog_generadores):
    if not homolog_generadores:
        return df

    def corregir(valor):
        variante = normalizar_nombre_para_buscar(valor)
        return homolog_generadores.get(variante, valor)

    df[col_generador] = df[col_generador].apply(corregir)
    return df


# ══════════════════════════════════════════════════════════════════
# FORMATO DEL ENCABEZADO
# ══════════════════════════════════════════════════════════════════
# Estas columnas se destacan con otro color porque no vienen tal cual de
# la planilla de origen: son derivadas o inferidas por el consolidador.
# Verlas distinto al abrir el archivo evita tratarlas como dato de terreno.
COLUMNAS_DESTACADAS = {
    "Origen ID",
    "Movimiento interempresa",
    "Destino inferido",
}

# Paleta Ambipar
COLOR_TEAL = "FF032024"   # fondo del encabezado normal
COLOR_LIMA = "FFCDFF00"   # texto del encabezado normal
COLOR_CREMA = "FFF5F4ED"  # fondo de las columnas destacadas


def formatear_encabezado(ws, columnas):
    """Pinta la fila 1: teal por defecto, crema en las columnas derivadas."""
    for i, nombre in enumerate(columnas, start=1):
        celda = ws.cell(row=1, column=i)
        if nombre in COLUMNAS_DESTACADAS:
            celda.font = Font(bold=True, color=COLOR_TEAL)
            celda.fill = PatternFill("solid", fgColor=COLOR_CREMA)
        else:
            celda.font = Font(bold=True, color=COLOR_LIMA)
            celda.fill = PatternFill("solid", fgColor=COLOR_TEAL)
    ws.freeze_panes = "A2"

def guardar_excel(df, ruta, p):
    for intento in range(1, MAX_REINTENTOS + 1):
        try:
            if ruta.exists():
                wb = load_workbook(ruta)
                if HOJA_DESTINO in wb.sheetnames:
                    del wb[HOJA_DESTINO]
                ws = wb.create_sheet(HOJA_DESTINO)
            else:
                wb = Workbook()
                ws = wb.active
                ws.title = HOJA_DESTINO

            ws.append(list(df.columns))
            for fila in df.itertuples(index=False):
                ws.append([None if str(v) in ("nan", "NaT", "None") else v for v in fila])

            formatear_encabezado(ws, list(df.columns))

            wb.save(ruta)
            p(f"  ✓ Guardado en: {ruta.name}")
            return
        except PermissionError:
            p(f"  ⚠ Archivo bloqueado — intento {intento}/{MAX_REINTENTOS}")
            if intento < MAX_REINTENTOS:
                time.sleep(ESPERA_REINTENTO)

    raise PermissionError(f"No se pudo guardar {ruta.name}. Ciérralo en Excel.")


# ══════════════════════════════════════════════════════════════════
# LOOKUPS
# ══════════════════════════════════════════════════════════════════
def cargar_lookups(rutas, p):
    p("\n── Cargando tablas de lookup ──")

    df_t = leer_excel(rutas["transportistas"], p, sheet_name="Hoja1", header=0)
    df_t = df_t[["Transportista", "RUT"]].dropna(subset=["Transportista"])
    df_t["Transportista"] = df_t["Transportista"].astype(str).str.strip()
    df_t["RUT"] = df_t["RUT"].astype(str).str.strip()
    transportistas = dict(zip(df_t["Transportista"], df_t["RUT"]))
    p(f"  Transportistas:     {len(transportistas)} entradas")

    df_m = leer_excel(rutas["sinader"], p, sheet_name="Clasificación Residuos", header=1)
    df_m = df_m[["TIPO", "CÓDIGOS SINADER"]].dropna(subset=["TIPO"])
    df_m["TIPO"] = df_m["TIPO"].astype(str).str.strip()
    df_m["CÓDIGOS SINADER"] = df_m["CÓDIGOS SINADER"].astype(str).str.strip()
    df_m = df_m.drop_duplicates(subset=["TIPO"])
    materiales = dict(zip(df_m["TIPO"], df_m["CÓDIGOS SINADER"]))
    p(f"  Materiales SINADER: {len(materiales)} tipos")

    df_d = leer_excel(rutas["destinatarios"], p, sheet_name=HOJA_DESTINATARIOS, header=1)
    cols = [
        "NOMBRE DE FANTASÍA", "COMUNA DE ESTABLECIMIENTO", "CÓDIGOS LER",
        "CÓDIGO ESTABLECIMIENTO SINADER", "RUT DESTINATARIO",
        "CÓDIGO DE TRATAMIENTO SINADER",
    ]
    df_d = df_d[cols].dropna(subset=["NOMBRE DE FANTASÍA"])
    for c in cols:
        df_d[c] = df_d[c].astype(str).str.strip()
    p(f"  Destinatarios:      {len(df_d)} entradas")

    return transportistas, materiales, df_d



# ══════════════════════════════════════════════════════════════════
# ID DE TRAZABILIDAD
# ══════════════════════════════════════════════════════════════════
# El consolidado ya no publica "Ticket de pesaje". En su lugar sale "ID",
# que toma el primer valor disponible en este orden de prioridad:
#     1) N° Guía Cliente   2) N° Guía Ecofibras   3) Ticket de pesaje
# y "N/A" si ninguna de las tres trae dato.
#
# "Origen ID" registra cuál de las tres se usó. Sin esa columna, un número
# en ID puede ser tres documentos distintos y no habría forma de saber cuál,
# que es justo lo que importa al reportar a SINADER.
#
# Cada procesar_*() deja las columnas de trabajo _guia_cliente y
# _guia_ecofibras; construir_id() las consume y luego las elimina.
VALORES_NULOS_ID = {
    "", "-", "--", ".", "0", "S/I", "N/A", "NA", "NONE", "NAN", "NAT",
    "SIN GUIA", "SIN GUÍA", "SIN TICKET", "SIN INFORMACION",
    "SIN INFORMACIÓN", "SIN HR ASOCIADO",
}


def _valor_id(v):
    """Normaliza un identificador. Devuelve None si está vacío o es placeholder."""
    if v is None:
        return None
    try:
        if pd.isna(v):
            return None
    except (TypeError, ValueError):
        pass
    s = str(v).strip()
    if s.upper() in VALORES_NULOS_ID:
        return None
    # Excel entrega los correlativos como float: "45954.0" → "45954"
    if s.endswith(".0") and s[:-2].isdigit():
        s = s[:-2]
    # Después de quitar el ".0" se vuelve a revisar: "0.0" o "000" también
    # son "sin dato" y el ID debe quedar N/A.
    if s.upper() in VALORES_NULOS_ID or (s.isdigit() and int(s) == 0):
        return None
    return s or None


# Contrato: si viene vacío o con un marcador de vacío ("-", "0", "N/A"...),
# se deja VACÍO en el consolidado. Los números que Excel entrega como decimal
# (261581.0) quedan enteros. Contratos con letras (por ejemplo "1A") se respetan.
VALORES_NULOS_CONTRATO = {
    "", "-", "--", "---", ".", "0", "S/I", "S/C", "N/A", "NA", "NONE", "NAN",
    "NAT", "SIN CONTRATO", "SIN INFORMACION", "SIN INFORMACIÓN",
}


def limpiar_contrato(v):
    """Devuelve el contrato limpio, o None si está vacío o es un marcador."""
    if v is None:
        return None
    try:
        if pd.isna(v):
            return None
    except (TypeError, ValueError):
        pass
    s = str(v).strip()
    if s.endswith(".0") and s[:-2].isdigit():
        s = s[:-2]
    if s.upper() in VALORES_NULOS_CONTRATO or (s.isdigit() and int(s) == 0):
        return None
    # Número de contrato como número (igual que en las planillas fuente).
    return int(s) if s.isdigit() else s


def construir_id(df, p):
    """Crea ID y Origen ID según la cadena de prioridad y descarta las auxiliares."""
    for col in ("_guia_cliente", "_guia_ecofibras"):
        if col not in df.columns:
            df[col] = None

    vacio = pd.Series([None] * len(df), index=df.index, dtype=object)
    cliente = df["_guia_cliente"].map(_valor_id)
    ecofibras = df["_guia_ecofibras"].map(_valor_id)
    ticket = df["Ticket de pesaje"].map(_valor_id) if "Ticket de pesaje" in df.columns else vacio

    df["ID"] = cliente.fillna(ecofibras).fillna(ticket).fillna("N/A")

    origen = vacio.copy()
    origen = origen.mask(ticket.notna(), "Ticket de pesaje")
    origen = origen.mask(ecofibras.notna(), "Guía Ecofibras")
    origen = origen.mask(cliente.notna(), "Guía cliente")
    df["Origen ID"] = origen.fillna("N/A")

    p("\n── Construcción de ID (Guía cliente → Guía Ecofibras → Ticket) ──")
    total = len(df)
    reparto = df["Origen ID"].value_counts().to_dict()
    for etiqueta in ("Guía cliente", "Guía Ecofibras", "Ticket de pesaje", "N/A"):
        n = int(reparto.get(etiqueta, 0))
        pct = f"{100 * n / total:.1f}%" if total else "0.0%"
        p(f"  • {etiqueta:<18} {n:>6} filas ({pct})")
    n_na = int((df["ID"] == "N/A").sum())
    if n_na:
        p(f"  ⚠ {n_na} filas sin identificador en ninguna de las tres columnas. REVISAR.")

    return df.drop(columns=["_guia_cliente", "_guia_ecofibras"])


# ══════════════════════════════════════════════════════════════════
# FUENTES
# ══════════════════════════════════════════════════════════════════
def procesar_bo(rutas, homolog_c, homolog_g, p):
    p("\n── BO San Bernardo ──")
    df = leer_tabla_nombrada(rutas["bo"], "Tabla_operacion", p)
    n_leidas = len(df)
    p(f"  • Filas leídas: {n_leidas}")

    # Filtro año
    df["Fecha"] = pd.to_datetime(df["Fecha"], errors="coerce")
    n_antes = len(df)
    df = df[df["Fecha"].dt.year >= AÑO_DESDE]
    n_excluidas = n_antes - len(df)
    p(f"  • Filtro año ≥ {AÑO_DESDE}: {len(df)} filas (excluidas: {n_excluidas})")

    df["Movimiento"] = "Traslado"
    df["Gestor"] = "AMBIPAR ENVIRONMENT CHILE"
    df["Transportista"] = "AMBIPAR ENVIRONMENT CHILE"
    df["Rut transportista"] = "96824110-9"
    df["Destino inferido"] = "No"
    df["Región"] = REGION_RM
    df["Movimiento interempresa"] = "No"  # el concepto solo aplica entre Ecofibras SB y GIRI
    df = df.rename(columns={"Comuna destino": "Comuna Destino"})

    # Filtro destino
    n_antes = len(df)
    df = df[df["Destino"].notna()]
    df = df[~df["Destino"].isin(["ECOFIBRAS SAN BERNARDO", "GIRI"])]
    n_excluidas = n_antes - len(df)
    p(f"  • Filtro Destino válido: {len(df)} filas (excluidas: {n_excluidas})")

    # Homologación
    n_cli_antes = df["Cliente"].nunique()
    df = aplicar_homologacion_cliente(df, "Cliente", "RUT", homolog_c)
    n_cli_despues = df["Cliente"].nunique()
    p(f"  • Homologación aplicada: clientes únicos {n_cli_antes} → {n_cli_despues}")

    df = aplicar_homologacion_generador(df, "Generador", homolog_g)

    # Alertas
    sin_patente = df[df["Patente de Camión"].isna()]
    if len(sin_patente) > 0:
        p(f"  ⚠ Filas sin patente: {len(sin_patente)} (SE MANTIENEN en el consolidado)")

    # Las fuentes sin guía igual deben exponer las columnas auxiliares:
    # construir_id() las espera presentes en todas las fuentes.
    for _c in ("_guia_cliente", "_guia_ecofibras"):
        if _c not in df.columns:
            df[_c] = None

    df = df[[
        "Fecha", "Mes", "Cliente", "RUT", "Gestor", "Contrato", "Generador",
        "Transportista", "Rut transportista", "Patente de Camión", "Ticket de pesaje",
        "_guia_cliente", "_guia_ecofibras",
        "Peso neto", "Unidad", "Destino", "Comuna Destino", "TIPO", "Movimiento",
        "Región", "Destino inferido", "Movimiento interempresa",
    ]]
    p(f"  ✓ BO final: {len(df)} filas")
    return df


def procesar_bo_valparaiso(rutas, homolog_c, homolog_g, p):
    p("\n── BO Valparaíso ──")
    df = leer_tabla_nombrada(rutas["bo_valparaiso"], "Tabla_operacion", p)
    n_leidas = len(df)
    p(f"  • Filas leídas: {n_leidas}")

    # Ajustes de columnas propios de esta fuente (no calzan 1 a 1 con BO San Bernardo)
    df = df.rename(columns={
        "Peso neto [kg]": "Peso neto",
        "Comuna destino": "Comuna Destino",
    })
    df["Unidad"] = "kg"

    # Filtro año
    df["Fecha"] = pd.to_datetime(df["Fecha"], errors="coerce")
    n_antes = len(df)
    df = df[df["Fecha"].dt.year >= AÑO_DESDE]
    n_excluidas = n_antes - len(df)
    p(f"  • Filtro año ≥ {AÑO_DESDE}: {len(df)} filas (excluidas: {n_excluidas})")

    df["Movimiento"] = "Traslado"
    df["Gestor"] = "AMBIPAR ENVIRONMENT CHILE"
    df["Transportista"] = "AMBIPAR ENVIRONMENT CHILE"
    df["Rut transportista"] = "96824110-9"
    df["Destino inferido"] = "No"
    df["Región"] = REGION_VALPARAISO
    df["Movimiento interempresa"] = "No"  # BO Valparaíso no traslada a plantas propias

    # Filtro destino (sin exclusiones internas: no aplica a Ecofibras/GIRI)
    n_antes = len(df)
    df = df[df["Destino"].notna()]
    n_excluidas = n_antes - len(df)
    p(f"  • Filtro Destino no vacío: {len(df)} filas (excluidas: {n_excluidas})")

    # Homologación
    n_cli_antes = df["Cliente"].nunique()
    df = aplicar_homologacion_cliente(df, "Cliente", "RUT", homolog_c)
    n_cli_despues = df["Cliente"].nunique()
    p(f"  • Homologación aplicada: clientes únicos {n_cli_antes} → {n_cli_despues}")

    df = aplicar_homologacion_generador(df, "Generador", homolog_g)

    # Alertas
    sin_patente = df[df["Patente de Camión"].isna()]
    if len(sin_patente) > 0:
        p(f"  ⚠ Filas sin patente: {len(sin_patente)} (SE MANTIENEN en el consolidado)")

    # Las fuentes sin guía igual deben exponer las columnas auxiliares:
    # construir_id() las espera presentes en todas las fuentes.
    for _c in ("_guia_cliente", "_guia_ecofibras"):
        if _c not in df.columns:
            df[_c] = None

    df = df[[
        "Fecha", "Mes", "Cliente", "RUT", "Gestor", "Contrato", "Generador",
        "Transportista", "Rut transportista", "Patente de Camión", "Ticket de pesaje",
        "_guia_cliente", "_guia_ecofibras",
        "Peso neto", "Unidad", "Destino", "Comuna Destino", "TIPO", "Movimiento",
        "Región", "Destino inferido", "Movimiento interempresa",
    ]]
    p(f"  ✓ BO Valparaíso final: {len(df)} filas")
    return df


# ══════════════════════════════════════════════════════════════════
# BO ADICIONALES (diciembre 2026) — se activan solas
#
# Cada una tiene su propio archivo, igual al de BO Talca (hoja "TRASLADOS BO",
# tabla "Tabla_operacion"). Mientras el archivo se llame
# "PENDIENTE BBDD BO ....xlsx" el código NO lo lee. Al quitar "PENDIENTE " del
# nombre, la BO entra sola en la próxima corrida. No hay que tocar el código.
# ══════════════════════════════════════════════════════════════════
BO_ADICIONALES_CENTRO = {
    "bo_la_calera": ("BO La Calera", "Región de Valparaíso"),
    "bo_san_antonio": ("BO San Antonio", "Región de Valparaíso"),
}


def procesar_bo_adicional_centro(rutas, clave, homolog_c, homolog_g, p):
    """BO adicional de Zona Centro (mismo formato que BO Valparaíso/Talca).
    Devuelve None si el archivo todavía está PENDIENTE o no existe."""
    nombre_bo, region_bo = BO_ADICIONALES_CENTRO[clave]
    ruta_bo = rutas.get(clave)
    if not ruta_bo or not Path(ruta_bo).exists():
        p(f"\n── {nombre_bo} ──\n  • Pendiente: no se lee (archivo con PENDIENTE en el nombre o aún no creado)")
        return None
    p(f"\n── {nombre_bo} ──")
    df = leer_tabla_nombrada(ruta_bo, "Tabla_operacion", p)
    n_leidas = len(df)
    p(f"  • Filas leídas: {n_leidas}")

    # Ajustes de columnas propios de esta fuente (no calzan 1 a 1 con BO San Bernardo)
    df = df.rename(columns={
        "Peso neto [kg]": "Peso neto",
        "Comuna destino": "Comuna Destino",
    })
    if "Unidad" not in df.columns:
        df["Unidad"] = "kg"
    df["Unidad"] = df["Unidad"].fillna("kg")

    # Filtro año
    df["Fecha"] = pd.to_datetime(df["Fecha"], errors="coerce")
    n_antes = len(df)
    df = df[df["Fecha"].dt.year >= AÑO_DESDE]
    n_excluidas = n_antes - len(df)
    p(f"  • Filtro año ≥ {AÑO_DESDE}: {len(df)} filas (excluidas: {n_excluidas})")

    df["Movimiento"] = "Traslado"
    df["Gestor"] = "AMBIPAR ENVIRONMENT CHILE"
    df["Transportista"] = "AMBIPAR ENVIRONMENT CHILE"
    df["Rut transportista"] = "96824110-9"
    df["Destino inferido"] = "No"
    df["Región"] = region_bo
    df["Movimiento interempresa"] = "No"  # la regla nacional se aplica después de combinar

    # Filtro destino (sin exclusiones internas: no aplica a Ecofibras/GIRI)
    n_antes = len(df)
    df = df[df["Destino"].notna()]
    n_excluidas = n_antes - len(df)
    p(f"  • Filtro Destino no vacío: {len(df)} filas (excluidas: {n_excluidas})")

    # Homologación
    n_cli_antes = df["Cliente"].nunique()
    df = aplicar_homologacion_cliente(df, "Cliente", "RUT", homolog_c)
    n_cli_despues = df["Cliente"].nunique()
    p(f"  • Homologación aplicada: clientes únicos {n_cli_antes} → {n_cli_despues}")

    df = aplicar_homologacion_generador(df, "Generador", homolog_g)

    # Alertas
    sin_patente = df[df["Patente de Camión"].isna()]
    if len(sin_patente) > 0:
        p(f"  ⚠ Filas sin patente: {len(sin_patente)} (SE MANTIENEN en el consolidado)")

    # Las fuentes sin guía igual deben exponer las columnas auxiliares:
    # construir_id() las espera presentes en todas las fuentes.
    for _c in ("_guia_cliente", "_guia_ecofibras"):
        if _c not in df.columns:
            df[_c] = None

    df = df[[
        "Fecha", "Mes", "Cliente", "RUT", "Gestor", "Contrato", "Generador",
        "Transportista", "Rut transportista", "Patente de Camión", "Ticket de pesaje",
        "_guia_cliente", "_guia_ecofibras",
        "Peso neto", "Unidad", "Destino", "Comuna Destino", "TIPO", "Movimiento",
        "Región", "Destino inferido", "Movimiento interempresa",
    ]]
    p(f"  ✓ {nombre_bo} final: {len(df)} filas")
    return df


def procesar_giri(rutas, transportistas, homolog_c, homolog_g, p):
    p("\n── GIRI ──")
    df = leer_tabla_nombrada(rutas["giri"], "INGRESO", p)
    n_leidas = len(df)
    p(f"  • Filas leídas: {n_leidas}")

    # Normalizar y filtrar Movimiento (la tabla trae filas vacías/fila Total al final)
    df["MOVIMIENTO"] = df["MOVIMIENTO"].astype(str).str.strip().str.upper()
    n_antes = len(df)
    df = df[df["MOVIMIENTO"].isin(["INGRESO", "TRASLADO"])]
    n_excluidas = n_antes - len(df)
    p(f"  • Filtro Movimiento válido (Ingreso/Traslado): {len(df)} filas (excluidas: {n_excluidas})")

    # Filtro año
    df["FECHA"] = pd.to_datetime(df["FECHA"], errors="coerce")
    n_antes = len(df)
    df = df[df["FECHA"].dt.year >= AÑO_DESDE]
    n_excluidas = n_antes - len(df)
    p(f"  • Filtro año ≥ {AÑO_DESDE}: {len(df)} filas (excluidas: {n_excluidas})")

    # Filtro cliente
    n_antes = len(df)
    df = df[df["CLIENTE"].notna()]
    df = df[~df["CLIENTE"].astype(str).str.strip().isin(["0"])]
    n_excluidas = n_antes - len(df)
    p(f"  • Filtro Cliente válido: {len(df)} filas (excluidas: {n_excluidas})")

    df["Unidad"] = "kg"

    es_traslado = df["MOVIMIENTO"].eq("TRASLADO")

    # Destino: si es Traslado, toma la columna DESTINO de la planilla;
    # si es Ingreso, sigue siendo GIRI por defecto (como antes)
    df["Destino"] = df["DESTINO"].astype(str).str.strip().where(es_traslado, "GIRI")

    # Comuna Destino: fija para Ingreso (QUILICURA); para Traslado se deja vacía
    # a propósito — el join global con BBDD DESTINATARIO.xlsx (más abajo en el
    # pipeline) ya la completa automáticamente cruzando por nombre de Destino.
    df["Comuna Destino"] = pd.NA
    df.loc[~es_traslado, "Comuna Destino"] = "QUILICURA"

    df["Movimiento"] = es_traslado.map({True: "Traslado", False: "Ingreso"})

    # Excluir traslados con Destino=ECOFIBRAS SAN BERNARDO: ese movimiento ya
    # queda registrado con su propio ticket de pesaje en el libro de Ingreso de
    # Ecofibras (CLIENTE=GIRI). Dejar ambas filas duplicaría el peso — mismo
    # criterio que usa BO San Bernardo y que se aplica en procesar_ecofibras().
    n_antes = len(df)
    df = df[~((es_traslado) & (df["Destino"].str.upper() == "ECOFIBRAS SAN BERNARDO"))]
    es_traslado = es_traslado.loc[df.index]
    n_excluidas = n_antes - len(df)
    p(f"  • Filtro Traslado→Ecofibras excluido (ya registrado en Ecofibras): {len(df)} filas (excluidas: {n_excluidas})")

    n_traslados = int(es_traslado.sum())
    p(f"  • Movimientos: {len(df) - n_traslados} Ingreso / {n_traslados} Traslado")

    df["Destino inferido"] = "No"
    df["Región"] = REGION_RM

    # Interempresa: Ecofibras → GIRI (ingreso con Cliente=ECOFIBRAS S.A).
    # El caso GIRI → Ecofibras ya no aparece aquí, se excluyó arriba para no duplicar.
    es_interempresa = df["CLIENTE"].astype(str).str.strip().eq("ECOFIBRAS S.A") & ~es_traslado
    df["Movimiento interempresa"] = es_interempresa.map({True: "Sí", False: "No"})
    n_interempresa = int(es_interempresa.sum())
    p(f"  • Movimientos interempresa (Ecofibras → GIRI): {n_interempresa}")

    df["Transportista"] = df["GESTOR"].astype(str).str.strip()
    df["Rut transportista"] = df["Transportista"].map(transportistas)

    # Alertas transportista
    sin_rut = df[df["Rut transportista"].isna()]["Transportista"].dropna().unique()
    if len(sin_rut) > 0:
        p(f"  ⚠ Gestores sin RUT en Transportistas: {len(sin_rut)}")
        for g in sin_rut[:5]:
            p(f"     → '{g}'")

    df = df.rename(columns={
        "FECHA": "Fecha",
        "MES": "Mes",
        "CLIENTE": "Cliente",
        "RUT CLIENTE": "RUT",
        "GESTOR": "Gestor",
        "GENERADOR": "Generador",
        "N° CONTRATO": "Contrato",
        "PATENTE DE CAMIÓN": "Patente de Camión",
        "TICKET DE PESAJE": "Ticket de pesaje",
        "PESO NETO KG": "Peso neto",
    })

    # GIRI trae una sola columna de guía y es la del cliente: la numeración
    # es heterogénea (1 a 8 dígitos), propia del documento que emite el
    # generador, no un correlativo interno.
    for _c in ("N° DE GUÍA", "N° GUÍA", "N° DE GUIA"):
        if _c in df.columns:
            df["_guia_cliente"] = limpiar_texto_serie(df[_c])
            break
    else:
        df["_guia_cliente"] = None
    df["_guia_ecofibras"] = None

    # Homologación
    n_cli_antes = df["Cliente"].nunique()
    df = aplicar_homologacion_cliente(df, "Cliente", "RUT", homolog_c)
    n_cli_despues = df["Cliente"].nunique()
    p(f"  • Homologación aplicada: clientes únicos {n_cli_antes} → {n_cli_despues}")

    df = aplicar_homologacion_generador(df, "Generador", homolog_g)

    # Las fuentes sin guía igual deben exponer las columnas auxiliares:
    # construir_id() las espera presentes en todas las fuentes.
    for _c in ("_guia_cliente", "_guia_ecofibras"):
        if _c not in df.columns:
            df[_c] = None

    df = df[[
        "Fecha", "Mes", "Cliente", "RUT", "Gestor", "Contrato", "Generador",
        "Transportista", "Rut transportista", "Patente de Camión", "Ticket de pesaje",
        "_guia_cliente", "_guia_ecofibras",
        "Peso neto", "Unidad", "Destino", "Comuna Destino", "TIPO", "Movimiento",
        "Región", "Destino inferido", "Movimiento interempresa",
    ]]
    p(f"  ✓ GIRI final: {len(df)} filas")
    return df


def procesar_ecofibras(rutas, transportistas, homolog_c, homolog_g, p):
    p("\n── Ecofibras San Bernardo ──")
    df = leer_tabla_nombrada(rutas["ecofibras"], "INGRESO", p)
    n_leidas = len(df)
    p(f"  • Filas leídas: {n_leidas}")

    # Normalizar y filtrar Movimiento (la tabla trae filas vacías al final)
    df["MOVIMIENTO"] = df["MOVIMIENTO"].astype(str).str.strip().str.upper()
    n_antes = len(df)
    df = df[df["MOVIMIENTO"].isin(["INGRESO", "TRASLADO"])]
    n_excluidas = n_antes - len(df)
    p(f"  • Filtro Movimiento válido (Ingreso/Traslado): {len(df)} filas (excluidas: {n_excluidas})")

    # Filtro año
    df["FECHA"] = pd.to_datetime(df["FECHA"], errors="coerce")
    n_antes = len(df)
    df = df[df["FECHA"].dt.year >= AÑO_DESDE]
    n_excluidas = n_antes - len(df)
    p(f"  • Filtro año ≥ {AÑO_DESDE}: {len(df)} filas (excluidas: {n_excluidas})")

    df["Unidad"] = "kg"

    es_traslado = df["MOVIMIENTO"].eq("TRASLADO")

    # Destino: si es Traslado, toma la columna DESTINO de la planilla;
    # si es Ingreso, sigue siendo ECOFIBRAS SAN BERNARDO por defecto (como antes)
    df["Destino"] = df["DESTINO"].astype(str).str.strip().where(es_traslado, "ECOFIBRAS SAN BERNARDO")

    # Comuna Destino: fija para Ingreso (SAN BERNARDO); para Traslado se deja vacía
    # a propósito — el join global con BBDD DESTINATARIO.xlsx más adelante en el
    # pipeline ya la completa automáticamente cruzando por nombre de Destino.
    df["Comuna Destino"] = pd.NA
    df.loc[~es_traslado, "Comuna Destino"] = "SAN BERNARDO"

    df["Movimiento"] = es_traslado.map({True: "Traslado", False: "Ingreso"})

    # Excluir traslados con Destino=GIRI: ese movimiento ya queda registrado
    # con su propio ticket de pesaje en el libro de Ingreso de GIRI (CLIENTE=ECOFIBRAS S.A).
    # Dejar ambas filas duplicaría el peso — mismo criterio que usa BO San Bernardo.
    n_antes = len(df)
    df = df[~((es_traslado) & (df["Destino"].str.upper() == "GIRI"))]
    es_traslado = es_traslado.loc[df.index]
    n_excluidas = n_antes - len(df)
    p(f"  • Filtro Traslado→GIRI excluido (ya registrado en GIRI): {len(df)} filas (excluidas: {n_excluidas})")

    n_traslados = int(es_traslado.sum())
    p(f"  • Movimientos: {len(df) - n_traslados} Ingreso / {n_traslados} Traslado")

    df["Destino inferido"] = "No"
    df["Región"] = REGION_RM
    df["Transportista"] = df["GESTOR"].astype(str).str.strip()
    df["Rut transportista"] = df["Transportista"].map(transportistas)

    # Interempresa: GIRI → Ecofibras (ingreso con Cliente=GIRI).
    # El caso Ecofibras → GIRI ya no aparece aquí, se excluyó arriba para no duplicar.
    es_interempresa = df["CLIENTE"].astype(str).str.strip().str.upper().eq("GIRI") & ~es_traslado
    df["Movimiento interempresa"] = es_interempresa.map({True: "Sí", False: "No"})
    n_interempresa = int(es_interempresa.sum())
    p(f"  • Movimientos interempresa (GIRI → Ecofibras): {n_interempresa}")

    # Alertas transportista
    sin_rut = df[df["Rut transportista"].isna()]["Transportista"].dropna().unique()
    if len(sin_rut) > 0:
        p(f"  ⚠ Gestores sin RUT en Transportistas: {len(sin_rut)}")
        for g in sin_rut[:5]:
            p(f"     → '{g}'")

    df = df.rename(columns={
        "FECHA": "Fecha",
        "MES": "Mes",
        "CLIENTE": "Cliente",
        "RUT CLIENTE": "RUT",
        "GESTOR": "Gestor",
        "GENERADOR": "Generador",
        "N° CONTRATO": "Contrato",
        "PATENTE CAMIÓN": "Patente de Camión",
        "TICKET DE PESAJE": "Ticket de pesaje",
        "PESO NETO KG": "Peso neto",
    })

    # Ecofibras San Bernardo tiene una sola columna de guía, "N° GUÍAS", y es
    # la del cliente: cruzada contra la hoja ESTADO DE PAGO coincide 248/248
    # con N° GUÍA CLIENTE y casi nada con N° GUÍA ECOFIBRAS.
    for _c in ("N° GUÍAS", "N° GUÍA CLIENTE", "N° GUIAS"):
        if _c in df.columns:
            df["_guia_cliente"] = limpiar_texto_serie(df[_c])
            break
    else:
        df["_guia_cliente"] = None
    df["_guia_ecofibras"] = None

    # Homologación
    n_cli_antes = df["Cliente"].nunique()
    df = aplicar_homologacion_cliente(df, "Cliente", "RUT", homolog_c)
    n_cli_despues = df["Cliente"].nunique()
    p(f"  • Homologación aplicada: clientes únicos {n_cli_antes} → {n_cli_despues}")

    df = aplicar_homologacion_generador(df, "Generador", homolog_g)

    # Las fuentes sin guía igual deben exponer las columnas auxiliares:
    # construir_id() las espera presentes en todas las fuentes.
    for _c in ("_guia_cliente", "_guia_ecofibras"):
        if _c not in df.columns:
            df[_c] = None

    df = df[[
        "Fecha", "Mes", "Cliente", "RUT", "Gestor", "Contrato", "Generador",
        "Transportista", "Rut transportista", "Patente de Camión", "Ticket de pesaje",
        "_guia_cliente", "_guia_ecofibras",
        "Peso neto", "Unidad", "Destino", "Comuna Destino", "TIPO", "Movimiento",
        "Región", "Destino inferido", "Movimiento interempresa",
    ]]
    p(f"  ✓ Ecofibras final: {len(df)} filas")
    return df


def procesar_proveedores(rutas, transportistas, homolog_c, homolog_g, p):
    p("\n── Proveedores ──")
    df = leer_tabla_nombrada(rutas["proveedores"], "Tabla2", p)
    n_leidas = len(df)
    p(f"  • Filas leídas: {n_leidas}")

    # Filtro año
    df["Fecha"] = pd.to_datetime(df["Fecha"], errors="coerce")
    n_antes = len(df)
    df = df[df["Fecha"].dt.year >= AÑO_DESDE]
    n_excluidas = n_antes - len(df)
    p(f"  • Filtro año ≥ {AÑO_DESDE}: {len(df)} filas (excluidas: {n_excluidas})")

    df = df.rename(columns={
        "RUT CLIENTE": "RUT",
        # La columna se llama "N° Guía" pero opera como ticket de pesaje;
        # esta fuente no aporta guía, así que el ID sale del ticket.
        "N° Guía": "Ticket de pesaje",
        "Cantidad (Kg)": "Peso neto",
        "Patente": "Patente de Camión",
        "Destinatario": "Destino",
    })
    df["Unidad"] = "kg"
    df["Movimiento"] = "Traslado externo"
    df["Contrato"] = None
    df["Destino inferido"] = "No"
    df["Región"] = REGION_RM
    df["Movimiento interempresa"] = "No"
    df["Transportista"] = df["Gestor"].astype(str).str.strip()
    df["Rut transportista"] = df["Transportista"].map(transportistas)

    # Alertas transportista
    sin_rut = df[df["Rut transportista"].isna()]["Transportista"].dropna().unique()
    if len(sin_rut) > 0:
        p(f"  ⚠ Gestores sin RUT en Transportistas: {len(sin_rut)}")
        for g in sin_rut[:5]:
            p(f"     → '{g}'")

    # Homologación
    n_cli_antes = df["Cliente"].nunique()
    df = aplicar_homologacion_cliente(df, "Cliente", "RUT", homolog_c)
    n_cli_despues = df["Cliente"].nunique()
    p(f"  • Homologación aplicada: clientes únicos {n_cli_antes} → {n_cli_despues}")

    df = aplicar_homologacion_generador(df, "Generador", homolog_g)

    # Las fuentes sin guía igual deben exponer las columnas auxiliares:
    # construir_id() las espera presentes en todas las fuentes.
    for _c in ("_guia_cliente", "_guia_ecofibras"):
        if _c not in df.columns:
            df[_c] = None

    df = df[[
        "Fecha", "Mes", "Cliente", "RUT", "Gestor", "Contrato", "Generador",
        "Transportista", "Rut transportista", "Patente de Camión", "Ticket de pesaje",
        "_guia_cliente", "_guia_ecofibras",
        "Peso neto", "Unidad", "Destino", "Comuna Destino", "TIPO", "Movimiento",
        "Región", "Destino inferido", "Movimiento interempresa",
    ]]
    p(f"  ✓ Proveedores final: {len(df)} filas")
    return df


def procesar_tradicionales(rutas, homolog_c, p):
    p("\n── Tradicionales ──")
    p("  • Fuente: tabla 'Analizado' ya actualizada en BBDD TRADICIONALES.xlsx")

    # ⚠️ REGISTRO INICIAL — GARANTÍA DE NO PERDER FILAS
    df = leer_tabla_nombrada(rutas["tradicionales"], "Analizado", p)
    n_leidas = len(df)
    p(f"  • Filas leídas de 'Analizado': {n_leidas}")

    # Tipos base
    df["Fec_salida"] = pd.to_datetime(df["Fec_salida"], errors="coerce")
    df["Rut"] = pd.to_numeric(df["Rut"], errors="coerce")
    df["Contratato"] = pd.to_numeric(df["Contratato"], errors="coerce")
    df["Peso Final [kg]"] = pd.to_numeric(df["Peso Final [kg]"], errors="coerce")
    df["RtHruFol"] = pd.to_numeric(df["RtHruFol"], errors="coerce")

    if "Camiones.Patente" in df.columns:
        df["Camiones.Patente"] = limpiar_texto_serie(df["Camiones.Patente"])
    else:
        df["Camiones.Patente"] = None

    if "Destino" in df.columns:
        df["Destino"] = limpiar_texto_serie(df["Destino"])
    else:
        df["Destino"] = None

    # Filtro camión T0000: código de rutas no financiadas, no se consideran en el consolidado
    if "camion" in df.columns:
        n_antes = len(df)
        df = df[df["camion"].astype(str).str.strip().str.upper() != "T0000"]
        p(f"  • Filtro camión ≠ 'T0000' (rutas no financiadas): {len(df)} filas  (excluidas: {n_antes - len(df)})")
    else:
        p("  ⚠ Columna 'camion' no encontrada en 'Analizado' — no se pudo aplicar el filtro T0000")

    # Filtro año
    n_antes = len(df)
    df = df[df["Fec_salida"].dt.year >= AÑO_DESDE]
    p(f"  • Filtro año ≥ {AÑO_DESDE}: {len(df)} filas  (excluidas: {n_antes - len(df)})")

    # Renombres / columnas derivadas
    df = df.rename(columns={
        "Fec_salida": "Fecha",
        "Raz_social": "Cliente",
        "Rut": "RUT",
        "Contratato": "Contrato",
        # RtHruFol es la hoja de ruta, no una guía de despacho.
        "RtHruFol": "Ticket de pesaje",
        "Peso Final [kg]": "Peso neto",
        "Camiones.Patente": "Patente de Camión",
    })

    df["Mes"] = df["Fecha"].apply(nombre_mes)
    df["Gestor"] = "AMBIPAR ENVIRONMENT CHILE"
    df["Generador"] = df["Cliente"]
    df["Transportista"] = "AMBIPAR ENVIRONMENT CHILE"
    df["Rut transportista"] = "96824110-9"
    df["Unidad"] = "kg"
    df["TIPO"] = "ASIMILABLE A DOMICILIARIO"
    df["Movimiento"] = "Traslado"
    df["Destino inferido"] = "No"
    df["Región"] = REGION_RM
    df["Movimiento interempresa"] = "No"

    # Reemplazos equivalentes a Power Query
    reemplazos_cliente = {
        "GESTION VIAL S.A.": "GESTION VIAL S.A",
        "INMOBILIARIA RECONQUISTA S.A.": "INMOBILIARIA RECONQUISTA S.A",
        "INMOBILIARIA Y CONSTRUCTORA PEDRO DE VALDIVIA II S.A.": "INMOBILIARIA Y CONSTRUCTORA PEDRO DE VALDIVIA II S.A",
        "KOMATSU CHILE S.A.": "KOMATSU CHILE S.A",
        "LINDE GAS CHILE S.A.": "LINDE GAS CHILE S.A",
        "SACYR CHILE SA": "SACYR CHILE S.A",
        "SERVICIOS AVO II SpA": "SERVICIOS AVO II SPA",
        "SODEXO CHILE SPA.": "SODEXO CHILE SPA",
        "Servicios COVI SpA": "SERVICIOS COVI SPA",
    }
    df["Cliente"] = df["Cliente"].replace(reemplazos_cliente)

    # Filtros como en la consulta final de trazabilidad
    n_antes = len(df)
    df = df[df["estado"] == "C"]
    p(f"  • Filtro estado = 'C': {len(df)} filas  (excluidas: {n_antes - len(df)})")

    n_antes = len(df)
    df = df[df["Peso neto"].fillna(0) != 0]
    p(f"  • Filtro Peso neto ≠ 0: {len(df)} filas  (excluidas: {n_antes - len(df)})")

    # Homologación ANTES de inferir destino
    n_cli_antes = df["Cliente"].nunique(dropna=True)
    df = aplicar_homologacion_cliente(df, "Cliente", "RUT", homolog_c)
    n_cli_despues = df["Cliente"].nunique(dropna=True)
    p(f"  • Homologación aplicada: clientes únicos {n_cli_antes} → {n_cli_despues}")

    # ⚠️ ALERTA: Filas incompletas (sin patente, sin destino, sin ticket)
    sin_patente = df[df["Patente de Camión"].isna()]
    sin_ticket = df[df["Ticket de pesaje"].isna()]
    sin_destino = df[df["Destino"].isna()]
    if len(sin_patente) > 0:
        p(f"  ⚠ Filas sin patente: {len(sin_patente)} (SE MANTIENEN en el consolidado)")
    if len(sin_ticket) > 0:
        p(f"  ⚠ Filas sin ticket de pesaje: {len(sin_ticket)} (SE MANTIENEN en el consolidado)")
    if len(sin_destino) > 0:
        p(f"  ⚠ Filas sin destino: {len(sin_destino)} (se van a inferir o marcar pendiente)")

    # Inferencia de destino SOLO si está vacío
    df["Destino"] = limpiar_texto_serie(df["Destino"])

    df_con_dest = df[df["Destino"].notna()].copy()
    destino_frecuente = (
        df_con_dest.groupby("Cliente")["Destino"]
        .agg(lambda x: x.value_counts().index[0] if len(x) > 0 else None)
        .to_dict()
    )

    def resolver_destino(row):
        destino_actual = row["Destino"]
        if pd.notna(destino_actual) and str(destino_actual).strip() not in ("", "None", "nan"):
            return pd.Series([destino_actual, "No"])

        destino_hist = destino_frecuente.get(row["Cliente"])
        if pd.notna(destino_hist) and str(destino_hist).strip() not in ("", "None", "nan"):
            return pd.Series([destino_hist, "Sí (frecuencia)"])

        # Sin fallback automático: si no hay destino confirmado, marcar pendiente
        return pd.Series([None, "Pendiente revisión"])

    res = df.apply(resolver_destino, axis=1)
    df["Destino"] = res[0]
    df["Destino inferido"] = res[1]

    n_inferidos = (df["Destino inferido"] == "Sí (frecuencia)").sum()
    n_pendientes = (df["Destino inferido"] == "Pendiente revisión").sum()
    p(f"  • Destinos inferidos por frecuencia: {n_inferidos}")
    p(f"  • Destinos pendientes de revisión:   {n_pendientes}")

    # La comuna se completa después con Destinatarios
    df["Comuna Destino"] = None

    # ⚠️ GARANTÍA: Seleccionar columnas SIN perder filas
    # Las fuentes sin guía igual deben exponer las columnas auxiliares:
    # construir_id() las espera presentes en todas las fuentes.
    for _c in ("_guia_cliente", "_guia_ecofibras"):
        if _c not in df.columns:
            df[_c] = None

    df = df[[
        "Fecha", "Mes", "Cliente", "RUT", "Gestor", "Contrato", "Generador",
        "Transportista", "Rut transportista", "Patente de Camión", "Ticket de pesaje",
        "_guia_cliente", "_guia_ecofibras",
        "Peso neto", "Unidad", "Destino", "Comuna Destino", "TIPO", "Movimiento",
        "Región", "Destino inferido", "Movimiento interempresa",
    ]]

    # ⚠️ VALIDACIÓN CRÍTICA: ¿Se perdieron filas?
    n_finales = len(df)
    if n_finales < n_leidas:
        p(f"  ⚠ ALERTA: Se perdieron {n_leidas - n_finales} filas")
        p(f"     Entrada: {n_leidas} | Salida: {n_finales}")
        p(f"     (Esto no debería ocurrir — revisar filtros)")
    elif n_finales == n_leidas:
        p(f"  ✓ Garantía cumplida: 0 filas perdidas ({n_finales} = {n_leidas})")
    else:
        p(f"  ⚠ Filas ganadas (?): {n_finales} > {n_leidas}")

    p(f"  ✓ Tradicionales final: {n_finales} filas")
    return df


# ══════════════════════════════════════════════════════════════════
# PIPELINE
# ══════════════════════════════════════════════════════════════════
# ══════════════════════════════════════════════════════════════════
# CRUCE CON DESTINATARIOS (hoja NACIONAL): bloque común RM · SUR · NORTE
# ──────────────────────────────────────────────────────────────────
# Este bloque es IDÉNTICO en los tres consolidadores (web y PC).
#
# Reglas (diciembre 2026):
#   1. La fuente de verdad es la hoja NACIONAL de BBDD_DESTINATARIO.
#      El código solo la lee: nunca borra ni modifica filas del maestro.
#   2. Cada movimiento se cruza con UN establecimiento. El establecimiento
#      se identifica por NOMBRE DE FANTASÍA normalizado + CÓDIGO
#      ESTABLECIMIENTO SINADER, y debe tener registrado el LER del
#      movimiento.
#   3. El nombre tiene que ser IGUAL al de NACIONAL. Solo se toleran
#      tildes, mayúsculas, puntos y espacios dobles. No hay coincidencias
#      parciales ("IRAR" no es "IRAR LOS ÁNGELES") ni "el primero que
#      aparezca".
#   4. La comuna NO es parte de la clave: solo desempata cuando hay dos
#      establecimientos con el mismo nombre y LER (y después la región).
#      Si aun así queda más de uno, no se adivina.
#   5. Si no hay coincidencia exacta y única, la fila queda "SIN CRUCE"
#      en RUT DESTINATARIO, CÓDIGO ESTABLECIMIENTO SINADER y CÓDIGO DE
#      TRATAMIENTO SINADER. Nunca se le asigna otro destino. El Destino
#      queda tal como venía en la planilla de origen.
#   6. Un código de establecimiento no numérico (o vacío) se convierte en 0.
#   7. Las filas sin cruce van a la hoja "SIN CRUCE DESTINATARIOS" del
#      consolidado, con el motivo y sugerencias para corregir.
#      Las sugerencias son solo una ayuda: NO se asignan.
# ══════════════════════════════════════════════════════════════════
import re as _re_dc
import unicodedata as _ud_dc
import difflib as _difflib_dc

SIN_CRUCE = "SIN CRUCE"
HOJA_SIN_CRUCE = "SIN CRUCE DESTINATARIOS"
_DC_COLS_MAESTRO = ["RUT DESTINATARIO", "CÓDIGO ESTABLECIMIENTO SINADER", "CÓDIGO DE TRATAMIENTO SINADER"]
_DC_COLS_REGION = [
    "REGIÓN DE ESTABLECIMIENTO NORMALIZADA_ORIGINAL", "REGIÓN DE ESTABLECIMIETNO",
    "REGIÓN DE ESTABLECIMIENTO", "REGION DE ESTABLECIMIENTO", "REGIÓN", "REGION",
]
# Palabras que no sirven para sugerir un destino parecido.
_DC_GENERICAS = {"S", "A", "SA", "SPA", "LTDA", "LIMITADA", "CHILE", "DE", "DEL", "LA", "EL",
                 "LOS", "LAS", "Y", "PLANTA", "RELLENO", "VERTEDERO", "SANITARIO", "BO"}


def _dc_vacio(x):
    if x is None:
        return True
    try:
        if pd.isna(x):
            return True
    except (TypeError, ValueError):
        pass
    return str(x).strip().lower() in {"", "nan", "none", "nat"}


def _dc_limpio(x):
    return None if _dc_vacio(x) else str(x).strip()


def _dc_txt(x):
    """Normaliza un nombre para comparar: mayúsculas, sin tildes, sin puntuación."""
    if _dc_vacio(x):
        return ""
    s = _ud_dc.normalize("NFKD", str(x).upper()).encode("ascii", "ignore").decode("ascii")
    s = s.replace(".", "")
    s = _re_dc.sub(r"[^A-Z0-9]+", " ", s)
    return _re_dc.sub(r"\s+", " ", s).strip()


def _dc_region(x):
    n = _dc_txt(x)
    for pref in ("REGION DEL ", "REGION DE ", "REGION "):
        if n.startswith(pref):
            n = n[len(pref):]
    return n.replace("METROPOLITANA DE SANTIAGO", "METROPOLITANA").strip()


def _dc_ler(x):
    """'20 01 01', '200101', '20-01-01' → '200101'. Lo que no es LER queda como texto."""
    t = _dc_txt(x)
    d = _re_dc.sub(r"\D", "", t)
    return d if len(d) == 6 else t


def _dc_lers(x):
    if _dc_vacio(x):
        return []
    partes = _re_dc.split(r"[;,\n\r/|]+", str(x))
    return [l for l in (_dc_ler(p) for p in partes) if l]


def _dc_numero(x, si_no_numerico):
    """Número entero desde Excel ('5484253', '5484253.0', '5.484.253')."""
    if _dc_vacio(x):
        return si_no_numerico
    s = str(x).strip()
    if _re_dc.fullmatch(r"\d{1,3}(\.\d{3})+", s):
        s = s.replace(".", "")
    try:
        v = float(s.replace(",", "."))
    except ValueError:
        return si_no_numerico
    if v != v or v in (float("inf"), float("-inf")) or v != int(v):
        return si_no_numerico
    return int(v)


def codigo_establecimiento(x):
    """Regla de la base: un código de establecimiento no numérico se convierte en 0."""
    return _dc_numero(x, 0)


def _dc_tratamiento(x):
    n = _dc_numero(x, None)
    return n if n is not None else _dc_limpio(x)


def _dc_preparar_maestro(df_dest):
    """Una fila por establecimiento × LER, con la fila de Excel de la hoja NACIONAL."""
    col_region = next((c for c in _DC_COLS_REGION if c in df_dest.columns), None)
    filas = []
    for idx, r in df_dest.iterrows():
        k = _dc_txt(r.get("NOMBRE DE FANTASÍA"))
        if not k:
            continue
        base = {
            # header=1 → fila 1 título, fila 2 encabezado, el índice 0 es la fila 3.
            "fila": int(idx) + 3 if isinstance(idx, (int,)) or str(idx).isdigit() else None,
            "nombre": str(r.get("NOMBRE DE FANTASÍA")).strip(),
            "k_nombre": k,
            "codigo": codigo_establecimiento(r.get("CÓDIGO ESTABLECIMIENTO SINADER")),
            "rut": _dc_limpio(r.get("RUT DESTINATARIO")),
            "trat": _dc_tratamiento(r.get("CÓDIGO DE TRATAMIENTO SINADER")),
            "comuna": _dc_limpio(r.get("COMUNA DE ESTABLECIMIENTO")),
            "k_comuna": _dc_txt(r.get("COMUNA DE ESTABLECIMIENTO")),
            "k_region": _dc_region(r.get(col_region)) if col_region else "",
        }
        for l in (_dc_lers(r.get("CÓDIGOS LER")) or [""]):
            filas.append({**base, "k_ler": l})
    por_nombre = {}
    for f in filas:
        por_nombre.setdefault(f["k_nombre"], []).append(f)
    return filas, por_nombre


def _dc_describe(cands, max_n=5):
    vistos, out = set(), []
    for c in cands:
        clave = (c["k_nombre"], c["codigo"])
        if clave in vistos:
            continue
        vistos.add(clave)
        out.append(f"{c['nombre']} (cód. {c['codigo']}, {c['comuna'] or 's/comuna'}, fila {c['fila']})")
    extra = f" y {len(vistos) - max_n} más" if len(vistos) > max_n else ""
    return "; ".join(out[:max_n]) + extra


def _dc_sugerencias(k_nombre, por_nombre):
    """Nombres de NACIONAL parecidos. Solo para el reporte: nunca se asignan."""
    tokens = {t for t in k_nombre.split() if t not in _DC_GENERICAS and len(t) >= 3}
    parecidos = [n for n in por_nombre if tokens & set(n.split())]
    parecidos += [n for n in _difflib_dc.get_close_matches(k_nombre, list(por_nombre), n=3, cutoff=0.8)
                  if n not in parecidos]
    cands = [c for n in parecidos for c in por_nombre[n]]
    return ("Parecidos en NACIONAL (no se asignaron): " + _dc_describe(cands)) if cands else ""


def _dc_resolver(por_nombre, k_nombre, k_ler, k_comuna, k_region):
    """Devuelve (fila_maestro | None, motivo, detalle)."""
    if not k_nombre:
        return None, "Movimiento sin destino", ""
    cands = por_nombre.get(k_nombre)
    if not cands:
        return None, "El destino no existe con ese nombre en la hoja NACIONAL", _dc_sugerencias(k_nombre, por_nombre)
    if not k_ler:
        return None, "El movimiento no tiene código LER", "Establecimientos: " + _dc_describe(cands)
    con_ler = [c for c in cands if c["k_ler"] == k_ler]
    if not con_ler:
        lers = sorted({c["k_ler"] for c in cands if c["k_ler"]})
        lers_txt = ", ".join(f"{l[:2]} {l[2:4]} {l[4:]}" if len(l) == 6 and l.isdigit() else l for l in lers)
        return (None, f"El destino existe en NACIONAL pero no tiene registrado ese LER",
                f"LER registrados: {lers_txt}")

    def _establecimientos(lista):
        return {(c["k_nombre"], c["codigo"]) for c in lista}

    # "Familia" del nombre: establecimientos cuyo nombre EMPIEZA con el nombre
    # escrito y tienen el mismo LER. Ej.: "HIDRONOR" (Pudahuel) también es el
    # comienzo de "HIDRONOR CHILE S.A (COPIULEMU)". Si la planilla dice solo
    # "HIDRONOR", no se sabe a cuál fue: la comuna o la región tienen que
    # dejar uno solo, y ese uno tiene que ser el de nombre exacto.
    pref = k_nombre + " "
    familia = [c for n, lista in por_nombre.items() if n.startswith(pref)
               for c in lista if c["k_ler"] == k_ler]
    candidatos = con_ler + familia
    if len(_establecimientos(candidatos)) > 1 and k_comuna:
        f = [c for c in candidatos if c["k_comuna"] == k_comuna]
        candidatos = f or candidatos
    if len(_establecimientos(candidatos)) > 1 and k_region:
        f = [c for c in candidatos if c["k_region"] and c["k_region"] == k_region]
        candidatos = f or candidatos
    if len(_establecimientos(candidatos)) > 1:
        return (None, f"Ambiguo: {len(_establecimientos(candidatos))} establecimientos posibles para ese nombre y LER",
                "Candidatos (no se asignaron): " + _dc_describe(candidatos))
    if candidatos[0]["k_nombre"] != k_nombre:
        return (None, "El destino no existe con ese nombre en la hoja NACIONAL",
                "Parecido en NACIONAL (no se asignó): " + _dc_describe(candidatos))
    con_ler = candidatos
    if len({(c["rut"], c["trat"]) for c in con_ler}) > 1:
        detalle = "; ".join(f"fila {c['fila']}: RUT {c['rut']}, trat. {c['trat']}" for c in con_ler)
        return None, "Ambiguo: el establecimiento tiene más de un RUT o tratamiento para ese LER", detalle
    return con_ler[0], "", ""


def _dc_claves(df):
    def col(nombre):
        return df[nombre] if nombre in df.columns else pd.Series([None] * len(df), index=df.index)
    return pd.DataFrame({
        "k_nombre": col("Destino").map(_dc_txt),
        "k_ler": col("CÓDIGOS SINADER").map(_dc_ler),
        "k_comuna": col("Comuna Destino").map(_dc_txt),
        "k_region": col("Región").map(_dc_region),
    }, index=df.index)


def _dc_unir_destinatarios(df, df_dest, p):
    p("\n── Cruce con DESTINATARIOS (hoja NACIONAL · nombre exacto + LER · único por establecimiento) ──")
    df = df.copy()
    for c in ["Destino", "Comuna Destino"] + _DC_COLS_MAESTRO:
        if c not in df.columns:
            df[c] = None
    for c in ["Destino", "Comuna Destino"] + _DC_COLS_MAESTRO:
        df[c] = df[c].astype(object)

    filas, por_nombre = _dc_preparar_maestro(df_dest)
    n_est = len({(f["k_nombre"], f["codigo"]) for f in filas})
    p(f"  Maestro NACIONAL: {len(df_dest)} filas · {n_est} establecimientos · {len(filas)} pares establecimiento+LER")
    sin_codigo = sorted({f["nombre"] for f in filas if f["codigo"] == 0})
    if sin_codigo:
        p(f"  ⚠ Establecimientos con código no numérico o vacío (se usa 0): {sin_codigo[:10]}")

    claves = _dc_claves(df)
    combos = claves.drop_duplicates()
    resultado = {}
    for t in combos.itertuples(index=False):
        resultado[tuple(t)] = _dc_resolver(por_nombre, t.k_nombre, t.k_ler, t.k_comuna, t.k_region)

    n_ok, n_sin, comunas_corregidas = 0, 0, {}
    sin_detalle = {}
    for idx, t in zip(claves.index, claves.itertuples(index=False)):
        m, motivo, _ = resultado[tuple(t)]
        if m is None:
            df.at[idx, "RUT DESTINATARIO"] = SIN_CRUCE
            df.at[idx, "CÓDIGO ESTABLECIMIENTO SINADER"] = SIN_CRUCE
            df.at[idx, "CÓDIGO DE TRATAMIENTO SINADER"] = SIN_CRUCE
            n_sin += 1
            orig = df.at[idx, "__origen__"] if "__origen__" in df.columns else ""
            k = (df.at[idx, "Destino"], df.at[idx, "CÓDIGOS SINADER"] if "CÓDIGOS SINADER" in df.columns else None, motivo)
            sin_detalle.setdefault(k, [0, set()])
            sin_detalle[k][0] += 1
            sin_detalle[k][1].add(str(orig))
            continue
        n_ok += 1
        com_antes = df.at[idx, "Comuna Destino"]
        if not _dc_vacio(com_antes) and _dc_txt(com_antes) != m["k_comuna"]:
            clave = (m["nombre"], str(com_antes).strip(), m["comuna"])
            comunas_corregidas[clave] = comunas_corregidas.get(clave, 0) + 1
        df.at[idx, "Destino"] = m["nombre"]
        df.at[idx, "Comuna Destino"] = m["comuna"]
        df.at[idx, "RUT DESTINATARIO"] = m["rut"]
        df.at[idx, "CÓDIGO ESTABLECIMIENTO SINADER"] = m["codigo"]
        df.at[idx, "CÓDIGO DE TRATAMIENTO SINADER"] = m["trat"]

    p(f"  ✓ Cruzaron: {n_ok}/{len(df)} filas")
    if comunas_corregidas:
        p("  • Comuna Destino corregida con la de NACIONAL (la de la planilla no coincidía):")
        for (nom, antes, despues), n in sorted(comunas_corregidas.items(), key=lambda x: -x[1])[:15]:
            p(f"     · {nom}: '{antes}' → '{despues}' ({n} filas)")
    if n_sin:
        p(f"  ⚠ {n_sin} filas quedaron {SIN_CRUCE} (no se les asignó ningún destino). "
          f"Detalle en la hoja '{HOJA_SIN_CRUCE}':")
        for (dest, ler, motivo), (n, origs) in sorted(sin_detalle.items(), key=lambda x: -x[1][0])[:30]:
            p(f"     [{', '.join(sorted(origs))}] {dest} | LER {ler} | {n} filas → {motivo}")
    else:
        p("  ✓ Todas las filas cruzaron con un único establecimiento de NACIONAL")
    return df


_DC_COLS_REPORTE = [
    "Fecha", "Cliente", "RUT", "Generador", "Patente de Camión", "ID", "TIPO", "CÓDIGOS SINADER",
    "Peso neto (kg)", "Destino", "Comuna Destino", "Región",
]


def reporte_sin_cruce(df, df_dest):
    """Filas del consolidado sin datos de destinatario, con motivo y sugerencias.

    Incluye las marcadas SIN CRUCE y las filas antiguas (modo acumulativo)
    que quedaron con RUT DESTINATARIO vacío.
    """
    if df is None or len(df) == 0 or "RUT DESTINATARIO" not in df.columns:
        return pd.DataFrame()
    rut = df["RUT DESTINATARIO"]
    mask = rut.map(_dc_vacio) | (rut.astype(str).str.strip() == SIN_CRUCE)
    if not mask.any():
        return pd.DataFrame()
    _, por_nombre = _dc_preparar_maestro(df_dest)
    pos = pd.Series(range(len(df)), index=df.index)
    sub = df.loc[mask]
    claves = _dc_claves(sub)
    filas = []
    for idx, t in zip(sub.index, claves.itertuples(index=False)):
        m, motivo, detalle = _dc_resolver(por_nombre, t.k_nombre, t.k_ler, t.k_comuna, t.k_region)
        if m is not None:
            motivo = "Fila antigua sin datos de destino: hoy SÍ cruza con NACIONAL"
            detalle = f"Cruzaría con {m['nombre']} (cód. {m['codigo']}). Re-procesar para completarla."
        fila = {"__index__": idx, "Fila en consolidado": int(pos[idx]) + 2}
        for c in _DC_COLS_REPORTE:
            if c in sub.columns:
                fila[c] = sub.at[idx, c]
        fila["Motivo"] = motivo
        fila["Detalle / sugerencias"] = detalle
        filas.append(fila)
    return pd.DataFrame(filas)


def escribir_hoja_sin_cruce(ruta, df_rep, p):
    """Escribe (o borra si no hay filas) la hoja de filas sin cruce en el Excel."""
    try:
        wb = load_workbook(ruta)
    except Exception as e:  # el consolidado ya se guardó; esto es solo el reporte
        p(f"  ⚠ No se pudo abrir {Path(ruta).name} para el reporte sin cruce: {e}")
        return
    if HOJA_SIN_CRUCE in wb.sheetnames:
        del wb[HOJA_SIN_CRUCE]
    if df_rep is not None and len(df_rep) > 0:
        ws = wb.create_sheet(HOJA_SIN_CRUCE)
        cols = [c for c in df_rep.columns if c != "__index__"]
        ws.append(cols)
        for r in df_rep[cols].itertuples(index=False):
            ws.append([None if _dc_vacio(v) else (v.to_pydatetime() if hasattr(v, "to_pydatetime") else v)
                       for v in r])
        for celda in ws[1]:
            celda.font = Font(bold=True, color="FFFFFFFF")
            celda.fill = PatternFill("solid", fgColor="FFB00020")
        ws.freeze_panes = "A2"
        for letra, ancho in zip("ABCDEFGHIJKLMNOP", [10, 12, 30, 12, 34, 12, 12, 26, 12, 12, 28, 16, 22, 52, 80]):
            ws.column_dimensions[letra].width = ancho
    try:
        wb.save(ruta)
        if df_rep is not None and len(df_rep) > 0:
            p(f"  ⚠ Hoja '{HOJA_SIN_CRUCE}': {len(df_rep)} filas para revisar en {Path(ruta).name}")
    except Exception as e:
        p(f"  ⚠ No se pudo guardar la hoja '{HOJA_SIN_CRUCE}': {e}")


def avisar_cambio_de_destino(df_existente, df_nuevas, p):
    """Modo acumulativo: avisa filas nuevas que ya existían con OTRO destino.

    La llave de duplicados incluye Destino. Si una corrida anterior cruzó mal
    un destino y ahora sale corregido, la fila corregida entra como nueva y la
    antigua sigue en la base: el peso quedaría contado dos veces.
    """
    llave = ["Fecha", "Cliente", "ID", "TIPO", "Peso neto (kg)"]
    if df_existente is None or df_existente.empty or df_nuevas.empty:
        return
    if not all(c in df_existente.columns and c in df_nuevas.columns for c in llave + ["Destino"]):
        return
    def _k(d):
        return d[llave].astype(str).apply(lambda s: s.str.strip()).apply(tuple, axis=1)
    k_exist = _k(df_existente)
    k_nuevas = _k(df_nuevas)
    choque = k_nuevas.isin(set(k_exist))
    if choque.any():
        destinos_antes = {k: int(v) for k, v in df_existente.loc[k_exist.isin(set(k_nuevas[choque])), "Destino"]
                          .astype(str).value_counts().head(5).items()}
        destinos_ahora = {k: int(v) for k, v in df_nuevas.loc[choque, "Destino"]
                          .astype(str).value_counts().head(5).items()}
        p(f"  ⚠ {int(choque.sum())} filas nuevas ya estaban en la base con OTRO destino "
          f"(antes: {destinos_antes} · ahora: {destinos_ahora}). "
          f"Se agregan igual: revisar y borrar las antiguas, o correr en modo RESET.")


# ═══════════════════ FIN BLOQUE CRUCE DESTINATARIOS ═══════════════════


def unir_destinatarios(df, df_dest, p):
    return _dc_unir_destinatarios(df, df_dest, p)


def consolidar(rutas, ruta_prueba=None, ruta_log=None, modo_reset=False,
               modo_prueba=False, mostrar=True):
    """Ejecuta la consolidación completa de RM.

    Parámetros
    ----------
    rutas : dict
        Diccionario con las 9 rutas de fuentes/tablas + 'homologacion' y
        'destino_real'. Se arma con rutas_desde_config().
    ruta_prueba : str o Path, opcional
        Dónde escribir el consolidado en modo prueba. Obligatorio si
        modo_prueba=True.
    ruta_log : str o Path, opcional
        Archivo de auditoría (se agrega, nunca se borra). Si se omite, no
        se escribe ningún log en disco — solo queda en el 'log' devuelto.
    modo_reset : bool
        Si es True, reemplaza la trazabilidad completa en vez de acumular.
    modo_prueba : bool
        Si es True, escribe en ruta_prueba y NO toca el archivo real.
    mostrar : bool
        Si es True imprime el avance en pantalla.

    Devuelve
    --------
    dict con las claves:
        consolidado   : DataFrame final (mismo que se escribió)
        filas, columnas
        log           : todo el texto del avance
    """
    p = Registro(mostrar=mostrar, ruta_log=ruta_log)

    verificar_rutas(rutas)
    if modo_prueba and not ruta_prueba:
        raise ValueError("modo_prueba=True requiere indicar ruta_prueba.")

    p("\n" + "═" * 60)
    if modo_prueba:
        p("  INICIO — MODO PRUEBA")
    elif modo_reset:
        p("  INICIO — RESET COMPLETO")
    else:
        p("  INICIO — MODO ACUMULATIVO")
    p(f"  {datetime.now().strftime('%d/%m/%Y %H:%M:%S')}")
    p(f"  Procesando registros desde: {AÑO_DESDE} en adelante")
    p("═" * 60)

    homolog_c, homolog_g = cargar_homologacion(rutas["homologacion"], p)
    transportistas, materiales, df_dest = cargar_lookups(rutas, p)

    df_bo = procesar_bo(rutas, homolog_c, homolog_g, p)
    df_bo_valp = procesar_bo_valparaiso(rutas, homolog_c, homolog_g, p)
    df_giri = procesar_giri(rutas, transportistas, homolog_c, homolog_g, p)
    df_eco = procesar_ecofibras(rutas, transportistas, homolog_c, homolog_g, p)
    df_prov = procesar_proveedores(rutas, transportistas, homolog_c, homolog_g, p)
    df_trad = procesar_tradicionales(rutas, homolog_c, p)
    bo_adicionales = {}
    for _clave_bo, (_nombre_bo, _region_bo) in BO_ADICIONALES_CENTRO.items():
        _df_bo = procesar_bo_adicional_centro(rutas, _clave_bo, homolog_c, homolog_g, p)
        if _df_bo is not None:
            bo_adicionales[_nombre_bo] = _df_bo

    p("\n── Combinando las 6 fuentes ──")
    conteos = {
        "BO": len(df_bo),
        "BO_Valparaíso": len(df_bo_valp),
        "GIRI": len(df_giri),
        "Ecofibras": len(df_eco),
        "Proveedores": len(df_prov),
        "Tradicionales": len(df_trad),
        **{n: len(d) for n, d in bo_adicionales.items()},
    }
    for nombre, n in conteos.items():
        p(f"  {nombre:<15} {n:>6} filas")
    suma_fuentes = sum(conteos.values())
    p(f"  {'─' * 24}")
    p(f"  Suma esperada:   {suma_fuentes:>6} filas")

    df_bo["__origen__"] = "BO"
    df_bo_valp["__origen__"] = "BO_Valparaíso"
    df_giri["__origen__"] = "GIRI"
    df_eco["__origen__"] = "Ecofibras"
    df_prov["__origen__"] = "Proveedores"
    df_trad["__origen__"] = "Tradicionales"
    for _n, _d in bo_adicionales.items():
        _d["__origen__"] = _n

    df = pd.concat([df_bo, df_bo_valp, df_giri, df_eco, df_prov, df_trad, *bo_adicionales.values()], ignore_index=True)
    df["__idx__"] = df.index

    # ⚠️ VALIDACIÓN CRÍTICA: ¿Se perdieron filas en la combinación?
    suma_combinada = len(df)
    if suma_combinada == suma_fuentes:
        p(f"  ✓ Combinado: {suma_combinada} filas (suma exacta, 0 pérdidas)")
    elif suma_combinada < suma_fuentes:
        p(f"  ⚠ ALERTA: Se perdieron filas en la combinación")
        p(f"     Esperadas: {suma_fuentes} | Obtenidas: {suma_combinada}")
        p(f"     Diferencia: {suma_fuentes - suma_combinada} filas PERDIDAS")
    else:
        p(f"  ⚠ Filas ganadas (?): {suma_combinada} > {suma_fuentes}")

    # ── Regla nacional: plantas propias e interempresa ───────────
    # Traslados de BO San Bernardo, BO Valparaíso, GIRI, Ecofibras y
    # Proveedores hacia CUALQUIER planta propia activa del grupo (de cualquier
    # zona) se descartan: la planta los registra como Ingreso. Tradicionales
    # queda fuera de esta regla porque su destino puede ser inferido.
    p("\n── Regla nacional: plantas propias e interempresa ──")
    _no_trad = df["__origen__"].ne("Tradicionales")
    _antes = len(df)
    df = pd.concat([excluir_traslados_grupo(df.loc[_no_trad], p, "RM (todas las fuentes salvo Tradicionales)"),
                    df.loc[~_no_trad]]).sort_values("__idx__")
    if len(df) == _antes:
        p("  ✓ Sin traslados adicionales a plantas propias de otras zonas")
    df = marcar_interempresa(df, p)

    # ── Join SINADER ─────────────────────────────────────────────
    p("\n── Join con SINADER (TIPO → CÓDIGOS SINADER) ──")
    df["CÓDIGOS SINADER"] = df["TIPO"].astype(str).str.strip().map(materiales)

    sin_tipo = df[df["CÓDIGOS SINADER"].isna() & df["TIPO"].notna()][["__origen__", "TIPO"]]
    if len(sin_tipo) > 0:
        agrupado_tipo = (
            sin_tipo.groupby("TIPO")["__origen__"]
            .agg(lambda x: ", ".join(sorted(set(x))))
            .reset_index()
            .rename(columns={"__origen__": "ORIGEN"})
        )
        p(f"  ⚠ {len(sin_tipo)} filas sin código SINADER:")
        for _, r in agrupado_tipo.head(15).iterrows():
            p(f"     [{r['ORIGEN']}] → '{r['TIPO']}'")
    else:
        p("  ✓ Todos los TIPO tienen código SINADER")

    # ── Join DESTINATARIOS (bloque común, hoja NACIONAL) ─────────
    df = unir_destinatarios(df, df_dest, p)
    df = df.drop(columns=["__idx__"], errors="ignore")

    # Limpieza final
    df = df.drop(columns=["Unidad", "__origen__"], errors="ignore")
    df = df.rename(columns={"Peso neto": "Peso neto (kg)"})

    # Estandarizar mes en español.
    df["Fecha"] = pd.to_datetime(df["Fecha"], errors="coerce")
    df["Mes"] = df["Fecha"].apply(nombre_mes)

    # Región: cada procesador ya asigna la suya (BO Valparaíso → Valparaíso).
    # Aquí SOLO se rellenan las que quedaron vacías, con RM por defecto.
    if "Región" not in df.columns:
        df["Región"] = None
    n_sin_region = int(df["Región"].isna().sum())
    df["Región"] = df["Región"].fillna(REGION_RM)
    if n_sin_region:
        p(f"  • Filas sin región asignada → {REGION_RM}: {n_sin_region}")
    for reg, n in df["Región"].value_counts().items():
        p(f"     {reg}: {n} filas")

    # Evitar que entren filas tipo total/arrastre sin datos mínimos
    df = limpiar_filas_invalidas(df, p)

    df = construir_id(df, p)
    _n_ctr = df["Contrato"].notna().sum() if "Contrato" in df.columns else 0
    if "Contrato" in df.columns:
        df["Contrato"] = df["Contrato"].map(limpiar_contrato)
        _vacios = int(df["Contrato"].isna().sum())
        p(f"  • Contrato: {_vacios} filas sin contrato quedan vacías "
           f"({int(_n_ctr) - int(df['Contrato'].notna().sum())} tenían un marcador como '-' o '0')")

    for col in COLUMNAS_FINALES:
        if col not in df.columns:
            df[col] = None
    df = df[COLUMNAS_FINALES]

    p(f"\n── DataFrame final: {len(df)} filas × {len(df.columns)} columnas ──")

    # Guardar
    if modo_prueba:
        ruta_prueba = Path(ruta_prueba)
        # Se agrega fecha y hora al nombre para que cada corrida quede aparte
        # y no pise la anterior. Esto es temporal para la Etapa 1: en la
        # Etapa 2 el destino del archivo lo decide la aplicación, no una
        # carpeta fija en este computador.
        sello = datetime.now().strftime("%Y-%m-%d_%H%M")
        ruta_prueba = ruta_prueba.with_name(f"{ruta_prueba.stem}_{sello}{ruta_prueba.suffix}")
        p(f"\n── Modo PRUEBA — guardando en: {ruta_prueba.name} ──")
        p("  (El archivo real de trazabilidad NO se modifica)")
        guardar_excel(df, ruta_prueba, p)
        sin_cruce = reporte_sin_cruce(df, df_dest)
        escribir_hoja_sin_cruce(ruta_prueba, sin_cruce, p)
        df_final = df
    else:
        ruta_destino = Path(rutas["destino_real"])
        if modo_reset:
            p("\n── Modo RESET — reemplazando trazabilidad completa ──")
            df_final = df.copy()
        else:
            p("\n── Modo ACUMULATIVO ──")
            if ruta_destino.exists():
                df_existente = leer_excel(ruta_destino, p, sheet_name=HOJA_DESTINO)
                # pandas interpreta el texto literal "N/A" como celda vacía al releer
                # el Excel (comportamiento por defecto de pd.read_excel, no es un bug
                # de este script). Sin este fix, cada ciclo ACUMULATIVO iba borrando
                # el "N/A" que puso construir_id() en el archivo anterior.
                for _col in ("ID", "Origen ID"):
                    if _col in df_existente.columns:
                        df_existente[_col] = df_existente[_col].fillna("N/A")
                # Contratos con marcador ("-", "0") en filas anteriores: también quedan vacíos.
                if "Contrato" in df_existente.columns:
                    df_existente["Contrato"] = df_existente["Contrato"].map(limpiar_contrato)
                p(f"  Trazabilidad existente: {len(df_existente)} filas")
            else:
                df_existente = pd.DataFrame(columns=COLUMNAS_FINALES)
                p("  Archivo destino no existe — se creará nuevo")

            if not df_existente.empty:
                for col in CLAVE_DEDUP:
                    if col in df_existente.columns:
                        df_existente[col] = df_existente[col].astype(str)
                    if col in df.columns:
                        df[col] = df[col].astype(str)

                llave_exist = df_existente[CLAVE_DEDUP].apply(tuple, axis=1)
                llave_nueva = df[CLAVE_DEDUP].apply(tuple, axis=1)
                df_nuevas = df[~llave_nueva.isin(llave_exist)].copy()
            else:
                df_nuevas = df.copy()

            p(f"  Filas nuevas a agregar: {len(df_nuevas)}")
            p(f"  Duplicadas omitidas:    {len(df) - len(df_nuevas)}")
            avisar_cambio_de_destino(df_existente, df_nuevas, p)
            df_final = pd.concat([df_existente, df_nuevas], ignore_index=True)

        p(f"  Total final: {len(df_final)} filas")
        guardar_excel(df_final, ruta_destino, p)
        sin_cruce = reporte_sin_cruce(df_final, df_dest)
        escribir_hoja_sin_cruce(ruta_destino, sin_cruce, p)

    p("\n" + "═" * 60)
    p("  CONSOLIDACIÓN COMPLETADA ✓")
    p("═" * 60 + "\n")

    return {
        "consolidado": df_final,
        "filas": len(df_final),
        "columnas": len(df_final.columns),
        "log": p.texto(),
        "sin_cruce": sin_cruce,
    }


# ══════════════════════════════════════════════════════════════════
# USO DESDE LA TERMINAL — se conserva para poder seguir trabajando igual
# ══════════════════════════════════════════════════════════════════
def _main():
    """Permite ejecutar este archivo desde la terminal, igual que antes.

        python consolidar.py --prueba
        python consolidar.py --reset
        python consolidar.py
    """
    sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
    from config import carpetas, ConfiguracionFaltante

    modo_reset = "--reset" in sys.argv
    modo_prueba = "--prueba" in sys.argv

    try:
        rutas = rutas_desde_config()
        c = carpetas()
    except ConfiguracionFaltante as e:
        print(f"\n✗ {e}\n")
        sys.exit(2)

    ruta_prueba = c["rm"] / "PRUEBA_TRAZABILIDAD_RM.xlsx"
    ruta_log = c["rm"] / "log_consolidacion_rm.txt"

    try:
        consolidar(
            rutas,
            ruta_prueba=ruta_prueba,
            ruta_log=ruta_log,
            modo_reset=modo_reset,
            modo_prueba=modo_prueba,
        )
    except (ArchivoFaltante, PermissionError, ValueError) as e:
        print(f"\n✗ ERROR CRÍTICO: {e}\n")
        sys.exit(2)


if __name__ == "__main__":
    _main()
