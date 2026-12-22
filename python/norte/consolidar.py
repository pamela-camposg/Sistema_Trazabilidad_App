"""
consolidar.py — Consolidador de Trazabilidad Zona Norte (versión refactorizada)
Ambipar Group — Proyecto TRZ-APP-001, Etapa 1

Mismo patrón que src/rm/consolidar.py y src/sur/consolidar.py: la lógica de
las 3 fuentes, el cruce con SINADER y el cruce (de dos pasadas) con
Destinatarios son exactamente los mismos que en 02_consolidar_norte.py,
línea por línea.

Diferencias reales respecto de Sur (no son errores, están documentadas en el
script original):
    - PLANTAS_PROPIAS_ACTIVAS es la lista NACIONAL del grupo (diciembre 2026,
      mismo bloque en rm/, sur/ y norte/): un traslado hacia cualquier planta
      propia activa, de cualquier zona, se descarta del lado de quien despacha.
    - Al cargar Destinatarios, Norte NO excluye la Región Metropolitana (Sur
      sí la excluye). Una BO del norte puede despachar a un destinatario
      metropolitano y ese cruce debe funcionar.
    - unir_destinatarios tiene solo DOS pasadas (con región, sin región), no
      las tres de Sur — Norte no tiene la pasada de respaldo "solo destino +
      LER, casos inequívocos".
    - El establecimiento de Arica se normaliza siempre a "RECYNOR ARICA"
      (nombre de Ventanilla Única), aunque en los archivos operativos
      aparezca como "IRAR ARICA".

Se puede usar de dos formas:

    Desde otro programa:
        from consolidar import consolidar, rutas_desde_config
        rutas = rutas_desde_config()
        resultado = consolidar(rutas, modo_prueba=True)

    Desde la terminal, igual que antes:
        python consolidar.py --prueba
        python consolidar.py --reset
"""

import re
import sys
import time
import unicodedata
from datetime import datetime
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill


# ══════════════════════════════════════════════════════════════════
# CONSTANTES DE LA ZONA NORTE — reglas de negocio, no rutas
# ══════════════════════════════════════════════════════════════════
FECHA_DESDE_NORTE = "2026-07-01"
HOJA_DESTINO = "TRAZABILIDAD"

REGION_RECYNOR    = "Región de Tarapacá"
REGION_BO_IQUIQUE = "Región de Tarapacá"
REGION_IRAR_ARICA = "Región de Arica y Parinacota"

# El establecimiento de Arica está inscrito en Ventanilla Única como
# "RECYNOR ARICA": nombre canónico que debe salir al consolidado y el que
# debe existir en BBDD_DESTINATARIO. "IRAR ARICA" es el nombre operativo
# interno del mismo lugar; ambos se normalizan a RECYNOR ARICA.
PLANTA_IRAR_ARICA = "RECYNOR ARICA"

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

MAX_REINTENTOS = 5
ESPERA_REINTENTO = 30

MESES_ES = {
    1: "enero", 2: "febrero", 3: "marzo", 4: "abril",
    5: "mayo", 6: "junio", 7: "julio", 8: "agosto",
    9: "septiembre", 10: "octubre", 11: "noviembre", 12: "diciembre",
}


class ArchivoFaltante(Exception):
    """Se lanza cuando falta algún archivo fuente obligatorio."""


# ══════════════════════════════════════════════════════════════════
# REGISTRO DE MENSAJES
# ══════════════════════════════════════════════════════════════════
class Registro:
    """Ver docstring de la clase equivalente en src/rm/consolidar.py."""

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
    sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
    from config import carpetas

    c = carpetas(base)
    zona = c["zona_norte"]
    info = c["info_base"]

    rutas = {
        "recynor":        zona / "BBDD RECYNOR.xlsx",
        "bo_iquique":      zona / "BBDD BO IQUIQUE.xlsx",
        "bo_calama": zona / "BBDD BO CALAMA.xlsx",
        "bo_antofagasta": zona / "BBDD BO ANTOFAGASTA.xlsx",
        "bo_copiapo": zona / "BBDD BO COPIAPÓ.xlsx",
        "bo_vallenar": zona / "BBDD BO VALLENAR.xlsx",
        "bo_coquimbo": zona / "BBDD BO COQUIMBO.xlsx",
        "bo_limari": zona / "BBDD BO LIMARÍ.xlsx",
        "bo_choapa": zona / "BBDD BO CHOAPA.xlsx",
        "irar_arica":      zona / "BBDD IRAR ARICA.xlsx",
        "homologacion":    info / "HOMOLOGACION.xlsx",
        "destinatarios":   info / "BBDD_DESTINATARIO.xlsx",
        "sinader":         info / "Clasificación_Residuos SINADER.xlsx",
        "transportistas":  info / "Transportistas.xlsx",
        "destino_real":    c["bbdd"] / "BBDD_TRAZABILIDAD_NORTE.xlsx",
    }
    alt_dest = info / "BBDD DESTINATARIO.xlsx"
    if not rutas["destinatarios"].exists() and alt_dest.exists():
        rutas["destinatarios"] = alt_dest

    return rutas


def verificar_rutas(rutas):
    """irar_arica es opcional — el script original la omite si no existe."""
    obligatorias = [
        "recynor", "bo_iquique", "homologacion", "destinatarios",
        "sinader", "transportistas",
    ]
    faltan = [f"{k}: {rutas[k]}" for k in obligatorias if k not in rutas or not Path(rutas[k]).exists()]
    if faltan:
        detalle = "\n".join(f"    · {f}" for f in faltan)
        raise ArchivoFaltante(f"No se encontraron estos archivos:\n{detalle}")


# ══════════════════════════════════════════════════════════════════
# FUNCIONES DE TEXTO — idénticas a 02_consolidar_norte.py
# ══════════════════════════════════════════════════════════════════
def nombre_mes(fecha):
    try:
        return MESES_ES[pd.Timestamp(fecha).month]
    except Exception:
        return ""


def limpiar_texto(x):
    if pd.isna(x):
        return None
    s = str(x).strip()
    if s.lower() in {"", "nan", "none", "nat", "#n/a", "n/a"}:
        return None
    return re.sub(r"\s+", " ", s).strip()


def normalizar_texto(x):
    s = limpiar_texto(x)
    if not s:
        return ""
    s = s.upper()
    s = unicodedata.normalize("NFKD", s).encode("ascii", "ignore").decode("utf-8")
    s = s.replace(".", "")
    s = re.sub(r"[^A-Z0-9 ]", " ", s)
    s = re.sub(r"\s+", " ", s)
    return s.strip()


def normalizar_nombre_para_buscar(x):
    return normalizar_texto(x)


def normalizar_region_para_cruce(x):
    """Normaliza regiones para poder cruzar (ej. 'Región de Tarapacá' -> 'TARAPACA')."""
    n = normalizar_texto(x)
    n = n.replace("REGION DE ", "")
    n = n.replace("REGION DEL ", "")
    n = n.replace("REGION ", "")
    n = n.replace("METROPOLITANA DE SANTIAGO", "METROPOLITANA")
    return n.strip()


def es_cliente_resimple(x):
    """Detecta RESIMPLE aunque venga como RE SIMPLE, RE-SIMPLE, RESIMPLE S.A., etc."""
    n = normalizar_texto(x)
    n_sin_espacios = re.sub(r"[^A-Z0-9]", "", n)
    return "RESIMPLE" in n_sin_espacios


def limpiar_numero(x):
    if pd.isna(x):
        return None
    s = str(x).strip()
    if s.lower() in {"", "nan", "none", "nat", "#n/a", "n/a", "-"}:
        return None
    if re.match(r"^\d{1,3}(\.\d{3})+(,\d+)?$", s):
        s = s.replace(".", "")
    s = s.replace(",", ".")
    s = re.sub(r"[^0-9.\-]", "", s)
    if s in {"", ".", "-", "-."}:
        return None
    try:
        return float(s)
    except Exception:
        return None


def normalizar_movimiento(x, default=None):
    s = limpiar_texto(x)
    if not s:
        return default
    n = normalizar_texto(s)
    if "INGRES" in n:
        return "Ingreso"
    if "TRASL" in n:
        return "Traslado"
    if "SALIDA" in n:
        return "Salida"
    return s.strip()


# Palabras que no identifican un establecimiento (razón social, genéricos).
# Sirven para reconocer cuando la planilla escribe SOLO la marca:
# "GIRI AMBIPAR", "Recynor S.A." → GIRI / RECYNOR.
_PALABRAS_SOLO_MARCA = {"S", "A", "SA", "SPA", "LTDA", "LIMITADA", "CHILE", "AMBIPAR", "EMPRESA", "GRUPO"}


def _es_solo_marca(n, marca, ubicacion=""):
    """True si el texto es la marca sola, con palabras genéricas o su única ubicación."""
    permitidas = _PALABRAS_SOLO_MARCA | {marca} | set(ubicacion.split())
    tokens = n.split()
    return marca in tokens and all(t in permitidas for t in tokens)


def normalizar_destino(x, planta_si_ecofibras=None):
    """Unifica la forma de escribir un destino. NO adivina el establecimiento.

    Solo se traduce cuando el texto identifica un único lugar: la marca más
    la ubicación ("RECYNOR ARICA", "IRAR LOS ÁNGELES") o la marca sola
    cuando esa marca tiene un solo establecimiento ("GIRI AMBIPAR" → GIRI).
    Cualquier otra cosa sale tal cual (en mayúsculas) y el cruce con
    NACIONAL decide: si no existe igual, queda SIN CRUCE y va al reporte.

    Antes "IRAR" en cualquier parte del texto pasaba a "IRAR LOS ÁNGELES",
    aunque fuera otra planta IRAR (por ejemplo IRAR BAHAMONDE, en Aysén).
    """
    s = limpiar_texto(x)
    if not s:
        return None
    n = normalizar_texto(s)
    tokens = n.split()
    # Establecimiento de Arica: en Ventanilla Única es "RECYNOR ARICA".
    # "IRAR ARICA" es el nombre operativo interno del mismo lugar.
    # No confundir con la planta RECYNOR de Iquique.
    es_irar = "IRAR" in tokens or "I R A R" in n
    if ("RECYNOR" in tokens or es_irar) and "ARICA" in tokens:
        return "RECYNOR ARICA"
    if es_irar and "LOS ANGELES" in n:
        return "IRAR LOS ÁNGELES"
    if _es_solo_marca(n, "RECYNOR", "IQUIQUE ALTO HOSPICIO"):
        return "RECYNOR"
    if _es_solo_marca(n, "GIRI", "QUILICURA"):
        return "GIRI"
    if "ECOFIBRAS SAN BERNARDO" in n:
        return "ECOFIBRAS SAN BERNARDO"
    if planta_si_ecofibras and _es_solo_marca(n, "ECOFIBRAS"):
        return planta_si_ecofibras
    return s.strip().upper()


# Comuna conocida de cada destino ya normalizado. Comparación EXACTA con el
# nombre (antes bastaba con que el texto contuviera "IRAR" o "LOS ANGELES").
# El cruce con NACIONAL deja igual la comuna oficial; esto solo sirve para
# desempatar cuando dos establecimientos se llaman igual.
_COMUNA_POR_DESTINO = {
    "RECYNOR ARICA": "ARICA",
    "RECYNOR": "IQUIQUE",
    "IRAR LOS ANGELES": "LOS ÁNGELES",
    "GIRI": "QUILICURA",
    "ECOFIBRAS SAN BERNARDO": "SAN BERNARDO",
}


def comuna_por_destino(destino):
    return _COMUNA_POR_DESTINO.get(normalizar_texto(destino))


def buscar_columna(df, opciones, obligatorio=False):
    mapa = {normalizar_texto(c): c for c in df.columns}
    for op in opciones:
        key = normalizar_texto(op)
        if key in mapa:
            return mapa[key]
    if obligatorio:
        raise ValueError(f"No encontré ninguna columna entre: {opciones}. Columnas disponibles: {list(df.columns)}")
    return None


def tomar_columna(df, opciones, default=None, obligatorio=False):
    col = buscar_columna(df, opciones, obligatorio=obligatorio)
    if col is None:
        return pd.Series([default] * len(df), index=df.index)
    return df[col]


# ══════════════════════════════════════════════════════════════════
# LECTURA DE ARCHIVOS
# ══════════════════════════════════════════════════════════════════
def leer_excel(path, p, **kwargs):
    for intento in range(1, MAX_REINTENTOS + 1):
        try:
            return pd.read_excel(path, **kwargs)
        except PermissionError:
            p(f"  ⚠ Bloqueado: {Path(path).name} — intento {intento}/{MAX_REINTENTOS}")
            if intento < MAX_REINTENTOS:
                time.sleep(ESPERA_REINTENTO)
    raise PermissionError(f"No se pudo abrir {path}. Cierra el archivo en Excel.")


def leer_fuente(path, hoja, p, headers_fallback=(0, 7, 8, 9)):
    path = Path(path)
    for intento in range(1, MAX_REINTENTOS + 1):
        try:
            wb = load_workbook(path, data_only=True, read_only=False)
            if hoja not in wb.sheetnames:
                wb.close()
                raise ValueError(f"No existe la hoja '{hoja}' en {path.name}. Hojas: {wb.sheetnames}")
            ws = wb[hoja]
            if ws.tables:
                tabla = list(ws.tables.values())[0]
                filas = [[c.value for c in fila] for fila in ws[tabla.ref]]
                headers = filas[0]
                df = pd.DataFrame(filas[1:], columns=headers)
                wb.close()
                df.columns = df.columns.astype(str).str.strip()
                return df.dropna(how="all").reset_index(drop=True)
            wb.close()

            mejor = None
            mejor_score = -1
            claves = [
                "FECHA", "CLIENTE", "RUT", "GENERADOR", "TRANSPORTISTA",
                "DESTINO", "TIPO", "MOVIMIENTO", "PESO", "TICKET", "PATENTE",
            ]
            for header in headers_fallback:
                try:
                    cand = pd.read_excel(path, sheet_name=hoja, header=header)
                    cand.columns = cand.columns.astype(str).str.strip()
                    cand = cand.dropna(how="all").reset_index(drop=True)
                    score = 0
                    cols_norm = [normalizar_texto(c) for c in cand.columns]
                    for clave in claves:
                        if any(clave in c for c in cols_norm):
                            score += 1
                    if score > mejor_score:
                        mejor = cand
                        mejor_score = score
                except Exception:
                    pass
            if mejor is None:
                raise ValueError(f"No se pudo leer {path.name} / hoja {hoja}")
            return mejor
        except PermissionError:
            p(f"  ⚠ Bloqueado: {path.name} — intento {intento}/{MAX_REINTENTOS}")
            if intento < MAX_REINTENTOS:
                time.sleep(ESPERA_REINTENTO)
    raise PermissionError(f"No se pudo abrir {path}. Cierra el archivo en Excel.")


def cargar_homologacion(ruta_homologacion, p):
    homolog_clientes = {}
    homolog_generadores = {}

    ruta = Path(ruta_homologacion)
    p("\n── Cargando HOMOLOGACION desde OneDrive ──")
    p(f"  {ruta}")

    if not ruta.exists():
        p("  ⚠ No se encontró HOMOLOGACION.xlsx — se continúa sin correcciones")
        return homolog_clientes, homolog_generadores

    try:
        df_cli = leer_excel(ruta, p, sheet_name="clientes")
        df_cli = df_cli.dropna(subset=["NOMBRE_VARIANTE"])
        for _, row in df_cli.iterrows():
            variante = normalizar_nombre_para_buscar(row.get("NOMBRE_VARIANTE"))
            nombre_correcto = limpiar_texto(row.get("NOMBRE_CORRECTO"))
            rut_correcto = limpiar_texto(row.get("RUT_CORRECTO"))
            if variante and nombre_correcto:
                homolog_clientes[variante] = {"nombre": nombre_correcto, "rut": rut_correcto}
        p(f"  Clientes homologados: {len(homolog_clientes)}")
    except Exception as e:
        p(f"  ⚠ No se pudo leer hoja clientes: {e}")

    try:
        df_gen = leer_excel(ruta, p, sheet_name="generadores")
        df_gen = df_gen.dropna(subset=["NOMBRE_VARIANTE"])
        for _, row in df_gen.iterrows():
            variante = normalizar_nombre_para_buscar(row.get("NOMBRE_VARIANTE"))
            nombre_correcto = limpiar_texto(row.get("NOMBRE_CORRECTO"))
            if variante and nombre_correcto:
                homolog_generadores[variante] = nombre_correcto
        p(f"  Generadores homologados: {len(homolog_generadores)}")
    except Exception as e:
        p(f"  ⚠ No se pudo leer hoja generadores: {e}")

    return homolog_clientes, homolog_generadores


def aplicar_homologacion_cliente(df, col_nombre, col_rut, homolog_clientes):
    if not homolog_clientes or col_nombre not in df.columns:
        return df
    if col_rut not in df.columns:
        df[col_rut] = None

    def corregir(row):
        variante = normalizar_nombre_para_buscar(row.get(col_nombre))
        if variante in homolog_clientes:
            corr = homolog_clientes[variante]
            nuevo_nombre = corr["nombre"]
            nuevo_rut = corr["rut"] if corr["rut"] else row.get(col_rut)
            return pd.Series([nuevo_nombre, nuevo_rut])
        return pd.Series([row.get(col_nombre), row.get(col_rut)])

    df[[col_nombre, col_rut]] = df.apply(corregir, axis=1)
    return df


def aplicar_homologacion_generador(df, col_generador, homolog_generadores):
    if not homolog_generadores or col_generador not in df.columns:
        return df

    def corregir(x):
        key = normalizar_nombre_para_buscar(x)
        return homolog_generadores.get(key, x)

    df[col_generador] = df[col_generador].apply(corregir)
    return df


def cargar_lookups(rutas, p):
    p("\n── Cargando maestros compartidos desde OneDrive ──")

    df_t = leer_excel(rutas["transportistas"], p, sheet_name="Hoja1", header=0)
    df_t.columns = df_t.columns.astype(str).str.strip()
    df_t = df_t[["Transportista", "RUT"]].dropna(subset=["Transportista"])
    df_t["Transportista"] = df_t["Transportista"].astype(str).str.strip()
    df_t["RUT"] = df_t["RUT"].astype(str).str.strip()
    transportistas = dict(zip(df_t["Transportista"], df_t["RUT"]))
    p(f"  Transportistas: {len(transportistas)}")

    df_m = leer_excel(rutas["sinader"], p, sheet_name="Clasificación Residuos", header=1)
    df_m.columns = df_m.columns.astype(str).str.strip()
    df_m = df_m[["TIPO", "CÓDIGOS SINADER"]].dropna(subset=["TIPO"])
    df_m["TIPO"] = df_m["TIPO"].astype(str).str.strip()
    df_m["CÓDIGOS SINADER"] = df_m["CÓDIGOS SINADER"].astype(str).str.strip()
    df_m = df_m.drop_duplicates(subset=["TIPO"])
    materiales = dict(zip(df_m["TIPO"], df_m["CÓDIGOS SINADER"]))
    if "ASIMILABLE A DOMICILIARIO" not in materiales:
        materiales["ASIMILABLE A DOMICILIARIO"] = "20 03 01"
    p(f"  SINADER: {len(materiales)} tipos")

    df_d = leer_excel(rutas["destinatarios"], p, sheet_name=HOJA_DESTINATARIOS, header=1)
    df_d.columns = df_d.columns.astype(str).str.strip()

    col_region_dest = buscar_columna(
        df_d,
        ["REGIÓN DE ESTABLECIMIETNO", "REGIÓN DE ESTABLECIMIENTO", "REGION DE ESTABLECIMIENTO", "REGIÓN", "REGION"],
        obligatorio=True,
    )

    # A diferencia de Sur, aquí NO se excluye la RM: una BO del norte puede
    # despachar a un destinatario metropolitano y ese cruce debe funcionar.
    df_d["_REGION_DEST_NORM"] = df_d[col_region_dest].apply(normalizar_region_para_cruce)
    p(f"  Destinatarios disponibles: {len(df_d)}")

    regiones_norte = {"TARAPACA", "ANTOFAGASTA", "ARICA Y PARINACOTA", "ATACAMA", "COQUIMBO"}
    n_norte = int(df_d["_REGION_DEST_NORM"].isin(regiones_norte).sum())
    if n_norte == 0:
        p("  ⚠ La hoja NACIONAL no tiene ningún destinatario del norte del país.")
        p("     Todas las filas de esta zona van a quedar sin RUT DESTINATARIO")
        p("     ni código de establecimiento SINADER hasta que se carguen.")
    else:
        p(f"  Destinatarios de regiones del norte: {n_norte}")

    cols = [
        "NOMBRE DE FANTASÍA", "COMUNA DE ESTABLECIMIENTO", col_region_dest, "CÓDIGOS LER",
        "CÓDIGO ESTABLECIMIENTO SINADER", "RUT DESTINATARIO", "CÓDIGO DE TRATAMIENTO SINADER",
    ]
    df_d = df_d[cols].dropna(subset=["NOMBRE DE FANTASÍA"])
    for c in cols:
        df_d[c] = df_d[c].astype(str).str.strip()
    df_d = df_d.rename(columns={col_region_dest: "REGIÓN DE ESTABLECIMIENTO NORMALIZADA_ORIGINAL"})

    p(f"  Destinatarios disponibles para cruce LER+Región: {len(df_d)}")

    return transportistas, materiales, df_d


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
            p(f"  ✓ Guardado en: {ruta}")
            return
        except PermissionError:
            p(f"  ⚠ Archivo bloqueado — intento {intento}/{MAX_REINTENTOS}: {ruta.name}")
            if intento < MAX_REINTENTOS:
                time.sleep(ESPERA_REINTENTO)
    raise PermissionError(f"No se pudo guardar {ruta}. Ciérralo en Excel.")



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
def base_final(n):
    return pd.DataFrame(index=range(n), columns=[
        "Fecha", "Mes", "Cliente", "RUT", "Gestor", "Contrato", "Generador",
        "Transportista", "Rut transportista", "Patente de Camión", "Ticket de pesaje",
        "_guia_cliente", "_guia_ecofibras",
        "Peso neto", "Unidad", "Destino", "Comuna Destino", "TIPO", "Movimiento",
        "Movimiento interempresa", "Región", "Destino inferido",
    ])


def filtrar_cliente_resimple(df, col_cliente, nombre_fuente, p):
    if col_cliente not in df.columns:
        p(f"  ⚠ No se encontró columna cliente para filtrar RESIMPLE en {nombre_fuente}")
        return df
    mask_resimple = df[col_cliente].apply(es_cliente_resimple)
    n = int(mask_resimple.sum())
    if n > 0:
        p(f"  • Filtro Cliente contiene RESIMPLE: excluidas {n} filas en {nombre_fuente}")
    return df.loc[~mask_resimple].copy()


def excluir_traslados_a_planta_propia(out, nombre_fuente, p):
    """Usa la regla nacional (bloque de plantas propias del grupo, arriba)."""
    return excluir_traslados_grupo(out, p, nombre_fuente)


def destino_recynor(row):
    """Recynor opera como planta y como base operacional.

    La columna MOVIMIENTO manda: INGRESO → destino = RECYNOR;
    RETIRO → destino = columna DESTINO (equivale a un traslado de BO).
    """
    if row.get("Movimiento_final") == "Ingreso":
        return "RECYNOR"
    return normalizar_destino(row.get("DESTINO_COL"))


def procesar_recynor(rutas, transportistas, homolog_c, homolog_g, p):
    """Recynor — planta de reciclaje Y base operacional. Iquique, Tarapacá.

    Nota: ECOFIBRAS S.A. aparece como cliente frecuente. Desde diciembre 2026
    (regla nacional) sus ingresos quedan con Movimiento interempresa = Sí,
    igual que cualquier ingreso cuyo cliente es una empresa del grupo.
    """
    p("\n── Recynor — planta + BO (hoja INGRESOS) ──")

    df = leer_fuente(rutas["recynor"], "INGRESOS", p, headers_fallback=(0, 8, 9, 7))
    p(f"  • Filas leídas: {len(df)}")

    fecha_col = tomar_columna(df, ["FECHA", "Fecha"])
    df["_Fecha"] = pd.to_datetime(fecha_col, errors="coerce")

    n_antes = len(df)
    df = df[df["_Fecha"] >= pd.Timestamp(FECHA_DESDE_NORTE)].copy()
    p(f"  • Filtro Norte (>= {FECHA_DESDE_NORTE}): {len(df)} filas (excluidas: {n_antes - len(df)})")

    col_cli = buscar_columna(df, ["CLIENTE", "Cliente"], obligatorio=False)
    if col_cli:
        df = filtrar_cliente_resimple(df, col_cli, "Recynor", p)

    out = base_final(len(df))

    mov_col     = tomar_columna(df, ["MOVIMIENTO", "Movimiento"])
    destino_col = tomar_columna(df, ["DESTINO", "Destino", "DESTINO FINAL"])

    tmp = pd.DataFrame(index=df.index)
    # RETIRO no cae en ninguna regla de normalizar_movimiento, así que llega
    # como "RETIRO"; se traduce explícitamente a Traslado.
    tmp["Movimiento_final"] = mov_col.apply(
        lambda x: "Traslado" if "RETIRO" in normalizar_texto(x) else normalizar_movimiento(x, default="Ingreso")
    )
    tmp["DESTINO_COL"] = destino_col

    p(f"  • Distribución Movimiento: {tmp['Movimiento_final'].value_counts(dropna=False).to_dict()}")

    col_dest = buscar_columna(df, ["DESTINO", "Destino"])
    if col_dest is None:
        p("  ⚠ No existe columna DESTINO en Recynor: los RETIRO quedarán sin destino.")
    else:
        n_retiro_sin_destino = int(
            (tmp["Movimiento_final"].eq("Traslado") & tmp["DESTINO_COL"].apply(limpiar_texto).isna()).sum()
        )
        if n_retiro_sin_destino:
            p(f"  ⚠ RETIRO sin destino informado: {n_retiro_sin_destino} filas")
            p("     Esas filas no van a cruzar con BBDD DESTINATARIO. Pedir que se complete la columna DESTINO.")

    out["Fecha"]             = df["_Fecha"].values
    out["Mes"]               = out["Fecha"].apply(nombre_mes)
    out["Cliente"]           = tomar_columna(df, ["CLIENTE", "Cliente"]).apply(limpiar_texto).values
    out["RUT"]               = tomar_columna(df, ["RUT CLIENTE", "RUT"]).apply(limpiar_texto).values
    out["Gestor"]            = tomar_columna(df, ["TRANSPORTISTA", "GESTOR"]).apply(limpiar_texto).values
    out["Contrato"]          = tomar_columna(df, ["ORDEN DE SERVICIO", "CONTRATO"]).apply(limpiar_texto).values
    out["Generador"]         = tomar_columna(df, ["GENERADOR", "Generador"]).apply(limpiar_texto).values
    out["Transportista"]     = tomar_columna(df, ["TRANSPORTISTA", "Transportista"]).apply(limpiar_texto).values
    out["Rut transportista"] = out["Transportista"].map(transportistas)
    out["Patente de Camión"] = tomar_columna(df, ["PATENTE CAMIÓN", "PATENTE", "Patente"]).apply(limpiar_texto).values
    out["Ticket de pesaje"]  = tomar_columna(df, ["TICKET DE PESAJE", "Ticket de pesaje"]).apply(limpiar_texto).values

    # Recynor no registra guía: el ID sale del ticket de pesaje.
    out["_guia_cliente"]   = None
    out["_guia_ecofibras"] = None
    out["Peso neto"]         = tomar_columna(df, ["PESO NETO KG", "PESO NETO", "Peso neto"]).apply(limpiar_numero).values
    out["Unidad"]            = "kg"
    out["Movimiento"]        = tmp["Movimiento_final"].values
    out["Destino"]           = tmp.apply(destino_recynor, axis=1).values
    out["Comuna Destino"]    = out["Destino"].apply(comuna_por_destino)
    out["TIPO"]              = tomar_columna(df, ["TIPO", "TIPO RESIDUO"]).apply(limpiar_texto).values
    out["Movimiento interempresa"] = "No"
    out["Región"]            = REGION_RECYNOR
    out["Destino inferido"]  = "No"

    # Recynor también actúa como BO: si traslada a otra planta propia activa,
    # ese viaje lo registra la planta receptora.
    out = excluir_traslados_a_planta_propia(out, "Recynor", p)

    out = aplicar_homologacion_cliente(out, "Cliente", "RUT", homolog_c)
    out = aplicar_homologacion_generador(out, "Generador", homolog_g)

    sin_rut = out[out["Rut transportista"].isna()]["Transportista"].dropna().unique()
    if len(sin_rut) > 0:
        p(f"  ⚠ Transportistas sin RUT en maestro: {len(sin_rut)}")
        for g in sin_rut[:5]:
            p(f"     → '{g}'")

    p(f"  ✓ Recynor final: {len(out)} filas")
    return out


def _procesar_bo_norte(ruta, hoja, nombre_bo, region_bo, homolog_c, homolog_g, p, headers_fallback):
    """Base operacional de Norte, siempre Traslado (BO Iquique y BO adicionales)."""
    p(f"\n── {nombre_bo} — SIEMPRE Traslado (hoja {hoja}) ──")

    df = leer_fuente(ruta, hoja, p, headers_fallback=headers_fallback)
    p(f"  • Filas leídas: {len(df)}")

    fecha_col = tomar_columna(df, ["Fecha", "FECHA"])
    df["_Fecha"] = pd.to_datetime(fecha_col, errors="coerce")

    n_antes = len(df)
    df = df[df["_Fecha"] >= pd.Timestamp(FECHA_DESDE_NORTE)].copy()
    p(f"  • Filtro Norte (>= {FECHA_DESDE_NORTE}): {len(df)} filas (excluidas: {n_antes - len(df)})")

    col_cli = buscar_columna(df, ["Cliente", "CLIENTE"], obligatorio=False)
    if col_cli:
        df = filtrar_cliente_resimple(df, col_cli, nombre_bo, p)

    out = base_final(len(df))

    out["Fecha"]             = df["_Fecha"].values
    out["Mes"]               = out["Fecha"].apply(nombre_mes)
    out["Cliente"]           = tomar_columna(df, ["Cliente", "CLIENTE"]).apply(limpiar_texto).values
    out["RUT"]               = tomar_columna(df, ["RUT", "RUT CLIENTE"]).apply(limpiar_texto).values
    out["Gestor"]            = "AMBIPAR ENVIRONMENT CHILE"
    out["Contrato"]          = tomar_columna(df, ["Contrato", "N° CONTRATO"]).apply(limpiar_texto).values
    out["Generador"]         = tomar_columna(df, ["Generador", "GENERADOR"]).apply(limpiar_texto).values
    out["Transportista"]     = "AMBIPAR ENVIRONMENT CHILE"
    out["Rut transportista"] = "96824110-9"
    out["Patente de Camión"] = tomar_columna(df, ["Patente de Camión", "PATENTE DE CAMIÓN", "Patente"]).apply(limpiar_texto).values
    out["Ticket de pesaje"]  = tomar_columna(df, ["Ticket de pesaje", "TICKET DE PESAJE"]).apply(limpiar_texto).values

    # Sin guía: el ID sale del ticket de pesaje.
    out["_guia_cliente"]   = None
    out["_guia_ecofibras"] = None
    out["Peso neto"]         = tomar_columna(df, ["Peso neto [KG]", "Peso neto", "PESO NETO KG", "Peso neto (kg)"]).apply(limpiar_numero).values
    out["Unidad"]            = tomar_columna(df, ["Unidad", "UNIDAD"], default="kg").apply(limpiar_texto).fillna("kg").values
    out["Movimiento"]        = "Traslado"
    out["Destino"]           = tomar_columna(df, ["Destino", "DESTINO"]).apply(lambda x: normalizar_destino(x)).values
    out["Comuna Destino"]    = tomar_columna(df, ["Comuna destino", "Comuna Destino", "COMUNA DESTINO"], default=None).apply(limpiar_texto).values
    out["Comuna Destino"]    = out["Comuna Destino"].fillna(out["Destino"].apply(comuna_por_destino))
    out["TIPO"]              = tomar_columna(df, ["TIPO", "TIPO RESIDUO"]).apply(limpiar_texto).values
    out["Movimiento interempresa"] = "No"
    out["Región"]            = region_bo
    out["Destino inferido"]  = "No"

    out = excluir_traslados_a_planta_propia(out, nombre_bo, p)

    out = aplicar_homologacion_cliente(out, "Cliente", "RUT", homolog_c)
    out = aplicar_homologacion_generador(out, "Generador", homolog_g)

    p(f"  ✓ {nombre_bo} final: {len(out)} filas")
    return out


def procesar_bo_iquique(rutas, homolog_c, homolog_g, p):
    """BO Iquique — base operacional, Región de Tarapacá. Siempre Traslado."""
    return _procesar_bo_norte(rutas["bo_iquique"], "BBDD", "BO Iquique", REGION_BO_IQUIQUE, homolog_c, homolog_g, p, (0, 7, 8, 9))


# ══════════════════════════════════════════════════════════════════
# BO ADICIONALES (diciembre 2026) — se activan solas
#
# Cada una tiene su propio archivo, igual al de BO Talca (hoja "TRASLADOS BO",
# tabla "Tabla_operacion"). Mientras el archivo se llame
# "PENDIENTE BBDD BO ....xlsx" el código NO lo lee. Al quitar "PENDIENTE " del
# nombre, la BO entra sola en la próxima corrida. No hay que tocar el código.
# ══════════════════════════════════════════════════════════════════
BO_ADICIONALES_NORTE = {
    "bo_calama": ("BO Calama", "Región de Antofagasta"),
    "bo_antofagasta": ("BO Antofagasta", "Región de Antofagasta"),
    "bo_copiapo": ("BO Copiapó", "Región de Atacama"),
    "bo_vallenar": ("BO Vallenar", "Región de Atacama"),
    "bo_coquimbo": ("BO Coquimbo", "Región de Coquimbo"),
    "bo_limari": ("BO Limarí", "Región de Coquimbo"),
    "bo_choapa": ("BO Choapa", "Región de Coquimbo"),
}


def procesar_bo_adicional_norte(rutas, clave, homolog_c, homolog_g, p):
    """BO adicional de Norte (mismo formato que BO Talca: hoja TRASLADOS BO).
    Devuelve None si el archivo todavía está PENDIENTE o no existe."""
    nombre_bo, region_bo = BO_ADICIONALES_NORTE[clave]
    ruta_bo = rutas.get(clave)
    if not ruta_bo or not Path(ruta_bo).exists():
        p(f"\n── {nombre_bo} ──\n  • Pendiente: no se lee (archivo con PENDIENTE en el nombre o aún no creado)")
        return None
    return _procesar_bo_norte(ruta_bo, "TRASLADOS BO", nombre_bo, region_bo, homolog_c, homolog_g, p, (7, 8, 0, 1))


def procesar_irar_arica(rutas, transportistas, homolog_c, homolog_g, p):
    """IRAR Arica — Región de Arica y Parinacota. Planta + base operativa.

    Ingreso → destino = RECYNOR ARICA (funciona como planta).
    Traslado → destino = columna DESTINO (funciona como BO).
    SÍ está en PLANTAS_PROPIAS_ACTIVAS.
    """
    p("\n── IRAR Arica — planta + BO (hoja INGRESOS) ──")

    if rutas.get("irar_arica") is None or not Path(rutas["irar_arica"]).exists():
        p("  ⚠ Archivo BBDD IRAR ARICA.xlsx no encontrado — fuente omitida")
        return base_final(0)

    df = leer_fuente(rutas["irar_arica"], "INGRESOS", p, headers_fallback=(0, 7, 8, 9))
    p(f"  • Filas leídas: {len(df)}")

    fecha_col = tomar_columna(df, ["Fecha", "FECHA"])
    df["_Fecha"] = pd.to_datetime(fecha_col, errors="coerce")

    n_antes = len(df)
    df = df[df["_Fecha"] >= pd.Timestamp(FECHA_DESDE_NORTE)].copy()
    p(f"  • Filtro Norte (>= {FECHA_DESDE_NORTE}): {len(df)} filas (excluidas: {n_antes - len(df)})")

    col_cli = buscar_columna(df, ["Cliente", "CLIENTE"], obligatorio=False)
    if col_cli:
        df = filtrar_cliente_resimple(df, col_cli, "IRAR Arica", p)

    mov_col     = tomar_columna(df, ["Movimiento", "MOVIMIENTO"])
    destino_col = tomar_columna(df, ["DESTINO", "Destino"])

    dist_mov = mov_col.apply(lambda x: normalizar_movimiento(x, default=None)).value_counts(dropna=False).to_dict()
    p(f"  • Distribución Movimiento en archivo: {dist_mov}")

    mov_norm      = mov_col.apply(lambda x: normalizar_movimiento(x, default="Ingreso"))
    destinos_norm = destino_col.apply(lambda x: normalizar_destino(x))
    p(f"  • Destinos declarados: {destinos_norm.value_counts(dropna=False).to_dict()}")

    # Regla: Ingreso → el material se queda en la planta, destino = IRAR ARICA
    #        Traslado → destino = columna DESTINO
    destino_final = [
        PLANTA_IRAR_ARICA if mv == "Ingreso" else dc
        for mv, dc in zip(mov_norm, destinos_norm)
    ]

    incoherentes = [
        dc for mv, dc in zip(mov_norm, destinos_norm)
        if mv == "Ingreso" and dc is not None and dc != PLANTA_IRAR_ARICA
    ]
    if incoherentes:
        det = pd.Series(incoherentes).value_counts().to_dict()
        p(f"  ⚠ {len(incoherentes)} filas con Movimiento = Ingreso pero DESTINO a un tercero: {det}")
        p(f"     Se registran como Ingreso a RECYNOR ARICA. Si el material efectivamente SALIÓ,")
        p(f"     esas filas deben marcarse como Traslado en el archivo fuente. REVISAR.")

    n_traslado_sin_dest = sum(1 for mv, dc in zip(mov_norm, destinos_norm) if mv != "Ingreso" and dc is None)
    if n_traslado_sin_dest:
        p(f"  ⚠ {n_traslado_sin_dest} traslados sin DESTINO: quedan sin destino trazado. REVISAR.")

    tk = tomar_columna(df, ["Ticket pesaje", "Ticket de pesaje", "TICKET DE PESAJE"], default=None)
    n_sin_ticket = int(tk.isna().sum()) if tk is not None else len(df)
    if n_sin_ticket:
        p(f"  ⚠ {n_sin_ticket} filas sin Ticket de pesaje. Como IRAR Arica está en "
          f"PLANTAS_PROPIAS_ACTIVAS, los traslados de otras BO hacia acá se descartan "
          f"asumiendo que esta planta los registra. Sin ticket no hay respaldo. REVISAR.")

    out = base_final(len(df))

    out["Fecha"]             = df["_Fecha"].values
    out["Mes"]               = out["Fecha"].apply(nombre_mes)
    out["Cliente"]           = tomar_columna(df, ["Cliente", "CLIENTE"]).apply(limpiar_texto).values
    out["RUT"]               = tomar_columna(df, ["Rut Cliente", "RUT CLIENTE", "RUT"]).apply(limpiar_texto).values
    out["Gestor"]            = "AMBIPAR ENVIRONMENT CHILE"
    out["Contrato"]          = tomar_columna(df, ["Contrato", "N° CONTRATO"], default=None).apply(limpiar_texto).values
    out["Generador"]         = tomar_columna(df, ["Generador", "GENERADOR"]).apply(limpiar_texto).values
    out["Transportista"]     = tomar_columna(df, ["Transportista", "TRANSPORTISTA"]).apply(limpiar_texto).values
    out["Rut transportista"] = out["Transportista"].map(transportistas)
    out["Patente de Camión"] = tomar_columna(df, ["Patente", "PATENTE", "Patente de Camión"]).apply(limpiar_texto).values
    out["Ticket de pesaje"]  = tomar_columna(df, ["Ticket pesaje", "Ticket de pesaje", "TICKET DE PESAJE"]).apply(limpiar_texto).values

    # IRAR Arica sí prioriza la guía del cliente. Hoy la columna existe pero
    # está vacía; cuando operaciones la llene, el ID la toma sin tocar código.
    out["_guia_cliente"]   = tomar_columna(df, ["N° Guía Cliente", "N° GUÍA CLIENTE", "N° Guía"]).apply(limpiar_texto).values
    out["_guia_ecofibras"] = None
    out["Peso neto"]         = tomar_columna(df, ["Peso neto [kg]", "PESO NETO KG", "Peso neto"]).apply(limpiar_numero).values
    out["Unidad"]            = "kg"
    out["Destino"]           = destino_final
    out["Comuna Destino"]    = out["Destino"].apply(comuna_por_destino)
    out["TIPO"]              = tomar_columna(df, ["Tipo Residuo", "TIPO", "TIPO RESIDUO"]).apply(limpiar_texto).values
    out["Movimiento"]        = mov_norm.values
    out["Movimiento interempresa"] = "No"
    out["Región"]            = REGION_IRAR_ARICA
    out["Destino inferido"]  = "No"

    out = excluir_traslados_a_planta_propia(out, "IRAR Arica", p)

    out = aplicar_homologacion_cliente(out, "Cliente", "RUT", homolog_c)
    out = aplicar_homologacion_generador(out, "Generador", homolog_g)

    p(f"  ✓ IRAR Arica final: {len(out)} filas")
    return out


# ══════════════════════════════════════════════════════════════════
# JOINS
# ══════════════════════════════════════════════════════════════════
def unir_sinader(df, materiales, p):
    p("\n── Join con SINADER (TIPO → CÓDIGOS SINADER) ──")

    df["CÓDIGOS SINADER"] = df["TIPO"].astype(str).str.strip().map(materiales)

    sin = df[df["CÓDIGOS SINADER"].isna() & df["TIPO"].notna()][["__origen__", "TIPO"]]

    if len(sin) > 0:
        p(f"  ⚠ {len(sin)} filas sin código SINADER")
        for _, r in sin.drop_duplicates().head(20).iterrows():
            p(f"     [{r['__origen__']}] {r['TIPO']}")
    else:
        p("  ✓ Todos los TIPO tienen código SINADER")

    return df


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


def limpiar_filas_invalidas(df, p):
    claves = ["Fecha", "Cliente", "Destino", "TIPO"]
    temp = df[claves].copy()

    for c in claves:
        temp[c] = temp[c].astype(str).str.strip().str.lower()

    vacia = temp.isin(["", "nan", "none", "nat"]).all(axis=1)
    n = int(vacia.sum())

    if n > 0:
        p(f"  ⚠ Filas inválidas eliminadas: {n}")

    return df.loc[~vacia].copy()


# ══════════════════════════════════════════════════════════════════
# PIPELINE
# ══════════════════════════════════════════════════════════════════
def consolidar(rutas, ruta_prueba=None, ruta_log=None, modo_reset=False,
               modo_prueba=False, mostrar=True):
    """Ejecuta la consolidación completa de Norte.

    Ver docstring de la versión RM para el detalle de parámetros y de lo que
    devuelve — el patrón es idéntico.
    """
    p = Registro(mostrar=mostrar, ruta_log=ruta_log)

    verificar_rutas(rutas)
    if modo_prueba and not ruta_prueba:
        raise ValueError("modo_prueba=True requiere indicar ruta_prueba.")

    p("\n" + "═" * 72)
    p("  INICIO CONSOLIDACIÓN ZONA NORTE" + (" — MODO PRUEBA" if modo_prueba else ""))
    p(f"  {datetime.now().strftime('%d/%m/%Y %H:%M:%S')}")
    p(f"  Procesando registros desde: {FECHA_DESDE_NORTE}")
    p("═" * 72)

    homolog_c, homolog_g = cargar_homologacion(rutas["homologacion"], p)
    transportistas, materiales, df_dest = cargar_lookups(rutas, p)

    df_recynor    = procesar_recynor(rutas, transportistas, homolog_c, homolog_g, p)
    df_bo_iquique = procesar_bo_iquique(rutas, homolog_c, homolog_g, p)
    bo_adicionales = {}
    for _clave_bo, (_nombre_bo, _region_bo) in BO_ADICIONALES_NORTE.items():
        _df_bo = procesar_bo_adicional_norte(rutas, _clave_bo, homolog_c, homolog_g, p)
        if _df_bo is not None:
            bo_adicionales[_nombre_bo.upper().replace(" ", "_")] = _df_bo
    df_irar_arica = procesar_irar_arica(rutas, transportistas, homolog_c, homolog_g, p)

    fuentes = {
        "RECYNOR":    df_recynor,
        "BO_IQUIQUE": df_bo_iquique,
        "IRAR_ARICA": df_irar_arica,
        **bo_adicionales,
    }

    p("\n── Combinando fuentes Zona Norte ──")

    suma_fuentes = 0
    lista = []

    for nombre, dfi in fuentes.items():
        dfi = dfi.copy()
        dfi["__origen__"] = nombre
        lista.append(dfi)
        p(f"  {nombre:<20} {len(dfi):>6} filas")
        suma_fuentes += len(dfi)

    p(f"  {'─' * 30}")
    p(f"  Suma esperada:       {suma_fuentes:>6} filas")

    df = pd.concat(lista, ignore_index=True)
    df["__idx__"] = df.index

    if len(df) == suma_fuentes:
        p(f"  ✓ Combinado: {len(df)} filas (0 pérdidas)")
    else:
        p(f"  ⚠ Diferencia en combinación: esperadas {suma_fuentes}, obtenidas {len(df)}")

    df["Destino inferido"] = "No"

    if "Movimiento interempresa" not in df.columns:
        df["Movimiento interempresa"] = "No"
    df["Movimiento interempresa"] = df["Movimiento interempresa"].fillna("No")
    df = marcar_interempresa(df, p)

    df = unir_sinader(df, materiales, p)
    df = unir_destinatarios(df, df_dest, p)

    df = df.drop(columns=["Unidad", "__origen__", "__idx__"], errors="ignore")
    df = df.rename(columns={"Peso neto": "Peso neto (kg)"})

    df["Fecha"] = pd.to_datetime(df["Fecha"], errors="coerce")
    df["Mes"]   = df["Fecha"].apply(nombre_mes)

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

    p(f"\n── DataFrame final NORTE: {len(df)} filas × {len(df.columns)} columnas ──")

    if modo_prueba:
        ruta_prueba = Path(ruta_prueba)
        # Sello de fecha/hora para no pisar corridas anteriores (igual que RM y Sur).
        sello = datetime.now().strftime("%Y-%m-%d_%H%M")
        ruta_prueba = ruta_prueba.with_name(f"{ruta_prueba.stem}_{sello}{ruta_prueba.suffix}")
        p(f"\n── Modo PRUEBA — guardando {ruta_prueba.name} ──")
        guardar_excel(df, ruta_prueba, p)
        sin_cruce = reporte_sin_cruce(df, df_dest)
        escribir_hoja_sin_cruce(ruta_prueba, sin_cruce, p)
        df_final = df
    else:
        ruta_destino = Path(rutas["destino_real"])

        if modo_reset:
            p("\n── Modo RESET — reemplazando BBDD_TRAZABILIDAD_NORTE.xlsx ──")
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
                p(f"  Trazabilidad NORTE existente: {len(df_existente)} filas")
            else:
                df_existente = pd.DataFrame(columns=COLUMNAS_FINALES)
                p("  Archivo NORTE final no existe — se creará nuevo")

            if not df_existente.empty:
                temp_exist = df_existente.copy()
                temp_new   = df.copy()

                for col in CLAVE_DEDUP:
                    temp_exist[col] = temp_exist[col].astype(str).str.strip() if col in temp_exist.columns else ""
                    temp_new[col]   = temp_new[col].astype(str).str.strip()   if col in temp_new.columns   else ""

                llave_exist = temp_exist[CLAVE_DEDUP].apply(tuple, axis=1)
                llave_nueva = temp_new[CLAVE_DEDUP].apply(tuple, axis=1)

                df_nuevas = df[~llave_nueva.isin(llave_exist)].copy()
            else:
                df_nuevas = df.copy()

            p(f"  Filas nuevas a agregar: {len(df_nuevas)}")
            p(f"  Duplicadas omitidas:    {len(df) - len(df_nuevas)}")

            avisar_cambio_de_destino(df_existente, df_nuevas, p)
            df_final = pd.concat([df_existente, df_nuevas], ignore_index=True)

        for col in COLUMNAS_FINALES:
            if col not in df_final.columns:
                df_final[col] = None
        df_final = df_final[COLUMNAS_FINALES]

        p(f"  Total final NORTE: {len(df_final)} filas")
        guardar_excel(df_final, ruta_destino, p)
        sin_cruce = reporte_sin_cruce(df_final, df_dest)
        escribir_hoja_sin_cruce(ruta_destino, sin_cruce, p)

    p("\n" + "═" * 72)
    p("  CONSOLIDACIÓN NORTE COMPLETADA ✓")
    p("═" * 72 + "\n")

    return {
        "consolidado": df_final,
        "filas": len(df_final),
        "columnas": len(df_final.columns),
        "log": p.texto(),
        "sin_cruce": sin_cruce,
    }


# ══════════════════════════════════════════════════════════════════
# USO DESDE LA TERMINAL
# ══════════════════════════════════════════════════════════════════
def _main():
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

    ruta_prueba = c["norte"] / "PRUEBA_TRAZABILIDAD_NORTE.xlsx"
    ruta_log = c["norte"] / "log_consolidacion_norte.txt"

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
