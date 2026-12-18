import streamlit as st
import anthropic
import base64
import json
import re
import io
from datetime import datetime
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from reportlab.lib.pagesizes import letter, landscape
from reportlab.lib import colors
from reportlab.lib.units import cm
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_CENTER, TA_RIGHT
import os
import zipfile
import hashlib
from zoneinfo import ZoneInfo
import unicodedata
from decimal import Decimal, ROUND_HALF_UP

# ── Configuración de página ──────────────────────────────────────────────────
st.set_page_config(
    page_title="Facturas del Exterior",
    page_icon="🧾",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ── CSS personalizado ─────────────────────────────────────────────────────────
st.markdown("""
<style>
    .main-header {
        background: linear-gradient(90deg, #1e3a5f 0%, #2d6a9f 100%);
        padding: 1.5rem 2rem;
        border-radius: 10px;
        margin-bottom: 1.5rem;
        color: white;
    }
    .main-header h1 { color: white; margin: 0; font-size: 1.8rem; }
    .main-header p { color: #b8d4f0; margin: 0.3rem 0 0; font-size: 0.95rem; }
    .step-card {
        background: #f8fafc;
        border: 1px solid #e2e8f0;
        border-left: 4px solid #2d6a9f;
        border-radius: 8px;
        padding: 1rem 1.2rem;
        margin-bottom: 1rem;
    }
    .step-card h3 { color: #1e3a5f; margin: 0 0 0.5rem; font-size: 1rem; }
    .success-box {
        background: #f0fdf4;
        border: 1px solid #86efac;
        border-radius: 8px;
        padding: 0.8rem 1rem;
        color: #166534;
    }
    .warning-box {
        background: #fffbeb;
        border: 1px solid #fcd34d;
        border-radius: 8px;
        padding: 0.8rem 1rem;
        color: #92400e;
    }
    .info-box {
        background: #eff6ff;
        border: 1px solid #93c5fd;
        border-radius: 8px;
        padding: 0.8rem 1rem;
        color: #1e40af;
    }
    .metric-card {
        background: white;
        border: 1px solid #e2e8f0;
        border-radius: 8px;
        padding: 1rem;
        text-align: center;
    }
    .metric-card .value { font-size: 1.6rem; font-weight: 700; color: #1e3a5f; }
    .metric-card .label { font-size: 0.8rem; color: #64748b; margin-top: 0.2rem; }
    .empresa-tag {
        display: inline-block;
        background: #dbeafe;
        color: #1e40af;
        border-radius: 12px;
        padding: 2px 10px;
        font-size: 0.8rem;
        font-weight: 600;
    }
    div[data-testid="stDataFrame"] { border-radius: 8px; overflow: hidden; }
    .stButton > button {
        border-radius: 8px;
        font-weight: 600;
    }
</style>
""", unsafe_allow_html=True)

# ── API Key ───────────────────────────────────────────────────────────────────
API_KEY = os.environ.get("ANTHROPIC_API_KEY", "")
if not API_KEY:
    st.error("⚠️ No se encontró la API key de Anthropic. Configúrala en Streamlit Secrets como `ANTHROPIC_API_KEY`.")
    st.stop()

client = anthropic.Anthropic(api_key=API_KEY)

# ── Contraseña opcional (recomendada si se guardan datos en Neon) ─────────────
def leer_secreto(nombre: str) -> str:
    valor = os.environ.get(nombre, "")
    if not valor:
        try:
            valor = st.secrets.get(nombre, "")
        except Exception:
            valor = ""
    return str(valor or "").strip()

APP_PASSWORD = leer_secreto("APP_PASSWORD")
if APP_PASSWORD and not st.session_state.get("acceso_ok"):
    st.markdown("### 🔒 Facturas del Exterior")
    clave = st.text_input("Contraseña", type="password")
    if clave:
        if clave == APP_PASSWORD:
            st.session_state.acceso_ok = True
            st.rerun()
        st.error("Contraseña incorrecta.")
    st.stop()

# ── Base de datos Neon (Postgres) para guardar trabajos ───────────────────────
DATABASE_URL = leer_secreto("DATABASE_URL")
TABLA_TRABAJOS = "trabajos_no_domiciliados"
TABLA_TC = "tipos_cambio_sunat"  # global: un tipo de cambio por mes para todas las empresas

def db_conectar():
    import psycopg
    return psycopg.connect(DATABASE_URL, connect_timeout=15, autocommit=True)

@st.cache_resource(show_spinner=False)
def db_preparar(url: str) -> bool:
    """Crea la tabla la primera vez. Cada trabajo = una empresa + un periodo."""
    with db_conectar() as con:
        con.execute(f"""
            CREATE TABLE IF NOT EXISTS {TABLA_TRABAJOS} (
                empresa     TEXT NOT NULL,
                periodo     TEXT NOT NULL,
                datos       JSONB NOT NULL,
                n_invoices  INTEGER NOT NULL DEFAULT 0,
                actualizado TIMESTAMPTZ NOT NULL DEFAULT now(),
                PRIMARY KEY (empresa, periodo)
            )""")
        con.execute(f"""
            CREATE TABLE IF NOT EXISTS {TABLA_TC} (
                periodo     TEXT PRIMARY KEY,
                valores     JSONB NOT NULL,
                actualizado TIMESTAMPTZ NOT NULL DEFAULT now()
            )""")
    return True

def limpiar_para_json(valor):
    """Convierte NaN, tipos de numpy/pandas y fechas a valores que Postgres acepta en JSONB."""
    if isinstance(valor, dict):
        return {str(k): limpiar_para_json(v) for k, v in valor.items()}
    if isinstance(valor, (list, tuple)):
        return [limpiar_para_json(v) for v in valor]
    if isinstance(valor, bool) or valor is None or isinstance(valor, str):
        return valor
    if hasattr(valor, "item"):  # numpy
        valor = valor.item()
    if isinstance(valor, float):
        return None if valor != valor or valor in (float("inf"), float("-inf")) else valor
    if isinstance(valor, int):
        return valor
    if hasattr(valor, "isoformat"):
        return valor.isoformat()
    return str(valor)

def db_guardar(empresa: str, periodo: str, datos: dict, n_invoices: int):
    from psycopg.types.json import Jsonb
    with db_conectar() as con:
        con.execute(f"""
            INSERT INTO {TABLA_TRABAJOS} (empresa, periodo, datos, n_invoices, actualizado)
            VALUES (%s, %s, %s, %s, now())
            ON CONFLICT (empresa, periodo)
            DO UPDATE SET datos = EXCLUDED.datos, n_invoices = EXCLUDED.n_invoices, actualizado = now()
        """, (empresa, periodo, Jsonb(datos), n_invoices))

@st.cache_data(ttl=60, show_spinner=False)
def db_listar(url: str) -> list:
    with db_conectar() as con:
        filas_db = con.execute(
            f"SELECT empresa, periodo, n_invoices, actualizado FROM {TABLA_TRABAJOS} ORDER BY actualizado DESC"
        ).fetchall()
    return [{"empresa": e, "periodo": p, "n_invoices": n, "actualizado": a} for e, p, n, a in filas_db]

def db_abrir(empresa: str, periodo: str) -> dict | None:
    with db_conectar() as con:
        fila = con.execute(
            f"SELECT datos FROM {TABLA_TRABAJOS} WHERE empresa = %s AND periodo = %s", (empresa, periodo)
        ).fetchone()
    return fila[0] if fila else None

def db_guardar_tc(periodo: str, tc: dict):
    from psycopg.types.json import Jsonb
    with db_conectar() as con:
        con.execute(f"""
            INSERT INTO {TABLA_TC} (periodo, valores, actualizado) VALUES (%s, %s, now())
            ON CONFLICT (periodo) DO UPDATE SET valores = EXCLUDED.valores, actualizado = now()
        """, (periodo, Jsonb({str(k): float(v) for k, v in tc.items()})))
    db_leer_tc.clear()
    db_listar_tc.clear()

@st.cache_data(ttl=300, show_spinner=False)
def db_leer_tc(url: str, periodo: str):
    """Devuelve ({dia: tc}, fecha de actualización) o (None, None)."""
    with db_conectar() as con:
        fila = con.execute(f"SELECT valores, actualizado FROM {TABLA_TC} WHERE periodo = %s", (periodo,)).fetchone()
    if not fila:
        return None, None
    return {int(k): float(v) for k, v in fila[0].items()}, fila[1]

@st.cache_data(ttl=300, show_spinner=False)
def db_listar_tc(url: str) -> list:
    with db_conectar() as con:
        return [r[0] for r in con.execute(f"SELECT periodo FROM {TABLA_TC} ORDER BY periodo DESC").fetchall()]

def db_eliminar(empresa: str, periodo: str):
    with db_conectar() as con:
        con.execute(f"DELETE FROM {TABLA_TRABAJOS} WHERE empresa = %s AND periodo = %s", (empresa, periodo))

def huella(datos: dict) -> str:
    return hashlib.md5(json.dumps(datos, sort_keys=True, default=str).encode()).hexdigest()

def datos_de_empresa(empresa: str) -> dict:
    filas_emp = [f for f in st.session_state.filas if f.get("empresa") == empresa]
    return limpiar_para_json({
        "version": 1,
        "filas": filas_emp,
        "tipo_cambio": {str(k): v for k, v in st.session_state.tipo_cambio.items()},
    })

def autoguardar() -> list:
    """Guarda en Neon cada empresa de la sesión cuyos datos cambiaron. Devuelve mensajes de error."""
    errores = []
    if not DATABASE_URL or not st.session_state.filas:
        return errores
    periodo = st.session_state.mes_activo
    guardados = st.session_state.setdefault("huellas_guardadas", {})
    for emp in dict.fromkeys(f.get("empresa", "") for f in st.session_state.filas):
        datos = datos_de_empresa(emp)
        h = huella(datos)
        if guardados.get(f"{emp}|{periodo}") == h:
            continue
        try:
            db_guardar(emp, periodo, datos, len(datos["filas"]))
            guardados[f"{emp}|{periodo}"] = h
            st.session_state.ultimo_guardado = datetime.now(ZoneInfo("America/Lima")).strftime("%H:%M")
            db_listar.clear()
        except Exception as e:
            errores.append(f"No se pudo guardar {emp}: {e}")
    return errores

def abrir_trabajo(empresa: str, periodo: str):
    datos = db_abrir(empresa, periodo)
    if not datos:
        raise ValueError("No se encontró ese trabajo.")
    filas_db = datos.get("filas", [])
    st.session_state.filas = filas_db
    st.session_state.tipo_cambio = {int(k): float(v) for k, v in (datos.get("tipo_cambio") or {}).items()}
    st.session_state.empresa_activa = empresa
    st.session_state.mes_activo = periodo
    st.session_state.nps_cruzados = {
        i: str(f.get("nac", "")).replace("16630-", "")
        for i, f in enumerate(filas_db) if str(f.get("nac", "16630-")) not in ("16630-", "")
    }
    st.session_state.tc_archivo = None
    st.session_state.tc_error = None
    st.session_state.tc_periodo = None
    st.session_state.setdefault("huellas_guardadas", {})[f"{empresa}|{periodo}"] = huella(datos_de_empresa(empresa))

DB_ACTIVA = False
DB_ERROR = ""
if DATABASE_URL:
    try:
        DB_ACTIVA = db_preparar(DATABASE_URL)
    except Exception as e:
        DB_ERROR = str(e)

# ── Session state ─────────────────────────────────────────────────────────────
if "tipo_cambio" not in st.session_state:
    st.session_state.tipo_cambio = {}
if "filas" not in st.session_state:
    st.session_state.filas = []
if "empresa_activa" not in st.session_state:
    st.session_state.empresa_activa = "EMPRESA1"
if "mes_activo" not in st.session_state:
    st.session_state.mes_activo = ""
if "nps_cruzados" not in st.session_state:
    st.session_state.nps_cruzados = {}

# ── Helpers ───────────────────────────────────────────────────────────────────
def pdf_to_base64(file_bytes: bytes) -> str:
    return base64.standard_b64encode(file_bytes).decode("utf-8")

def parse_json_ia(text: str):
    """Extrae el JSON de la respuesta de la IA aunque venga con texto o ```json alrededor."""
    text = (text or "").strip()
    text = re.sub(r"```(?:json)?", "", text).strip()
    try:
        return json.loads(text)
    except json.JSONDecodeError:
        pass
    # Buscar el primer bloque {...} o [...] dentro del texto
    for abre, cierra in (("{", "}"), ("[", "]")):
        ini, fin = text.find(abre), text.rfind(cierra)
        if ini != -1 and fin > ini:
            try:
                return json.loads(text[ini:fin + 1])
            except json.JSONDecodeError:
                continue
    resumen = text[:200].replace("\n", " ")
    raise ValueError(f"La IA no devolvió datos legibles. Respuesta: «{resumen}»")

def parse_monto(valor) -> float:
    """Convierte '244,96', '1.234,56', '1,234.56', '$ 244.96' o 244.96 a float."""
    if isinstance(valor, (int, float)):
        return float(valor)
    s = re.sub(r"[^\d,.\-]", "", str(valor or ""))
    if not s:
        return 0.0
    if "," in s and "." in s:
        # El separador que aparece al final es el decimal
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        partes = s.split(",")
        s = s.replace(",", ".") if len(partes[-1]) in (1, 2) else s.replace(",", "")
    return float(s)

def expandir_archivos(archivos) -> tuple[list, list]:
    """
    Recibe los archivos subidos (PDFs y/o ZIPs) y devuelve:
      - lista de (nombre, bytes) con todos los PDFs (los de dentro de los ZIP incluidos)
      - lista de avisos (archivos ignorados o ZIP dañados)
    """
    pdfs, avisos = [], []
    vistos = set()
    for f in archivos:
        nombre = f.name
        data = f.getvalue()
        if nombre.lower().endswith(".zip"):
            try:
                with zipfile.ZipFile(io.BytesIO(data)) as zf:
                    for info in zf.infolist():
                        interno = info.filename
                        base = interno.replace("\\", "/").split("/")[-1]
                        if info.is_dir() or "__MACOSX" in interno or base.startswith("."):
                            continue
                        if not base.lower().endswith(".pdf"):
                            avisos.append(f"{nombre} → {base}: no es PDF, se ignoró.")
                            continue
                        contenido = zf.read(info)
                        if contenido in vistos:
                            continue
                        vistos.add(contenido)
                        pdfs.append((f"{nombre} → {base}", contenido))
            except zipfile.BadZipFile:
                avisos.append(f"{nombre}: el ZIP está dañado o no es un ZIP válido.")
        elif nombre.lower().endswith(".pdf"):
            if data in vistos:
                continue
            vistos.add(data)
            pdfs.append((nombre, data))
        else:
            avisos.append(f"{nombre}: no es PDF ni ZIP, se ignoró.")
    return pdfs, avisos

def redondear(valor) -> int:
    """Redondeo comercial a entero (0.5 sube), como lo hace SUNAT. round() de Python redondea 150.5 a 150."""
    try:
        numero = float(valor)
    except (TypeError, ValueError):
        return 0
    if numero != numero or numero in (float("inf"), float("-inf")):  # NaN o infinito
        return 0
    # str(round(x, 2)) evita arrastrar errores de coma flotante (149.465 -> "149.47" ya viene calculado)
    return int(Decimal(str(round(numero, 2))).quantize(Decimal("1"), rounding=ROUND_HALF_UP))

def normalizar_comprobante(numero) -> str:
    """
    Deja el N° de comprobante con UNA sola serie, como exige el SIRE de SUNAT.
    Si tiene 3 partes y la primera son solo letras (prefijo del proveedor), se quita:
      FBADS-702-106823354 -> 702-106823354
      MV-431-100002720    -> 431-100002720
      62A8E305-0014       -> 62A8E305-0014 (sin cambios)
    """
    s = re.sub(r"\s*-\s*", "-", str(numero or "").strip().upper())
    partes = [p for p in s.split("-") if p]
    if len(partes) >= 3 and partes[0].isalpha():
        partes = partes[1:]
    if len(partes) > 2:
        # Por si queda más de una serie: serie = primera parte, número = el resto junto
        partes = [partes[0], "".join(partes[1:])]
    return "-".join(partes)

def get_tc(fecha_str: str, tc_dict: dict) -> float:
    """
    Devuelve el tipo de cambio venta para una fecha dada.
    Si ese día no hay publicación (domingos, feriados), usa el último TC publicado
    antes de esa fecha dentro del mes, como indica SUNAT.
    """
    try:
        day = datetime.strptime(fecha_str, "%Y-%m-%d").day
    except (TypeError, ValueError):
        return 0.0
    for d in range(day, 0, -1):
        if tc_dict.get(d):
            return tc_dict[d]
    return 0.0

def calcular_fila(usd: float, tc: float) -> dict:
    sin_igv = round(usd * tc, 2)
    igv_soles = round(sin_igv * 0.18, 2)
    igv_usd = round(usd * 0.18, 2)
    total_soles = round(sin_igv + igv_soles, 2)
    renta = round(sin_igv * 0.30, 2)
    renta_usd = round(usd * 0.30, 2)
    return {
        "sin_igv": sin_igv,
        "igv_soles": igv_soles,
        "igv_usd": igv_usd,
        "total_soles": total_soles,
        "renta": renta,
        "renta_usd": renta_usd,
    }

# ── Extracción con IA ─────────────────────────────────────────────────────────
def extraer_tipo_cambio(pdf_bytes: bytes) -> tuple[dict, str]:
    """Lee el PDF de tipo de cambio SUNAT y devuelve ({dia: tc_venta}, periodo aaaamm o "")."""
    b64 = pdf_to_base64(pdf_bytes)
    prompt = """Extrae el tipo de cambio VENTA de cada día del mes de este PDF de SUNAT.
Responde SOLO con JSON válido sin markdown, formato exacto:
{"periodo": "202611", "valores": {"1": 3.495, "2": 3.467, ...}}
"periodo" es el año y mes del reporte (aaaamm). En "valores" solo incluye los días que tienen valor. Usa punto decimal.
Si el documento NO es un reporte de tipo de cambio (por ejemplo, es una factura o invoice),
responde exactamente: {"error": "NO_ES_TIPO_CAMBIO", "documento": "qué tipo de documento es"}"""

    resp = client.messages.create(
        model="claude-sonnet-4-6",
        max_tokens=1000,
        messages=[{
            "role": "user",
            "content": [
                {"type": "document", "source": {"type": "base64", "media_type": "application/pdf", "data": b64}},
                {"type": "text", "text": prompt}
            ]
        }]
    )
    try:
        raw = parse_json_ia(resp.content[0].text)
    except ValueError:
        raise ValueError(
            "No se pudo leer el tipo de cambio. ¿Seguro que es el PDF de tipo de cambio de SUNAT? "
            "Las facturas se suben en el Paso 2 — Invoices."
        )
    if not isinstance(raw, dict) or "error" in raw:
        doc = raw.get("documento", "otro documento") if isinstance(raw, dict) else "otro documento"
        raise ValueError(
            f"Este PDF no es el reporte de tipo de cambio de SUNAT (parece: {doc}). "
            "Las facturas se suben en el Paso 2 — Invoices."
        )
    periodo_pdf = str(raw.get("periodo") or "").strip()
    if not re.fullmatch(r"20\d{2}(0[1-9]|1[0-2])", periodo_pdf):
        periodo_pdf = ""
    valores = raw.get("valores") if isinstance(raw.get("valores"), dict) else raw
    tc = {}
    for k, v in valores.items():
        try:
            # El TC siempre tiene decimales: "3,467" significa 3.467
            tc[int(k)] = float(str(v).strip().replace(",", "."))
        except (TypeError, ValueError):
            continue
    if not tc:
        raise ValueError("No se encontraron valores de tipo de cambio en el PDF.")
    return tc, periodo_pdf

def extraer_invoice(pdf_bytes: bytes, tc_dict: dict, empresa: str) -> dict:
    """Extrae datos de un PDF de invoice usando Claude. Lanza ValueError con el motivo si falla."""
    b64 = pdf_to_base64(pdf_bytes)
    prompt = f"""Extrae los datos de esta factura del exterior. Responde SOLO con JSON válido sin markdown:
{{
  "empresa": "{empresa}",
  "fecha": "YYYY-MM-DD",
  "proveedor": "nombre completo del emisor",
  "pais": "país del emisor en español",
  "domicilio": "dirección completa del emisor",
  "vat": "número VAT/RUC/Tax ID del emisor",
  "ruc_cliente": "RUC peruano de 11 dígitos del cliente que recibe la factura, o vacío si no aparece",
  "invoice": "número de factura exacto",
  "monto_original": número_decimal_del_monto_tal_como_aparece_en_la_factura,
  "moneda_original": "USD o PEN"
}}
IMPORTANTE:
- El campo monto_original es el monto EXACTO como aparece en la factura (puede ser USD o PEN/soles).
- El campo moneda_original indica la moneda: "USD" si está en dólares, "PEN" si está en soles peruanos.
- NO conviertas monedas, solo extrae el monto original y la moneda.
- monto_original es el TOTAL de la factura (en Meta/Facebook es el importe "Pagado"; en Google es el "Total").
  Escríbelo como número con punto decimal: "244,96 $" → 244.96.
- El emisor es el proveedor del exterior (ej. Meta Platforms Ireland Limited, Google Ireland Limited),
  NO el cliente peruano que recibe la factura.
- fecha es la fecha de la factura o del pago (ej. "22 nov. 2026" → "2026-11-22").
- invoice es el número de factura completo (ej. "FBADS-702-106864981").
- Si el documento NO es una factura, responde: {{"error": "NO_ES_FACTURA", "documento": "qué es"}}"""

    resp = client.messages.create(
        model="claude-sonnet-4-6",
        max_tokens=1000,
        messages=[{
            "role": "user",
            "content": [
                {"type": "document", "source": {"type": "base64", "media_type": "application/pdf", "data": b64}},
                {"type": "text", "text": prompt}
            ]
        }]
    )
    data = parse_json_ia(resp.content[0].text)
    if not isinstance(data, dict):
        raise ValueError("La IA devolvió un formato inesperado.")
    if "error" in data:
        raise ValueError(f"No parece una factura (parece: {data.get('documento', 'otro documento')}).")
    try:
        monto_original = parse_monto(data.get("monto_original", 0))
        moneda = str(data.get("moneda_original") or "USD").upper()
        fecha = data.get("fecha", "")
        tc = get_tc(fecha, tc_dict)

        # Conversión PEN→USD hecha en Python (más confiable que pedirle a la IA)
        if moneda == "PEN":
            usd = round(monto_original / tc, 2) if tc > 0 else 0.0
        else:
            usd = monto_original

        calcs = calcular_fila(usd, tc)
        return {
            "empresa": empresa,
            "fecha": fecha,
            "proveedor": data.get("proveedor", ""),
            "pais": data.get("pais", ""),
            "domicilio": data.get("domicilio", ""),
            "vat": data.get("vat", ""),
            "invoice": normalizar_comprobante(data.get("invoice", "")),
            "ruc_cliente": re.sub(r"\D", "", str(data.get("ruc_cliente") or ""))[:11],
            "nac": "16630-",
            "usd": usd,
            "tc": tc,
            **calcs,
            "estado": "OK" if tc > 0 else "REVISAR T.C.",
        }
    except (TypeError, ValueError) as e:
        raise ValueError(f"Datos incompletos en la factura: {e}")

FORMULARIOS_PAGO_VALIDOS = {"1662", "1663"}

def texto_pdf(pdf_bytes: bytes) -> str:
    """Texto del PDF (vacío si es escaneado o no se puede leer)."""
    try:
        from pypdf import PdfReader
        return "\n".join((p.extract_text() or "") for p in PdfReader(io.BytesIO(pdf_bytes)).pages)
    except Exception:
        return ""

def es_reporte_declaraciones(pdf_bytes: bytes) -> bool:
    t = texto_pdf(pdf_bytes).upper()
    return "DECLARACIONES Y PAGOS" in t

def leer_reporte_pagos_texto(pdf_bytes: bytes) -> list:
    """
    Lee el PDF 'Reporte de Declaraciones y Pagos' de SUNAT sin IA. Cada fila es como:
      202611 1662 1221352433 18/12/2026 VISA RECAUDACION - - 14,00
    Devuelve solo pagos reales (formularios 1662/1663 con monto > 0).
    """
    patron = re.compile(r"^\s*(\d{6})\s+(\d{4})\s+(\d{6,})\s+\d{2}/\d{2}/\d{4}\b.*?([\d.,]+)\s*$")
    pagos = []
    for linea in texto_pdf(pdf_bytes).splitlines():
        m = patron.match(linea)
        if not m:
            continue
        periodo, formulario, n_orden, monto = m.groups()
        if formulario not in FORMULARIOS_PAGO_VALIDOS:
            continue
        try:
            importe = redondear(parse_monto(monto))
        except ValueError:
            continue
        if importe > 0:
            pagos.append({"periodo": periodo, "formulario": formulario, "n_orden": n_orden, "importe": importe})
    return pagos

def extraer_detalle_declaraciones(file_bytes: bytes, filename: str) -> list:
    """
    Extrae las filas de pago del reporte SUNAT 'Detalle de Declaraciones y Pagos'.
    Acepta PDF o Excel (.xls/.xlsx) y devuelve una lista de:
    {"periodo": "202605", "n_orden": "228769105", "importe": 276}
    Solo se consideran filas tipo 'BOLETA DE PAGO - NPS' (pagos reales),
    excluyendo PLANILLA ELECTRONICA y PDT OTRAS RETENCIONES con importe 0.
    """
    ext = filename.lower().split(".")[-1]

    if ext in ("xls", "xlsx"):
        df = None
        for engine in (["xlrd"] if ext == "xls" else ["openpyxl"]):
            try:
                df = pd.read_excel(io.BytesIO(file_bytes), engine=engine, header=None)
                break
            except Exception:
                continue
        if df is None:
            try:
                df = pd.read_excel(io.BytesIO(file_bytes), header=None)
            except Exception as e:
                raise ValueError(f"No se pudo leer el archivo Excel: {e}")

        # Localizar la fila de cabecera real (la que contiene "N°ORDEN")
        header_row_idx = None
        for i in range(len(df)):
            fila_vals = [str(v).upper() for v in df.iloc[i].tolist()]
            if any(("N°ORDEN" in v) or ("NORDEN" in v.replace("°", "")) for v in fila_vals):
                header_row_idx = i
                break

        pagos = []
        if header_row_idx is not None:
            # Nota: usamos str(v) celda por celda en vez de .astype(str) porque en algunas
            # versiones de pandas, .astype(str) sobre una Series con NaN deja el NaN como
            # float en vez de convertirlo al string "nan", lo que rompe las búsquedas por
            # substring más abajo (find_col) con un TypeError.
            cols = [str(v).upper().strip() if pd.notna(v) else "" for v in df.iloc[header_row_idx].tolist()]

            def find_col(*keywords):
                for idx, c in enumerate(cols):
                    if all(k in c for k in keywords):
                        return idx
                return None

            col_periodo = find_col("PERIODO")
            col_orden = find_col("ORDEN")
            col_desc = find_col("DESCRIPCION")
            col_importe = find_col("IMPORTE")
            col_formulario = find_col("FORMULARIO")

            # Formularios SUNAT que corresponden a pagos reales de IGV/renta no domiciliado
            # (Boleta de pago NPS / Boleta de pago Virtual). Se usan como respaldo cuando el
            # reporte no trae texto descriptivo en la columna DESCRIPCION (formato nuevo de
            # SUNAT "REPORTE de Declaraciones y Pagos", donde esa columna viene vacía "-").
            for i in range(header_row_idx + 1, len(df)):
                row = df.iloc[i]
                desc_val = str(row[col_desc]) if col_desc is not None and pd.notna(row[col_desc]) else ""
                formulario_val = str(row[col_formulario]).strip() if col_formulario is not None and pd.notna(row[col_formulario]) else ""
                formulario_val = re.sub(r"\.0$", "", formulario_val)

                es_pago_por_descripcion = "BOLETA DE PAGO" in desc_val.upper() or "NPS" in desc_val.upper()
                es_pago_por_formulario = formulario_val in FORMULARIOS_PAGO_VALIDOS

                if not es_pago_por_descripcion and not es_pago_por_formulario:
                    continue
                try:
                    importe_raw = row[col_importe] if col_importe is not None else None
                    importe = redondear(float(importe_raw))
                except (TypeError, ValueError):
                    continue
                if importe <= 0:
                    continue
                n_orden = str(row[col_orden]).strip() if col_orden is not None else ""
                n_orden = re.sub(r"\.0$", "", n_orden)
                periodo = str(row[col_periodo]).strip() if col_periodo is not None else ""
                periodo = re.sub(r"\.0$", "", periodo)
                pagos.append({"periodo": periodo, "formulario": formulario_val, "n_orden": n_orden, "importe": importe})

        if pagos:
            return pagos
        # Si el parseo estructurado no encontró nada, cae a extracción con IA como respaldo
        tabla_texto = df.to_csv(index=False)
        content_block = {"type": "text", "text": f"Contenido del reporte SUNAT (filas crudas):\n{tabla_texto}"}
    else:
        pagos_texto = leer_reporte_pagos_texto(file_bytes)
        if pagos_texto:
            return pagos_texto
        b64 = pdf_to_base64(file_bytes)
        content_block = {"type": "document", "source": {"type": "base64", "media_type": "application/pdf", "data": b64}}

    prompt = """Este es un reporte SUNAT de declaraciones y pagos. Puede venir en dos formatos distintos:

FORMATO A ("Detalle de Declaraciones y Pagos"): tiene una columna DESCRIPCION con texto como
"BOLETA DE PAGO - NPS" o "BOLETA DE PAGO - VIRTUAL" para los pagos reales, y "PLANILLA ELECTRONICA"
o "PDT OTRAS RETENCIONES" para las declaraciones sin pago (a ignorar).

FORMATO B ("Reporte de Declaraciones y Pagos", más reciente): la columna Descripción suele venir
vacía ("-"). En este formato, identifica los pagos reales por el N° de Formulario: los formularios
1662 y 1663 son pagos reales de IGV/renta no domiciliado (van en la sección "I. Formularios que
registran Importe a Pagar" con Monto > 0). Ignora los formularios de la sección "II. Formularios
que no registran importe a pagar o registran cero" (Monto = 0), como 0601 o 0617.

En cualquier formato, extrae SOLO las filas de pagos reales de IGV/renta no domiciliado (nunca
las de Monto/Importe = 0). Para cada fila relevante extrae: PERIODO (o el período del reporte si
no aparece por fila), N° DE ORDEN, e IMPORTE/MONTO PAGADO (siempre un número entero en soles, sin
decimales — redondea si viene con decimales) y el N° de FORMULARIO si aparece.

Responde SOLO con JSON válido sin markdown, en este formato exacto:
[
  {"periodo": "202605", "formulario": "1662", "n_orden": "228769105", "importe": 276},
  {"periodo": "202605", "formulario": "1662", "n_orden": "228768591", "importe": 2}
]"""

    resp = client.messages.create(
        model="claude-sonnet-4-6",
        max_tokens=2000,
        messages=[{"role": "user", "content": [content_block, {"type": "text", "text": prompt}]}]
    )
    try:
        data = parse_json_ia(resp.content[0].text)
        for d in data:
            d["importe"] = redondear(float(d["importe"]))
        return data
    except Exception:
        return []


def extraer_formulario_1662(pdf_bytes: bytes) -> list:
    b64 = pdf_to_base64(pdf_bytes)
    prompt = """Este es un PDF del 'Resumen de Transacciones' o constancias del Formulario 1662 de SUNAT
para pago de IGV servicios no domiciliados. Extrae cada pago individual.
Para cada uno extrae el Numero de Orden, el numero de comprobante (Serie y numero),
y el importe pagado en soles.
El numero de comprobante aparece en formatos como:
- '62A8E305 - 0009' -> comprobante: '62A8E305-0009'
- '702 - 106054117' -> comprobante: '702-106054117'
- '379 - 100001292' -> comprobante: '379-100001292'
- 'INV - 5626352153' -> comprobante: 'INV-5626352153'
Responde SOLO con JSON valido sin markdown:
[
  {"n_orden": "1196817219", "comprobante": "62A8E305-0009", "importe": 14},
  {"n_orden": "1196817220", "comprobante": "702-106054117", "importe": 274}
]
El campo comprobante une serie y numero con guion, sin espacios.
El importe siempre es numero entero en soles."""
    resp = client.messages.create(
        model="claude-sonnet-4-6", max_tokens=2000,
        messages=[{"role": "user", "content": [
            {"type": "document", "source": {"type": "base64", "media_type": "application/pdf", "data": b64}},
            {"type": "text", "text": prompt}
        ]}]
    )
    try:
        data = parse_json_ia(resp.content[0].text)
        for d in data:
            d["importe"] = redondear(float(d["importe"]))
        return data
    except Exception:
        return []

def cruzar_formulario_1662_con_invoices(pagos_1662: list, filas: list, ya_cruzados: dict | None = None) -> dict:
    ya_cruzados = ya_cruzados or {}
    resultado = {}
    filas_pendientes = [i for i in range(len(filas)) if i not in ya_cruzados]
    ordenes_usadas = {str(v) for v in ya_cruzados.values()}
    for pago in pagos_1662:
        if str(pago.get("n_orden", "")) in ordenes_usadas:
            continue
        # Normalizar comprobante: quitar guiones, espacios, prefijos como INV
        comp_raw = pago.get("comprobante", "").replace(" ", "").replace("-", "").upper()
        comp_raw = re.sub(r"^INV", "", comp_raw)  # quitar prefijo INV de Google
        for idx in filas_pendientes:
            invoice = str(filas[idx].get("invoice", "")).replace(" ", "").replace("-", "").upper()
            invoice = re.sub(r"^INV", "", invoice)
            # Match si uno contiene al otro o son iguales
            if comp_raw and invoice and (comp_raw in invoice or invoice.endswith(comp_raw) or invoice == comp_raw or comp_raw.endswith(invoice)):
                resultado[idx] = pago["n_orden"]
                filas_pendientes.remove(idx)
                break
    return resultado

def calcular_renta_por_proveedor(filas: list) -> list:
    from collections import defaultdict
    grupos = defaultdict(lambda: {"proveedor": "", "pais": "", "vat": "", "domicilio": "", "sin_igv": 0.0, "renta": 0.0, "invoices": 0})
    for f in filas:
        key = f.get("vat", f.get("proveedor", ""))
        grupos[key]["proveedor"] = f.get("proveedor", "")
        grupos[key]["pais"] = f.get("pais", "")
        grupos[key]["vat"] = f.get("vat", "")
        # Tomar el domicilio del primer invoice que lo tenga (todos del mismo proveedor son iguales)
        if not grupos[key]["domicilio"] and f.get("domicilio", ""):
            dom = f.get("domicilio", "").upper()  # SUNAT pide en mayúsculas
            grupos[key]["domicilio"] = dom[:40]   # límite de 40 caracteres como en SUNAT
        grupos[key]["sin_igv"] += float(f.get("sin_igv", 0))
        grupos[key]["renta"] += float(f.get("renta", 0))
        grupos[key]["invoices"] += 1
    result = []
    for g in grupos.values():
        result.append({
            "Proveedor": g["proveedor"],
            "País": g["pais"],
            "RUC/VAT": g["vat"],
            "Dirección (máx. 40 car.)": g["domicilio"],
            "N° invoices": g["invoices"],
            "Total S/. sin IGV": round(g["sin_igv"], 2),
            "Renta 30% S/.": round(g["renta"], 2),
        })
    return sorted(result, key=lambda x: x["Total S/. sin IGV"], reverse=True)


def cruzar_pagos_con_invoices(pagos: list, filas: list, ya_cruzados: dict | None = None) -> dict:
    """
    Cruza los pagos SUNAT (montos redondos en soles) con los invoices por monto de IGV redondeado.
    Si dos invoices tienen el mismo IGV redondeado, el orden es intercambiable (mismo resultado).
    Primero usa los pagos del Formulario 1662 (los del módulo de No Domiciliados) y después los demás,
    para que un pago 1663 de otro tributo no le quite el N° de orden a un invoice.
    Retorna {indice_fila: numero_orden}
    """
    ya_cruzados = ya_cruzados or {}
    resultado = {}
    filas_pendientes = [i for i in range(len(filas)) if i not in ya_cruzados]
    ordenes_usadas = {str(v) for v in ya_cruzados.values()}
    pagos = sorted(pagos, key=lambda p: 0 if str(p.get("formulario", "")) == "1662" else 1)

    for pago in pagos:
        if str(pago.get("n_orden", "")) in ordenes_usadas:
            continue
        monto_pago = redondear(pago["importe"])

        for idx in filas_pendientes:
            fila = filas[idx]
            igv_fila = redondear(fila["igv_soles"])
            if igv_fila == monto_pago:
                resultado[idx] = pago["n_orden"]
                filas_pendientes.remove(idx)
                break

    return resultado

# ── Archivo de importación SUNAT (Comprobantes Servicios No Domiciliados) ───
MESES_ES = {"ENERO": 1, "FEBRERO": 2, "MARZO": 3, "ABRIL": 4, "MAYO": 5, "JUNIO": 6, "JULIO": 7,
            "AGOSTO": 8, "SETIEMBRE": 9, "SEPTIEMBRE": 9, "OCTUBRE": 10, "NOVIEMBRE": 11, "DICIEMBRE": 12}

def periodo_sugerido(mes_texto: str, filas: list) -> str:
    """Deduce el periodo aaaamm a partir del mes de la barra lateral (11_2026, NOVIEMBRE_2026...) o de las fechas."""
    t = str(mes_texto or "").upper()
    anio = re.search(r"(20\d{2})", t)
    if anio:
        resto = t.replace(anio.group(1), " ")
        mes_num = re.search(r"\b(0?[1-9]|1[0-2])\b", re.sub(r"[_\-/]", " ", resto))
        mes = int(mes_num.group(1)) if mes_num else next((v for k, v in MESES_ES.items() if k in resto), None)
        if mes:
            return f"{anio.group(1)}{mes:02d}"
    fechas = [str(f.get("fecha", ""))[:7] for f in filas if re.match(r"\d{4}-\d{2}", str(f.get("fecha", "")))]
    if fechas:
        frecuente = max(set(fechas), key=fechas.count)
        return frecuente.replace("-", "")
    return ""

def limpiar_campo_sunat(texto: str) -> str:
    """Solo letras y números, sin tildes ni signos (SUNAT rechaza caracteres especiales: error P109)."""
    t = unicodedata.normalize("NFKD", str(texto or "")).encode("ascii", "ignore").decode()
    return re.sub(r"[^A-Za-z0-9]", "", t).upper()

def separar_serie_numero(invoice: str) -> tuple[str, str]:
    """702-106823354 -> ("702", "106823354"). Sin serie -> ("NNNN", número), como indica SUNAT."""
    partes = [p for p in normalizar_comprobante(invoice).split("-") if p]
    if len(partes) >= 2:
        return limpiar_campo_sunat(partes[0]), limpiar_campo_sunat("".join(partes[1:]))
    return "NNNN", limpiar_campo_sunat(partes[0] if partes else "")

def preparar_importacion_sunat(filas: list, periodo: str) -> tuple[list, list]:
    """Devuelve (registros para el archivo, avisos). IGV redondeado a entero."""
    registros, avisos, vistos = [], [], set()
    for f in filas:
        serie, numero = separar_serie_numero(f.get("invoice", ""))
        igv = redondear(f.get("igv_soles", 0))
        etiqueta = f"{f.get('proveedor', '')} · {f.get('invoice', '') or 'sin número'}"
        if not numero or set(numero) == {"0"}:
            avisos.append(f"{etiqueta}: no tiene número de comprobante, no se incluyó.")
            continue
        if igv <= 0:
            avisos.append(f"{etiqueta}: el IGV redondeado es 0, no se incluyó.")
            continue
        if len(serie) > 10 or len(numero) > 15:
            avisos.append(f"{etiqueta}: la serie ({serie}) supera 10 caracteres o el número ({numero}) supera 15. SUNAT lo rechazará; corrígelo en la tabla.")
            continue
        if (serie, numero) in vistos:
            avisos.append(f"{etiqueta}: está repetido, se incluyó una sola vez.")
            continue
        vistos.add((serie, numero))
        registros.append({"periodo": periodo, "serie": serie, "numero": numero, "igv": igv,
                          "proveedor": f.get("proveedor", ""), "fecha": f.get("fecha", "")})
    return registros, avisos

def generar_zip_sunat(ruc: str, periodo: str, correlativo: int, registros: list) -> tuple[str, bytes, str]:
    """Arma RUC_ND_aaaamm_NN.txt (campos separados por |) dentro de un ZIP con el mismo nombre."""
    base = f"{ruc}_ND_{periodo}_{correlativo:02d}"
    lineas = [f"{r['periodo']}|{r['serie']}|{r['numero']}|{r['igv']}.00|" for r in registros]
    contenido = "\r\n".join(lineas) + "\r\n"
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr(f"{base}.txt", contenido.encode("ascii"))
    return f"{base}.zip", buffer.getvalue(), contenido

# ── Generación de Excel ───────────────────────────────────────────────────────
def generar_excel(filas: list, mes: str) -> bytes:
    wb = Workbook()
    wb.remove(wb.active)

    empresas = list(dict.fromkeys(f["empresa"] for f in filas))

    # Estilos
    header_fill = PatternFill("solid", fgColor="1e3a5f")
    header_font = Font(bold=True, color="FFFFFF", size=9)
    total_fill = PatternFill("solid", fgColor="dbeafe")
    total_font = Font(bold=True, size=9)
    data_font = Font(size=9)
    thin = Side(style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    right = Alignment(horizontal="right", vertical="center")

    headers = [
        "Fecha Invoice", "Proveedor", "PAIS DE RESIDENCIA", "DOMICILIO",
        "RUC/VAT", "Invoice", "Nacionalización", "Monto USD",
        "Tipo de cambio\nSUNAT (venta)", "Monto en S/.\n(sin IGV)",
        "IGV (18%)\nen S/.", "IGV USD", "Total con\nIGV (S/.)",
        "Renta", "Renta USD"
    ]
    col_widths = [12, 28, 16, 35, 14, 22, 18, 10, 11, 13, 11, 10, 13, 11, 10]

    for empresa in empresas:
        ws = wb.create_sheet(title=f"{empresa}_{mes}")
        rows_emp = [f for f in filas if f["empresa"] == empresa]

        # Cabecera
        for col_idx, (h, w) in enumerate(zip(headers, col_widths), 1):
            cell = ws.cell(row=1, column=col_idx, value=h)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = center
            cell.border = border
            ws.column_dimensions[get_column_letter(col_idx)].width = w
        ws.row_dimensions[1].height = 30

        # Datos
        for row_idx, fila in enumerate(rows_emp, 2):
            fecha_val = fila["fecha"]
            try:
                fecha_val = datetime.strptime(fila["fecha"], "%Y-%m-%d")
            except:
                pass

            valores = [
                fecha_val, fila.get("proveedor", ""), fila.get("pais", ""), fila.get("domicilio", ""),
                fila.get("vat", ""), fila.get("invoice", ""), fila.get("nac", "16630-"),
                fila.get("usd", 0), fila.get("tc", 0), fila.get("sin_igv", 0),
                fila.get("igv_soles", 0), fila.get("igv_usd", 0), fila.get("total_soles", 0),
                fila.get("renta", 0), fila.get("renta_usd", 0)
            ]

            for col_idx, val in enumerate(valores, 1):
                cell = ws.cell(row=row_idx, column=col_idx, value=val)
                cell.font = data_font
                cell.border = border
                if col_idx == 1 and isinstance(val, datetime):
                    cell.number_format = "DD/MM/YYYY"
                    cell.alignment = center
                elif col_idx in [8, 9, 10, 11, 12, 13, 14, 15]:
                    cell.number_format = "#,##0.00"
                    cell.alignment = right
                else:
                    cell.alignment = Alignment(vertical="center", wrap_text=True)

        # Fila de totales
        tot_row = len(rows_emp) + 2
        ws.cell(row=tot_row, column=1, value="Totales").font = total_font
        ws.cell(row=tot_row, column=2, value="—").font = total_font
        for col_idx in range(1, 16):
            ws.cell(row=tot_row, column=col_idx).fill = total_fill
            ws.cell(row=tot_row, column=col_idx).border = border

        sum_cols = {8: "usd", 10: "sin_igv", 11: "igv_soles", 13: "total_soles", 14: "renta"}
        for col_idx, field in sum_cols.items():
            val = sum(f.get(field, 0) for f in rows_emp)
            cell = ws.cell(row=tot_row, column=col_idx, value=round(val, 2))
            cell.font = total_font
            cell.number_format = "#,##0.00"
            cell.alignment = right

        ws.freeze_panes = "A2"

    # ── Pestaña de Renta por proveedor ───────────────────────────────────────
    ws_renta = wb.create_sheet(title=f"RENTA_{mes}")
    renta_headers = ["Proveedor", "País", "RUC/VAT", "Dirección (máx. 40 car.)", "N° invoices", "Total S/. sin IGV", "Renta 30% S/."]
    renta_widths = [30, 16, 16, 42, 12, 20, 18]

    for col_idx, (h, w) in enumerate(zip(renta_headers, renta_widths), 1):
        cell = ws_renta.cell(row=1, column=col_idx, value=h)
        cell.fill = PatternFill("solid", fgColor="0f4c35")
        cell.font = Font(bold=True, color="FFFFFF", size=9)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = Border(left=Side(style="thin", color="CBD5E1"), right=Side(style="thin", color="CBD5E1"),
                             top=Side(style="thin", color="CBD5E1"), bottom=Side(style="thin", color="CBD5E1"))
        ws_renta.column_dimensions[get_column_letter(col_idx)].width = w
    ws_renta.row_dimensions[1].height = 24

    renta_data = calcular_renta_por_proveedor(filas)
    for row_idx, r in enumerate(renta_data, 2):
        for col_idx, key in enumerate(renta_headers, 1):
            val = r[key]
            cell = ws_renta.cell(row=row_idx, column=col_idx, value=val)
            cell.font = Font(size=9)
            cell.border = Border(left=Side(style="thin", color="CBD5E1"), right=Side(style="thin", color="CBD5E1"),
                                 top=Side(style="thin", color="CBD5E1"), bottom=Side(style="thin", color="CBD5E1"))
            if col_idx in (6, 7):
                cell.number_format = "#,##0.00"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif col_idx == 5:
                cell.alignment = Alignment(horizontal="center", vertical="center")
            else:
                cell.alignment = Alignment(vertical="center", wrap_text=True)

    # Fila total renta
    tot_renta_row = len(renta_data) + 2
    ws_renta.cell(row=tot_renta_row, column=1, value="TOTAL").font = Font(bold=True, size=9)
    for col_idx in range(1, 8):
        ws_renta.cell(row=tot_renta_row, column=col_idx).fill = PatternFill("solid", fgColor="d1fae5")
        ws_renta.cell(row=tot_renta_row, column=col_idx).border = Border(
            left=Side(style="thin", color="CBD5E1"), right=Side(style="thin", color="CBD5E1"),
            top=Side(style="thin", color="CBD5E1"), bottom=Side(style="thin", color="CBD5E1"))
    for col_idx, key in [(6, "Total S/. sin IGV"), (7, "Renta 30% S/.")]:
        val = sum(r[key] for r in renta_data)
        cell = ws_renta.cell(row=tot_renta_row, column=col_idx, value=round(val, 2))
        cell.font = Font(bold=True, size=9)
        cell.number_format = "#,##0.00"
        cell.alignment = Alignment(horizontal="right", vertical="center")
    ws_renta.freeze_panes = "A2"

    output = io.BytesIO()
    wb.save(output)
    return output.getvalue()

# ── Reporte de IGV / NPS pendientes ───────────────────────────────────────────
def filas_nps_pendientes(filas: list) -> list:
    """Filtra los invoices con IGV > S/1 (los que requieren generar NPS individual)."""
    pendientes = []
    for f in filas:
        igv_redondeado = redondear(f["igv_soles"])
        if igv_redondeado > 1:
            pendientes.append({**f, "igv_redondeado": igv_redondeado})
    return pendientes

def generar_excel_nps(filas: list, mes: str) -> bytes:
    """Genera un Excel simple con los datos necesarios para crear los NPS en SUNAT."""
    pendientes = filas_nps_pendientes(filas)

    wb = Workbook()
    ws = wb.active
    ws.title = "NPS_Pendientes"

    header_fill = PatternFill("solid", fgColor="1e3a5f")
    header_font = Font(bold=True, color="FFFFFF", size=10)
    data_font = Font(size=10)
    total_fill = PatternFill("solid", fgColor="dbeafe")
    total_font = Font(bold=True, size=10)
    thin = Side(style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center")
    right = Alignment(horizontal="right", vertical="center")

    headers = ["Empresa", "Fecha", "Proveedor", "N° Invoice", "Monto USD", "IGV S/. (a pagar en SUNAT)"]
    widths = [14, 12, 28, 22, 12, 22]

    for col_idx, (h, w) in enumerate(zip(headers, widths), 1):
        cell = ws.cell(row=1, column=col_idx, value=h)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = center
        cell.border = border
        ws.column_dimensions[get_column_letter(col_idx)].width = w
    ws.row_dimensions[1].height = 24

    row_idx = 2
    for f in pendientes:
        fecha_val = f["fecha"]
        try:
            fecha_val = datetime.strptime(f["fecha"], "%Y-%m-%d")
        except Exception:
            pass
        valores = [f["empresa"], fecha_val, f["proveedor"], f["invoice"], f["usd"], f["igv_redondeado"]]
        for col_idx, val in enumerate(valores, 1):
            cell = ws.cell(row=row_idx, column=col_idx, value=val)
            cell.font = data_font
            cell.border = border
            if col_idx == 2 and isinstance(val, datetime):
                cell.number_format = "DD/MM/YYYY"
                cell.alignment = center
            elif col_idx in (5, 6):
                cell.number_format = "#,##0.00" if col_idx == 5 else "#,##0"
                cell.alignment = right
            else:
                cell.alignment = Alignment(vertical="center")
        row_idx += 1

    ws.cell(row=row_idx, column=1, value="Total a pagar en SUNAT (IGV)").font = total_font
    for c in range(1, 7):
        ws.cell(row=row_idx, column=c).fill = total_fill
        ws.cell(row=row_idx, column=c).border = border
    total_igv = sum(f["igv_redondeado"] for f in pendientes)
    cell_total = ws.cell(row=row_idx, column=6, value=total_igv)
    cell_total.font = total_font
    cell_total.number_format = "#,##0"
    cell_total.alignment = right

    ws.freeze_panes = "A2"
    output = io.BytesIO()
    wb.save(output)
    return output.getvalue()

def generar_pdf_nps(filas: list, mes: str, empresa_nombre: str) -> bytes:
    """Genera un PDF simple con los datos necesarios para crear los NPS en SUNAT."""
    pendientes = filas_nps_pendientes(filas)

    buffer = io.BytesIO()
    doc = SimpleDocTemplate(
        buffer, pagesize=landscape(letter),
        leftMargin=1.5 * cm, rightMargin=1.5 * cm, topMargin=1.5 * cm, bottomMargin=1.5 * cm
    )
    styles = getSampleStyleSheet()
    title_style = ParagraphStyle("title", parent=styles["Heading1"], fontSize=16, textColor=colors.HexColor("#1e3a5f"))
    subtitle_style = ParagraphStyle("subtitle", parent=styles["Normal"], fontSize=10, textColor=colors.HexColor("#64748b"))

    story = [
        Paragraph(f"IGV No Domiciliado — Pendiente de pago en SUNAT", title_style),
        Paragraph(f"{empresa_nombre} · Periodo {mes}", subtitle_style),
        Spacer(1, 16),
    ]

    table_data = [["Fecha", "Proveedor", "N° Invoice", "Monto USD", "IGV S/. a pagar"]]
    for f in pendientes:
        fecha_fmt = f["fecha"]
        try:
            fecha_fmt = datetime.strptime(f["fecha"], "%Y-%m-%d").strftime("%d/%m/%Y")
        except Exception:
            pass
        table_data.append([
            fecha_fmt, f["proveedor"], f["invoice"],
            f"$ {f['usd']:,.2f}", f"S/ {f['igv_redondeado']:,}"
        ])

    total_igv = sum(f["igv_redondeado"] for f in pendientes)
    table_data.append(["", "", "", "Total IGV a pagar:", f"S/ {total_igv:,}"])

    tbl = Table(table_data, colWidths=[3.2 * cm, 7.5 * cm, 5 * cm, 3.5 * cm, 4 * cm])
    tbl.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1e3a5f")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, -1), 9),
        ("ALIGN", (3, 0), (4, -1), "RIGHT"),
        ("ALIGN", (0, 0), (-1, 0), "CENTER"),
        ("GRID", (0, 0), (-1, -2), 0.5, colors.HexColor("#cbd5e1")),
        ("ROWBACKGROUNDS", (0, 1), (-1, -2), [colors.white, colors.HexColor("#f8fafc")]),
        ("BACKGROUND", (0, -1), (-1, -1), colors.HexColor("#dbeafe")),
        ("FONTNAME", (0, -1), (-1, -1), "Helvetica-Bold"),
        ("TOPPADDING", (0, 0), (-1, -1), 6),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
        ("LEFTPADDING", (0, 0), (-1, -1), 6),
    ]))
    story.append(tbl)
    story.append(Spacer(1, 14))
    story.append(Paragraph(
        f"Nota: se excluyen invoices con IGV ≤ S/ 1, ya que no requieren generación de NPS individual. "
        f"Total de invoices con NPS pendiente: {len(pendientes)}.",
        subtitle_style
    ))

    doc.build(story)
    return buffer.getvalue()

# ── UI Principal ──────────────────────────────────────────────────────────────
st.markdown("""
<div class="main-header">
    <h1>🧾 Facturas del Exterior</h1>
    <p>Procesamiento automático de invoices · IGV no domiciliado · Retención de renta</p>
</div>
""", unsafe_allow_html=True)

# ── Sidebar ───────────────────────────────────────────────────────────────────
with st.sidebar:
    st.markdown("### ⚙️ Configuración")
    
    empresa = st.text_input(
        "Nombre de empresa",
        value=st.session_state.empresa_activa,
        placeholder="Ej: ESSENTTA, SERPRESS...",
        help="Puedes cambiar esto para procesar otra empresa."
    )
    st.session_state.empresa_activa = empresa.upper().strip() if empresa else "EMPRESA"

    mes = st.text_input(
        "Mes / período",
        value=st.session_state.mes_activo,
        placeholder="Ej: ABRIL_2026, MAYO_2026...",
        help="Se usará como nombre de pestaña en el Excel."
    )
    st.session_state.mes_activo = mes.upper().strip() if mes else "MES_2026"

    st.divider()

    if st.session_state.filas:
        empresas_cargadas = list(dict.fromkeys(f["empresa"] for f in st.session_state.filas))
        st.markdown("**Datos en memoria:**")
        for emp in empresas_cargadas:
            n = sum(1 for f in st.session_state.filas if f["empresa"] == emp)
            st.markdown(f'<span class="empresa-tag">{emp}</span> · {n} invoices', unsafe_allow_html=True)
        
        st.divider()
        if st.button("🗑️ Limpiar todo", use_container_width=True):
            st.session_state.filas = []
            st.session_state.tipo_cambio = {}
            st.session_state.nps_cruzados = {}
            st.session_state.tc_archivo = None
            st.session_state.tc_error = None
            st.session_state.tc_periodo = None  # al volver a cargar se toma el tipo de cambio global del mes
            st.session_state.tc_aviso = None
            st.rerun()
        if DB_ACTIVA:
            st.caption("Limpiar todo solo vacía la pantalla: lo guardado en Neon se mantiene.")

    estado_guardado = st.empty()

    st.divider()
    st.markdown("**💾 Trabajos guardados**")
    if not DATABASE_URL:
        st.caption("Para guardar trabajos y retomarlos después, agrega `DATABASE_URL` (Neon) en los Secrets de Streamlit.")
    elif not DB_ACTIVA:
        st.error(f"No se pudo conectar a Neon: {DB_ERROR[:200]}")
    else:
        try:
            trabajos = db_listar(DATABASE_URL)
        except Exception as e:
            trabajos = []
            st.error(f"No se pudo leer Neon: {str(e)[:200]}")
        if not trabajos:
            st.caption("Aún no hay trabajos guardados. Se guardan solos al procesar invoices.")
        else:
            tz_lima = ZoneInfo("America/Lima")
            etiquetas = {
                f"{t['empresa']} · {t['periodo']} · {t['n_invoices']} inv. · "
                f"{t['actualizado'].astimezone(tz_lima).strftime('%d/%m %H:%M')}": t
                for t in trabajos
            }
            elegido = st.selectbox("Trabajo", list(etiquetas.keys()), key="trabajo_elegido", label_visibility="collapsed")
            t_sel = etiquetas[elegido]
            col_a, col_b = st.columns(2)
            with col_a:
                if st.button("📂 Abrir", use_container_width=True, type="primary"):
                    errores_previos = autoguardar()  # no perder lo que hay en pantalla
                    if errores_previos:
                        for e in errores_previos:
                            st.error(e)
                    else:
                        try:
                            abrir_trabajo(t_sel["empresa"], t_sel["periodo"])
                            st.rerun()
                        except Exception as e:
                            st.error(f"No se pudo abrir: {e}")
            with col_b:
                confirmar = st.checkbox("Confirmar", key="confirmar_borrar", help="Marca para habilitar Eliminar")
                if st.button("🗑️ Eliminar", use_container_width=True, disabled=not confirmar):
                    try:
                        db_eliminar(t_sel["empresa"], t_sel["periodo"])
                        st.session_state.get("huellas_guardadas", {}).pop(f"{t_sel['empresa']}|{t_sel['periodo']}", None)
                        db_listar.clear()
                        st.rerun()
                    except Exception as e:
                        st.error(f"No se pudo eliminar: {e}")

        if not st.session_state.filas:
            pendiente = next((t for t in trabajos if t["empresa"] == st.session_state.empresa_activa
                              and t["periodo"] == st.session_state.mes_activo), None)
            if pendiente:
                st.info(f"Ya hay un trabajo guardado de {pendiente['empresa']} · {pendiente['periodo']}. Ábrelo arriba para no empezar de cero.")

    st.divider()
    st.markdown("**Cómo usar:**")
    st.markdown("""
1. Configura empresa y mes
2. Sube el PDF de tipo de cambio SUNAT
3. Sube los PDFs de invoices (o un ZIP con todos)
4. Revisa y edita la tabla, y descarga el ZIP para "Importar" en SUNAT
5. Sube el reporte "Detalle de Declaraciones y Pagos" de SUNAT para llenar N° orden
6. Descarga el Excel
    """)

# ── Tabs principales ──────────────────────────────────────────────────────────
tab1, tab2, tab3, tab4, tab5, tab6 = st.tabs([
    "📄 1. Tipo de cambio",
    "📥 2. Invoices",
    "✏️ 3. Revisar tabla",
    "🔢 4. N° Órdenes SUNAT",
    "📊 5. Exportar Excel",
    "💰 6. Renta por proveedor"
])

# ═══════════════════════════════════════════════════════════════════════════════
# TAB 1 — Tipo de cambio
# ═══════════════════════════════════════════════════════════════════════════════
# ── Tipo de cambio global (Neon): se carga solo según el mes de la barra lateral ──
PERIODO_TC = periodo_sugerido(st.session_state.mes_activo, st.session_state.filas)
NOMBRES_MES = ["", "enero", "febrero", "marzo", "abril", "mayo", "junio", "julio",
               "agosto", "setiembre", "octubre", "noviembre", "diciembre"]

def nombre_periodo(periodo: str) -> str:
    if re.fullmatch(r"\d{6}", str(periodo or "")):
        return f"{NOMBRES_MES[int(periodo[4:])]} {periodo[:4]}"
    return str(periodo or "")

if DB_ACTIVA and PERIODO_TC and st.session_state.get("tc_periodo") != PERIODO_TC:
    try:
        tc_global, tc_fecha = db_leer_tc(DATABASE_URL, PERIODO_TC)
    except Exception:
        tc_global, tc_fecha = None, None
    if tc_global:
        st.session_state.tipo_cambio = tc_global
        st.session_state.tc_periodo = PERIODO_TC
        st.session_state.tc_origen = f"Neon · guardado el {tc_fecha.astimezone(ZoneInfo('America/Lima')).strftime('%d/%m/%Y %H:%M')}"
        st.session_state.tc_error = None

with tab1:
    st.markdown('<div class="step-card"><h3>📄 Paso 1 — Tipo de cambio SUNAT</h3>Sube el PDF mensual de tipo de cambio que descargas de SUNAT. Se guarda para <b>todas las empresas</b>: el mismo mes no hay que subirlo otra vez.</div>', unsafe_allow_html=True)

    col1, col2 = st.columns([1, 1])
    with col1:
        tc_listo = bool(st.session_state.tipo_cambio) and st.session_state.get("tc_periodo") == PERIODO_TC
        if tc_listo and st.session_state.get("tc_origen", "").startswith("Neon"):
            st.markdown(f'<div class="success-box">✅ Tipo de cambio de <strong>{nombre_periodo(PERIODO_TC)}</strong> cargado automáticamente ({st.session_state.tc_origen}). No necesitas subirlo.</div>', unsafe_allow_html=True)
        elif st.session_state.tipo_cambio and st.session_state.get("tc_periodo") and st.session_state.tc_periodo != PERIODO_TC:
            st.markdown(f'<div class="warning-box">⚠️ El tipo de cambio cargado es de <strong>{nombre_periodo(st.session_state.tc_periodo)}</strong>, pero el mes de la barra lateral es <strong>{nombre_periodo(PERIODO_TC) or st.session_state.mes_activo}</strong>. Sube el PDF de ese mes.</div>', unsafe_allow_html=True)

        pdf_tc = st.file_uploader(
            "Subir o reemplazar PDF Tipo de Cambio SUNAT (solo 1 archivo)" if tc_listo else "PDF Tipo de Cambio SUNAT (solo 1 archivo)",
            type=["pdf"], key="tc_uploader",
            help="Aquí va SOLO el PDF de tipo de cambio del mes. Las facturas se suben en el Paso 2."
        )

        if pdf_tc:
            # Evita volver a llamar a la IA en cada recarga si es el mismo archivo
            firma_tc = (pdf_tc.name, pdf_tc.size)
            if st.session_state.get("tc_archivo") != firma_tc:
                with st.spinner("Extrayendo tipo de cambio..."):
                    try:
                        tc_dict, periodo_pdf = extraer_tipo_cambio(pdf_tc.getvalue())
                        periodo_guardar = periodo_pdf or PERIODO_TC
                        st.session_state.tipo_cambio = tc_dict
                        st.session_state.tc_periodo = periodo_guardar
                        st.session_state.tc_archivo = firma_tc
                        st.session_state.tc_error = None
                        st.session_state.tc_origen = "PDF subido"
                        st.session_state.tc_aviso = None
                        if DB_ACTIVA and periodo_guardar:
                            try:
                                db_guardar_tc(periodo_guardar, tc_dict)
                                st.session_state.tc_origen = "PDF subido · guardado en Neon para todas las empresas"
                            except Exception as e:
                                st.session_state.tc_aviso = f"No se pudo guardar en Neon: {e}"
                        elif DB_ACTIVA:
                            st.session_state.tc_aviso = "No se pudo saber de qué mes es el PDF, así que no se guardó para las demás empresas. Revisa el campo Mes / período."
                        if periodo_pdf and PERIODO_TC and periodo_pdf != PERIODO_TC:
                            st.session_state.tc_aviso = (
                                f"El PDF es de {nombre_periodo(periodo_pdf)}, pero el mes de la barra lateral es "
                                f"{nombre_periodo(PERIODO_TC)}. Se guardó como {nombre_periodo(periodo_pdf)}."
                            )
                    except Exception as e:
                        st.session_state.tc_archivo = firma_tc
                        st.session_state.tc_error = str(e)
            if st.session_state.get("tc_error"):
                st.error(f"⚠️ {st.session_state.tc_error}")
            elif st.session_state.tipo_cambio:
                st.markdown(f'<div class="success-box">✅ Tipo de cambio de {nombre_periodo(st.session_state.get("tc_periodo")) or "el mes"} cargado ({st.session_state.get("tc_origen", "PDF subido")}).</div>', unsafe_allow_html=True)
            if st.session_state.get("tc_aviso"):
                st.warning(st.session_state.tc_aviso)

        if DB_ACTIVA:
            try:
                meses_tc = db_listar_tc(DATABASE_URL)
            except Exception:
                meses_tc = []
            if meses_tc:
                st.caption("Meses con tipo de cambio guardado: " + ", ".join(nombre_periodo(m) for m in meses_tc))

    with col2:
        if st.session_state.tipo_cambio:
            st.markdown("**Tipo de cambio venta cargado:**")
            tc_df = pd.DataFrame([
                {"Día": k, "TC Venta": v}
                for k, v in sorted(st.session_state.tipo_cambio.items())
            ])
            st.dataframe(tc_df, use_container_width=True, hide_index=True, height=300)
        else:
            st.markdown('<div class="info-box">ℹ️ Aún no hay tipo de cambio cargado. Sube el PDF de SUNAT.</div>', unsafe_allow_html=True)

# ═══════════════════════════════════════════════════════════════════════════════
# TAB 2 — Invoices
# ═══════════════════════════════════════════════════════════════════════════════
with tab2:
    st.markdown('<div class="step-card"><h3>📥 Paso 2 — Subir invoices</h3>Sube los PDFs de facturas del mes, o un ZIP con todos los PDFs adentro. La IA extrae automáticamente los datos de cada uno.</div>', unsafe_allow_html=True)

    if not st.session_state.tipo_cambio:
        st.markdown('<div class="warning-box">⚠️ Primero carga el tipo de cambio SUNAT en el Paso 1.</div>', unsafe_allow_html=True)
    else:
        archivos_invoices = st.file_uploader(
            "PDFs de invoices o un ZIP con los PDFs (puedes subir varios a la vez)",
            type=["pdf", "zip"],
            accept_multiple_files=True,
            key="invoices_uploader"
        )

        if archivos_invoices:
            empresa_actual = st.session_state.empresa_activa
            pdfs_invoices, avisos_zip = expandir_archivos(archivos_invoices)
            for aviso in avisos_zip:
                st.warning(aviso)

            if not pdfs_invoices:
                st.markdown('<div class="warning-box">⚠️ No se encontraron PDFs en lo que subiste.</div>', unsafe_allow_html=True)
            else:
                st.info(f"Se procesarán {len(pdfs_invoices)} invoice(s) para la empresa **{empresa_actual}**")
                with st.expander("Ver lista de PDFs"):
                    for nombre, _ in pdfs_invoices:
                        st.markdown(f"- {nombre}")

            if pdfs_invoices and st.button("🤖 Procesar invoices con IA", type="primary", use_container_width=True):
                progress = st.progress(0)
                status = st.empty()
                nuevos = 0
                fallidos = []
                duplicados = []
                sin_tc = []
                ya_cargados = {
                    (f["empresa"], str(f.get("invoice", "")).strip().upper())
                    for f in st.session_state.filas if f.get("invoice")
                }

                for i, (nombre, contenido) in enumerate(pdfs_invoices):
                    status.markdown(f"Procesando **{nombre}**...")
                    try:
                        result = extraer_invoice(contenido, st.session_state.tipo_cambio, empresa_actual)
                        clave = (empresa_actual, str(result.get("invoice", "")).strip().upper())
                        if clave[1] and clave in ya_cargados:
                            duplicados.append(f"{nombre} ({result['invoice']})")
                        else:
                            st.session_state.filas.append(result)
                            ya_cargados.add(clave)
                            nuevos += 1
                            if result["tc"] <= 0:
                                sin_tc.append(f"{nombre} (fecha {result['fecha'] or 'no detectada'})")
                    except Exception as e:
                        fallidos.append((nombre, str(e)))
                    progress.progress((i + 1) / len(pdfs_invoices))

                status.empty()
                progress.empty()
                st.markdown(f'<div class="success-box">✅ Se procesaron <strong>{nuevos}</strong> de {len(pdfs_invoices)} invoice(s) correctamente. Ve al Paso 3 para revisar.</div>', unsafe_allow_html=True)
                if duplicados:
                    st.warning("Ya estaban cargados (no se duplicaron): " + "; ".join(duplicados))
                if sin_tc:
                    st.warning(
                        "No se encontró tipo de cambio para estas fechas (¿factura de otro mes?). "
                        "Corrige el T.C. en el Paso 3: " + "; ".join(sin_tc)
                    )
                if fallidos:
                    st.error(f"❌ {len(fallidos)} archivo(s) no se pudieron leer:")
                    for nombre, motivo in fallidos:
                        st.markdown(f"- **{nombre}**: {motivo}")

# ═══════════════════════════════════════════════════════════════════════════════
# TAB 3 — Revisar tabla
# ═══════════════════════════════════════════════════════════════════════════════
with tab3:
    st.markdown('<div class="step-card"><h3>✏️ Paso 3 — Revisar y editar</h3>Verifica los datos extraídos. Puedes editar cualquier celda directamente.</div>', unsafe_allow_html=True)

    if not st.session_state.filas:
        st.markdown('<div class="info-box">ℹ️ Aún no hay datos. Procesa los invoices en el Paso 2.</div>', unsafe_allow_html=True)
    else:
        filas = st.session_state.filas
        
        # Métricas resumen
        empresas_unicas = list(dict.fromkeys(f["empresa"] for f in filas))
        col1, col2, col3, col4 = st.columns(4)
        with col1:
            st.metric("Total invoices", len(filas))
        with col2:
            st.metric("Total USD", f"${sum(f['usd'] for f in filas):,.2f}")
        with col3:
            st.metric("Total S/. sin IGV", f"S/{sum(f['sin_igv'] for f in filas):,.2f}")
        with col4:
            st.metric("IGV total S/.", f"S/{sum(f['igv_soles'] for f in filas):,.2f}")

        st.divider()

        # Filtro por empresa
        if len(empresas_unicas) > 1:
            empresa_filtro = st.selectbox("Filtrar por empresa:", ["Todas"] + empresas_unicas)
        else:
            empresa_filtro = "Todas"

        filas_mostrar = filas if empresa_filtro == "Todas" else [f for f in filas if f["empresa"] == empresa_filtro]

        # Tabla editable
        df = pd.DataFrame(filas_mostrar)
        display_cols = ["empresa", "fecha", "proveedor", "pais", "domicilio", "vat", "invoice", "nac", "usd", "tc", "sin_igv", "igv_soles", "igv_usd", "total_soles", "renta", "renta_usd"]
        for c in display_cols:
            if c not in df.columns:
                df[c] = ""
        col_labels = {
            "empresa": "Empresa", "fecha": "Fecha", "proveedor": "Proveedor",
            "pais": "País", "domicilio": "Domicilio", "vat": "RUC/VAT", "invoice": "N° Invoice",
            "nac": "Nacionalización", "usd": "USD", "tc": "T.C. Venta",
            "sin_igv": "S/. sin IGV", "igv_soles": "IGV S/.", "igv_usd": "IGV USD",
            "total_soles": "Total S/.", "renta": "Renta S/.", "renta_usd": "Renta USD"
        }
        df_display = df[display_cols].rename(columns=col_labels)
        
        edited_df = st.data_editor(
            df_display,
            use_container_width=True,
            num_rows="dynamic",
            hide_index=True,
            column_config={
                "USD": st.column_config.NumberColumn(format="%.2f"),
                "T.C. Venta": st.column_config.NumberColumn(format="%.3f"),
                "S/. sin IGV": st.column_config.NumberColumn(format="%.2f"),
                "IGV S/.": st.column_config.NumberColumn(format="%.2f"),
                "IGV USD": st.column_config.NumberColumn(format="%.2f"),
                "Total S/.": st.column_config.NumberColumn(format="%.2f"),
                "Renta S/.": st.column_config.NumberColumn(format="%.2f"),
                "Renta USD": st.column_config.NumberColumn(format="%.2f"),
            },
            key="tabla_editor"
        )

        if st.button("💾 Guardar cambios", type="primary"):
            inv_labels = {v: k for k, v in col_labels.items()}
            edited_back = edited_df.rename(columns=inv_labels)
            
            if empresa_filtro == "Todas":
                nuevas_filas = edited_back.to_dict("records")
            else:
                otras = [f for f in filas if f["empresa"] != empresa_filtro]
                nuevas_filas = otras + edited_back.to_dict("records")
            
            # Recalcular campos derivados si cambiaron USD o TC
            for fila in nuevas_filas:
                try:
                    usd = float(fila.get("usd", 0))
                    tc = float(fila.get("tc", 0))
                    calcs = calcular_fila(usd, tc)
                    fila.update(calcs)
                except:
                    pass
            
            st.session_state.filas = nuevas_filas
            st.success("✅ Cambios guardados.")
            st.rerun()

        st.divider()

        # ── Reporte de IGV / NPS pendientes (siempre visible, exportar es opcional) ──
        st.markdown('<div class="step-card"><h3>🧾 IGV para crear NPS en SUNAT</h3>Estos son los montos de IGV por invoice para crear las constancias NPS y enviarlas al cliente. Se excluyen automáticamente los invoices con IGV ≤ S/ 1.</div>', unsafe_allow_html=True)

        pendientes_preview = filas_nps_pendientes(filas_mostrar)
        excluidos = len(filas_mostrar) - len(pendientes_preview)

        c1, c2, c3 = st.columns(3)
        c1.metric("Invoices con NPS pendiente", len(pendientes_preview))
        c2.metric("Total IGV a pagar", f"S/ {sum(f['igv_redondeado'] for f in pendientes_preview):,}")
        c3.metric("Excluidos (IGV ≤ S/1)", excluidos)

        if pendientes_preview:
            tabla_nps = pd.DataFrame([
                {
                    "Fecha": f["fecha"],
                    "Proveedor": f["proveedor"],
                    "N° Invoice": f["invoice"],
                    "Monto USD": f["usd"],
                    "IGV S/. a pagar": f["igv_redondeado"],
                }
                for f in pendientes_preview
            ])
            st.dataframe(
                tabla_nps,
                use_container_width=True,
                hide_index=True,
                column_config={
                    "Monto USD": st.column_config.NumberColumn(format="%.2f"),
                    "IGV S/. a pagar": st.column_config.NumberColumn(format="%d"),
                },
            )
            st.caption("Puedes copiar estos montos directamente al crear cada NPS en SUNAT — no es necesario exportar nada para continuar.")
        else:
            st.markdown('<div class="info-box">ℹ️ No hay invoices con IGV mayor a S/1 en esta vista.</div>', unsafe_allow_html=True)

        with st.expander("⬇️ Exportar este reporte (opcional)"):
            col_exp1, col_exp2 = st.columns(2)
            empresa_nombre_export = empresa_filtro if empresa_filtro != "Todas" else "Todas las empresas"

            with col_exp1:
                excel_nps_bytes = generar_excel_nps(filas_mostrar, st.session_state.mes_activo or "MES")
                st.download_button(
                    "📊 Descargar Excel (NPS pendientes)",
                    data=excel_nps_bytes,
                    file_name=f"IGV_NPS_pendientes_{empresa_nombre_export}_{st.session_state.mes_activo or 'MES'}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                )
            with col_exp2:
                pdf_nps_bytes = generar_pdf_nps(filas_mostrar, st.session_state.mes_activo or "MES", empresa_nombre_export)
                st.download_button(
                    "📄 Descargar PDF (NPS pendientes)",
                    data=pdf_nps_bytes,
                    file_name=f"IGV_NPS_pendientes_{empresa_nombre_export}_{st.session_state.mes_activo or 'MES'}.pdf",
                    mime="application/pdf",
                    use_container_width=True,
                )

        st.divider()

        # ── Archivo para importar en SUNAT ───────────────────────────────────
        st.markdown('<div class="step-card"><h3>📤 Archivo para "Importar" en SUNAT</h3>Genera el ZIP para cargar todos los invoices de una vez en SUNAT → Comprobantes Servicios No Domiciliados → botón <b>Importar</b>. El IGV va redondeado a soles enteros.</div>', unsafe_allow_html=True)

        empresas_en_vista = list(dict.fromkeys(f["empresa"] for f in filas_mostrar))
        if len(empresas_en_vista) > 1:
            st.markdown('<div class="info-box">ℹ️ Hay varias empresas cargadas. Elige una en "Filtrar por empresa" (arriba de la tabla): SUNAT pide un archivo por RUC.</div>', unsafe_allow_html=True)
        elif empresas_en_vista:
            emp_sunat = empresas_en_vista[0]
            rucs_guardados = st.session_state.setdefault("rucs_empresa", {})
            ruc_detectado = next((f.get("ruc_cliente") for f in filas_mostrar if len(str(f.get("ruc_cliente", ""))) == 11), "")

            c1, c2, c3 = st.columns(3)
            with c1:
                ruc_sunat = st.text_input(
                    f"RUC de {emp_sunat}", value=rucs_guardados.get(emp_sunat, ruc_detectado),
                    max_chars=11, key=f"ruc_sunat_{emp_sunat}",
                    help="Se lee de las facturas cuando aparece. Va en el nombre del archivo."
                ).strip()
                rucs_guardados[emp_sunat] = ruc_sunat
            with c2:
                periodo_sunat = st.text_input(
                    "Periodo (aaaamm)", value=periodo_sugerido(st.session_state.mes_activo, filas_mostrar),
                    max_chars=6, key="periodo_sunat",
                    help="Debe ser el mismo periodo que eliges en la pantalla de SUNAT (ej. 11/2026 → 202611)."
                ).strip()
            with c3:
                correlativo_sunat = st.number_input(
                    "N° de envío", min_value=1, max_value=99, value=1, step=1, key="correlativo_sunat",
                    help="01 para el primer archivo del periodo. Si vuelves a importar en el mismo periodo, usa 02, 03..."
                )

            errores_sunat = []
            if not re.fullmatch(r"\d{11}", ruc_sunat):
                errores_sunat.append("El RUC debe tener 11 dígitos.")
            if not re.fullmatch(r"20\d{2}(0[1-9]|1[0-2])", periodo_sunat):
                errores_sunat.append("El periodo debe tener el formato aaaamm, por ejemplo 202611.")

            if errores_sunat:
                for e in errores_sunat:
                    st.warning(e)
            else:
                registros_sunat, avisos_sunat = preparar_importacion_sunat(filas_mostrar, periodo_sunat)
                for aviso in avisos_sunat:
                    st.warning(aviso)
                otros_meses = [r for r in registros_sunat if r["fecha"] and str(r["fecha"])[:7].replace("-", "") != periodo_sunat]
                if otros_meses:
                    st.info(f"ℹ️ {len(otros_meses)} invoice(s) tienen fecha de otro mes y se registrarán en el periodo {periodo_sunat}. Revisa que sea correcto.")

                if registros_sunat:
                    st.dataframe(
                        pd.DataFrame([{"Periodo": r["periodo"], "Serie": r["serie"], "Número": r["numero"],
                                       "IGV por pagar": r["igv"], "Proveedor": r["proveedor"]} for r in registros_sunat]),
                        use_container_width=True, hide_index=True,
                        column_config={"IGV por pagar": st.column_config.NumberColumn(format="S/ %d")},
                    )
                    nombre_zip, zip_bytes, contenido_txt = generar_zip_sunat(ruc_sunat, periodo_sunat, int(correlativo_sunat), registros_sunat)
                    st.metric("Total IGV en el archivo", f"S/ {sum(r['igv'] for r in registros_sunat):,}")
                    st.download_button(
                        f"📤 Descargar {nombre_zip}", data=zip_bytes, file_name=nombre_zip,
                        mime="application/zip", type="primary", use_container_width=True,
                    )
                    with st.expander("Ver contenido del archivo"):
                        st.code(contenido_txt, language="text")
                    st.caption("En SUNAT: elige el mismo periodo → Importar → selecciona este ZIP. Descarga y guarda la constancia y el archivo de errores que muestra SUNAT, porque solo se pueden bajar una vez.")

        st.divider()

        # Agregar fila manual
        with st.expander("➕ Agregar invoice manualmente"):
            c1, c2, c3 = st.columns(3)
            with c1:
                m_empresa = st.text_input("Empresa", value=st.session_state.empresa_activa, key="m_emp")
                m_fecha = st.text_input("Fecha (YYYY-MM-DD)", key="m_fecha")
                m_proveedor = st.text_input("Proveedor", key="m_prov")
                m_pais = st.text_input("País", key="m_pais")
                m_domicilio = st.text_input("Domicilio", key="m_dom")
            with c2:
                m_vat = st.text_input("RUC/VAT", key="m_vat")
                m_invoice = st.text_input("N° Invoice", key="m_inv")
                m_usd = st.number_input("Monto USD", min_value=0.0, step=0.01, key="m_usd")
                m_tc = st.number_input("Tipo de cambio", min_value=0.0, step=0.001, format="%.3f", key="m_tc")
            with c3:
                if m_usd and m_tc:
                    calcs = calcular_fila(m_usd, m_tc)
                    st.metric("S/. sin IGV", f"{calcs['sin_igv']:,.2f}")
                    st.metric("IGV S/.", f"{calcs['igv_soles']:,.2f}")
                    st.metric("Total S/.", f"{calcs['total_soles']:,.2f}")
                    st.metric("Renta S/.", f"{calcs['renta']:,.2f}")
            
            if st.button("Agregar fila", key="btn_agregar"):
                if m_fecha and m_proveedor and m_usd:
                    calcs = calcular_fila(m_usd, m_tc)
                    st.session_state.filas.append({
                        "empresa": m_empresa.upper(),
                        "fecha": m_fecha,
                        "proveedor": m_proveedor,
                        "pais": m_pais,
                        "domicilio": m_domicilio,
                        "vat": m_vat,
                        "invoice": normalizar_comprobante(m_invoice),
                        "nac": "16630-",
                        "usd": m_usd,
                        "tc": m_tc,
                        **calcs,
                        "estado": "Manual"
                    })
                    st.success("✅ Fila agregada.")
                    st.rerun()

# ═══════════════════════════════════════════════════════════════════════════════
# TAB 4 — N° Órdenes SUNAT
# ═══════════════════════════════════════════════════════════════════════════════
with tab4:
    st.markdown('<div class="step-card"><h3>🔢 Paso 4 — Asignar N° de órdenes SUNAT</h3>Elige el tipo de documento que tienes disponible para cruzar los pagos con los invoices.</div>', unsafe_allow_html=True)

    if not st.session_state.filas:
        st.markdown('<div class="info-box">ℹ️ Primero carga y revisa los invoices en los pasos anteriores.</div>', unsafe_allow_html=True)
    else:
        metodo = st.radio(
            "¿Qué documento vas a subir?",
            ["📋 Formulario 1662 — Resumen de Transacciones (método nuevo)",
             "📊 Detalle de Declaraciones y Pagos — Excel/PDF (método anterior)"],
            key="metodo_cruce"
        )

        if "1662" in metodo:
            st.markdown('<div class="info-box">ℹ️ Sube el PDF "Resumen de Transacciones" que genera SUNAT al pagar con el Formulario 1662. El sistema cruza usando el número de comprobante de cada pago (que coincide con el N° de invoice).</div>', unsafe_allow_html=True)
            archivo_1662 = st.file_uploader(
                "PDF Resumen de Transacciones (Formulario 1662)",
                type=["pdf"], key="uploader_1662"
            )
            if archivo_1662:
                if st.button("🔄 Cruzar con Formulario 1662", type="primary", use_container_width=True):
                    bytes_1662 = archivo_1662.getvalue()
                    pagos_1662 = []
                    if es_reporte_declaraciones(bytes_1662):
                        st.markdown('<div class="warning-box">⚠️ Este PDF es el <strong>Reporte de Declaraciones y Pagos</strong>, no el Resumen de Transacciones del Formulario 1662. Marca arriba la opción <strong>"📊 Detalle de Declaraciones y Pagos — Excel/PDF (método anterior)"</strong> y súbelo ahí.</div>', unsafe_allow_html=True)
                    else:
                        with st.spinner("Leyendo Formulario 1662..."):
                            try:
                                pagos_1662 = extraer_formulario_1662(bytes_1662)
                            except Exception as e:
                                st.error(f"Error: {e}")
                        if not pagos_1662:
                            st.markdown('<div class="warning-box">⚠️ No se encontraron pagos en el PDF. Si es el reporte "Detalle de Declaraciones y Pagos", usa la otra opción de arriba.</div>', unsafe_allow_html=True)

                    if pagos_1662:
                        cruce = cruzar_formulario_1662_con_invoices(pagos_1662, st.session_state.filas, st.session_state.nps_cruzados)
                        for idx, n_orden in cruce.items():
                            st.session_state.filas[idx]["nac"] = f"16630-{n_orden}"
                        st.session_state.nps_cruzados = {**st.session_state.nps_cruzados, **cruce}

                        st.markdown(f'<div class="success-box">✅ Se cruzaron <strong>{len(cruce)}</strong> invoice(s) nuevos con número de orden ({len(st.session_state.nps_cruzados)} de {len(st.session_state.filas)} en total).</div>', unsafe_allow_html=True)

                        st.markdown("**Pagos detectados:**")
                        st.dataframe(pd.DataFrame(pagos_1662), use_container_width=True, hide_index=True)

                        if cruce:
                            st.markdown("**Resultado del cruce:**")
                            resumen = []
                            for idx, n_orden in cruce.items():
                                fila = st.session_state.filas[idx]
                                resumen.append({
                                    "Proveedor": fila["proveedor"],
                                    "Invoice": fila["invoice"],
                                    "N° Orden asignado": f"16630-{n_orden}"
                                })
                            st.dataframe(pd.DataFrame(resumen), use_container_width=True, hide_index=True)

        else:
            st.markdown('<div class="info-box">ℹ️ Descarga el reporte desde SUNAT Operaciones en Línea → Consultas → Detalle de Declaraciones y Pagos. Acepta PDF y Excel (.xls/.xlsx).</div>', unsafe_allow_html=True)
            archivos_detalle = st.file_uploader(
                "Reporte 'Detalle de Declaraciones y Pagos' (PDF y/o Excel, puedes subir ambos)",
                type=["pdf", "xls", "xlsx"], accept_multiple_files=True, key="detalle_uploader"
            )
            if archivos_detalle:
                if st.button("🔄 Cruzar pagos con invoices", type="primary", use_container_width=True):
                    with st.spinner("Leyendo reporte SUNAT..."):
                        pagos, ordenes_vistas = [], set()
                        for archivo_detalle in archivos_detalle:
                            try:
                                for pago in extraer_detalle_declaraciones(archivo_detalle.getvalue(), archivo_detalle.name):
                                    # El PDF y el Excel traen los mismos pagos: cada N° de orden se usa una vez
                                    if str(pago.get("n_orden")) not in ordenes_vistas:
                                        ordenes_vistas.add(str(pago.get("n_orden")))
                                        pagos.append(pago)
                            except Exception as e:
                                st.error(f"Error al leer {archivo_detalle.name}: {e}")

                    if not pagos:
                        st.markdown('<div class="warning-box">⚠️ No se encontraron pagos tipo "BOLETA DE PAGO - NPS" en el archivo.</div>', unsafe_allow_html=True)
                    else:
                        cruce = cruzar_pagos_con_invoices(pagos, st.session_state.filas, st.session_state.nps_cruzados)
                        for idx, n_orden in cruce.items():
                            st.session_state.filas[idx]["nac"] = f"16630-{n_orden}"
                        st.session_state.nps_cruzados = {**st.session_state.nps_cruzados, **cruce}

                        st.markdown(f'<div class="success-box">✅ Se cruzaron <strong>{len(cruce)}</strong> invoice(s) nuevos con número de orden ({len(st.session_state.nps_cruzados)} de {len(st.session_state.filas)} en total).</div>', unsafe_allow_html=True)
                        st.markdown("**Pagos detectados:**")
                        st.dataframe(pd.DataFrame(pagos), use_container_width=True, hide_index=True)

                        if cruce:
                            st.markdown("**Resultado del cruce:**")
                            resumen = []
                            for idx, n_orden in cruce.items():
                                fila = st.session_state.filas[idx]
                                resumen.append({
                                    "Proveedor": fila["proveedor"],
                                    "Invoice": fila["invoice"],
                                    "IGV S/. (redondeado)": redondear(fila["igv_soles"]),
                                    "N° Orden asignado": f"16630-{n_orden}"
                                })
                            st.dataframe(pd.DataFrame(resumen), use_container_width=True, hide_index=True)

        sin_cruzar = [i for i in range(len(st.session_state.filas)) if i not in st.session_state.nps_cruzados]
        if sin_cruzar:
            st.markdown("**⚠️ Invoices sin N° de orden:**")
            for idx in sin_cruzar:
                f = st.session_state.filas[idx]
                st.markdown(f"- {f['proveedor']} · {f['invoice']} · IGV S/. {redondear(f['igv_soles'])}")

    st.divider()

    # ── Asignación manual de N° de orden ─────────────────────────────────────

    st.markdown('<div class="step-card"><h3>✏️ O ingresa los N° de orden manualmente</h3>Si ya tienes los números de orden a mano (por ejemplo porque ya entraste a SUNAT a revisarlos), puedes escribirlos directamente aquí sin necesidad de subir ningún archivo.</div>', unsafe_allow_html=True)

    if not st.session_state.filas:
        st.markdown('<div class="info-box">ℹ️ Aún no hay invoices cargados. Puedes agregarlos en el Paso 2, o agregar uno manualmente en el Paso 3.</div>', unsafe_allow_html=True)
    else:
        tabla_manual = pd.DataFrame([
            {
                "Empresa": f["empresa"],
                "Proveedor": f["proveedor"],
                "N° Invoice": f["invoice"],
                "IGV S/.": redondear(f["igv_soles"]),
                "N° de orden (sin 16630-)": f.get("nac", "16630-").replace("16630-", ""),
            }
            for f in st.session_state.filas
        ])

        tabla_editada = st.data_editor(
            tabla_manual,
            use_container_width=True,
            hide_index=True,
            disabled=["Empresa", "Proveedor", "N° Invoice", "IGV S/."],
            key="editor_nro_orden",
        )

        if st.button("💾 Guardar números de orden", type="primary", use_container_width=True):
            for idx, row in tabla_editada.iterrows():
                n_orden = str(row["N° de orden (sin 16630-)"]).strip()
                st.session_state.filas[idx]["nac"] = f"16630-{n_orden}" if n_orden else "16630-"
            st.success("✅ Números de orden guardados.")
            st.rerun()

# ═══════════════════════════════════════════════════════════════════════════════
# TAB 5 — Exportar
# ═══════════════════════════════════════════════════════════════════════════════
with tab5:
    st.markdown('<div class="step-card"><h3>📊 Paso 5 — Exportar Excel</h3>Genera el Excel final con una pestaña por empresa, en el formato exacto de tu plantilla.</div>', unsafe_allow_html=True)

    if not st.session_state.filas:
        st.markdown('<div class="info-box">ℹ️ No hay datos para exportar. Completa los pasos anteriores.</div>', unsafe_allow_html=True)
    else:
        filas = st.session_state.filas
        empresas = list(dict.fromkeys(f["empresa"] for f in filas))
        mes = st.session_state.mes_activo or "MES_2026"

        # Resumen por empresa
        st.markdown("**Resumen por empresa:**")
        for emp in empresas:
            rows_emp = [f for f in filas if f["empresa"] == emp]
            tot_usd = sum(f["usd"] for f in rows_emp)
            tot_soles = sum(f["sin_igv"] for f in rows_emp)
            tot_igv = sum(f["igv_soles"] for f in rows_emp)
            tot_renta = sum(f["renta"] for f in rows_emp)
            sin_orden = sum(1 for f in rows_emp if f.get("nac", "16630-") == "16630-")
            
            with st.expander(f"🏢 {emp} · {len(rows_emp)} invoices", expanded=True):
                c1, c2, c3, c4 = st.columns(4)
                c1.metric("Total USD", f"${tot_usd:,.2f}")
                c2.metric("Total S/. sin IGV", f"S/{tot_soles:,.2f}")
                c3.metric("IGV Total S/.", f"S/{tot_igv:,.2f}")
                c4.metric("Retención Renta S/.", f"S/{tot_renta:,.2f}")
                if sin_orden > 0:
                    st.markdown(f'<div class="warning-box">⚠️ {sin_orden} invoice(s) aún sin número de orden (Nacionalización = "16630-"). Puedes descargar igual y completar después.</div>', unsafe_allow_html=True)

        st.divider()

        nombre_archivo = f"{'_'.join(empresas)}_{mes}.xlsx"
        
        if st.button("📥 Generar y descargar Excel", type="primary", use_container_width=True):
            with st.spinner("Generando Excel..."):
                excel_bytes = generar_excel(filas, mes)
            
            st.download_button(
                label="⬇️ Descargar Excel ahora",
                data=excel_bytes,
                file_name=nombre_archivo,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
            )
            st.markdown(f'<div class="success-box">✅ Excel generado: <strong>{nombre_archivo}</strong><br>Pestañas incluidas: {", ".join(f"{e}_{mes}" for e in empresas)}</div>', unsafe_allow_html=True)

# ═══════════════════════════════════════════════════════════════════════════════
# TAB 6 — Renta por proveedor
# ═══════════════════════════════════════════════════════════════════════════════
with tab6:
    st.markdown('<div class="step-card"><h3>💰 Retención de Renta por proveedor</h3>Resumen del total S/. sin IGV agrupado por proveedor, con el cálculo del 30% de retención de renta para declarar en SUNAT. Ingresas cada proveedor con su monto base y SUNAT calcula el 30% automáticamente.</div>', unsafe_allow_html=True)

    if not st.session_state.filas:
        st.markdown('<div class="info-box">ℹ️ Carga los invoices del mes en el Paso 2 para ver este resumen.</div>', unsafe_allow_html=True)
    else:
        filas_renta = st.session_state.filas
        empresa_renta = st.selectbox(
            "Filtrar por empresa:",
            ["Todas"] + list(dict.fromkeys(f["empresa"] for f in filas_renta)),
            key="sel_empresa_renta"
        )
        if empresa_renta != "Todas":
            filas_renta = [f for f in filas_renta if f["empresa"] == empresa_renta]

        renta_data = calcular_renta_por_proveedor(filas_renta)

        # Métricas
        total_base = sum(r["Total S/. sin IGV"] for r in renta_data)
        total_renta = sum(r["Renta 30% S/."] for r in renta_data)
        col1, col2, col3 = st.columns(3)
        col1.metric("Proveedores", len(renta_data))
        col2.metric("Total base S/. sin IGV", f"S/ {total_base:,.2f}")
        col3.metric("Total Renta 30% S/.", f"S/ {total_renta:,.2f}")

        st.markdown("**Detalle por proveedor — para ingresar en SUNAT:**")
        st.caption("Ingresa cada proveedor con su 'Total S/. sin IGV' en el formulario de SUNAT. SUNAT calculará automáticamente el 30% de retención.")

        df_renta = pd.DataFrame(renta_data)
        st.dataframe(
            df_renta,
            use_container_width=True,
            hide_index=True,
            column_config={
                "Dirección (máx. 40 car.)": st.column_config.TextColumn(width="large"),
                "Total S/. sin IGV": st.column_config.NumberColumn(format="%.2f"),
                "Renta 30% S/.": st.column_config.NumberColumn(format="%.2f"),
                "N° invoices": st.column_config.NumberColumn(format="%d"),
            }
        )

        st.markdown('<div class="info-box">ℹ️ La pestaña <strong>RENTA_{mes}</strong> en el Excel exportado (Paso 5) contiene este mismo resumen.</div>', unsafe_allow_html=True)

# ═══════════════════════════════════════════════════════════════════════════════
# Guardado automático en Neon (al final, cuando ya se aplicaron los cambios)
# ═══════════════════════════════════════════════════════════════════════════════
if DB_ACTIVA:
    for error_guardado in autoguardar():
        estado_guardado.error(error_guardado)
    if st.session_state.get("ultimo_guardado") and st.session_state.filas:
        estado_guardado.caption(f"☁️ Guardado en Neon · {st.session_state.ultimo_guardado}")
