"""
Resumen anual / multi-período Galicia.

Toma N Excel mensuales generados por la app (hoja "Reporte Galicia"),
clasifica cada movimiento en columnas contables y genera la planilla
anual con las hojas DATOS CUENTAS, MOVIMIENTOS y resumen (año),
respetando el formato de la planilla manual del estudio.

Este módulo no depende de Streamlit (la UI está en galicia_anual_app.py).
"""
import functools
import io
import json
import re
import unicodedata
from collections import OrderedDict, defaultdict
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta

from openpyxl import Workbook, load_workbook
from openpyxl.comments import Comment
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.utils.indexed_list import IndexedList
from openpyxl.worksheet.properties import PageSetupProperties

MESES = ["ENERO", "FEBRERO", "MARZO", "ABRIL", "MAYO", "JUNIO", "JULIO",
         "AGOSTO", "SEPTIEMBRE", "OCTUBRE", "NOVIEMBRE", "DICIEMBRE"]

UMBRAL_TERCEROS = None  # transferencias a terceros: columna propia si superan este total (None = todas a la hoja TERCEROS)

# Bancos soportados: nombre en el título del Excel mensual ("REPORTE <BANCO> - ...") -> CUIT del banco
BANCOS_INFO = {
    "GALICIA": "30-50000173-5",
    "CREDICOOP": "30-57142135-2",
    "MERCADO PAGO": "30-70308853-4",  # Mercado Libre S.R.L.
    "SANTANDER": "30-50000845-4",
}

# Formatos de la planilla original
FMT_NUM = "#,##0.00"
FMT_CONT = '_(* #,##0.00_);_(* \\(#,##0.00\\);_(* \\-??_);_(@_)'
FMT_PESOS = '_-[$$-2C0A]\\ * #,##0.00_-;\\-[$$-2C0A]\\ * #,##0.00_-;_-[$$-2C0A]\\ * \\-??_-;_-@_-'

FILL_MES = PatternFill(start_color="C0C0C0", end_color="C0C0C0", fill_type="solid")
FILL_TOT = PatternFill(start_color="00CCFF", end_color="00CCFF", fill_type="solid")
FILL_SALDO = PatternFill(start_color="CCFFFF", end_color="CCFFFF", fill_type="solid")

# Código de entidad (3 primeros dígitos del CBU) -> banco
BANCOS_CBU = {
    "007": "GALICIA", "011": "NACION", "014": "PROVINCIA", "015": "ICBC",
    "016": "CITIBANK", "017": "BBVA", "020": "CORDOBA", "027": "SUPERVIELLE",
    "029": "CIUDAD", "034": "PATAGONIA", "044": "HIPOTECARIO", "045": "SAN JUAN",
    "060": "TUCUMAN", "072": "SANTANDER", "083": "CHUBUT", "086": "SANTA CRUZ",
    "093": "LA PAMPA", "094": "CORRIENTES", "097": "NEUQUEN", "143": "BRUBANK",
    "147": "INTERFINANZAS", "150": "HSBC", "191": "CREDICOOP", "198": "VALORES",
    "247": "ROELA", "259": "ITAU", "268": "TIERRA DEL FUEGO", "269": "URUGUAY",
    "277": "SAENZ", "281": "MERIDIAN", "285": "MACRO", "299": "COMAFI",
    "300": "BICE", "301": "PIANO", "305": "JULIO", "309": "RIOJA", "310": "DEL SOL",
    "311": "CHACO", "312": "VOII", "315": "FORMOSA", "319": "CMF", "321": "SANTIAGO DEL ESTERO",
    "322": "INDUSTRIAL", "330": "SANTA FE", "331": "CETELEM", "332": "SERVICIOS FINANCIEROS",
    "338": "SERVICIOS Y TRANSACCIONES", "339": "RCI", "340": "BACS", "341": "MAS VENTAS",
    "386": "ENTRE RIOS", "389": "COLUMBIA", "426": "BICA", "431": "COINAG",
    "432": "COMERCIO", "435": "SUCREDITO", "448": "DINO",
}
# CVU (billeteras): "0000" + código de PSP de 4 dígitos (dígitos 5 a 8). Sólo códigos verificados;
# el resto sale como "BILLETERA (PSP xxxx)" para poder identificarlo.
PSP_CVU = {"0031": "MERCADO PAGO", "0079": "UALA", "0761": "PERSONAL PAY"}
# Pistas en el texto cuando la descripción no trae CBU/CVU
PISTAS_BANCO = [
    (r"MERCADO LIBRE|MERCADO PAGO", "MERCADO PAGO"),
    (r"\bUALA\b", "UALA"),
    (r"PERSONAL PAY", "PERSONAL PAY"),
    (r"BANCO DE GALICIA|TRANSF\.PROPIAS", "GALICIA"),
    (r"CREDICOOP", "CREDICOOP"),
]


# ---------------------------------------------------------------------------
# Modelo
# ---------------------------------------------------------------------------

@dataclass
class Periodo:
    archivo: str
    titular: str
    desde: date
    hasta: date
    saldo_inicial: float
    saldo_final: float
    creditos: list  # [(fecha_str, descripcion, importe)]
    debitos: list
    etiqueta: str = ""
    banco: str = "GALICIA"
    fijas: dict = None  # {"C": [clave|None, ...], "D": [...]}: columnas ya definidas (períodos leídos de un anual de la app)
    vacio: bool = False  # mes del ejercicio sin resumen: se carga en 0 arrastrando el saldo
    cuenta: str = ""     # cuenta dentro del resumen ("" = cuenta única); un anual por cuenta
    moneda: str = "$"    # "$" o "USD"

    @property
    def total_creditos(self):
        return round(sum(m[2] for m in self.creditos), 2)

    @property
    def total_debitos(self):
        return round(sum(m[2] for m in self.debitos), 2)

    @property
    def control(self):
        return round(self.saldo_inicial + self.total_creditos - self.total_debitos - self.saldo_final, 2)


@dataclass
class Contraparte:
    cuit: str
    nombre: str
    cbu: str
    banco: str

    @property
    def clave(self):
        return self.cuit or self.nombre

    @property
    def display(self):
        return self.nombre or (f"CUIT {self.cuit}" if self.cuit else "")


@dataclass
class Movimiento:
    id: str
    periodo_idx: int
    lado: str  # "C" crédito / "D" débito
    fecha: str
    descripcion: str
    importe: float
    concepto: str  # descripción normalizada sin números (para asignar a todos los iguales)
    contraparte: Contraparte = None
    columna: str = ""        # clave de columna final
    sugerida: str = ""       # clave sugerida por las reglas automáticas
    dudoso: bool = False
    motivo: str = ""
    origen: str = "regla"    # regla | identificado | manual
    detalle: str = ""        # fila en la hoja de detalle (contraparte, marca de tarjeta...)
    detalle_cuit: str = ""


@dataclass
class Columna:
    clave: str
    lado: str
    grupo: str
    sub: str = None
    seccion: int = 2  # 1 = créditos/impuestos (sección 1 del resumen), 2 = débitos
    opcional: bool = False  # sólo aparece si algún movimiento la usa

    @property
    def etiqueta(self):
        pref = "C" if self.lado == "C" else "D"
        return f"{pref} · {self.grupo}" + (f" / {self.sub}" if self.sub else "")


# Columnas base (orden de la planilla original)
COLS_CREDITO_BASE = [
    Columna("C_EFECT", "C", "DEPOSITO", "EFECT", 1),
    Columna("C_CHEQUES", "C", "DEPOSITO", "CHEQUES", 1),
    Columna("C_COELSA", "C", "TRANSFERENCIAS RECIBIDAS", "COELSA", 1),
    Columna("C_TERCEROS", "C", "TRANSFERENCIAS RECIBIDAS", "DE TERCEROS", 1),
    # Créditos sin regla (como OTROS en débitos): una sola columna, para revisar
    Columna("C_OTROS", "C", "TRANSFERENCIAS RECIBIDAS", "OTROS", 1, opcional=True),
    Columna("C_PROPIA", "C", "TRANSFERENCIA PROPIA", None, 1),
    Columna("C_TARJ", "C", "LIQUIDACION TARJETAS", None, 1, opcional=True),
    Columna("C_CH_RECH", "C", "CHEQUES RECHAZADOS", "DEVUELTOS", 1, opcional=True),
    Columna("C_RESCATE", "C", "RESCATE FCI", None, 1),
    Columna("C_PROMO", "C", "PROMOCIONES", None, 1),
    Columna("C_INTERESES", "C", "INTERESES", None, 1),
    Columna("C_DEV_LEY", "C", "DEVOLUCIONES", "IMP LEY 25413", 1),
    Columna("C_DEV_COM", "C", "DEVOLUCIONES", "COMISION RESUMEN ELECT.", 1),
    Columna("C_DEV_INT", "C", "DEVOLUCIONES", "INT. COMPENSATORIOS", 1),
    Columna("C_DEV_OTRAS", "C", "DEVOLUCIONES", "OTRAS", 1, opcional=True),
]
COLS_IMPUESTOS = [
    Columna("D_LEY_DEB", "D", "IMP LEY 25413", "S/DEB", 1),
    Columna("D_LEY_CRED", "D", "IMP LEY 25413", "S/CRED", 1),
    Columna("D_EXENTO", "D", "GTOS BANCARIOS", "EXENTO", 1),
    Columna("D_GRAV21", "D", "GTOS BANCARIOS", "GRAV 21%", 1),
    Columna("D_IVA21", "D", "GTOS BANCARIOS", "IVA 21%", 1),
    Columna("D_GRAV105", "D", "GTOS BANCARIOS", "GRAV 10,5%", 1),
    Columna("D_IVA105", "D", "GTOS BANCARIOS", "IVA 10,5%", 1),
    Columna("D_PERC_IVA", "D", "PERCEP I.V.A.", None, 1),
    Columna("D_PERC_IIBB", "D", "PERC. IIBB", None, 1),
    Columna("D_SIRCREB", "D", "SIRCREB", None, 1),
    Columna("D_AFIP", "D", "AFIP", None, 1),
]
COL_SUSC = Columna("D_SUSC", "D", "SUSCRIPCION FCI", None)
COL_HABERES = Columna("D_HABERES", "D", "TRANSFERENCIAS A TERCEROS", "HABERES")
COL_OTROS = Columna("D_OTROS", "D", "TRANSFERENCIAS A TERCEROS", "OTROS")
COLS_DEBITO_FINAL = [
    Columna("D_CH_PAG", "D", "CHEQUES PAGADOS", None, opcional=True),
    Columna("D_ECHEQ", "D", "ECHEQ PAGADOS", None, opcional=True),
    Columna("D_SERVICIOS", "D", "PAGO DE SERVICIOS", None, opcional=True),
    Columna("D_DEVOLUCION", "D", "DEVOLUCIONES", None, opcional=True),
    Columna("D_CH_RECH", "D", "CHEQUES RECHAZADOS", None),
    Columna("D_CONTRACARGO", "D", "CONTRACARGOS TARJETAS", None, opcional=True),
    Columna("D_PAYWAY", "D", "SERVICIOS PAYWAY", None, opcional=True),
    Columna("D_VISA", "D", "PAGO TARJETA VISA", None),
    Columna("D_MASTER", "D", "PAGO TARJETA MASTER", None),
    Columna("D_AMEX", "D", "PAGO TARJETA AMEX", None, opcional=True),
    Columna("D_NARANJA", "D", "PAGO TARJETA NARANJA", None, opcional=True),
    Columna("D_CABAL", "D", "PAGO TARJETA CABAL", None, opcional=True),
    Columna("D_DINERS", "D", "PAGO TARJETA DINERS", None, opcional=True),
    Columna("D_COMPRA_DEB", "D", "COMPRA T. DEBITO", None),
    Columna("D_COMPENSACION", "D", "COMPENSACION ENTRE CUENTAS", None, opcional=True),
    Columna("D_EMBARGO", "D", "EMBARGOS JUDICIALES", None, opcional=True),
    Columna("D_PRESTAMO", "D", "CUOTA PRESTAMO", None, opcional=True),
    Columna("D_EXTRACCION", "D", "EXTRACCION EFECTIVO", None, opcional=True),
]

# Columnas cuyo detalle se despliega en una hoja aparte (una fila por contraparte / marca)
HOJA_DETALLE = {
    "C_COELSA": "TERCEROS", "C_TERCEROS": "TERCEROS", "C_OTROS": "TERCEROS", "D_OTROS": "TERCEROS",
    "D_HABERES": "TERCEROS",
    "C_TARJ": "TARJETAS", "D_CONTRACARGO": "TARJETAS",
}

# Liquidaciones de tarjetas (Prisma / Credicoop): código -> marca
MARCAS_TARJETA = {
    "PAVIDE": "VISA DEBITO", "PAVICR": "VISA CREDITO", "PAMADE": "MASTERCARD DEBITO",
    "PAMACR": "MASTERCARD CREDITO", "PACADE": "CABAL DEBITO", "PACACR": "CABAL CREDITO",
    "PAAMCR": "AMERICAN EXPRESS CREDITO", "PAPREP": "PREPAGAS",
}


# ---------------------------------------------------------------------------
# Utilidades de texto
# ---------------------------------------------------------------------------

def pdf_sin_texto(contenido, paginas=3):
    """True si el PDF no tiene texto (escaneado o guardado con 'Imprimir como PDF' como imagen)."""
    import PyPDF2
    try:
        reader = PyPDF2.PdfReader(io.BytesIO(contenido))
        texto = "".join((p.extract_text() or "") for p in reader.pages[:paginas])
    except Exception:
        return False  # que lo intente el lector del banco y muestre su error
    return len(texto.strip()) < 20


MSG_PDF_IMAGEN = ("el PDF es una imagen (no tiene texto): suele pasar si se guardó con 'Imprimir como PDF' o si es "
                  "un escaneo. Descargalo de nuevo desde el banco.")


def normalizar(texto):
    """Mayúsculas, sin acentos, espacios simples."""
    if texto is None:
        return ""
    t = unicodedata.normalize("NFKD", str(texto))
    t = "".join(c for c in t if not unicodedata.combining(c))
    t = re.sub(r"[‐-―−]", "-", t)  # guiones tipográficos / signo menos -> "-"
    return re.sub(r"\s+", " ", t.upper()).strip()


def concepto_de(descripcion):
    """Descripción normalizada sin palabras con dígitos (agrupa conceptos iguales). También descarta el código de
    operación en letras que algunos bancos agregan ("NAVE PAGO CON TARJETA Operación JRJ")."""
    d = re.sub(r"(OPERA\w*:?)\s+[A-Z]{2,5}\b", r"\1", normalizar(descripcion))
    palabras = [w for w in d.split(" ") if not re.search(r"\d", w)]
    return " ".join(palabras).strip()


def nombre_columna_concepto(descripcion, max_palabras=4):
    palabras = concepto_de(descripcion).split(" ")
    return " ".join(palabras[:max_palabras]).strip() or "SIN DESCRIPCION"


RE_CUIT = re.compile(r"(?<!\d)((?:20|23|24|27|30|33|34)\d{9})(?!\d)")
# Galicia muestra el CBU/CVU con 20 dígitos (sin los 2 verificadores); se aceptan 20 a 22
RE_CBU = re.compile(r"(?<!\d)(\d{20,22})(?!\d)")
PREFIJOS_TRANSFERENCIA = [
    "TRANSFERENCIA A TERCEROS",
    "TRANSFERENCIA DE TERCEROS",
    "CREDITO TRANSFERENCIA COELSA",
    "CREDITO TRANSFERENCIA",
    "TRANSFERENCIAS CASH PROVEEDORES",
    "TRF INMED PROVEED",
    "TRF INMED",
    "TRANSFERENCIA CASH PROVEEDORES",
    "SERVICIO PAGO A PROVEEDORES",
    "SNP PAGO A PROVEEDORES",
    "TRANSF.FONDOS ENTRE BANCOS",
    "TRANSF. FONDOS ENTRE BANCOS",
    "TRANSFERENCIA DE CUENTA PROPIA",
    "TRANSF. CTAS PROPIAS",
    "TRANSFERENCIA RECIBIDA",  # Mercado Pago: "Transferencia recibida <nombre>"
    "TRANSFERENCIA ENVIADA",   # Mercado Pago: "Transferencia enviada <nombre>"
]
PALABRAS_RUIDO = {"VARIOS", "FACTURA", "FACTURAS", "EXPENSAS", "CU", "NO"}


def banco_por_cbu(cbu, texto=""):
    """
    Banco o billetera a partir del CBU/CVU: los 3 primeros dígitos del CBU son el código de entidad del BCRA;
    los CVU empiezan con 000 y los dígitos 5 a 8 son el código del proveedor (PSP). Sin CBU, usa pistas del texto.
    """
    if cbu:
        if cbu.startswith("000"):
            psp = cbu[4:8]
            return PSP_CVU.get(psp, f"BILLETERA (PSP {psp})")
        return BANCOS_CBU.get(cbu[:3], f"BANCO {cbu[:3]}")
    for patron, banco in PISTAS_BANCO:
        if re.search(patron, texto or ""):
            return banco
    return ""


RE_RUIDO_CREDICOOP = re.compile(r"\s*CREDICOOP RESPONDE:.*$")
# Credicoop: (regex, grupo CUIT/DNI, grupo nombre, grupo CBU, es_cuit)
PATRONES_CREDICOOP = [
    (re.compile(r"CUIT/L:\s*(\d{11})-(.+)$"), 1, 2, None, True),                       # Transfer. e/Cuentas de Distinto Titular
    (re.compile(r"\(DEBIN\)(?: DIST TITULAR)?\s+(\d{11})-VAR-(.+?)(?: CBU ORIGEN:\s*(\d{22}))?$"), 1, 2, 3, True),
    (re.compile(r"PAGO CT PEI - DIST TIT\s+(\d{7,8})-PCT-(.+)$"), 1, 2, None, False),  # PEI (número = DNI)
    (re.compile(r"ORD\.:\s*(\d{11})-(.+)$"), 1, 2, None, True),                        # Interbanking
    # Santander: "Pago a proveedores 123BSM TRANSPORTES SA CUIT 306956 01855" (CUIT partido)
    (re.compile(r"^PAGO A PROVEEDORES\s+\d*\s*(.+?)\s+CUIT\s+([\d ]{11,14})"), 2, 1, None, True),
    # Santander: "Transferencia recibida De GARCIA, JUAN / - fac /", "Credito transf online banking emp De X /",
    # "Transferencia ctas mobile banking A X /" (sólo nombre)
    (re.compile(r"^(?:TRANSFERENCIA (?:RECIBIDA|REALIZADA|NO GRAVADA|INMEDIATA)|CREDITO TRANSF ONLINE BANKING|"
                r"DEBITO TRANSF POR (?:ONLINE|MOBILE) BANKING|TRANSFERENCIA CTAS (?:MOBILE|ONLINE) BANKING)"
                r"[^/]*?\s(?:DE|A)\s+([^/]+?)\s*/"), None, 1, None, False),
]


def _limpiar_nombre(nombre):
    nombre = re.sub(r"[/,]", " ", nombre)
    return " ".join(w for w in nombre.split() if w not in PALABRAS_RUIDO).strip()


def extraer_contraparte(descripcion):
    d = RE_RUIDO_CREDICOOP.sub("", normalizar(descripcion))
    for rx, g_id, g_nom, g_cbu, es_cuit in PATRONES_CREDICOOP:
        m = rx.search(d)
        if m:
            cbu = (m.group(g_cbu) or "") if g_cbu else ""
            cuit = re.sub(r"\D", "", m.group(g_id)) if g_id and es_cuit else ""
            return Contraparte(cuit=cuit if len(cuit) == 11 else "", nombre=_limpiar_nombre(m.group(g_nom)),
                               cbu=cbu, banco=banco_por_cbu(cbu, d))
    resto = None
    for pref in PREFIJOS_TRANSFERENCIA:
        if d.startswith(pref):
            resto = d[len(pref):].strip()
            break
    if resto is None:
        return None
    m_cuit = RE_CUIT.search(resto)
    m_cbu = RE_CBU.search(resto)
    cuit = m_cuit.group(1) if m_cuit else ""
    cbu = m_cbu.group(1) if m_cbu else ""
    # El nombre es lo que está antes del CUIT (o del primer número largo)
    corte = m_cuit.start() if m_cuit else None
    if corte is None:
        m_num = re.search(r"\d{8,}", resto)
        corte = m_num.start() if m_num else len(resto)
    nombre = resto[:corte]
    nombre = re.sub(r"^-?\s*CREDIN\b.*$", "", nombre)  # Santander: "- credin Id debin xxx" (sin nombre)
    nombre = re.sub(r"^((CU|NO|RECIBIDAS?|PARTICULARES|EMPRESAS?)\s+)+", "", nombre)
    nombre = re.sub(r"[/,]", " ", nombre)
    nombre = " ".join(w for w in nombre.split() if w not in PALABRAS_RUIDO).strip()
    if not cuit and not nombre:
        return None
    return Contraparte(cuit=cuit, nombre=nombre, cbu=cbu, banco=banco_por_cbu(cbu, d))


def _coincide_nombre(nombre_buscado, descripcion_norm):
    """
    El nombre coincide si aparecen todas sus palabras, o al menos 2 de ellas (de 4+ letras): el banco trunca
    los nombres y a veces omite o agrega uno ("GIANNINO CRISTINA MEDINA" vs "CRISTINA MARIA GIANN").
    """
    tokens_b = [t for t in normalizar(nombre_buscado).replace(",", " ").replace("/", " ").split() if t]
    if not tokens_b:
        return False
    tokens_d = re.sub(r"[/,]", " ", descripcion_norm).split()

    def aparece(t):
        return any(w == t or (len(w) >= 4 and t.startswith(w)) or (len(t) >= 4 and w.startswith(t)) for w in tokens_d)
    encontrados = [t for t in tokens_b if aparece(t)]
    if len(encontrados) == len(tokens_b):
        return True
    return len([t for t in encontrados if len(t) >= 4]) >= 2


# ---------------------------------------------------------------------------
# 1. Lectura de Excel mensuales
# ---------------------------------------------------------------------------

def _a_float(v):
    if v is None or v == "":
        return 0.0
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).replace("$", "").replace(" ", "")
    if "," in s:
        s = s.replace(".", "").replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return 0.0


MESES_ABREV = {"ENE": 1, "FEB": 2, "MAR": 3, "ABR": 4, "MAY": 5, "JUN": 6, "JUL": 7, "AGO": 8, "SEP": 9, "SET": 9,
               "OCT": 10, "NOV": 11, "DIC": 12}


def _parse_fecha(s):
    if isinstance(s, datetime):
        return s.date()
    if isinstance(s, date):
        return s
    s = str(s).strip()
    for fmt in ("%d/%m/%y", "%d/%m/%Y", "%d-%m-%Y", "%d-%m-%y", "%Y-%m-%d"):
        try:
            return datetime.strptime(s[:10] if fmt == "%Y-%m-%d" else s, fmt).date()
        except ValueError:
            pass
    m = re.match(r"^(\d{1,2})[-/ ]([A-Za-z]{3})[A-Za-z]*[-/ ]?(\d{2,4})?$", s)  # 05-ENE-2024 (Galicia Más)
    if m and normalizar(m.group(2)) in MESES_ABREV:
        anio = int(m.group(3)) if m.group(3) else date.today().year
        anio = anio + 2000 if anio < 100 else anio
        try:
            return date(anio, MESES_ABREV[normalizar(m.group(2))], int(m.group(1)))
        except ValueError:
            return None
    return None


def _periodo_en_texto(texto):
    """'Del 1 al 30 de abril de 2026' / 'Del 15 de marzo al 14 de abril de 2026' -> [desde, hasta] (o [])."""
    m = re.search(r"DEL\s+(\d{1,2})(?:\s+DE\s+([A-Z]+))?(?:\s+(?:DE\s+)?(\d{4}))?\s+AL\s+(\d{1,2})\s+DE\s+([A-Z]+)"
                  r"(?:\s+(?:DE\s+)?(\d{4}))", normalizar(texto))
    if not m or m.group(5) not in MESES:
        return []
    d1, mes1, a1, d2, mes2, a2 = m.groups()
    a2 = int(a2)
    hasta_m = MESES.index(m.group(5)) + 1
    desde_m = MESES.index(mes1) + 1 if mes1 in MESES else hasta_m
    a1 = int(a1) if a1 else (a2 - 1 if desde_m > hasta_m else a2)
    try:
        return [date(a1, desde_m, int(d1)), date(a2, hasta_m, int(d2))]
    except ValueError:
        return []


def _detectar_banco(ws):
    """Banco según el título 'REPORTE <BANCO> - <TITULAR>' del Excel mensual."""
    titulo = normalizar(ws.cell(1, 1).value)
    for banco in BANCOS_INFO:
        if banco in titulo or banco in normalizar(ws.title):
            return banco
    # Billeteras: Excel con el CVU como título u hoja (ej. Mercado Pago, versiones anteriores de la app)
    m = re.search(r"\b0000(\d{4})\d{14}\b", f"{titulo} {ws.title}")
    if m and PSP_CVU.get(m.group(1)) in BANCOS_INFO:
        return PSP_CVU[m.group(1)]
    return ""


def _columnas_lado(ws, fila_header):
    """Ubica (col_fecha, col_desc, col_importe) de créditos y débitos por el texto del encabezado."""
    lados, actual = [], {}
    for col in range(1, ws.max_column + 1):
        h = normalizar(ws.cell(fila_header, col).value)
        if h == "FECHA":
            if actual:
                lados.append(actual)
            actual = {"fecha": col}
        elif actual and h.startswith("DESCRIPCION"):
            actual["desc"] = col
        elif actual and h == "IMPORTE":
            actual["importe"] = col
    if actual:
        lados.append(actual)
    lados = [l for l in lados if {"fecha", "desc", "importe"} <= set(l)]
    return lados[:2] if len(lados) >= 2 else None


def _es_hoja_resumen(ws):
    """Hoja con el formato de los Excel mensuales de la app (SALDO INICIAL + tablas de movimientos)."""
    return any(normalizar(ws.cell(r, 1).value) == "SALDO INICIAL" for r in range(1, min(ws.max_row, 30) + 1))


def _nombre_cuenta(ws, varias):
    """Nombre de la cuenta: el de la hoja cuando el Excel trae varias cuentas (los lectores de PDF nombran cada
    hoja con el número de cuenta). Con una sola hoja tipo 'Reporte X' / 'Movimientos' es la cuenta única ("")."""
    titulo = str(ws.title).strip()
    if not varias and (normalizar(titulo).startswith("REPORTE") or normalizar(titulo) in ("MOVIMIENTOS", "HOJA1", "SHEET")):
        return ""
    return titulo


def _moneda_hoja(ws, cuenta):
    texto = normalizar(" ".join(str(ws.cell(r, c).value or "") for r in range(1, 6) for c in range(1, 8)) + " " + cuenta)
    formato = str(ws["B3"].number_format or "")
    if re.search(r"\bUSD\b|U\$S|DOLAR", texto) or "USD" in formato or "U$S" in formato:
        return "USD"
    return "$"


def leer_excel_mensual_cuentas(nombre_archivo, contenido, banco_esperado=None):
    """Lee un Excel mensual generado por la app. Devuelve [Periodo] (uno por cuenta/hoja) o lanza ValueError."""
    try:
        wb = load_workbook(io.BytesIO(contenido), data_only=False)
    except Exception as e:
        raise ValueError(f"{nombre_archivo}: no se pudo abrir el Excel ({e})")
    hojas = [ws for ws in wb.worksheets if ws.sheet_state == "visible" and _es_hoja_resumen(ws)] or [wb.worksheets[0]]
    varias = len(hojas) > 1
    out = []
    for ws in hojas:
        cuenta = _nombre_cuenta(ws, varias)
        # Mercado Pago: la hoja en pesos se llama "<CVU>" o "ARS <CVU>" según el mes traiga o no la cuenta en
        # dólares; es la misma cuenta
        cuenta = re.sub(r"^ARS\s+(?=\d{22}$)", "", cuenta)
        p = _leer_hoja_mensual(ws, nombre_archivo + (f" [{cuenta}]" if varias else ""), banco_esperado)
        p.cuenta, p.moneda = cuenta, _moneda_hoja(ws, cuenta)
        out.append(p)
    return out


def leer_excel_mensual(nombre_archivo, contenido, banco_esperado=None):
    """Compatibilidad: primera cuenta del Excel mensual."""
    return leer_excel_mensual_cuentas(nombre_archivo, contenido, banco_esperado)[0]


def _leer_hoja_mensual(ws, nombre_archivo, banco_esperado=None):
    """Lee una hoja de un Excel mensual generado por la app. Devuelve Periodo o lanza ValueError."""
    banco = _detectar_banco(ws)
    if not banco:
        raise ValueError(f"{nombre_archivo}: no se reconoce el banco (¿es un Excel mensual generado por la app?)")
    if banco_esperado and banco != banco_esperado:
        raise ValueError(f"{nombre_archivo}: es un resumen de {banco}, no de {banco_esperado}")

    saldo_ini = saldo_fin = None
    titular, periodo_txt = "", ""
    fila_header = None
    sin_movimientos = False
    for r in range(1, min(ws.max_row, 30) + 1):
        a = normalizar(ws.cell(r, 1).value)
        if a == "SALDO INICIAL":
            saldo_ini = _a_float(ws.cell(r, 2).value)
        elif a == "SALDO FINAL":
            saldo_fin = _a_float(ws.cell(r, 2).value)
        elif a.startswith("NO HUBO MOVIMIENTOS"):
            sin_movimientos = True
        for c in range(2, 13):  # etiqueta en cualquier columna, valor a la derecha
            et = normalizar(ws.cell(r, c).value)
            if et == "TITULAR" and not titular:
                titular = str(ws.cell(r, c + 1).value or "").strip()
            elif et == "PERIODO" and not periodo_txt:
                periodo_txt = str(ws.cell(r, c + 1).value or "")
        if a == "FECHA" and fila_header is None:
            fila_header = r
    if saldo_ini is None or saldo_fin is None or (fila_header is None and not sin_movimientos):
        raise ValueError(f"{nombre_archivo}: no se encontraron SALDO INICIAL / SALDO FINAL / encabezados de movimientos")
    lados = _columnas_lado(ws, fila_header) if fila_header else []
    if fila_header and not lados:
        raise ValueError(f"{nombre_archivo}: no se encontraron las columnas Fecha / Descripción / Importe")

    def leer_lado(cols):
        movs = []
        for r in range(fila_header + 1, ws.max_row + 1):
            f = ws.cell(r, cols["fecha"]).value
            fn = normalizar(f)
            if fn.startswith("TOTAL") or fn.startswith("SIN MOVIMIENTOS"):
                break
            if f is None:
                continue
            desc = ws.cell(r, cols["desc"]).value
            imp = ws.cell(r, cols["importe"]).value
            if isinstance(imp, str) and imp.startswith("="):
                continue
            movs.append((str(f).strip(), str(desc or "").strip(), round(_a_float(imp), 2)))
        return movs

    creditos = leer_lado(lados[0]) if lados else []
    debitos = leer_lado(lados[1]) if lados else []

    fechas = re.findall(r"\d{2}/\d{2}/\d{4}", periodo_txt)
    fechas = [datetime.strptime(x, "%d/%m/%Y").date() for x in fechas]
    if len(fechas) < 2:
        fechas = [datetime.strptime(x, "%d/%m/%y").date()
                  for x in re.findall(r"\b\d{2}/\d{2}/\d{2}\b", periodo_txt)]
    if len(fechas) < 2:
        fechas = _periodo_en_texto(periodo_txt)
    if len(fechas) >= 2:
        desde, hasta = min(fechas), max(fechas)
    else:
        fm = [_parse_fecha(m[0]) for m in creditos + debitos]
        fm = [x for x in fm if x]
        if not fm:
            raise ValueError(f"{nombre_archivo}: no se pudo determinar el período")
        desde, hasta = min(fm), max(fm)

    # Fechas a dd/mm/aaaa. Si el banco no informa el año (ej. "28-DIC" en un resumen que cierra en enero, al que
    # el lector le pone el año del cierre), un movimiento posterior al cierre es del año anterior.
    def normalizar_fecha(mov):
        f = _parse_fecha(mov[0])
        if not f:
            return mov
        if f > hasta + timedelta(days=7):
            try:
                f = f.replace(year=f.year - 1)
            except ValueError:
                f = f - timedelta(days=365)
        return (f.strftime("%d/%m/%Y"),) + tuple(mov[1:])
    creditos = [normalizar_fecha(m) for m in creditos]
    debitos = [normalizar_fecha(m) for m in debitos]

    return Periodo(archivo=nombre_archivo, titular=titular, desde=desde, hasta=hasta,
                   saldo_inicial=round(saldo_ini, 2), saldo_final=round(saldo_fin, 2),
                   creditos=creditos, debitos=debitos, banco=banco)


def _fin_real(p):
    """Fecha hasta la que el período tiene datos. Los meses que vienen de un anual de la app van del 1 al último
    día del mes, pero el último mes puede estar cargado en parte (ej. sólo hasta el 01/10): se usa la fecha del
    último movimiento, para no confundir el orden con un resumen nuevo que empieza el 02/10."""
    if p.fijas is None or p.vacio:
        return p.hasta
    fechas = [f for f in (_parse_fecha(m[0]) for m in p.creditos + p.debitos) if f]
    return max(fechas) if fechas else p.desde


def preparar_periodos(periodos):
    """Ordena por fecha de cierre, asigna etiquetas y devuelve (periodos, advertencias)."""
    periodos = sorted(periodos, key=lambda p: (_fin_real(p), p.desde))
    advertencias = []
    _etiquetar(periodos)
    todos, periodos = periodos, [p for p in periodos if not p.vacio]
    for p in periodos:
        if abs(p.control) > 0.01:
            advertencias.append(f"{p.etiqueta} ({p.archivo}): el control de saldos no cierra (diferencia {p.control:,.2f}).")
    # Duplicados = mismo período (desde/hasta). Dos resúmenes consecutivos que cierran en el mismo mes (ej. Santander:
    # 29/05-02/07 y 03/07-30/07) no son duplicados; si se pisan, lo avisa el control de superposición de abajo.
    rangos = [(p.desde, p.hasta) for p in periodos]
    for r in sorted(set(rangos)):
        if rangos.count(r) > 1:
            advertencias.append(f"Hay {rangos.count(r)} resúmenes del período {r[0]:%d/%m/%Y} al {r[1]:%d/%m/%Y}: "
                                "revisá si hay archivos duplicados.")
    for a, b in zip(periodos, periodos[1:]):
        if abs(a.saldo_final - b.saldo_inicial) > 0.01:
            advertencias.append(
                f"Saldo final de {a.etiqueta} ({a.saldo_final:,.2f}) ≠ saldo inicial de {b.etiqueta} ({b.saldo_inicial:,.2f}): "
                "puede faltar un resumen intermedio.")
        if b.desde < _fin_real(a):
            advertencias.append(f"Los períodos {a.etiqueta} y {b.etiqueta} se superponen.")
    cuentas = {p.cuenta for p in periodos}
    if len(cuentas) > 1:
        advertencias.append("Se mezclaron movimientos de cuentas distintas: " + ", ".join(sorted(c or "única" for c in cuentas)))
    bancos = {p.banco for p in periodos}
    if len(bancos) > 1:
        advertencias.append("Los archivos son de bancos distintos: " + ", ".join(sorted(bancos)))
    titulares = {normalizar(p.titular) for p in periodos if p.titular}
    if len(titulares) > 1:
        advertencias.append("Los archivos tienen titulares distintos: " + ", ".join(sorted(titulares)))
    return todos, advertencias


def _etiquetar(periodos):
    """Etiqueta = mes de cierre del resumen; se agrega el año si el conjunto abarca más de un año."""
    multi_anio = len({p.hasta.year for p in periodos}) > 1
    for p in periodos:
        p.etiqueta = MESES[p.hasta.month - 1] + (f" {p.hasta.year}" if multi_anio else "")


def meses_ejercicio(cierre):
    """[(año, mes)] de los 12 meses del ejercicio que termina en el mes de `cierre`."""
    y, m = cierre.year, cierre.month
    out = []
    for _ in range(12):
        out.append((y, m))
        y, m = (y, m - 1) if m > 1 else (y - 1, 12)
    return out[::-1]


def nombre_ejercicio(cierre):
    """'2026' si el ejercicio es año calendario; '2025-2026' si cruza dos años."""
    meses = meses_ejercicio(cierre)
    return str(meses[-1][0]) if meses[0][0] == meses[-1][0] else f"{meses[0][0]}-{meses[-1][0]}"


def reagrupar_por_fecha(periodos):
    """
    Reparte los movimientos en meses calendario según la FECHA de cada movimiento (un resumen del 26/12 al
    30/01 aporta a diciembre y a enero). El saldo de cada mes se arrastra desde el saldo inicial del primer
    período. Los períodos que vienen de un anual de la app (con `fijas`) conservan la columna de cada
    movimiento; si un resumen nuevo repite movimientos que ya estaban en el anual, no se duplican.
    Devuelve (períodos mensuales ordenados y etiquetados, advertencias).
    """
    import calendar
    reales = sorted([p for p in periodos if not p.vacio], key=lambda p: (p.desde, p.hasta))
    if not reales:
        return periodos, []
    previos = [p for p in reales if p.fijas is not None]
    nuevos = [p for p in reales if p.fijas is None]

    def clave(lado, mov):
        f = _parse_fecha(mov[0])
        return lado, f, normalizar(mov[1]), round(mov[2], 2)

    movs = []  # (fecha, orden, lado, mov, fija, archivo)
    ya_cargados = defaultdict(int)
    orden = 0
    for p in previos:
        for lado, lista in (("C", p.creditos), ("D", p.debitos)):
            fijas = (p.fijas or {}).get(lado) or []
            for i, mov in enumerate(lista):
                ya_cargados[clave(lado, mov)] += 1
                movs.append((_parse_fecha(mov[0]) or p.hasta, orden, lado, mov, fijas[i] if i < len(fijas) else None,
                             p.archivo))
                orden += 1
    repetidos = 0
    for p in nuevos:
        for lado, lista in (("C", p.creditos), ("D", p.debitos)):
            for mov in lista:
                k = clave(lado, mov)
                if ya_cargados[k] > 0:  # el anual ya lo tenía (con su columna, quizás corregida a mano)
                    ya_cargados[k] -= 1
                    repetidos += 1
                    continue
                movs.append((_parse_fecha(mov[0]) or p.hasta, orden, lado, mov, None, p.archivo))
                orden += 1
    movs.sort(key=lambda x: (x[0], x[1]))

    meses = OrderedDict()
    for f, _, lado, mov, fija, archivo in movs:
        meses.setdefault((f.year, f.month), []).append((lado, mov, fija, archivo))
    # meses cubiertos por algún resumen aunque no tengan movimientos
    for p in reales:
        y, m = p.desde.year, p.desde.month
        while (y, m) <= (p.hasta.year, p.hasta.month):
            meses.setdefault((y, m), [])
            y, m = (y, m + 1) if m < 12 else (y + 1, 1)

    base = reales[0]
    saldo = base.saldo_inicial
    out = []
    for (y, m) in sorted(meses):
        items = meses[(y, m)]
        cred = [mov for lado, mov, _, _ in items if lado == "C"]
        deb = [mov for lado, mov, _, _ in items if lado == "D"]
        fijas = {"C": [fj for lado, _, fj, _ in items if lado == "C"], "D": [fj for lado, _, fj, _ in items if lado == "D"]}
        archivos = list(dict.fromkeys(a for _, _, _, a in items)) or ["(sin movimientos)"]
        inicial = saldo
        saldo = round(saldo + sum(x[2] for x in cred) - sum(x[2] for x in deb), 2)
        out.append(Periodo(archivo=", ".join(archivos), titular=base.titular, desde=date(y, m, 1),
                           hasta=date(y, m, calendar.monthrange(y, m)[1]), saldo_inicial=round(inicial, 2),
                           saldo_final=saldo, creditos=cred, debitos=deb, banco=base.banco,
                           fijas=fijas if any(x is not None for v in fijas.values() for x in v) else None,
                           cuenta=base.cuenta, moneda=base.moneda))
    advertencias = []
    if repetidos:
        advertencias.append(f"{repetidos} movimiento(s) de los resúmenes subidos ya estaban en el anual: no se duplican.")
    ultimo = max(reales, key=lambda p: (_fin_real(p), p.desde))
    if abs(saldo - ultimo.saldo_final) > 0.01:
        advertencias.append(f"El saldo recalculado al {ultimo.hasta:%d/%m/%Y} ({saldo:,.2f}) no coincide con el saldo "
                            f"final del último resumen ({ultimo.saldo_final:,.2f}): puede faltar un resumen intermedio.")
    _etiquetar(out)
    return out, advertencias


def completar_ejercicio(periodos, cierre, descartar_fuera=False):
    """
    Agrega en 0 los meses del ejercicio (12 meses que terminan en `cierre`) que no tienen resumen,
    arrastrando el saldo. Descarta meses vacíos previos (por ej. de un anual anterior) y los recalcula.
    Con descartar_fuera=True (agrupación por fecha) quita los meses fuera del ejercicio: su movimiento ya está
    reflejado en el saldo inicial del primer mes.
    Devuelve (periodos ordenados y etiquetados, meses agregados, períodos reales fuera del ejercicio).
    """
    import calendar
    reales = sorted([p for p in periodos if not p.vacio], key=lambda p: (p.hasta, p.desde))
    if not reales:
        return periodos, [], []
    ventana = meses_ejercicio(cierre)
    fuera = [p for p in reales if (p.hasta.year, p.hasta.month) not in set(ventana)]
    if descartar_fuera:
        reales = [p for p in reales if p not in fuera]
        if not reales:
            return [], [], fuera
    con_resumen = {(p.hasta.year, p.hasta.month) for p in reales}
    base = reales[0]
    agregados = []
    for (y, m) in ventana:
        if (y, m) in con_resumen:
            continue
        agregados.append(Periodo(archivo="(sin resumen)", titular=base.titular, desde=date(y, m, 1),
                                 hasta=date(y, m, calendar.monthrange(y, m)[1]), saldo_inicial=0.0, saldo_final=0.0,
                                 creditos=[], debitos=[], banco=base.banco, vacio=True,
                                 cuenta=base.cuenta, moneda=base.moneda))
    todos = sorted(reales + agregados, key=lambda p: (p.hasta, p.desde))
    # Saldo de los meses vacíos: el del mes anterior (o el saldo inicial del primer resumen si están antes)
    saldo = base.saldo_inicial
    for p in todos:
        if p.vacio:
            p.saldo_inicial = p.saldo_final = saldo
        else:
            saldo = p.saldo_final
    _etiquetar(todos)
    return todos, agregados, fuera


# ---------------------------------------------------------------------------
# 2. Clasificación
# ---------------------------------------------------------------------------

# Compra / venta de moneda extranjera: débito = compra de dólares, crédito = venta de dólares
RE_MONEDA_EXT = r"COMPRA ?VENTA DE (DOLARES|DIVISAS|MONEDA)|(COMPRA|VENTA) DE (DOLARES|DIVISAS|MONEDA EXTRANJERA)|\bMEP\b"

REGLAS_CREDITO = [
    (r"EMBARGO", "C_EXTRA:DEVOLUCION EMBARGO"),
    (RE_MONEDA_EXT, "C_EXTRA:VENTA MONEDA EXTRANJERA"),
    (r"COMPENSACION ENTRE CUENTAS", "C_EXTRA:COMPENSACION ENTRE CUENTAS"),
    # Acreditación de ventas con tarjeta (NAVE, Payway, Prisma, Getnet, etc.)
    (r"VENTAS? CON TARJETA|PAGO CON TARJETA|LIQUIDACION (DE )?(VENTAS? |TARJETAS?)|ACREDITACION (DE )?VENTAS?|"
     r"PAGO A COMERCIOS", "C_TARJ"),
    (r"INTERESES COMPENSATORIOS", "C_DEV_INT"),
    (r"DEV.*LEY ?25413|DEV\.? ?IMP", "C_DEV_LEY"),
    (r"DEV\.? ?COM|DEVOLUCION (DE )?COMISION", "C_DEV_COM"),
    (r"DEVOLUC|^DEV\.? ", "C_DEV_OTRAS"),
    (r"CH\.? ?RECHAZ|CHEQUE RECHAZ", "C_CH_RECH"),
    (r"G\.? ?DE E-?CHEQ|DEPOSITO (DE )?E-?CHEQ", "C_CHEQUES"),
    (r"^NAVE\b.*PAGO CON TRANSFERENCIA|^NAVE\b.*COBRO", "C_TARJ"),
    (r"DEP\.? ?EFVO|DEPOSITO (EN )?EFECTIVO|DEP\.? EFECTIVO", "C_EFECT"),
    (r"G\.? ?DE CHEQUE|DEPOSITO DE CHEQUE|DEP\.? CHEQUE|CHEQUE DEPOSITADO", "C_CHEQUES"),
    (r"^CREDITO TRANSFERENCIA COELSA", "C_COELSA"),
    (r"^CREDITO TRANSFERENCIA", "C_TERCEROS"),
    (r"TRANSFERENCIAS? CASH PROVEEDORES|PAGO A PROVEEDORES|TRANSF\.? ?FONDOS ENTRE BANCOS|"
     r"TRANSFERENCIA RECIBIDA|TRANSF\.? RECIBIDA", "C_TERCEROS"),
    (r"ACREDITAMIENTO DE HABERES|ACREDITACION DE HABERES|ACRED\.? ?HABERES", "C_EXTRA:ACREDITACION DE HABERES"),
    (r"PRESTAMO", "C_EXTRA:CREDITO PRESTAMO"),
    (r"^TRANSFERENCIA DE TERCEROS", "C_TERCEROS"),
    (r"CUENTA PROPIA|CTAS PROPIAS|TRANSF\.? ?PROPIAS", "C_PROPIA"),
    (r"RESCATE (FIMA|FCI|FONDO)", "C_RESCATE"),
    (r"PROMOCION|REINTEGRO", "C_PROMO"),
    (r"INTERES", "C_INTERESES"),
]

REGLAS_DEBITO = [
    (r"EMBARGO", "D_EMBARGO"),
    (r"DEVOLUC|^DEV\.? ", "D_DEVOLUCION"),
    (RE_MONEDA_EXT, "D_EXTRA:COMPRA MONEDA EXTRANJERA"),
    (r"IMP\.? ?DEB|DEB\.? ?LEY ?25413", "D_LEY_DEB"),
    (r"IMP\.? ?CRE|CRED\.? ?LEY ?25413", "D_LEY_CRED"),
    (r"SIRCREB|ING\.? ?BRUTOS S/ ?CRED|IIBB S/ ?CRED", "D_SIRCREB"),  # recaudación IIBB sobre créditos
    (r"PERC.*(IIBB|ING\.? ?BRUTOS)|(IIBB|ING\.? ?BRUTOS).*PERC", "D_PERC_IIBB"),
    (r"PERC.*IVA|IVA.*PERC|RG ?2408", "D_PERC_IVA"),
    (r"^IVA\b", "IVA"),  # se resuelve 21% / 10,5% según la comisión previa
    (r"^COM\.|^COMISION|MANTENIMIENTO|GASTOS? (DE )?MANT", "COMISION"),
    (r"\bAFIP\b|\bARCA\b|\bVEP\b", "D_AFIP"),
    (r"SUSCRIPCION (FIMA|FCI|FONDO)", "D_SUSC"),
    (r"RECHAZO CH|CHEQUE RECHAZADO|CH\.? RECHAZADO", "D_CH_RECH"),
    # Pago del resumen de cada tarjeta ("PAGO TARJETA X" o "PAGO DE SERVICIOS X" = pago por pago de servicios)
    (r"PAGO (DE )?(TARJETA |SERVICIOS )?(AMEX|AMERICAN EXPRESS)", "D_AMEX"),
    (r"PAGO (DE )?(TARJETA |SERVICIOS )?NARANJA", "D_NARANJA"),
    (r"PAGO (DE )?(TARJETA |SERVICIOS )?CABAL", "D_CABAL"),
    (r"PAGO (DE )?(TARJETA |SERVICIOS )?DINERS", "D_DINERS"),
    (r"PAGO (DE )?(TARJETA |SERVICIOS )?VISA", "D_VISA"),
    (r"PAGO (DE )?(TARJETA |SERVICIOS )?MASTER", "D_MASTER"),
    (r"COMPENSACION ENTRE CUENTAS", "D_COMPENSACION"),
    (r"^E-?CHEQ", "D_ECHEQ"),
    (r"^CHEQUE\b|^CH\.? ?(PAGADO|COMPENSADO)|CHEQUE (PAGADO|COMPENSADO|DEBITADO)", "D_CH_PAG"),
    (r"HABERES", "D_HABERES"),
    (r"^PAGO (DE )?SERVICIOS?\b", "D_SERVICIOS"),  # después de las tarjetas: "PAGO DE SERVICIOS VISA" es Visa
    (r"^TRF INMED|^TRANSF(ERENCIA)? INMEDIATA", "TERCEROS"),
    (r"CUOTA (DE )?PRESTAMO|PRESTAMO.*CUOTA|PAGO (DE )?PRESTAMO|DEBITO PRESTAMO", "D_PRESTAMO"),
    (r"EXTRACCION|EXTRAC\.|RETIRO (DE )?EFECTIVO|EXTR\.? ?ATM", "D_EXTRACCION"),
    (r"^DEB(ITO)?\.? ?AUTOM", "DEB_AUT"),  # débito automático: una columna por entidad
    (r"INTERES(ES)? (POR |DE )?(SALDO )?DEUDOR|INTERES(ES)? (POR |DE )?DESCUBIERTO", "D_EXTRA:INTERESES DEUDORES"),
    (r"IMPUESTO DE SELLOS|IMP\.? (DE )?SELLOS", "D_EXTRA:IMPUESTO DE SELLOS"),
    (r"COMPRA (CON TARJETA DE )?DEBITO|COMPRA T\.? ?DEB", "D_COMPRA_DEB"),
    (r"CTAS PROPIAS|CUENTA PROPIA|TRANSF\.? ?PROPIAS", "PROPIA"),
    (r"^TRANSFERENCIA A TERCEROS", "TERCEROS"),
]


# Reglas propias de cada banco: se evalúan antes que las generales
REGLAS_BANCO = {
    "SANTANDER": {
        "C": [
            (r"^ANUL\.? IMP\.? LEY 25\.?413", "C_DEV_LEY"),
            (r"^ANUL", "C_DEV_OTRAS"),  # anulaciones (recaudación SIRCREB, comisiones, etc.)
            (r"VALOR AL COBRO|DEPOSITOS? CH(EQUES?)?\b|DEP\.? CH\b|CANJE INTERNO", "C_CHEQUES"),
            (r"TRANSFERENCIA RECIBIDA|CREDITO TRANSF|CREDIN|TRANSF MINORISTA RECIBIDA", "C_TERCEROS"),
            (r"\bPROMO\b|BONIFICACION|SUPERCLUB", "C_PROMO"),
        ],
        "D": [
            (r"LEY 25\.?413 (DEBITO|S/ ?DEB)", "D_LEY_DEB"),
            (r"LEY 25\.?413 (CREDITO|S/ ?CRED)", "D_LEY_CRED"),
            (r"RETENCION ARBA|RECAUDACION (IIBB|ARBA)|RET\.? ?IIBB", "D_SIRCREB"),  # IIBB sobre acreditaciones
            (r"^TRANSFERENCIA (CTAS|REALIZADA|NO GRAVADA|INMEDIATA)|^TRANSF[A-Z.]* (ONLINE|MOBILE)|"
             r"^DEBITO TRANSF", "TERCEROS"),
            (r"PAGO DE SERVICIOS\s+ARBA", "D_EXTRA:PAGO IIBB"),
            (r"RETIRO EN EFVO", "D_EXTRACCION"),
            (r"RECHAZO DEP\.? E?CHEQ", "D_CH_RECH"),
            (r"^ANUL", "D_DEVOLUCION"),
            (r"^PAGO DE TARJETA DE CREDITO", "D_EXTRA:PAGO TARJETA DE CREDITO"),
            (r"^SEG\b|SEGURO", "D_EXTRA:SEGUROS"),
        ],
    },
    "MERCADO PAGO": {
        "C": [
            (r"DINERO PLUS|DINERO EXPRESS|MONTO SOLICITADO|CREDITOS? DE MERCADO PAGO", "C_EXTRA:CREDITO PRESTAMO"),
            (r"^PAGO CANCELADO|^CANCELACION DE PAGO", "C_DEV_OTRAS"),
            (r"^LIQUIDACION DE DINERO|^DINERO RECIBIDO|^COBRO", "C_EXTRA:COBROS MERCADO PAGO"),
            (r"^RENDIMIENTOS?", "C_INTERESES"),
        ],
        "D": [
            (r"CREDITOS? DE MERCADO PAGO|PAGO DE CUOTA", "D_PRESTAMO"),
            (r"DEBITO POR DEUDA.*(IIBB|INGRESOS BRUTOS)", "D_EXTRA:PAGO IIBB"),
            (r"FACTURAS? (VENCIDAS? )?DE MERCADO LIBRE", "D_EXTRA:FACTURAS MERCADO LIBRE"),  # cargos de venta MELI
            (r"DEBITO POR DEUDA.*(VALOR AGREGADO|GANANCIAS|AUTONOMOS|MONOTRIBUTO|AFIP|ARCA)", "D_AFIP"),
            (r"^TRANSFERENCIA ENVIADA", "TERCEROS"),
            # Pagos con QR / a comercios / compras (las tarjetas, AFIP y servicios siguen con las reglas generales)
            (r"^(PAGO|COMPRA)\b(?!.*(VISA|MASTER|AMEX|AMERICAN EXPRESS|NARANJA|CABAL|DINERS|AFIP|ARCA|VEP|SERVICIO))",
             "D_EXTRA:PAGOS Y COMPRAS"),
        ],
    },
    "CREDICOOP": {
        "C": [
            (r"PAGO A COMERCIOS PRISMA|TARJETA NARANJA", "C_TARJ"),
            (r"DEPOSITO POR CAJA|DEPOSITO EN EFECTIVO", "C_EFECT"),
            (r"CHEQUE RECHAZADO", "C_CH_RECH"),
            (r"\(DEBIN\)|PAGO CT PEI|DISTINTO TITULAR|E/CUENTAS DE DISTINTO", "C_TERCEROS"),
            (r"MISMO TITULAR|E/CUENTAS DEL MISMO", "C_PROPIA"),
        ],
        "D": [
            (r"LEY 25\.?413.*S/ ?DEB", "D_LEY_DEB"),
            (r"LEY 25\.?413.*S/ ?CRED", "D_LEY_CRED"),
            (r"^I\.?V\.?A\.? ?- ?DEBITO FISCAL", "IVA"),
            (r"PERCEP.*INGR\.? ?BRUTOS", "D_PERC_IIBB"),
            (r"CONTRACARGO", "D_CONTRACARGO"),
            (r"PAYWAY", "D_PAYWAY"),
            (r"^COM\b|^COMISION", "COMISION"),
            (r"MULTA", "D_EXENTO"),
            (r"CANCELACION CHEQUE RECH|CHEQUE RECH", "D_CH_RECH"),
            (r"PAGO DE CHEQUE", "D_CH_PAG"),
            (r"DISTINTO TITULAR|E/CUENTAS DE DISTINTO|\(DEBIN\)", "TERCEROS"),
        ],
    },
}


def _palabras_nombre(texto, n=2):
    """Primeras n palabras de un nombre sin puntuación (para comparar razones sociales: 'S.A' == 'SA')."""
    return normalizar(re.sub(r"[.,/]", "", str(texto or ""))).split()[:n]


def detectar_cuit_titular(periodos):
    """CUIT del titular: el de las transferencias entre cuentas propias, o el de una contraparte
    cuyo nombre coincide con el del titular (ej. DEBIN desde otra cuenta de la misma empresa)."""
    cuenta = defaultdict(int)
    titular = _palabras_nombre(periodos[0].titular) if periodos else []
    for p in periodos:
        for _, desc, _ in p.creditos + p.debitos:
            d = normalizar(desc)
            if re.search(r"CUENTA PROPIA|CTAS PROPIAS", d):
                m = RE_CUIT.search(d)
                if m:
                    cuenta[m.group(1)] += 1
                    continue
            cp = extraer_contraparte(desc)
            if cp and cp.cuit and len(titular) >= 2 and _palabras_nombre(cp.nombre) == titular:
                cuenta[cp.cuit] += 1
    return max(cuenta, key=cuenta.get) if cuenta else ""


COLS_TRANSFERENCIA = {"C_COELSA", "C_TERCEROS", "C_PROPIA", "D_OTROS", "D_HABERES"}


def _es_transferencia(m):
    """Movimiento al que se le puede aplicar una contraparte identificada por el usuario."""
    return (m.contraparte is not None or m.dudoso or m.sugerida in COLS_TRANSFERENCIA
            or m.sugerida.startswith(("D_PROPIA:", "D_TER:", "TER?:")))


def _identificado(mov, identificados):
    """Devuelve el identificado (dict) que coincide con el movimiento, o None."""
    d = normalizar(mov.descripcion)
    digitos = re.sub(r"\D", "", d)
    cuit_mov = mov.contraparte.cuit if mov.contraparte and mov.contraparte.cuit else ""
    # 1) por CUIT (el dato más seguro)
    for ident in identificados:
        cuit = re.sub(r"\D", "", str(ident.get("CUIT") or ""))
        if cuit and len(cuit) >= 8 and cuit in digitos:
            return ident
    # 2) por nombre, sólo si el movimiento no trae CUIT: si lo trae y no coincidió, es otra persona
    #    (ej. "Thiago Javier Frasca 20514845728" no es "FRASCAROLI GUSTAVO JAVIER" aunque compartan 2 palabras)
    nombre_mov = mov.contraparte.nombre if mov.contraparte and mov.contraparte.nombre else d
    for ident in identificados:
        nombre = str(ident.get("Nombre") or "").strip()
        cuit = re.sub(r"\D", "", str(ident.get("CUIT") or ""))
        if not nombre or (cuit_mov and cuit and cuit_mov != cuit):
            continue
        if _coincide_nombre(nombre, nombre_mov):
            return ident
    return None


def _columna_identificado(ident):
    col = normalizar(ident.get("Columna") or ident.get("Nombre") or ident.get("CUIT") or "")
    return col or "IDENTIFICADO"


# ---------------------------------------------------------------------------
# Clientes del estudio (lista privada: .streamlit/secrets.toml / Secrets de Streamlit Cloud)
# ---------------------------------------------------------------------------

SUFIJOS_SOCIETARIOS = {"SA", "S", "A", "SRL", "SAS", "SH", "SOCIEDAD", "ANONIMA", "ANONIM", "Y", "DE", "LA", "EL", "LOS",
                       "CIA", "EX"}


def parsear_clientes_estudio(texto):
    """Texto 'Nombre;CUIT' (o separado por tabulación), una línea por cliente -> {cuit (11 dígitos): nombre}."""
    out = {}
    for linea in str(texto or "").splitlines():
        partes = re.split(r"[;\t]", linea.strip())
        if len(partes) < 2:
            continue
        nombre, cuit = partes[0].strip(), re.sub(r"\D", "", partes[-1])
        if len(cuit) == 11 and nombre and normalizar(nombre) != "CLIENTE":
            out[cuit] = normalizar(nombre)
    return out


@functools.lru_cache(maxsize=4096)
def _palabras_nombre(nombre):
    """Palabras significativas de un nombre (sin puntuación, sufijos societarios ni partículas)."""
    limpio = re.sub(r"[^A-Z0-9 ]", " ", normalizar(nombre))
    return tuple(w for w in limpio.split() if len(w) >= 2 and w not in SUFIJOS_SOCIETARIOS)


def _coincide_todo(nombre_cliente, nombre_mov):
    """Todas las palabras del cliente aparecen en el nombre del movimiento (admite truncados del banco)."""
    pc, pm = _palabras_nombre(nombre_cliente), _palabras_nombre(nombre_mov)
    if len(pc) < 2 or not pm:
        return False
    return all(any(w == t or (len(w) >= 4 and t.startswith(w)) for w in pm) for t in pc)


def _aplicar_clientes_estudio(movimientos, periodos, clientes, cuit_titular):
    """
    Transferencias con clientes del estudio -> columna propia por cliente ("recibido de" en créditos,
    "transferido a" en débitos). Por CUIT es seguro; por nombre (descripción sin CUIT) queda para revisar.
    El titular del anual no se toma como cliente (sus transferencias siguen siendo propias).
    """
    if not clientes:
        return
    titulares = {normalizar(p.titular) for p in periodos if p.titular}
    nombres = [(c, n) for c, n in clientes.items() if c != cuit_titular]
    for m in movimientos:
        if not _es_transferencia(m) or m.sugerida == "C_PROPIA" or m.sugerida.startswith("D_PROPIA:"):
            continue
        cp = m.contraparte
        cuit = cp.cuit if cp and cp.cuit in clientes else next(
            (c for c in RE_CUIT.findall(normalizar(m.descripcion)) if c in clientes), "")
        por_nombre = False
        if cuit:
            if cuit == cuit_titular:
                continue
            nombre = clientes[cuit]
        elif cp and cp.nombre and not cp.cuit:
            nombre = next((n for _, n in nombres if _coincide_todo(n, cp.nombre)), "")
            if not nombre or any(_coincide_todo(n, t) or _coincide_todo(t, n) for t in titulares for n in [nombre]):
                continue
            por_nombre = True
        else:
            continue
        col = re.sub(r"\s+", " ", nombre).strip()
        m.sugerida = m.columna = ("C_ID:" if m.lado == "C" else "D_TER:") + col
        m.origen = "estudio"
        if por_nombre:
            m.dudoso, m.motivo = True, f"Coincide por nombre con el cliente del estudio {col} (sin CUIT): confirmá"
        else:
            m.dudoso, m.motivo = False, ""


def clasificar(periodos, identificados=None, asignaciones=None, cuit_titular="", umbral=UMBRAL_TERCEROS,
               clientes_estudio=None):
    """
    Clasifica todos los movimientos.
    identificados: lista de dicts {CUIT, Nombre, Columna, Tipo}
    asignaciones: dict {"id:<mov_id>" | "concepto:<lado>:<concepto>": "<clave columna>" | "NEW:<nombre>"}
    Devuelve (movimientos, columnas).
    """
    identificados = [i for i in (identificados or []) if (i.get("CUIT") or i.get("Nombre"))]
    asignaciones = asignaciones or {}
    cuit_titular = re.sub(r"\D", "", cuit_titular or "")

    movimientos = []
    for pi, p in enumerate(periodos):
        for lado, lista in (("C", p.creditos), ("D", p.debitos)):
            ultima_comision = None
            for i, (fecha, desc, imp) in enumerate(lista):
                mov = Movimiento(id=f"{pi}-{lado}-{i}", periodo_idx=pi, lado=lado, fecha=fecha,
                                 descripcion=desc, importe=imp, concepto=concepto_de(desc),
                                 contraparte=extraer_contraparte(desc))
                _clasificar_auto(mov, cuit_titular, ultima_comision, p.banco, p.titular)
                if p.moneda == "USD":
                    mov.sugerida = CAMBIO_USD.get(mov.sugerida, mov.sugerida)
                if mov.sugerida in ("D_GRAV21", "D_GRAV105", "D_EXENTO"):
                    ultima_comision = mov
                elif mov.sugerida in ("D_IVA21", "D_IVA105"):
                    ultima_comision = None  # el IVA ya consumió su comisión
                movimientos.append(mov)

    # Umbral de transferencias a terceros (total acumulado del rango)
    totales = defaultdict(float)
    for m in movimientos:
        if m.sugerida.startswith("TER?:"):
            totales[m.sugerida] += m.importe
    for m in movimientos:
        if m.sugerida.startswith("TER?:"):
            if umbral is not None and totales[m.sugerida] > umbral:
                m.sugerida = "D_TER:" + m.contraparte.display
            else:
                m.sugerida = "D_OTROS"
        m.columna = m.sugerida

    # Clientes del estudio: columna propia por cliente (las identificadas por el usuario los pisan)
    _aplicar_clientes_estudio(movimientos, periodos, clientes_estudio or {}, re.sub(r"\D", "", cuit_titular or ""))

    # Contrapartes identificadas por el usuario (pisan reglas automáticas)
    for m in movimientos:
        if not _es_transferencia(m):
            continue
        ident = _identificado(m, identificados)
        if not ident:
            continue
        tipo = normalizar(ident.get("Tipo") or "")
        if tipo == "PROPIA":
            if m.lado == "C":
                m.columna = "C_PROPIA"
            else:
                banco = m.contraparte.banco if m.contraparte and m.contraparte.banco else \
                    (periodos[m.periodo_idx].banco or "GALICIA")
                m.columna = "D_PROPIA:" + banco
        else:
            nombre_col = _columna_identificado(ident)
            m.columna = ("C_ID:" if m.lado == "C" else "D_TER:") + nombre_col
        m.origen = "identificado"

    # Períodos que vienen de un anual generado por la app: se respeta la columna que tenían (hoja MOVIMIENTOS)
    for m in movimientos:
        fijas = (periodos[m.periodo_idx].fijas or {}).get(m.lado) or []
        idx = int(m.id.rsplit("-", 1)[1])
        if idx < len(fijas) and fijas[idx]:
            m.columna, m.origen, m.dudoso, m.motivo = fijas[idx], "anterior", False, ""

    # Asignaciones manuales (máxima prioridad). Las asignaciones por concepto no pisan lo que ya venía del
    # anual anterior (puede haber sido corregido a mano en MOVIMIENTOS); sólo una reasignación puntual lo hace.
    for m in movimientos:
        destino = asignaciones.get(f"id:{m.id}")
        if not destino and m.origen != "anterior":
            destino = asignaciones.get(f"concepto:{m.lado}:{m.concepto}")
        if not destino:
            continue
        if destino.startswith("NEW:"):
            nombre = normalizar(destino[4:]) or "NUEVA"
            m.columna = ("C_EXTRA:" if m.lado == "C" else "D_EXTRA:") + nombre
        elif destino.startswith(m.lado + "_"):
            m.columna = destino
        else:
            continue
        m.origen = "manual"

    for m in movimientos:
        m.detalle, m.detalle_cuit = _fila_detalle(m)

    columnas = construir_columnas(movimientos)
    return movimientos, columnas


def _marca_tarjeta(descripcion):
    d = normalizar(descripcion)
    m = re.search(r"\b(PA[A-Z]{4})-", d)
    if m and m.group(1) in MARCAS_TARJETA:
        return MARCAS_TARJETA[m.group(1)]
    for marca in ("NARANJA", "CABAL", "VISA", "MASTER", "AMEX", "AMERICAN"):
        if marca in d:
            return marca
    return "SIN DETALLE"


def _fila_detalle(m):
    """(texto de la fila, CUIT) en la hoja de detalle, o ('', '') si la columna no tiene detalle."""
    hoja = HOJA_DETALLE.get(m.columna)
    if hoja == "TARJETAS":
        return _marca_tarjeta(m.descripcion), ""
    if hoja == "TERCEROS":
        cp = m.contraparte
        if cp and cp.clave:
            return cp.display, cp.cuit
        return "SIN IDENTIFICAR - " + (m.concepto or "SIN DESCRIPCION")[:60], ""
    return "", ""


def _banco_destino(mov, d, banco_cuenta):
    """Banco de una transferencia propia: CBU/CVU o pistas del texto; si no hay datos, el banco de la cuenta
    (y queda para revisar)."""
    if mov.contraparte and mov.contraparte.banco:
        return mov.contraparte.banco
    pista = banco_por_cbu("", d)
    if pista:
        return pista
    mov.dudoso, mov.motivo = True, "Transferencia propia sin CBU: se asume el mismo banco de la cuenta"
    return banco_cuenta or "GALICIA"


def _es_titular(cp, cuit_titular, titular):
    """La contraparte es el propio titular: por CUIT o, si no hay CUIT, por nombre."""
    if not cp:
        return False
    if cp.cuit and cuit_titular:
        return cp.cuit == cuit_titular
    return bool(titular and cp.nombre and _coincide_nombre(titular, cp.nombre))


# En la cuenta en dólares lo que entra son dólares comprados y lo que sale, dólares vendidos
CAMBIO_USD = {"C_EXTRA:VENTA MONEDA EXTRANJERA": "C_EXTRA:COMPRA MONEDA EXTRANJERA",
              "D_EXTRA:COMPRA MONEDA EXTRANJERA": "D_EXTRA:VENTA MONEDA EXTRANJERA"}


def _clasificar_auto(mov, cuit_titular, ultima_comision, banco="", titular=""):
    d = RE_RUIDO_CREDICOOP.sub("", normalizar(mov.descripcion))
    extra = REGLAS_BANCO.get(banco, {})
    if mov.lado == "C":
        for patron, clave in extra.get("C", []) + REGLAS_CREDITO:
            if re.search(patron, d):
                if clave in ("C_TERCEROS", "C_COELSA") and _es_titular(mov.contraparte, cuit_titular, titular):
                    clave = "C_PROPIA"
                mov.sugerida = clave
                return
        # Igual que en débitos: va a OTROS y se revisa (desde la revisión se puede crear una columna propia)
        mov.sugerida = "C_OTROS"
        mov.dudoso, mov.motivo = True, "Crédito sin regla: va a OTROS (podés crear una columna nueva)"
        return

    for patron, clave in extra.get("D", []) + REGLAS_DEBITO:
        if not re.search(patron, d):
            continue
        if clave == "IVA":
            # La alícuota escrita en la descripción manda ("I.V.A. - Debito Fiscal 10,5%")
            if re.search(r"10[,.]5", d):
                mov.sugerida = "D_IVA105"
                # la comisión anterior pasa a GRAV 10,5% sólo si el IVA es justo el 10,5% de ella
                if (ultima_comision and ultima_comision.sugerida == "D_GRAV21" and ultima_comision.importe
                        and abs(mov.importe / ultima_comision.importe - 0.105) <= 0.005):
                    ultima_comision.sugerida = "D_GRAV105"
                return
            if ultima_comision and ultima_comision.importe:
                ratio = mov.importe / ultima_comision.importe
                if abs(ratio - 0.21) <= 0.005:
                    mov.sugerida = "D_IVA21"
                    return
                if abs(ratio - 0.105) <= 0.005:
                    mov.sugerida = "D_IVA105"
                    if ultima_comision.sugerida == "D_GRAV21":
                        ultima_comision.sugerida = "D_GRAV105"
                    return
            mov.sugerida = "D_IVA21"
            mov.dudoso, mov.motivo = True, "IVA sin comisión asociada clara: se asume 21%"
            return
        if clave == "COMISION":
            mov.sugerida = "D_GRAV21"
            return
        if clave == "DEB_AUT":
            resto = re.sub(r"^DEB(ITO)?\.? ?AUTOM(ATICO)?\.?\s*(DIRECTO\s+)?(DE\s+SERV\.?)?\s*", "", d)
            entidad = " ".join([w for w in resto.split() if not re.search(r"\d", w)][:4]) or "VARIOS"
            mov.sugerida = "D_EXTRA:DEB. AUTOM. " + entidad
            mov.dudoso, mov.motivo = True, "Débito automático: confirmá la columna (ej. AFIP si es un plan de pagos)"
            return
        if clave == "PROPIA":
            mov.sugerida = "D_PROPIA:" + _banco_destino(mov, d, banco)
            return
        if clave == "TERCEROS":
            if "HABERES" in d:
                mov.sugerida = "D_HABERES"
                return
            cp = mov.contraparte
            if _es_titular(cp, cuit_titular, titular):
                mov.sugerida = "D_PROPIA:" + _banco_destino(mov, d, banco)
                return
            if not cp or not cp.clave:
                mov.sugerida = "D_OTROS"
                mov.dudoso, mov.motivo = True, "Transferencia a terceros sin nombre ni CUIT"
                return
            mov.sugerida = "TER?:" + cp.clave
            return
        mov.sugerida = clave
        return
    mov.sugerida = "D_OTROS"
    mov.dudoso, mov.motivo = True, "Débito sin regla: va a OTROS"


SIEMPRE_PRESENTES = {"D_LEY_DEB", "D_LEY_CRED"}  # IMP LEY 25413: siempre, aunque estén en 0


def _columnas_conocidas():
    """Todas las columnas fijas por clave (para fórmulas de columnas que pueden no estar en este anual)."""
    return {c.clave: c for c in COLS_CREDITO_BASE + COLS_IMPUESTOS + [COL_SUSC, COL_HABERES, COL_OTROS]
            + COLS_DEBITO_FINAL}


def construir_columnas(movimientos):
    """Arma la lista ordenada de columnas según los movimientos clasificados."""
    usadas = OrderedDict()
    totales = defaultdict(float)
    for m in movimientos:
        usadas.setdefault(m.columna, True)
        totales[m.columna] += m.importe

    # Sólo las columnas que tienen movimientos; IMP LEY 25413 (S/DEB y S/CRED) siempre
    cols = [c for c in COLS_CREDITO_BASE if c.clave in usadas]
    for k in usadas:
        if k.startswith("C_ID:"):
            cols.append(Columna(k, "C", k[5:], None, 1))
    for k in usadas:
        if k.startswith("C_EXTRA:"):
            cols.append(Columna(k, "C", k[8:], None, 1))
    cols += [c for c in COLS_IMPUESTOS if c.clave in SIEMPRE_PRESENTES or c.clave in usadas]
    cols += [COL_SUSC] if COL_SUSC.clave in usadas else []
    # Sólo los bancos que efectivamente aparecen, ordenados por monto total
    bancos = sorted({k[9:] for k in usadas if k.startswith("D_PROPIA:")}, key=lambda b: -totales["D_PROPIA:" + b])
    cols += [Columna("D_PROPIA:" + b, "D", "TRANSFERENCIA PROPIA", b) for b in bancos]
    terceros = [k for k in usadas if k.startswith("D_TER:")]
    terceros.sort(key=lambda k: -totales[k])
    cols += [Columna(k, "D", "TRANSFERENCIAS A TERCEROS", k[6:]) for k in terceros]
    cols += [c for c in (COL_HABERES, COL_OTROS) if c.clave in usadas]
    cols += [c for c in COLS_DEBITO_FINAL if c.clave in usadas]
    for k in usadas:
        if k.startswith("D_EXTRA:"):
            cols.append(Columna(k, "D", k[8:], None))
    return cols


def resumen_contrapartes(movimientos):
    """Tabla de contrapartes detectadas en transferencias (para la previsualización)."""
    agg = OrderedDict()
    for m in movimientos:
        cp = m.contraparte
        if not cp or not cp.clave:
            continue
        k = (m.lado, cp.clave)
        if k not in agg:
            agg[k] = {"Lado": "Crédito" if m.lado == "C" else "Débito", "Nombre": cp.nombre,
                      "CUIT": cp.cuit, "Banco": cp.banco, "Cantidad": 0, "Total": 0.0, "Columnas": set()}
        a = agg[k]
        a["Cantidad"] += 1
        a["Total"] = round(a["Total"] + m.importe, 2)
        if not a["Nombre"] and cp.nombre:
            a["Nombre"] = cp.nombre
        a["Columnas"].add(m.columna)
    filas = list(agg.values())
    for f in filas:
        f["Columnas"] = ", ".join(sorted(f["Columnas"]))
    filas.sort(key=lambda f: -f["Total"])
    return filas


def totales_por_columna(movimientos, columnas, periodos):
    """{clave: [total por período]}"""
    idx = {c.clave: [0.0] * len(periodos) for c in columnas}
    for m in movimientos:
        idx.setdefault(m.columna, [0.0] * len(periodos))
        idx[m.columna][m.periodo_idx] = round(idx[m.columna][m.periodo_idx] + m.importe, 2)
    return idx


# ---------------------------------------------------------------------------
# 3. Generación del Excel
# ---------------------------------------------------------------------------

def _side(s):
    return Side(style=s) if s else Side()


def _brd(l=None, r=None, t=None, b=None):
    return Border(left=_side(l), right=_side(r), top=_side(t), bottom=_side(b))


def _font(size=10, bold=False, italic=False, name="Arial"):
    return Font(name=name, size=size, bold=bold, italic=italic)


def _grupos(columnas):
    """Agrupa columnas consecutivas con el mismo grupo -> [(grupo, [cols])]."""
    out = []
    for c in columnas:
        if out and out[-1][0] == c.grupo and c.sub and out[-1][1][-1].sub:
            out[-1][1].append(c)
        else:
            out.append((c.grupo, [c]))
    return out


def _header_2_filas(ws, fila, col_inicio, items, font_size=8):
    """
    Escribe encabezado de dos filas. items: lista de (texto_fila1, [subtextos o None], ancho)
    Para un ítem sin subtextos fusiona las dos filas.
    """
    col = col_inicio
    for texto, subs in items:
        if not subs:
            c = ws.cell(fila, col, texto)
            ws.merge_cells(start_row=fila, start_column=col, end_row=fila + 1, end_column=col)
            c.font = _font(font_size, True)
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            c.border = _brd("medium", "medium", "medium", "medium")
            ws.cell(fila + 1, col).border = _brd("medium", "medium", None, "medium")
            col += 1
            continue
        n = len(subs)
        c = ws.cell(fila, col, texto)
        if n > 1:
            ws.merge_cells(start_row=fila, start_column=col, end_row=fila, end_column=col + n - 1)
        c.font = _font(font_size, True)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for j in range(n):
            ws.cell(fila, col + j).border = _brd("medium" if j == 0 else None, "medium" if j == n - 1 else None, "medium", "thin")
            s = ws.cell(fila + 1, col + j, subs[j])
            s.font = _font(font_size, True)
            s.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            s.border = _brd("medium", "medium", "thin", "medium")
        col += n
    return col


def _celda_dato(c, valor, fmt=FMT_CONT, bold=False, primera=False, ultima=False, total=False, fill=None,
                izq="medium", der="medium"):
    c.value = valor
    c.number_format = fmt
    c.font = _font(10, bold)
    t = "medium" if (primera or total) else "thin"
    b = "medium" if (ultima or total) else "thin"
    c.border = _brd(izq, der, t, b)
    if fill:
        c.fill = fill


def generar_excel_anual(periodos, movimientos, columnas, datos_cuenta, config=None):
    """
    datos_cuenta: dict con sociedad, cuit, ejercicio_nro, fecha_cierre (date|None), tipo_cuenta (1/2/3),
                  nro_cuenta, moneda, cbu, saldo_anterior
    config: {"identificados": [...], "asignaciones": {...}, "umbral": n|None} (se guarda en el libro para
            poder agregarle meses después con leer_anual_app)
    Devuelve bytes del xlsx.
    """
    wb = Workbook()
    # Fuente por defecto del libro: Arial 10, como la planilla original (si no, las celdas sin formato salen en Calibri)
    wb._fonts = IndexedList()
    wb._fonts.add(Font(name="Arial", sz=10))
    ws_datos = wb.active
    ws_datos.title = "DATOS CUENTAS"
    ws_mov = wb.create_sheet("MOVIMIENTOS")
    anios = sorted({p.hasta.year for p in periodos})
    cierre = datos_cuenta.get("fecha_cierre")
    if isinstance(cierre, (date, datetime)):
        nombre_resumen = nombre_ejercicio(cierre)
    else:
        nombre_resumen = str(anios[0]) if len(anios) == 1 else f"{anios[0]}-{anios[-1]}"
    ws_res = wb.create_sheet(nombre_resumen)

    _hoja_datos(ws_datos, datos_cuenta, nombre_resumen)
    _hoja_movimientos(ws_mov, periodos, movimientos, columnas)
    ref = _ref_movimientos(columnas)
    subtitulo = datos_cuenta.get("subtitulo") or {1: "CUENTA CORRIENTE", 2: "CAJA DE AHORRO", 3: "CUENTA MERCADO PAGO"}.get(
        int(datos_cuenta.get("tipo_cuenta") or 2), "")
    totales = defaultdict(float)
    for m in movimientos:
        totales[m.columna] += m.importe
    _hoja_resumen(ws_res, periodos, columnas, ref, subtitulo, totales)

    usadas = {m.columna for m in movimientos}
    for hoja in dict.fromkeys(HOJA_DETALLE.values()):
        cols_hoja = [c for c in columnas if HOJA_DETALLE.get(c.clave) == hoja and c.clave in usadas]
        if cols_hoja:
            _hoja_detalle(wb.create_sheet(hoja), hoja, periodos, movimientos, cols_hoja, ref)

    ws_app = wb.create_sheet(HOJA_APP)
    _hoja_app(ws_app, periodos, columnas, datos_cuenta, config or {})

    wb.active = 2
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


# ---------------------------------------------------------------------------
# Hoja MOVIMIENTOS + hoja oculta _APP: permiten agregar meses a un anual generado por la app
# ---------------------------------------------------------------------------

HOJA_APP = "_APP"
MARCA_APP = "APP_BANCOS_RESUMEN_ANUAL"
COLS_MOV = ["MES", "FECHA", "TIPO", "DESCRIPCION", "CONTRAPARTE", "CUIT", "BANCO", "IMPORTE", "COLUMNA EXTRACTO",
            "PER", "LADO", "IDX"]  # las 3 últimas (ocultas) permiten reconstruir los períodos
_LM = {n: get_column_letter(i) for i, n in enumerate(COLS_MOV, start=1)}  # letra de cada columna de MOVIMIENTOS


def _criterio(texto):
    """Texto literal como criterio de SUMIFS (escapa comodines y comillas)."""
    t = str(texto).replace("~", "~~").replace("*", "~*").replace("?", "~?").replace('"', '""')
    return f'"{t}"'


def _ref_movimientos(columnas):
    """
    Devuelve ref(clave, celda_mes) -> fórmula que suma en MOVIMIENTOS los importes de esa columna y ese mes.
    Así la hoja del año se actualiza al instante si se cambia 'COLUMNA EXTRACTO' en MOVIMIENTOS.
    """
    etiqueta = {k: c.etiqueta for k, c in _columnas_conocidas().items()}
    etiqueta.update({c.clave: c.etiqueta for c in columnas})

    def ref(clave, celda_mes):
        imp, mes, col = _LM["IMPORTE"], _LM["MES"], _LM["COLUMNA EXTRACTO"]
        return (f"=SUMIFS(MOVIMIENTOS!${imp}:${imp},MOVIMIENTOS!${mes}:${mes},{celda_mes},"
                f"MOVIMIENTOS!${col}:${col},{_criterio(etiqueta[clave])})")
    return ref


def _json_a_celdas(ws, fila, clave, obj):
    """Guarda un JSON en una o más celdas (máx. 32.767 caracteres por celda). Devuelve la próxima fila libre."""
    texto = json.dumps(obj, ensure_ascii=False, default=str)
    for i in range(0, max(len(texto), 1), 30000):
        ws.cell(fila, 1, clave)
        ws.cell(fila, 2, texto[i:i + 30000])
        fila += 1
    return fila


def _hoja_app(ws, periodos, columnas, datos_cuenta, config):
    ws["A1"], ws["B1"] = MARCA_APP, 1
    periodos_json = [dict(archivo=p.archivo, titular=p.titular, desde=p.desde.isoformat(), hasta=p.hasta.isoformat(),
                          saldo_inicial=p.saldo_inicial, saldo_final=p.saldo_final, banco=p.banco,
                          vacio=p.vacio, cuenta=p.cuenta, moneda=p.moneda) for p in periodos]
    dc = {k: (v.isoformat() if isinstance(v, (date, datetime)) else v) for k, v in datos_cuenta.items()}
    fila = 2
    fila = _json_a_celdas(ws, fila, "PERIODOS", periodos_json)
    fila = _json_a_celdas(ws, fila, "DATOS_CUENTA", dc)
    fila = _json_a_celdas(ws, fila, "CONFIG", config)
    fila = _json_a_celdas(ws, fila, "COLUMNAS", [{"clave": c.clave, "etiqueta": c.etiqueta} for c in columnas])
    # Lista de columnas para el desplegable de MOVIMIENTOS
    ws["D1"], ws["E1"] = "ETIQUETA", "CLAVE"
    for i, c in enumerate(columnas, start=2):
        ws.cell(i, 4, c.etiqueta)
        ws.cell(i, 5, c.clave)
    ws.sheet_state = "hidden"


def _hoja_movimientos(ws, periodos, movimientos, columnas):
    from openpyxl.worksheet.datavalidation import DataValidation
    etiqueta = {c.clave: c.etiqueta for c in columnas}
    ws["A1"] = "MOVIMIENTOS"
    ws["A1"].font = _font(14, True)
    ws["A2"] = ("Un renglón por movimiento. Para corregir la clasificación cambiá 'COLUMNA EXTRACTO': la hoja del año "
                "se actualiza al instante y la app lo respeta cuando se le agregan meses a este anual.")
    ws["A2"].font = _font(9, italic=True)
    h = 4
    for j, t in enumerate(COLS_MOV, start=1):
        c = ws.cell(h, j, t)
        c.font, c.fill = _font(9, True), FILL_MES
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = _brd("thin", "thin", "medium", "medium")

    def orden(m):
        f = _parse_fecha(m.fecha)
        return (m.periodo_idx, f or date.min, 0 if m.lado == "C" else 1, int(m.id.rsplit("-", 1)[1]))

    fila = h + 1
    for m in sorted(movimientos, key=orden):
        cp = m.contraparte
        valores = {"MES": periodos[m.periodo_idx].etiqueta, "FECHA": m.fecha,
                   "TIPO": "Crédito" if m.lado == "C" else "Débito", "DESCRIPCION": m.descripcion,
                   "CONTRAPARTE": (cp.display if cp else "") or None, "CUIT": (cp.cuit if cp else "") or None,
                   "BANCO": (cp.banco if cp else "") or None, "IMPORTE": m.importe,
                   "COLUMNA EXTRACTO": etiqueta.get(m.columna, m.columna), "PER": m.periodo_idx, "LADO": m.lado,
                   "IDX": int(m.id.rsplit("-", 1)[1])}
        for j, nombre in enumerate(COLS_MOV, start=1):
            c = ws.cell(fila, j, valores[nombre])
            c.font = _font(9)
            c.border = _brd("thin", "thin", "thin", "thin")
        ws[f"{_LM['FECHA']}{fila}"].number_format = "@"
        ws[f"{_LM['CUIT']}{fila}"].number_format = "@"
        ws[f"{_LM['IMPORTE']}{fila}"].number_format = FMT_NUM
        fila += 1

    if fila > h + 1:
        dv = DataValidation(type="list", formula1=f"='{HOJA_APP}'!$D$2:$D${len(columnas) + 1}", allow_blank=False,
                            showErrorMessage=True, errorTitle="Columna inválida",
                            error="Elegí una de las columnas de la lista.")
        ws.add_data_validation(dv)
        col = _LM["COLUMNA EXTRACTO"]
        dv.add(f"{col}{h + 1}:{col}{fila - 1}")
        ws.auto_filter.ref = f"A{h}:{_LM[COLS_MOV[-1]]}{fila - 1}"
    anchos = {"MES": 14, "FECHA": 11, "TIPO": 9, "DESCRIPCION": 70, "CONTRAPARTE": 32, "CUIT": 14, "BANCO": 18,
              "IMPORTE": 15, "COLUMNA EXTRACTO": 42, "PER": 5, "LADO": 5, "IDX": 5}
    for nombre, w in anchos.items():
        ws.column_dimensions[_LM[nombre]].width = w
    for nombre in ("PER", "LADO", "IDX"):
        ws.column_dimensions[_LM[nombre]].hidden = True
    ws.freeze_panes = f"A{h + 1}"


def _celdas_a_json(ws, clave):
    partes = [str(ws.cell(r, 2).value or "") for r in range(2, ws.max_row + 1) if ws.cell(r, 1).value == clave]
    return json.loads("".join(partes)) if partes else None


def es_anual_app(contenido):
    try:
        wb = load_workbook(io.BytesIO(contenido), read_only=True)
        return HOJA_APP in wb.sheetnames and wb[HOJA_APP]["A1"].value == MARCA_APP
    except Exception:
        return False


def leer_anual_app(nombre_archivo, contenido):
    """
    Lee un anual generado por la app. Devuelve dict(periodos, datos_cuenta, config, advertencias).
    Cada período trae en `fijas` la columna de cada movimiento según la hoja MOVIMIENTOS (con las
    correcciones que haya hecho el contador ahí).
    """
    try:
        wb = load_workbook(io.BytesIO(contenido))
    except Exception as e:
        raise ValueError(f"{nombre_archivo}: no se pudo abrir ({e})")
    if HOJA_APP not in wb.sheetnames or wb[HOJA_APP]["A1"].value != MARCA_APP or "MOVIMIENTOS" not in wb.sheetnames:
        raise ValueError(f"{nombre_archivo}: no es un anual generado por la app (falta la hoja MOVIMIENTOS).")
    wa, wm = wb[HOJA_APP], wb["MOVIMIENTOS"]
    periodos_json = _celdas_a_json(wa, "PERIODOS") or []
    dc = _celdas_a_json(wa, "DATOS_CUENTA") or {}
    config = _celdas_a_json(wa, "CONFIG") or {}
    clave_por_etiqueta = {c["etiqueta"]: c["clave"] for c in (_celdas_a_json(wa, "COLUMNAS") or [])}
    if dc.get("fecha_cierre"):
        try:
            dc["fecha_cierre"] = date.fromisoformat(str(dc["fecha_cierre"])[:10])
        except ValueError:
            dc["fecha_cierre"] = None

    h = next((r for r in range(1, 20) if wm.cell(r, 1).value == "MES"), None)
    if h is None:
        raise ValueError(f"{nombre_archivo}: la hoja MOVIMIENTOS no tiene encabezados.")
    idx = {normalizar(wm.cell(h, j).value): j for j in range(1, wm.max_column + 1) if wm.cell(h, j).value}
    filas = defaultdict(list)  # (per, lado) -> [(idx, fecha, desc, importe, clave)]
    advertencias, sin_ref, sin_col = [], 0, 0
    for r in range(h + 1, wm.max_row + 1):
        per, lado, i = (wm.cell(r, idx[k]).value for k in ("PER", "LADO", "IDX"))
        imp = wm.cell(r, idx["IMPORTE"]).value
        if per is None or lado not in ("C", "D") or i is None:
            if imp is not None:
                sin_ref += 1
            continue
        etiq = str(wm.cell(r, idx["COLUMNA EXTRACTO"]).value or "").strip()
        clave = clave_por_etiqueta.get(etiq)
        if not clave:
            sin_col += 1
        filas[(int(per), lado)].append((int(i), str(wm.cell(r, idx["FECHA"]).value or ""),
                                        str(wm.cell(r, idx["DESCRIPCION"]).value or ""), round(_a_float(imp), 2), clave))
    if sin_ref:
        advertencias.append(f"{sin_ref} renglón(es) agregados a mano en MOVIMIENTOS no se pueden ubicar y se ignoran.")
    if sin_col:
        advertencias.append(f"{sin_col} movimiento(s) con una columna que no existe: se vuelven a clasificar.")

    periodos = []
    for pi, pj in enumerate(periodos_json):
        cred = sorted(filas.get((pi, "C"), []))
        deb = sorted(filas.get((pi, "D"), []))
        p = Periodo(archivo=f"{pj.get('archivo', '')} (del anual)", titular=pj.get("titular", ""),
                    desde=date.fromisoformat(pj["desde"]), hasta=date.fromisoformat(pj["hasta"]),
                    saldo_inicial=pj["saldo_inicial"], saldo_final=pj["saldo_final"],
                    creditos=[x[1:4] for x in cred], debitos=[x[1:4] for x in deb], banco=pj.get("banco", "GALICIA"),
                    fijas={"C": [x[4] for x in cred], "D": [x[4] for x in deb]}, vacio=bool(pj.get("vacio")),
                    cuenta=pj.get("cuenta", ""), moneda=pj.get("moneda", "$"))
        periodos.append(p)
    return {"periodos": periodos, "datos_cuenta": dc, "config": config, "advertencias": advertencias}


def _hoja_datos(ws, dc, anio):
    """Hoja DATOS CUENTAS idéntica a la planilla original del estudio."""
    gris = PatternFill(start_color="FFC0C0C0", end_color="FFC0C0C0", fill_type="solid")
    sin_fill = PatternFill(fill_type=None)
    der, izq, cen = Alignment(horizontal="right"), Alignment(horizontal="left"), Alignment(horizontal="center")

    # Fondo gris A1:Z30, salvo las celdas de datos y el bloque auxiliar N.G. / I.V.A.
    for r in range(1, 31):
        for col in range(1, 27):
            c = ws.cell(r, col)
            c.fill = gris
            c.font = _font(10, (r == 2 and col <= 2) or (3 <= r <= 7 and col <= 2))
    for coord in "D2 E2 F2 J2 D3 E3 J3 D4 E4 F4 J4 D5 E5 J5 D6 E6 D7 D8 E8 F8".split():
        ws[coord].fill = sin_fill
    for r in range(11, 21):
        for col in range(2, 11):
            ws.cell(r, col).fill = sin_fill
    for r, cols_ in {2: "G", 3: "FGH", 4: "GH", 5: "FGH", 6: "CFG", 7: "EFG", 8: "GHIJ", 9: "HIJ"}.items():
        for col in cols_:
            ws[f"{col}{r}"].font = _font(12, col == "C")
    ws["C6"].alignment = der

    for coord, texto in {"C2": "Sociedad:", "C3": "CUIT:", "C4": "Banco:", "C5": "CUIT:", "C7": "Cuenta en:",
                         "C8": "C.B.U.", "I2": "Ejercicio Ec Finalizado:", "I3": "Ejercicio Economico Nº:",
                         "I4": "Año:", "I5": "Saldo anterior:"}.items():
        ws[coord] = texto
        ws[coord].font, ws[coord].alignment = _font(12, True), der

    def val(coord, v, fmt=None, align=None):
        c = ws[coord]
        c.value = v
        c.font = _font(12)
        if fmt:
            c.number_format = fmt
        if align:
            c.alignment = align

    banco = dc.get("banco") or "GALICIA"
    cuit = re.sub(r"\D", "", str(dc.get("cuit") or ""))
    cuit = f"{cuit[:2]}-{cuit[2:10]}-{cuit[10:]}" if len(cuit) == 11 else (dc.get("cuit") or None)
    moneda = {"$": "PESOS", "USD": "DOLARES", "U$S": "DOLARES"}.get(str(dc.get("moneda") or "$"), dc.get("moneda"))
    cierre = dc.get("fecha_cierre")
    if isinstance(cierre, date) and not isinstance(cierre, datetime):
        cierre = datetime(cierre.year, cierre.month, cierre.day)
    ejercicio = dc.get("ejercicio_nro")
    if isinstance(ejercicio, str) and ejercicio.strip().isdigit():
        ejercicio = int(ejercicio)

    val("D2", dc.get("sociedad") or None)
    val("D3", cuit)
    val("D4", banco, align=izq)
    val("D5", BANCOS_INFO.get(banco))
    val("D6", dc.get("nro_cuenta") or None)
    val("D7", moneda)
    val("D8", dc.get("cbu") or None, fmt="@")
    val("J2", cierre, fmt="mm-dd-yy")
    val("J3", ejercicio or None, fmt="0")
    val("J4", anio, align=der)
    val("J5", dc.get("saldo_anterior") or 0, fmt=FMT_NUM)
    ws["L2"] = int(dc.get("tipo_cuenta") or 2)
    ws["L2"].font = _font(10)
    for rng in ("D2:F2", "D3:E3", "D4:F4", "D5:E5", "D6:E6", "D8:F8"):
        ws.merge_cells(rng)

    # Bloque auxiliar N.G. / I.V.A. (igual a la planilla original)
    b = _font(10, True)
    for coord, v, fmt in [("B11", "N.G.", FMT_NUM), ("C11", 21, "0"), ("D11", 19, "0"), ("E11", 10.5, "General"),
                          ("F11", 9.5, "General"), ("H11", "SUMAS", FMT_NUM), ("J11", "RESTAS", FMT_NUM),
                          ("B17", "I.V.A.", FMT_NUM), ("C17", "NG 21", FMT_NUM), ("D17", "NG 19", FMT_NUM),
                          ("E17", "NG 10,5", "General"), ("F17", "NG 9,5", "General")]:
        ws[coord] = v
        ws[coord].font, ws[coord].number_format, ws[coord].alignment = b, fmt, cen
    for r in (12, 13, 14):
        for col, k in zip("CDEF", ("0.21", "0.19", "0.105", "0.095")):
            ws[f"{col}{r}"] = f"=B{r}*{k}"
            ws[f"{col}{r}"].number_format = FMT_NUM
        ws[f"I{r}"] = "+ >"
    for r in (15, 16, 17):
        ws[f"I{r}"] = "- >"
    for r in range(12, 18):
        ws[f"I{r}"].alignment = der
        ws[f"I{r}"].number_format = "@"
        ws[f"H{r}"].number_format = FMT_NUM
        ws[f"J{r}"].number_format = FMT_NUM
    for r in (18, 19, 20):
        for col, k in zip("CDEF", ("0.21", "0.19", "0.105", "0.095")):
            ws[f"{col}{r}"] = f"=B{r}/{k}"
            ws[f"{col}{r}"].number_format = FMT_NUM
    for coord in ("B12", "B13", "B18", "B19", "H19", "I19", "H20", "I20"):
        ws[coord].number_format = FMT_NUM
    ws["J14"].border = _brd(None, None, None, "medium")
    ws["J18"] = "=+J12+J13+J14-J15-J16-J17"
    ws["J18"].number_format = FMT_NUM

    for col, w in {"A": 4.75, "B": 11.75, "G": 9.63, "H": 11.75, "J": 13.88, "K": 11.38, "L": 11.38, "M": 8.0}.items():
        ws.column_dimensions[col].width = w
    ws.row_dimensions[1].height = 12.75
    for r in range(2, 9):
        ws.row_dimensions[r].height = 15.75
    ws.row_dimensions[9].height = 15.0
    ws.page_setup.orientation = "landscape"


FILL_ERROR = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")


def _hoja_detalle(ws, hoja, periodos, movimientos, columnas, ref):
    """
    Una tabla por columna: filas = contraparte / marca, columnas = períodos + TOTAL.
    La fila CONTROL compara cada total contra la hoja MOVIMIENTOS (debe dar 0; si se reclasificó algo
    en MOVIMIENTOS, marca la diferencia hasta que se regenere el anual con la app).
    """
    L = get_column_letter
    n = len(periodos)
    con_cuit = hoja == "TERCEROS"
    c0 = 4 if con_cuit else 2          # primera columna de importes (TERCEROS: nombre, CUIT, BANCO)
    c_tot = c0 + n
    ws["A1"] = f"DETALLE {hoja}"
    ws["A1"].font = _font(14, True)
    ws["A2"] = "Cada tabla despliega una columna de la hoja del año. La fila CONTROL (contra MOVIMIENTOS) debe dar 0."
    ws["A2"].font = _font(9, italic=True)

    fila = 4
    for c in columnas:
        titulo = ("CRÉDITOS · " if c.lado == "C" else "DÉBITOS · ") + c.grupo + (f" / {c.sub}" if c.sub else "")
        t = ws.cell(fila, 1, titulo)
        t.font, t.fill = _font(11, True), FILL_MES
        for col in range(2, c_tot + 1):
            ws.cell(fila, col).fill = FILL_MES
        fila += 1
        fila_heads = fila
        heads = ["CONTRAPARTE" if con_cuit else "MARCA"] + (["CUIT", "BANCO"] if con_cuit else []) + \
                [p.etiqueta for p in periodos] + ["TOTAL"]
        for j, h in enumerate(heads):
            hc = ws.cell(fila, 1 + j, h)
            hc.font = _font(9, True)
            hc.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            hc.border = _brd("medium", "medium", "medium", "medium")
        fila += 1

        agg = OrderedDict()
        for m in movimientos:
            if m.columna != c.clave:
                continue
            k = m.detalle_cuit or m.detalle
            if k not in agg:
                agg[k] = {"nombre": m.detalle, "cuit": m.detalle_cuit, "imp": [0.0] * n, "bancos": defaultdict(float)}
            agg[k]["imp"][m.periodo_idx] = round(agg[k]["imp"][m.periodo_idx] + m.importe, 2)
            if m.contraparte and m.contraparte.banco:
                agg[k]["bancos"][m.contraparte.banco] += m.importe
            if not agg[k]["nombre"] and m.detalle:
                agg[k]["nombre"] = m.detalle
        filas = sorted(agg.values(), key=lambda a: -sum(a["imp"]))

        ini = fila
        for a in filas:
            ws.cell(fila, 1, a["nombre"]).font = _font(10)
            ws.cell(fila, 1).border = _brd("medium", "thin", "thin", "thin")
            if con_cuit:
                cc = ws.cell(fila, 2, a["cuit"] or None)
                cc.font, cc.border, cc.number_format = _font(10), _brd("thin", "thin", "thin", "thin"), "@"
                # Si la misma contraparte usó varios bancos, se listan todos (el de mayor monto primero)
                bancos = sorted(a["bancos"], key=lambda b: -a["bancos"][b])
                cb = ws.cell(fila, 3, ", ".join(bancos) or None)
                cb.font, cb.border = _font(10), _brd("thin", "medium", "thin", "thin")
            for pi in range(n):
                v = a["imp"][pi]
                cell = ws.cell(fila, c0 + pi, v if v else None)
                cell.number_format, cell.font, cell.border = FMT_NUM, _font(10), _brd("thin", "thin", "thin", "thin")
            tc = ws.cell(fila, c_tot, f"=SUM({L(c0)}{fila}:{L(c_tot - 1)}{fila})")
            tc.number_format, tc.font, tc.border = FMT_NUM, _font(10, True), _brd("medium", "medium", "thin", "thin")
            fila += 1
        fin = fila - 1

        # TOTAL
        ws.cell(fila, 1, "TOTAL").font = _font(10, True)
        for col in range(1, c_tot + 1):
            cell = ws.cell(fila, col)
            cell.fill, cell.border = FILL_TOT, _brd("medium", "medium", "medium", "medium")
            if col >= c0:
                cell.value = f"=SUM({L(col)}{ini}:{L(col)}{fin})"
                cell.number_format, cell.font = FMT_NUM, _font(10, True)
        fila_total = fila
        fila += 1

        # CONTROL contra MOVIMIENTOS
        ws.cell(fila, 1, "CONTROL vs MOVIMIENTOS").font = _font(9, True, True)
        for pi in range(n):
            col = c0 + pi
            suma = ref(c.clave, f"{L(col)}${fila_heads}")[1:]
            cell = ws.cell(fila, col, f"=ROUND({L(col)}{fila_total}-{suma},2)")
            cell.number_format, cell.font = FMT_NUM, _font(9, italic=True)
        cell = ws.cell(fila, c_tot, f"=ROUND(SUM({L(c0)}{fila}:{L(c_tot - 1)}{fila}),2)")
        cell.number_format, cell.font = FMT_NUM, _font(9, True, True)
        ws.conditional_formatting.add(f"{L(c0)}{fila}:{L(c_tot)}{fila}",
                                      CellIsRule(operator="notEqual", formula=["0"], fill=FILL_ERROR,
                                                 font=Font(name="Arial", bold=True, color="9C0006")))
        fila += 3

    ws.column_dimensions["A"].width = 42
    if con_cuit:
        ws.column_dimensions["B"].width = 14
        ws.column_dimensions["C"].width = 18
    for col in range(c0, c_tot + 1):
        ws.column_dimensions[L(col)].width = 15
    ws.freeze_panes = f"{L(c0)}4"
    ws.sheet_view.zoomScale = 85


def _hoja_resumen(ws, periodos, columnas, ref, subtitulo="", totales=None):
    n = len(periodos)
    col_c = [c for c in columnas if c.seccion == 1 and c.lado == "C"]
    col_d2 = [c for c in columnas if c.seccion == 2]
    imp = {c.clave: c for c in COLS_IMPUESTOS}

    def ext(clave, fila):
        """Suma en MOVIMIENTOS de esa columna para el mes de la fila (celda A)."""
        return ref(clave, f"$A{fila}")

    # ---------- Sección 1: créditos + impuestos ----------
    s1_head = 5
    s1_ini = s1_head + 2
    s1_tot = s1_ini + n
    nc = len(col_c)
    c_total = 2 + nc            # TOTAL CREDITO
    c_imp = c_total + 1         # IMP LEY 25413 S/DEB
    c_imp2 = c_total + 2        # IMP LEY 25413 S/CRED (siempre se crean las dos, aunque estén en 0)
    presentes = {c.clave for c in columnas}
    # GTOS BANCARIOS (EXENTO / GRAV / IVA CF) sólo si hubo gastos bancarios; percepciones sólo las usadas
    hay_gtos = bool(presentes & {"D_EXENTO", "D_GRAV21", "D_IVA21", "D_GRAV105", "D_IVA105"})
    perc_claves = [k for k in ("D_PERC_IVA", "D_PERC_IIBB", "D_SIRCREB", "D_AFIP") if k in presentes]
    if hay_gtos:
        c_exento, c_grav, c_ivacf = c_imp2 + 1, c_imp2 + 2, c_imp2 + 3
    else:
        c_exento = c_grav = c_ivacf = None
    base_perc = (c_ivacf or c_imp2) + 1
    c_perc = [base_perc + i for i in range(len(perc_claves))]
    ultima_s1 = c_perc[-1] if c_perc else (c_ivacf or c_imp2)

    # ---------- Sección 2: débitos ----------
    s2_head = s1_tot + 2
    s2_ini = s2_head + 2
    s2_tot = s2_ini + n
    nd = len(col_d2)
    c_totdeb = 2 + nd
    c_saldo = c_totdeb + 1

    # ---------- Sección 3: gastos e impuestos ----------
    s3_head = s2_tot + 2
    s3_ini = s3_head + 2
    s3_tot = s3_ini + n

    L = get_column_letter

    def laterales_s1(col):
        """Bordes laterales de la sección 1 como la planilla original: líneas finas dentro de créditos
        y de gastos bancarios, gruesas en el resto."""
        if 2 <= col < c_total:
            return {"izq": "medium", "der": "thin"}
        if col == c_total:
            return {"izq": "medium", "der": None}
        return {c_imp: {"izq": "medium", "der": "thin"}, c_imp2: {"izq": "thin", "der": "medium"},
                c_exento: {"izq": "medium", "der": "thin"}, c_grav: {"izq": "thin", "der": "thin"},
                c_ivacf: {"izq": "thin", "der": "medium"}}.get(col, {})

    # Títulos
    ult = max(ultima_s1, c_saldo, 12)
    col_cuit = min(10, ult - 3)
    ws["A1"] = "='DATOS CUENTAS'!D2"
    ws["A1"].font = _font(20, True, name="Times New Roman")
    ws.cell(1, col_cuit, "=CONCATENATE(\"CUIT: \",'DATOS CUENTAS'!D3)").font = _font(10, True)
    t1 = ws.cell(1, ultima_s1, "=CONCATENATE(\"EJERCICIO ECONOMICO N° \",'DATOS CUENTAS'!J3)")
    t1.font, t1.alignment = _font(12, True, True), Alignment(horizontal="right")
    ws["A2"] = "=CONCATENATE(\"Banco \",'DATOS CUENTAS'!D4,\"     CUIT: \",'DATOS CUENTAS'!D5)"
    ws["A2"].font = _font(14, True)
    t2 = ws.cell(2, ultima_s1, "=CONCATENATE(\"Año: \",'DATOS CUENTAS'!J4)")
    t2.font, t2.alignment = _font(10, True, True), Alignment(horizontal="right")
    ws["A3"] = ("=IF('DATOS CUENTAS'!L2=1,CONCATENATE(\"Cta. Cte. N° \",'DATOS CUENTAS'!D6),"
                "IF('DATOS CUENTAS'!L2=2,CONCATENATE(\"Caja de Ahorro N° \",'DATOS CUENTAS'!D6),"
                "IF('DATOS CUENTAS'!L2=3,\"Cuenta Mercado Pago\",\"ERROR\")))")
    ws["A3"].font = _font(12, True)
    ws.cell(3, 7, "=CONCATENATE(\"Cta. en \",'DATOS CUENTAS'!D7)").font = _font(12, True)
    ws.cell(3, col_cuit, "=CONCATENATE(\"CBU: \",'DATOS CUENTAS'!D8)").font = _font(10, True)
    sa = ws.cell(3, ultima_s1 - 1, "Saldo Anterior")
    sa.font, sa.alignment, sa.border = _font(12, True), Alignment(horizontal="right"), _brd(None, None, "medium", "medium")
    sv = ws.cell(3, ultima_s1, "='DATOS CUENTAS'!J5")
    sv.font, sv.number_format, sv.border = _font(11, True), FMT_NUM, _brd("medium", "medium", "medium", "medium")
    celda_saldo_ant = f"${L(ultima_s1)}$3"
    ws["A4"] = subtitulo or None
    ws["A4"].font = _font(12, True)

    def mes_header(fila):
        c = ws.cell(fila, 1, "MES")
        ws.merge_cells(start_row=fila, start_column=1, end_row=fila + 1, end_column=1)
        c.font = _font(8, True)
        c.alignment = Alignment(horizontal="center", vertical="bottom")  # como la original: "MES" abajo
        c.border = _brd("medium", "medium", "medium", "medium")
        ws.cell(fila + 1, 1).border = _brd("medium", "medium", None, "medium")

    def ref_header(cs):
        """Encabezados de dos filas: grupo y, si corresponde, sub-columna."""
        items = []
        for g, grupo_cols in _grupos(cs):
            primera = grupo_cols[0]
            if primera.sub:
                items.append((primera.grupo, [c.sub for c in grupo_cols]))
            else:
                items.append((primera.grupo, None))
        return items

    def fila_label(fila, texto, ultima=False, total=False):
        c = ws.cell(fila, 1, texto)
        c.font = _font(10, True)
        c.alignment = Alignment(horizontal="center")
        c.border = _brd("medium", "medium", "medium" if total else "thin", "medium" if (total or ultima) else "thin")

    # ---- Sección 1
    mes_header(s1_head)
    items = ref_header(col_c)
    items += [("TOTAL", ["CREDITO"]), ("IMP LEY 25413", ["S/DEB", "S/CRED"])]
    if hay_gtos:
        items += [("GTOS BANCARIOS", ["EXENTO", "GRAV", "IVA CF"])]
    items += ref_header([imp[k] for k in perc_claves])
    _header_2_filas(ws, s1_head, 2, items)
    # Bordes de encabezado como la original: TOTAL CREDITO abierto a la derecha
    ws.cell(s1_head, c_total).border = _brd("medium", None, "medium", None)
    ws.cell(s1_head + 1, c_total).border = _brd("medium", None, None, "medium")

    for pi, p in enumerate(periodos):
        r = s1_ini + pi
        r3 = s3_ini + pi
        kw = dict(primera=pi == 0, ultima=pi == n - 1)
        fila_label(r, p.etiqueta, ultima=pi == n - 1)
        for j, c in enumerate(col_c):
            _celda_dato(ws.cell(r, 2 + j), ext(c.clave, r), **kw, **laterales_s1(2 + j))
        _celda_dato(ws.cell(r, c_total), f"=SUM(B{r}:{L(c_total - 1)}{r})" if col_c else 0, **kw,
                    **laterales_s1(c_total))
        _celda_dato(ws.cell(r, c_imp), f"=G{r3}", **kw, **laterales_s1(c_imp))     # S/DEB (sección 3)
        _celda_dato(ws.cell(r, c_imp2), f"=H{r3}", **kw, **laterales_s1(c_imp2))   # S/CRED (sección 3)
        if hay_gtos:
            _celda_dato(ws.cell(r, c_exento), ext("D_EXENTO", r), **kw, **laterales_s1(c_exento))
            _celda_dato(ws.cell(r, c_grav), f"=B{r3}+D{r3}", **kw, **laterales_s1(c_grav))
            _celda_dato(ws.cell(r, c_ivacf), f"=C{r3}+E{r3}", **kw, **laterales_s1(c_ivacf))
        for col, clave in zip(c_perc, perc_claves):
            _celda_dato(ws.cell(r, col), ext(clave, r), **kw)
    fila_label(s1_tot, "TOTALES", total=True)
    for col in range(2, ultima_s1 + 1):
        _celda_dato(ws.cell(s1_tot, col), f"=SUM({L(col)}{s1_ini}:{L(col)}{s1_tot - 1})", total=True,
                    **laterales_s1(col))

    # ---- Sección 2
    mes_header(s2_head)
    items = ref_header(col_d2) + [("TOTAL", ["DEBITOS"]), ("SALDO", ["S/BCO."])]
    _header_2_filas(ws, s2_head, 2, items)
    # TOTAL DEBITOS sin líneas laterales (como la original); SALDO recuadrado sin línea entre sus 2 filas
    ws.cell(s2_head, c_totdeb).border = _brd(None, None, "medium", None)
    ws.cell(s2_head + 1, c_totdeb).border = _brd(None, None, None, "medium")
    ws.cell(s2_head, c_saldo).border = _brd("medium", "medium", "medium", None)
    ws.cell(s2_head + 1, c_saldo).border = _brd("medium", "medium", None, "medium")
    sin_laterales = {"izq": None, "der": None}
    for pi, p in enumerate(periodos):
        r = s2_ini + pi
        r1 = s1_ini + pi
        kw = dict(primera=pi == 0, ultima=pi == n - 1)
        fila_label(r, p.etiqueta, ultima=pi == n - 1)
        for j, c in enumerate(col_d2):
            _celda_dato(ws.cell(r, 2 + j), ext(c.clave, r), **kw)
        _celda_dato(ws.cell(r, c_totdeb),
                    f"=SUM({L(c_imp)}{r1}:{L(ultima_s1)}{r1})" + (f"+SUM(B{r}:{L(c_totdeb - 1)}{r})" if col_d2 else ""),
                    **kw, **sin_laterales)
        anterior = celda_saldo_ant if pi == 0 else f"{L(c_saldo)}{r - 1}"
        _celda_dato(ws.cell(r, c_saldo), f"={anterior}+{L(c_total)}{r1}-{L(c_totdeb)}{r}",
                    bold=True, fill=FILL_SALDO, **kw)
    fila_label(s2_tot, "TOTALES", total=True)
    for col in range(2, c_totdeb + 1):
        _celda_dato(ws.cell(s2_tot, col), f"=SUM({L(col)}{s2_ini}:{L(col)}{s2_tot - 1})", total=True,
                    **(sin_laterales if col == c_totdeb else {}))
    _celda_dato(ws.cell(s2_tot, c_saldo), f"={L(c_saldo)}{s2_tot - 1}", bold=True, total=True, fill=FILL_SALDO)

    # ---- Sección 3
    mes_header(s3_head)
    _header_2_filas(ws, s3_head, 2, [("GRAV", ["21%"]), ("IVA", ["21%"]), ("GRAV", ["10,5%"]), ("IVA", ["10,5%"])], font_size=10)
    _header_2_filas(ws, s3_head, 7, [("IMP LEY 25413", ["S/DEB", "S/CRED", "33% GCIA", "GTO TOTAL"]),
                                     ("GTO", ["BCO"]), ("TOTAL", ["GTO BCO"])], font_size=10)
    ws.cell(s3_head, 7).fill = FILL_MES
    ws.cell(s3_head + 1, 10).fill = FILL_MES
    # Laterales de la sección 3 como la original: cada par GRAV/IVA recuadrado, IMP LEY 25413 con línea
    # doble entre 33% GCIA y GTO TOTAL, y GTO BCO / TOTAL GTO BCO recuadrados.
    lat3 = {2: ("medium", "thin"), 3: ("thin", "medium"), 4: ("medium", "thin"), 5: ("thin", "medium"),
            7: ("medium", "thin"), 8: ("thin", "thin"), 9: (None, "double"), 10: ("double", "medium"),
            11: ("medium", "medium"), 12: ("medium", "medium")}
    for col, (izq, der) in lat3.items():
        if col not in (11, 12):  # GTO / TOTAL: encabezado sin línea entre sus 2 filas
            ws.cell(s3_head + 1, col).border = _brd(izq, der, "thin", "medium")
        else:
            ws.cell(s3_head, col).border = _brd(None, "medium", "medium", None)
            ws.cell(s3_head + 1, col).border = _brd(None, "medium", None, "medium")
    for col in (2, 3, 4, 5):
        izq, der = lat3[col]
        ws.cell(s3_head, col).border = _brd(izq, der, "medium", None)
        ws.cell(s3_head + 1, col).border = _brd(izq, der, None, "medium")
    ws.cell(s3_head, 1).border = _brd("medium", None, "medium", None)
    ws.cell(s3_head + 1, 1).border = _brd("medium", None, None, "medium")
    for pi in range(n):
        r = s3_ini + pi
        r1 = s1_ini + pi
        kw = dict(primera=pi == 0, ultima=pi == n - 1)
        fila_label(r, f"=A{r1}", ultima=pi == n - 1)
        for col, clave in zip((2, 3, 4, 5, 7, 8), ("D_GRAV21", "D_IVA21", "D_GRAV105", "D_IVA105", "D_LEY_DEB", "D_LEY_CRED")):
            _celda_dato(ws.cell(r, col), ext(clave, r), **kw, izq=lat3[col][0], der=lat3[col][1])
        _celda_dato(ws.cell(r, 9), f"=+(G{r}+H{r})*33%", **kw, izq=lat3[9][0], der=lat3[9][1])
        _celda_dato(ws.cell(r, 10), f"=+G{r}+H{r}-I{r}", **kw, izq=lat3[10][0], der=lat3[10][1])
        _celda_dato(ws.cell(r, 11), f"=B{r}+D{r}+{ext('D_EXENTO', r)[1:]}", **kw)
        _celda_dato(ws.cell(r, 12), f"=+J{r}+K{r}", **kw)
    fila_label(s3_tot, "TOTALES", total=True)
    for col in (2, 3, 4, 5, 7, 8, 9, 10, 11, 12):
        _celda_dato(ws.cell(s3_tot, col), f"=SUM({L(col)}{s3_ini}:{L(col)}{s3_tot - 1})", total=True,
                    izq=lat3[col][0], der=lat3[col][1])

    # Formato condicional de la planilla original: celdas en 0 -> fondo rosa claro, número violeta.
    # En la original es el color de tema "acento 6" (C9211E, tema LibreOffice) aclarado 80% = F8CFCE; se usa el
    # RGB explícito porque el tema por defecto de openpyxl/Office tiene otro acento 6 (verde).
    regla_cero = CellIsRule(operator="equal", formula=["0"], font=Font(name="Arial", color="800080"),
                            fill=PatternFill(start_color="F8CFCE", end_color="F8CFCE", fill_type="solid"))
    rangos = [f"B{s1_head}:{L(c_total - 1)}{s1_tot}", f"{L(c_imp)}{s1_ini}:{L(ultima_s1)}{s1_tot}",
              f"B{s2_head}:{L(c_totdeb - 1)}{s2_tot}"]
    ws.conditional_formatting.add(" ".join(rangos), regla_cero)
    ws.freeze_panes = "B1"

    # Dimensiones e impresión
    # Anchos de la planilla original (A..V); el resto, un ancho intermedio. Si el número más grande que va a
    # mostrar una columna (total anual) no entra, se ensancha lo justo para que no aparezca "#####".
    anchos = [14.75, 11.75, 12.25, 11.38, 16.88, 14.88, 12.25, 11.75, 13.25, 11.75, 14.25, 12.25, 14.25, 12.63,
              15.13, 16.75, 13.75, 16.13, 14.75, 12.63, 14.13, 12.88]
    T = totales or {}
    tot_cred = sum(T.get(c.clave, 0) for c in col_c)
    tot_deb = sum(v for k, v in T.items() if k.startswith("D_"))
    mayor = defaultdict(float)
    for col, v in ([(2 + j, T.get(c.clave, 0)) for j, c in enumerate(col_c)] +
                   [(2 + j, T.get(c.clave, 0)) for j, c in enumerate(col_d2)] +
                   [(c_total, tot_cred), (c_totdeb, tot_deb), (c_saldo, max(tot_cred, tot_deb)),
                    (c_imp, T.get("D_LEY_DEB", 0)), (c_imp2, T.get("D_LEY_CRED", 0))] +
                   ([(c_exento, T.get("D_EXENTO", 0)), (c_grav, T.get("D_GRAV21", 0) + T.get("D_GRAV105", 0)),
                     (c_ivacf, T.get("D_IVA21", 0) + T.get("D_IVA105", 0))] if hay_gtos else []) +
                   [(col, T.get(k, 0)) for col, k in zip(c_perc, perc_claves)] +
                   [(col, T.get(k, 0)) for col, k in zip((2, 3, 4, 5, 7, 8), ("D_GRAV21", "D_IVA21", "D_GRAV105",
                                                                             "D_IVA105", "D_LEY_DEB", "D_LEY_CRED"))] +
                   [(col, T.get("D_LEY_DEB", 0) + T.get("D_LEY_CRED", 0) + T.get("D_GRAV21", 0) + T.get("D_EXENTO", 0))
                    for col in (9, 10, 11, 12)]):
        mayor[col] = max(mayor[col], abs(v))
    # Que ninguna palabra de los encabezados de una sola columna se corte (ej. "COMPENSATORIOS")
    multi = {(r, c) for rng in ws.merged_cells.ranges if rng.max_col > rng.min_col
             for r in range(rng.min_row, rng.max_row + 1) for c in range(rng.min_col, rng.max_col + 1)}
    palabra = defaultdict(int)
    for r in (s1_head, s1_head + 1, s2_head, s2_head + 1):
        for col in range(2, ult + 1):
            v = ws.cell(r, col).value
            if isinstance(v, str) and not v.startswith("=") and (r, col) not in multi:
                palabra[col] = max([palabra[col]] + [len(w) for w in v.split()])
    for col in range(1, ult + 1):
        base = anchos[col - 1] if col <= len(anchos) else 14
        necesario = len(f"{mayor[col]:,.2f}") * 1.05 + 3 if mayor[col] else 0
        por_texto = palabra[col] * 1.05 + 2 if palabra[col] else 0  # Arial 8 negrita
        ws.column_dimensions[L(col)].width = round(max(base, necesario, por_texto), 2)
    for r, h in {1: 25.5, 2: 18.75, 3: 16.5, 4: 16.5, s1_head: 21, s1_head + 1: 24,
                 s2_head: 21, s2_head + 1: 24, s3_head + 1: 15}.items():
        ws.row_dimensions[r].height = h
    ws.page_setup.orientation = "landscape"
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.print_area = f"A1:{L(ult)}{s3_tot}"
