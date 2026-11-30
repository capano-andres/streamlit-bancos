"""
Resumen anual / multi-período Galicia.

Toma N Excel mensuales generados por la app (hoja "Reporte Galicia"),
clasifica cada movimiento en columnas contables y genera la planilla
anual con las hojas DATOS CUENTAS, EXTRACTO y resumen (año),
respetando el formato de la planilla manual del estudio.

Este módulo no depende de Streamlit (la UI está en galicia_anual_app.py).
"""
import io
import re
import unicodedata
from collections import OrderedDict, defaultdict
from dataclasses import dataclass, field
from datetime import date, datetime

from openpyxl import Workbook, load_workbook
from openpyxl.comments import Comment
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.properties import PageSetupProperties

MESES = ["ENERO", "FEBRERO", "MARZO", "ABRIL", "MAYO", "JUNIO", "JULIO",
         "AGOSTO", "SEPTIEMBRE", "OCTUBRE", "NOVIEMBRE", "DICIEMBRE"]

UMBRAL_TERCEROS = 1_000_000  # transferencias a terceros: columna propia si superan este total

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
# CVU (billeteras): prefijo 0000003 = Mercado Pago; resto = billetera genérica
BANCOS_FIJOS_PROPIA = ["SANTANDER", "BBVA", "MERCADO PAGO", "GALICIA"]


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


@dataclass
class Columna:
    clave: str
    lado: str
    grupo: str
    sub: str = None
    seccion: int = 2  # 1 = créditos/impuestos (sección 1 del resumen), 2 = débitos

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
    Columna("C_PROPIA", "C", "TRANSFERENCIA PROPIA", None, 1),
    Columna("C_RESCATE", "C", "RESCATE FCI", None, 1),
    Columna("C_PROMO", "C", "PROMOCIONES", None, 1),
    Columna("C_INTERESES", "C", "INTERESES", None, 1),
    Columna("C_DEV_LEY", "C", "DEVOLUCIONES", "IMP LEY 25413", 1),
    Columna("C_DEV_COM", "C", "DEVOLUCIONES", "COMISION RESUMEN ELECT.", 1),
    Columna("C_DEV_INT", "C", "DEVOLUCIONES", "INT. COMPENSATORIOS", 1),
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
    Columna("D_CH_RECH", "D", "CHEQUES RECHAZADOS", None),
    Columna("D_VISA", "D", "PAGO TARJETA VISA", None),
    Columna("D_MASTER", "D", "PAGO TARJETA MASTER", None),
    Columna("D_COMPRA_DEB", "D", "COMPRA T. DEBITO", None),
]


# ---------------------------------------------------------------------------
# Utilidades de texto
# ---------------------------------------------------------------------------

def normalizar(texto):
    """Mayúsculas, sin acentos, espacios simples."""
    if texto is None:
        return ""
    t = unicodedata.normalize("NFKD", str(texto))
    t = "".join(c for c in t if not unicodedata.combining(c))
    return re.sub(r"\s+", " ", t.upper()).strip()


def concepto_de(descripcion):
    """Descripción normalizada sin palabras con dígitos (agrupa conceptos iguales)."""
    palabras = [w for w in normalizar(descripcion).split(" ") if not re.search(r"\d", w)]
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
    "TRANSFERENCIA DE CUENTA PROPIA",
    "TRANSF. CTAS PROPIAS",
]
PALABRAS_RUIDO = {"VARIOS", "FACTURA", "FACTURAS", "EXPENSAS", "CU", "NO"}


def banco_por_cbu(cbu, texto=""):
    if cbu:
        if cbu.startswith("0000003"):
            return "MERCADO PAGO"
        if cbu.startswith("000"):
            return "BILLETERA VIRTUAL"
        return BANCOS_CBU.get(cbu[:3], f"BANCO {cbu[:3]}")
    if "MERCADO LIBRE" in texto or "MERCADO PAGO" in texto:
        return "MERCADO PAGO"
    if "BANCO DE GALICIA" in texto or "TRANSF.PROPIAS" in texto:
        return "GALICIA"
    return ""


def extraer_contraparte(descripcion):
    d = normalizar(descripcion)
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
    nombre = re.sub(r"^(CU|NO)\s+", "", nombre)
    nombre = re.sub(r"[/,]", " ", nombre)
    nombre = " ".join(w for w in nombre.split() if w not in PALABRAS_RUIDO).strip()
    if not cuit and not nombre:
        return None
    return Contraparte(cuit=cuit, nombre=nombre, cbu=cbu, banco=banco_por_cbu(cbu, d))


def _coincide_nombre(nombre_buscado, descripcion_norm):
    """Todas las palabras del nombre deben aparecer (admite nombres truncados por el banco)."""
    tokens_b = [t for t in normalizar(nombre_buscado).replace(",", " ").replace("/", " ").split() if t]
    if not tokens_b:
        return False
    tokens_d = re.sub(r"[/,]", " ", descripcion_norm).split()
    for t in tokens_b:
        ok = False
        for w in tokens_d:
            if w == t or (len(w) >= 4 and t.startswith(w)) or (len(t) >= 4 and w.startswith(t)):
                ok = True
                break
        if not ok:
            return False
    return True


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


def _parse_fecha(s):
    s = str(s).strip()
    for fmt in ("%d/%m/%y", "%d/%m/%Y"):
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            pass
    return None


def leer_excel_mensual(nombre_archivo, contenido):
    """Lee un Excel generado por galicia.py. Devuelve Periodo o lanza ValueError."""
    try:
        wb = load_workbook(io.BytesIO(contenido), data_only=False)
    except Exception as e:
        raise ValueError(f"{nombre_archivo}: no se pudo abrir el Excel ({e})")
    if "Reporte Galicia" not in wb.sheetnames:
        raise ValueError(f"{nombre_archivo}: no tiene la hoja 'Reporte Galicia' (¿es un Excel generado por la app para Galicia?)")
    ws = wb["Reporte Galicia"]

    saldo_ini = saldo_fin = None
    titular, periodo_txt = "", ""
    fila_header = None
    for r in range(1, min(ws.max_row, 30) + 1):
        a = normalizar(ws.cell(r, 1).value)
        d = normalizar(ws.cell(r, 4).value)
        if a == "SALDO INICIAL":
            saldo_ini = _a_float(ws.cell(r, 2).value)
        elif a == "SALDO FINAL":
            saldo_fin = _a_float(ws.cell(r, 2).value)
        if d == "TITULAR":
            titular = str(ws.cell(r, 5).value or "").strip()
        elif d == "PERIODO":
            periodo_txt = str(ws.cell(r, 5).value or "")
        if a == "FECHA" and fila_header is None:
            fila_header = r
    if saldo_ini is None or saldo_fin is None or fila_header is None:
        raise ValueError(f"{nombre_archivo}: no se encontraron SALDO INICIAL / SALDO FINAL / encabezados de movimientos")

    def leer_lado(col_fecha):
        movs = []
        for r in range(fila_header + 1, ws.max_row + 1):
            f = ws.cell(r, col_fecha).value
            fn = normalizar(f)
            if fn.startswith("TOTAL") or fn.startswith("SIN MOVIMIENTOS"):
                break
            if f is None:
                continue
            desc = ws.cell(r, col_fecha + 1).value
            imp = ws.cell(r, col_fecha + 2).value
            if isinstance(imp, str) and imp.startswith("="):
                continue
            movs.append((str(f).strip(), str(desc or "").strip(), round(_a_float(imp), 2)))
        return movs

    creditos = leer_lado(1)
    debitos = leer_lado(5)

    fechas = re.findall(r"\d{2}/\d{2}/\d{4}", periodo_txt)
    fechas = [datetime.strptime(x, "%d/%m/%Y").date() for x in fechas]
    if len(fechas) >= 2:
        desde, hasta = min(fechas), max(fechas)
    else:
        fm = [_parse_fecha(m[0]) for m in creditos + debitos]
        fm = [x for x in fm if x]
        if not fm:
            raise ValueError(f"{nombre_archivo}: no se pudo determinar el período")
        desde, hasta = min(fm), max(fm)

    return Periodo(archivo=nombre_archivo, titular=titular, desde=desde, hasta=hasta,
                   saldo_inicial=round(saldo_ini, 2), saldo_final=round(saldo_fin, 2),
                   creditos=creditos, debitos=debitos)


def preparar_periodos(periodos):
    """Ordena por fecha de cierre, asigna etiquetas y devuelve (periodos, advertencias)."""
    periodos = sorted(periodos, key=lambda p: (p.hasta, p.desde))
    advertencias = []
    multi_anio = len({p.hasta.year for p in periodos}) > 1
    for p in periodos:
        p.etiqueta = MESES[p.hasta.month - 1] + (f" {p.hasta.year}" if multi_anio else "")
        if abs(p.control) > 0.01:
            advertencias.append(f"{p.etiqueta} ({p.archivo}): el control de saldos no cierra (diferencia {p.control:,.2f}).")
    etiquetas = [p.etiqueta for p in periodos]
    for e in sorted(set(etiquetas)):
        if etiquetas.count(e) > 1:
            advertencias.append(f"Hay {etiquetas.count(e)} resúmenes que cierran en {e}: revisá si hay archivos duplicados.")
    for a, b in zip(periodos, periodos[1:]):
        if abs(a.saldo_final - b.saldo_inicial) > 0.01:
            advertencias.append(
                f"Saldo final de {a.etiqueta} ({a.saldo_final:,.2f}) ≠ saldo inicial de {b.etiqueta} ({b.saldo_inicial:,.2f}): "
                "puede faltar un resumen intermedio.")
        if b.desde < a.hasta:
            advertencias.append(f"Los períodos {a.etiqueta} y {b.etiqueta} se superponen.")
    titulares = {normalizar(p.titular) for p in periodos if p.titular}
    if len(titulares) > 1:
        advertencias.append("Los archivos tienen titulares distintos: " + ", ".join(sorted(titulares)))
    return periodos, advertencias


# ---------------------------------------------------------------------------
# 2. Clasificación
# ---------------------------------------------------------------------------

REGLAS_CREDITO = [
    (r"INTERESES COMPENSATORIOS", "C_DEV_INT"),
    (r"DEV.*LEY ?25413|DEV\.? ?IMP", "C_DEV_LEY"),
    (r"DEV\.? ?COM|DEVOLUCION (DE )?COMISION", "C_DEV_COM"),
    (r"DEP\.? ?EFVO|DEPOSITO (EN )?EFECTIVO|DEP\.? EFECTIVO", "C_EFECT"),
    (r"G\.? ?DE CHEQUE|DEPOSITO DE CHEQUE|DEP\.? CHEQUE|CHEQUE DEPOSITADO", "C_CHEQUES"),
    (r"^CREDITO TRANSFERENCIA COELSA", "C_COELSA"),
    (r"^TRANSFERENCIA DE TERCEROS", "C_TERCEROS"),
    (r"CUENTA PROPIA|CTAS PROPIAS|TRANSF\.? ?PROPIAS", "C_PROPIA"),
    (r"RESCATE (FIMA|FCI|FONDO)", "C_RESCATE"),
    (r"PROMOCION|REINTEGRO", "C_PROMO"),
    (r"INTERES", "C_INTERESES"),
]

REGLAS_DEBITO = [
    (r"IMP\.? ?DEB|DEB\.? ?LEY ?25413", "D_LEY_DEB"),
    (r"IMP\.? ?CRE|CRED\.? ?LEY ?25413", "D_LEY_CRED"),
    (r"SIRCREB", "D_SIRCREB"),
    (r"PERC.*(IIBB|ING\.? ?BRUTOS)|(IIBB|ING\.? ?BRUTOS).*PERC", "D_PERC_IIBB"),
    (r"PERC.*IVA|IVA.*PERC|RG ?2408", "D_PERC_IVA"),
    (r"^IVA\b", "IVA"),  # se resuelve 21% / 10,5% según la comisión previa
    (r"^COM\.|^COMISION|MANTENIMIENTO|GASTOS? (DE )?MANT", "COMISION"),
    (r"\bAFIP\b|\bARCA\b|\bVEP\b", "D_AFIP"),
    (r"SUSCRIPCION (FIMA|FCI|FONDO)", "D_SUSC"),
    (r"RECHAZO CH|CHEQUE RECHAZADO|CH\.? RECHAZADO", "D_CH_RECH"),
    (r"PAGO (TARJETA )?VISA", "D_VISA"),
    (r"PAGO (TARJETA )?MASTER", "D_MASTER"),
    (r"COMPRA (CON TARJETA DE )?DEBITO|COMPRA T\.? ?DEB", "D_COMPRA_DEB"),
    (r"CTAS PROPIAS|CUENTA PROPIA|TRANSF\.? ?PROPIAS", "PROPIA"),
    (r"^TRANSFERENCIA A TERCEROS", "TERCEROS"),
]


def detectar_cuit_titular(periodos):
    """CUIT más frecuente en transferencias entre cuentas propias."""
    cuenta = defaultdict(int)
    for p in periodos:
        for _, desc, _ in p.creditos + p.debitos:
            d = normalizar(desc)
            if re.search(r"CUENTA PROPIA|CTAS PROPIAS", d):
                m = RE_CUIT.search(d)
                if m:
                    cuenta[m.group(1)] += 1
    return max(cuenta, key=cuenta.get) if cuenta else ""


def _identificado(mov, identificados):
    """Devuelve el identificado (dict) que coincide con el movimiento, o None."""
    d = normalizar(mov.descripcion)
    digitos = re.sub(r"\D", "", d)
    for ident in identificados:
        cuit = re.sub(r"\D", "", str(ident.get("CUIT") or ""))
        nombre = str(ident.get("Nombre") or "").strip()
        if cuit and len(cuit) >= 8 and cuit in digitos:
            return ident
        if nombre and _coincide_nombre(nombre, d):
            return ident
    return None


def _columna_identificado(ident):
    col = normalizar(ident.get("Columna") or ident.get("Nombre") or ident.get("CUIT") or "")
    return col or "IDENTIFICADO"


def clasificar(periodos, identificados=None, asignaciones=None, cuit_titular="", umbral=UMBRAL_TERCEROS):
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
                _clasificar_auto(mov, cuit_titular, ultima_comision)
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
            if totales[m.sugerida] > umbral:
                m.sugerida = "D_TER:" + m.contraparte.display
            else:
                m.sugerida = "D_OTROS"
        m.columna = m.sugerida

    # Contrapartes identificadas por el usuario (pisan reglas automáticas)
    for m in movimientos:
        ident = _identificado(m, identificados)
        if not ident:
            continue
        tipo = normalizar(ident.get("Tipo") or "")
        if tipo == "PROPIA":
            if m.lado == "C":
                m.columna = "C_PROPIA"
            else:
                banco = m.contraparte.banco if m.contraparte and m.contraparte.banco else "GALICIA"
                m.columna = "D_PROPIA:" + banco
        else:
            nombre_col = _columna_identificado(ident)
            m.columna = ("C_ID:" if m.lado == "C" else "D_TER:") + nombre_col
        m.origen = "identificado"

    # Asignaciones manuales (máxima prioridad)
    for m in movimientos:
        destino = asignaciones.get(f"id:{m.id}") or asignaciones.get(f"concepto:{m.lado}:{m.concepto}")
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

    columnas = construir_columnas(movimientos)
    return movimientos, columnas


def _clasificar_auto(mov, cuit_titular, ultima_comision):
    d = normalizar(mov.descripcion)
    if mov.lado == "C":
        for patron, clave in REGLAS_CREDITO:
            if re.search(patron, d):
                if clave == "C_TERCEROS" and cuit_titular and mov.contraparte and mov.contraparte.cuit == cuit_titular:
                    clave = "C_PROPIA"
                mov.sugerida = clave
                return
        mov.sugerida = "C_EXTRA:" + nombre_columna_concepto(mov.descripcion)
        mov.dudoso, mov.motivo = True, "Crédito sin regla: se crea columna propia"
        return

    for patron, clave in REGLAS_DEBITO:
        if not re.search(patron, d):
            continue
        if clave == "IVA":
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
        if clave == "PROPIA":
            banco = mov.contraparte.banco if mov.contraparte and mov.contraparte.banco else "GALICIA"
            mov.sugerida = "D_PROPIA:" + banco
            return
        if clave == "TERCEROS":
            if "HABERES" in d:
                mov.sugerida = "D_HABERES"
                return
            cp = mov.contraparte
            if cp and cuit_titular and cp.cuit == cuit_titular:
                mov.sugerida = "D_PROPIA:" + (cp.banco or "GALICIA")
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


def construir_columnas(movimientos):
    """Arma la lista ordenada de columnas según los movimientos clasificados."""
    usadas = OrderedDict()
    totales = defaultdict(float)
    for m in movimientos:
        usadas.setdefault(m.columna, True)
        totales[m.columna] += m.importe

    cols = list(COLS_CREDITO_BASE)
    for k in usadas:
        if k.startswith("C_ID:"):
            cols.append(Columna(k, "C", k[5:], None, 1))
    for k in usadas:
        if k.startswith("C_EXTRA:"):
            cols.append(Columna(k, "C", k[8:], None, 1))
    cols += COLS_IMPUESTOS
    cols.append(COL_SUSC)
    bancos = list(BANCOS_FIJOS_PROPIA)
    for k in usadas:
        if k.startswith("D_PROPIA:") and k[9:] not in bancos:
            bancos.append(k[9:])
    cols += [Columna("D_PROPIA:" + b, "D", "TRANSFERENCIA PROPIA", b) for b in bancos]
    terceros = [k for k in usadas if k.startswith("D_TER:")]
    terceros.sort(key=lambda k: -totales[k])
    cols += [Columna(k, "D", "TRANSFERENCIAS A TERCEROS", k[6:]) for k in terceros]
    cols += [COL_HABERES, COL_OTROS]
    cols += COLS_DEBITO_FINAL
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


def _celda_dato(c, valor, fmt=FMT_CONT, bold=False, primera=False, ultima=False, total=False, fill=None):
    c.value = valor
    c.number_format = fmt
    c.font = _font(10, bold)
    t = "medium" if (primera or total) else "thin"
    b = "medium" if (ultima or total) else "thin"
    c.border = _brd("medium", "medium", t, b)
    if fill:
        c.fill = fill


def generar_excel_anual(periodos, movimientos, columnas, datos_cuenta, incluir_detalle=True):
    """
    datos_cuenta: dict con sociedad, cuit, ejercicio_nro, fecha_cierre (date|None), tipo_cuenta (1/2/3),
                  nro_cuenta, moneda, cbu, saldo_anterior
    Devuelve bytes del xlsx.
    """
    wb = Workbook()
    ws_datos = wb.active
    ws_datos.title = "DATOS CUENTAS"
    ws_ext = wb.create_sheet("EXTRACTO")
    anios = sorted({p.hasta.year for p in periodos})
    nombre_resumen = str(anios[0]) if len(anios) == 1 else f"{anios[0]}-{anios[-1]}"
    ws_res = wb.create_sheet(nombre_resumen)

    _hoja_datos(ws_datos, datos_cuenta, anios[-1])
    letra, filas_tot = _hoja_extracto(ws_ext, periodos, movimientos, columnas, incluir_detalle)
    _hoja_resumen(ws_res, periodos, columnas, letra, filas_tot)

    wb.active = 2
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


def _hoja_datos(ws, dc, anio):
    etiqueta = dict(font=_font(12, True), fill=FILL_MES, alignment=Alignment(horizontal="right"))

    def lbl(coord, texto):
        c = ws[coord]
        c.value = texto
        c.font, c.fill, c.alignment = etiqueta["font"], etiqueta["fill"], etiqueta["alignment"]

    def val(coord, v, fmt=None, merge=None, align=None):
        c = ws[coord]
        c.value = v
        c.font = _font(12)
        if fmt:
            c.number_format = fmt
        if align:
            c.alignment = Alignment(horizontal=align)
        if merge:
            ws.merge_cells(merge)

    lbl("C2", "Sociedad:"); val("D2", dc.get("sociedad") or None, merge="D2:F2")
    lbl("C3", "CUIT:"); val("D3", dc.get("cuit") or None, merge="D3:E3")
    lbl("C4", "Banco:"); val("D4", "GALICIA", merge="D4:F4")
    lbl("C5", "CUIT:"); val("D5", "30-50000173-5", merge="D5:E5")
    val("D6", dc.get("nro_cuenta") or None, merge="D6:E6", align="left")
    lbl("C7", "Cuenta en:"); val("D7", dc.get("moneda") or "$")
    lbl("C8", "C.B.U."); val("D8", dc.get("cbu") or None, fmt="@", merge="D8:F8")

    lbl("I2", "Ejercicio Ec Finalizado:"); val("J2", dc.get("fecha_cierre"), fmt="dd/mm/yyyy")
    ws["L2"] = int(dc.get("tipo_cuenta") or 2)
    ws["L2"].fill = FILL_MES
    ws["L2"].font = _font(10)
    lbl("I3", "Ejercicio Economico N°:"); val("J3", dc.get("ejercicio_nro") or None)
    lbl("I4", "Año:"); val("J4", anio)
    lbl("I5", "Saldo anterior:"); val("J5", dc.get("saldo_anterior") or 0, fmt=FMT_PESOS)

    # Bloque auxiliar N.G. / I.V.A. (igual a la planilla original)
    b = _font(10, True)
    for coord, v, fmt in [("B11", "N.G.", FMT_NUM), ("C11", 21, "0"), ("D11", 19, "0"), ("E11", 10.5, "General"),
                          ("F11", 9.5, "General"), ("H11", "SUMAS", FMT_NUM), ("J11", "RESTAS", FMT_NUM),
                          ("B17", "I.V.A.", FMT_NUM), ("C17", "NG 21", FMT_NUM), ("D17", "NG 19", FMT_NUM),
                          ("E17", "NG 10,5", "General"), ("F17", "NG 9,5", "General")]:
        ws[coord] = v
        ws[coord].font = b
        ws[coord].number_format = fmt
        ws[coord].alignment = Alignment(horizontal="center")
    for r in (12, 13, 14):
        for col, k in zip("CDEF", ("0.21", "0.19", "0.105", "0.095")):
            ws[f"{col}{r}"] = f"=B{r}*{k}"
            ws[f"{col}{r}"].number_format = FMT_NUM
        ws[f"I{r}"] = "+ >"
    for r in (15, 16, 17):
        ws[f"I{r}"] = "- >"
    for r in range(12, 18):
        ws[f"I{r}"].alignment = Alignment(horizontal="right")
        ws[f"I{r}"].number_format = "@"
    for r in (18, 19, 20):
        for col, k in zip("CDEF", ("0.21", "0.19", "0.105", "0.095")):
            ws[f"{col}{r}"] = f"=B{r}/{k}"
            ws[f"{col}{r}"].number_format = FMT_NUM
    ws["J18"] = "=+J12+J13+J14-J15-J16-J17"
    ws["J18"].number_format = FMT_NUM

    # Marco gris de la planilla original (celdas pintadas alrededor de los datos)
    for coord in ("A2 B2 C2 G2 I2 L2 A3 B3 C3 F3 G3 H3 I3 A4 B4 C4 G4 H4 I4 A5 B5 C5 F5 G5 H5 I5 "
                  "A6 B6 C6 F6 G6 A7 B7 C7 E7 F7 G7 C8 G8 H8 I8 J8 H9 I9 J9").split():
        ws[coord].fill = FILL_MES

    for col, w in {"A": 4.57, "B": 11.57, "C": 12, "D": 14, "E": 14, "F": 14, "G": 9.57,
                   "H": 11.57, "I": 26, "J": 16, "K": 11.43, "L": 11.43, "M": 11.43}.items():
        ws.column_dimensions[col].width = w
    for r in range(2, 9):
        ws.row_dimensions[r].height = 15.75


def _hoja_extracto(ws, periodos, movimientos, columnas, incluir_detalle):
    letra = {c.clave: get_column_letter(i + 2) for i, c in enumerate(columnas)}
    ncols = len(columnas) + 1

    # Encabezado
    a1 = ws.cell(1, 1, "MES")
    ws.merge_cells("A1:A2")
    a1.font = _font(8, True)
    a1.alignment = Alignment(horizontal="center", vertical="center")
    a1.border = _brd("medium", "medium", "medium", "medium")
    ws.cell(2, 1).border = _brd("medium", "medium", None, "medium")
    items = [(g, [c.sub for c in cs] if cs[0].sub else None) for g, cs in _grupos(columnas)]
    _header_2_filas(ws, 1, 2, items)
    ws.row_dimensions[1].height = 25.5
    ws.row_dimensions[2].height = 33
    ws.freeze_panes = "B3"

    por_periodo = defaultdict(lambda: defaultdict(list))
    for m in movimientos:
        por_periodo[m.periodo_idx][m.columna].append(m)

    filas_tot = []
    fila = 3
    for pi, p in enumerate(periodos):
        # Fila de mes
        for col in range(1, ncols + 1):
            c = ws.cell(fila, col, p.etiqueta)
            c.font = _font(10, True)
            c.fill = FILL_MES
        datos = por_periodo[pi]
        n = max([len(v) for v in datos.values()] + [1])
        ini = fila + 1
        for c in columnas:
            movs = datos.get(c.clave, [])
            col = columnas.index(c) + 2
            for j, m in enumerate(movs):
                cell = ws.cell(ini + j, col, m.importe)
                cell.number_format = FMT_NUM
                cell.font = _font(10)
                if incluir_detalle:
                    com = Comment(f"{m.fecha} - {m.descripcion}", "Resumen anual")
                    com.width, com.height = 320, 60
                    cell.comment = com
        fin = ini + n  # una fila en blanco antes de TOTALES
        tot = fin + 1
        ws.cell(tot, 1, "TOTALES")
        for col in range(1, ncols + 1):
            c = ws.cell(tot, col)
            c.font = _font(10, True)
            c.fill = FILL_TOT
            if col == 1:
                c.alignment = Alignment(horizontal="center")
            else:
                L = get_column_letter(col)
                c.value = f"=SUM({L}{ini}:{L}{fin})"
                c.number_format = FMT_NUM
        filas_tot.append(tot)
        fila = tot + 3

    ws.column_dimensions["A"].width = 13
    for i, c in enumerate(columnas):
        texto = c.sub or c.grupo
        ws.column_dimensions[get_column_letter(i + 2)].width = max(16, min(24, len(texto) * 0.95 + 3))
    ws.sheet_view.zoomScale = 70
    return letra, filas_tot


def _hoja_resumen(ws, periodos, columnas, letra, filas_tot):
    n = len(periodos)
    col_c = [c for c in columnas if c.seccion == 1 and c.lado == "C"]
    col_d2 = [c for c in columnas if c.seccion == 2]
    imp = {c.clave: c for c in COLS_IMPUESTOS}

    def ext(clave, pi):
        return f"=EXTRACTO!{letra[clave]}{filas_tot[pi]}"

    # ---------- Sección 1: créditos + impuestos ----------
    s1_head = 5
    s1_ini = s1_head + 2
    s1_tot = s1_ini + n
    nc = len(col_c)
    c_total = 2 + nc            # TOTAL CREDITO
    c_imp = c_total + 1         # IMP LEY 25413
    c_exento, c_grav, c_ivacf = c_imp + 1, c_imp + 2, c_imp + 3
    c_perc = [c_imp + 4, c_imp + 5, c_imp + 6, c_imp + 7]  # PERCEP IVA, PERC IIBB, SIRCREB, AFIP
    ultima_s1 = c_perc[-1]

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

    def mes_header(fila):
        c = ws.cell(fila, 1, "MES")
        ws.merge_cells(start_row=fila, start_column=1, end_row=fila + 1, end_column=1)
        c.font = _font(8, True)
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = _brd("medium", "medium", "medium", "medium")
        ws.cell(fila + 1, 1).border = _brd("medium", "medium", None, "medium")

    def ref_header(cs):
        """Encabezados que referencian a EXTRACTO (como la planilla original)."""
        items = []
        for g, grupo_cols in _grupos(cs):
            primera = grupo_cols[0]
            texto = f"=+EXTRACTO!{letra[primera.clave]}1"
            if primera.sub:
                items.append((texto, [f"=+EXTRACTO!{letra[c.clave]}2" for c in grupo_cols]))
            else:
                items.append((texto, None))
        return items

    def fila_label(fila, texto, ultima=False, total=False):
        c = ws.cell(fila, 1, texto)
        c.font = _font(10, True)
        c.alignment = Alignment(horizontal="center")
        c.border = _brd("medium", "medium", "medium" if total else "thin", "medium" if (total or ultima) else "thin")

    # ---- Sección 1
    mes_header(s1_head)
    items = ref_header(col_c)
    items += [("TOTAL", ["CREDITO"]), ("IMP", ["LEY 25413"]), ("GTOS BANCARIOS", ["EXENTO", "GRAV", "IVA CF"])]
    items += ref_header([imp["D_PERC_IVA"], imp["D_PERC_IIBB"], imp["D_SIRCREB"], imp["D_AFIP"]])
    _header_2_filas(ws, s1_head, 2, items)

    for pi, p in enumerate(periodos):
        r = s1_ini + pi
        r3 = s3_ini + pi
        kw = dict(primera=pi == 0, ultima=pi == n - 1)
        fila_label(r, p.etiqueta, ultima=pi == n - 1)
        for j, c in enumerate(col_c):
            _celda_dato(ws.cell(r, 2 + j), ext(c.clave, pi), **kw)
        _celda_dato(ws.cell(r, c_total), f"=SUM(B{r}:{L(c_total - 1)}{r})", **kw)
        _celda_dato(ws.cell(r, c_imp), f"=SUM(G{r3}:H{r3})", **kw)
        _celda_dato(ws.cell(r, c_exento), ext("D_EXENTO", pi), **kw)
        _celda_dato(ws.cell(r, c_grav), f"=B{r3}+D{r3}", **kw)
        _celda_dato(ws.cell(r, c_ivacf), f"=C{r3}+E{r3}", **kw)
        for col, clave in zip(c_perc, ("D_PERC_IVA", "D_PERC_IIBB", "D_SIRCREB", "D_AFIP")):
            _celda_dato(ws.cell(r, col), ext(clave, pi), **kw)
    fila_label(s1_tot, "TOTALES", total=True)
    for col in range(2, ultima_s1 + 1):
        _celda_dato(ws.cell(s1_tot, col), f"=SUM({L(col)}{s1_ini}:{L(col)}{s1_tot - 1})", total=True)

    # ---- Sección 2
    mes_header(s2_head)
    items = ref_header(col_d2) + [("TOTAL", ["DEBITOS"]), ("SALDO", ["S/BCO."])]
    _header_2_filas(ws, s2_head, 2, items)
    for pi, p in enumerate(periodos):
        r = s2_ini + pi
        r1 = s1_ini + pi
        kw = dict(primera=pi == 0, ultima=pi == n - 1)
        fila_label(r, p.etiqueta, ultima=pi == n - 1)
        for j, c in enumerate(col_d2):
            _celda_dato(ws.cell(r, 2 + j), ext(c.clave, pi), **kw)
        _celda_dato(ws.cell(r, c_totdeb),
                    f"=SUM({L(c_imp)}{r1}:{L(ultima_s1)}{r1})+SUM(B{r}:{L(c_totdeb - 1)}{r})", **kw)
        anterior = celda_saldo_ant if pi == 0 else f"{L(c_saldo)}{r - 1}"
        _celda_dato(ws.cell(r, c_saldo), f"={anterior}+{L(c_total)}{r1}-{L(c_totdeb)}{r}",
                    bold=True, fill=FILL_SALDO, **kw)
    fila_label(s2_tot, "TOTALES", total=True)
    for col in range(2, c_totdeb + 1):
        _celda_dato(ws.cell(s2_tot, col), f"=SUM({L(col)}{s2_ini}:{L(col)}{s2_tot - 1})", total=True)
    _celda_dato(ws.cell(s2_tot, c_saldo), f"={L(c_saldo)}{s2_tot - 1}", bold=True, total=True, fill=FILL_SALDO)

    # ---- Sección 3
    mes_header(s3_head)
    _header_2_filas(ws, s3_head, 2, [("GRAV", ["21%"]), ("IVA", ["21%"]), ("GRAV", ["10,5%"]), ("IVA", ["10,5%"])], font_size=10)
    _header_2_filas(ws, s3_head, 7, [("IMP LEY 25413", ["S/DEB", "S/CRED", "33% GCIA", "GTO TOTAL"]),
                                     ("GTO", ["BCO"]), ("TOTAL", ["GTO BCO"])], font_size=10)
    ws.cell(s3_head, 7).fill = FILL_MES
    ws.cell(s3_head + 1, 10).fill = FILL_MES
    for pi in range(n):
        r = s3_ini + pi
        r1 = s1_ini + pi
        kw = dict(primera=pi == 0, ultima=pi == n - 1)
        fila_label(r, f"=A{r1}", ultima=pi == n - 1)
        for col, clave in zip((2, 3, 4, 5, 7, 8), ("D_GRAV21", "D_IVA21", "D_GRAV105", "D_IVA105", "D_LEY_DEB", "D_LEY_CRED")):
            _celda_dato(ws.cell(r, col), ext(clave, pi), **kw)
        _celda_dato(ws.cell(r, 9), f"=+(G{r}+H{r})*33%", **kw)
        _celda_dato(ws.cell(r, 10), f"=+G{r}+H{r}-I{r}", **kw)
        _celda_dato(ws.cell(r, 11), f"=SUM({L(c_exento)}{r1}:{L(c_grav)}{r1})", **kw)
        _celda_dato(ws.cell(r, 12), f"=+J{r}+K{r}", **kw)
    fila_label(s3_tot, "TOTALES", total=True)
    for col in (2, 3, 4, 5, 7, 8, 9, 10, 11, 12):
        _celda_dato(ws.cell(s3_tot, col), f"=SUM({L(col)}{s3_ini}:{L(col)}{s3_tot - 1})", total=True)

    # Formato condicional de la planilla original: celdas en 0 -> fondo verde claro, número violeta
    regla_cero = CellIsRule(operator="equal", formula=["0"], font=Font(name="Arial", color="800080"),
                            fill=PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid"))
    rangos = [f"B{s1_head}:{L(c_total - 1)}{s1_tot}", f"{L(c_imp)}{s1_ini}:{L(ultima_s1)}{s1_tot}",
              f"B{s2_head}:{L(c_totdeb - 1)}{s2_tot}"]
    ws.conditional_formatting.add(" ".join(rangos), regla_cero)
    ws.freeze_panes = "B1"

    # Dimensiones e impresión
    ws.column_dimensions["A"].width = 14.6
    for col in range(2, ult + 1):
        ws.column_dimensions[L(col)].width = 17
    for r, h in {1: 25.5, 2: 18.75, 3: 16.5, 4: 16.5, s1_head: 21, s1_head + 1: 24,
                 s2_head: 21, s2_head + 1: 24, s3_head + 1: 15}.items():
        ws.row_dimensions[r].height = h
    ws.page_setup.orientation = "landscape"
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.print_area = f"A1:{L(ult)}{s3_tot}"
