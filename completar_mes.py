"""
Completar uno o más meses en una planilla anual hecha a mano (formato del estudio: hoja EXTRACTO con un
bloque por mes -fila con el nombre del mes, filas de importes y fila TOTALES- y una hoja del año con
fórmulas que apuntan a esos TOTALES).

La planilla se abre tal cual y sólo se escriben importes en el bloque del mes: el resto (otros meses,
hoja del año, formato, retoques manuales) no se toca.

Clasificación de cada movimiento, en orden:
  1. memoria del cliente (lo aprendido / lo que el usuario asignó antes), por CUIT o por concepto;
  2. nombre de una columna que aparece en la descripción (ej. "EDENOR");
  3. reglas generales (galicia_anual) mapeadas a los encabezados del cliente;
  4. si nada aplica: columna por defecto y queda como dudoso para que el usuario elija.

Este módulo no depende de Streamlit (la UI está en completar_mes_app.py).
"""
import io
import json
import os
import re
from collections import Counter, OrderedDict, defaultdict
from dataclasses import dataclass, field
from datetime import date, datetime

from openpyxl import load_workbook
from openpyxl.comments import Comment
from openpyxl.utils import get_column_letter

import galicia_anual as ga

MEMORIA_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "memoria_clientes")


# ---------------------------------------------------------------------------
# Lectura de la planilla manual
# ---------------------------------------------------------------------------

@dataclass
class ColManual:
    letra: str
    idx: int
    h1: str
    h2: str
    lado: str = "D"  # C / D

    @property
    def etiqueta(self):
        return self.h1 + (f" / {self.h2}" if self.h2 else "")

    @property
    def norm(self):
        return ga.normalizar(self.etiqueta)


@dataclass
class Bloque:
    mes: int          # 1..12
    fila_mes: int
    fila_tot: int

    @property
    def filas(self):
        return list(range(self.fila_mes + 1, self.fila_tot))


@dataclass
class Planilla:
    wb: object
    ws: object                       # hoja EXTRACTO
    columnas: list                   # [ColManual]
    bloques: dict                    # mes -> Bloque
    saldo_anterior: float = None
    sociedad: str = ""
    cuit: str = ""
    cierre: object = None            # fecha de cierre del ejercicio (DATOS CUENTAS J2, o 31/12 del año J4)
    advertencias: list = field(default_factory=list)

    def col(self, etiqueta):
        return next((c for c in self.columnas if c.etiqueta == etiqueta), None)

    def de_lado(self, lado):
        return [c for c in self.columnas if c.lado == lado]


def _texto_celda(ws, r, c):
    """Valor de la celda, o el de la celda superior-izquierda si está dentro de un rango combinado."""
    for rng in ws.merged_cells.ranges:
        if rng.min_row <= r <= rng.max_row and rng.min_col <= c <= rng.max_col:
            return ws.cell(rng.min_row, rng.min_col).value, (rng.min_row, rng.max_row, rng.min_col, rng.max_col)
    return ws.cell(r, c).value, None


def _hoja_extracto(wb):
    for ws in wb.worksheets:
        if ga.normalizar(ws.title) == "EXTRACTO":
            return ws
    for ws in wb.worksheets:  # sin nombre estándar: la que tenga "MES" en A1 y bloques TOTALES
        if ga.normalizar(ws.cell(1, 1).value) == "MES":
            return ws
    return None


def _lado_columnas(wb, ws_ext, columnas):
    """
    Créditos = columnas del EXTRACTO referenciadas en la hoja del año a la izquierda de 'TOTAL / CREDITO'.
    Si no se puede determinar, todo lo anterior a la primera columna de IMP LEY 25413 es crédito.
    """
    creditos = set()
    for ws in wb.worksheets:
        if ws is ws_ext:
            continue
        col_tc = fila_tc = None
        for row in ws.iter_rows(min_row=1, max_row=min(ws.max_row, 40)):
            for c in row:
                if ga.normalizar(c.value) == "CREDITO" and ga.normalizar(ws.cell(c.row - 1, c.column).value) == "TOTAL":
                    col_tc, fila_tc = c.column, c.row
                    break
            if col_tc:
                break
        if not col_tc:
            continue
        for r in range(fila_tc + 1, fila_tc + 4):
            for cidx in range(2, col_tc):
                v = ws.cell(r, cidx).value
                m = re.match(r"^=\+?'?EXTRACTO'?!\$?([A-Z]+)\$?\d+$", str(v or "").replace(" ", ""), re.I)
                if m:
                    creditos.add(m.group(1).upper())
        if creditos:
            break
    if not creditos:
        for c in columnas:
            if "25413" in c.norm or c.norm.startswith("IMP"):
                break
            creditos.add(c.letra)
    for c in columnas:
        c.lado = "C" if c.letra in creditos else "D"


def leer_planilla(contenido):
    try:
        wb = load_workbook(io.BytesIO(contenido))
    except Exception as e:
        raise ValueError(f"No se pudo abrir la planilla ({e})")
    if ga.HOJA_APP in wb.sheetnames:
        raise ValueError("Esta planilla fue generada por la app: para agregarle meses usá el modo 'Resumen anual / "
                         "varios períodos' y subila en 'Anual generado por la app' junto con el Excel mensual nuevo.")
    ws = _hoja_extracto(wb)
    if ws is None:
        raise ValueError("La planilla no tiene una hoja EXTRACTO.")

    # Encabezados (filas 1-2)
    columnas = []
    for cidx in range(2, ws.max_column + 1):
        v1, rng = _texto_celda(ws, 1, cidx)
        if v1 is None or str(v1).strip() == "":
            continue
        h1 = re.sub(r"\s+", " ", str(v1)).strip()
        h2 = None
        if not (rng and rng[1] >= 2):  # si la fila 1 no está combinada hacia abajo, puede haber subencabezado
            v2 = ws.cell(2, cidx).value
            h2 = re.sub(r"\s+", " ", str(v2)).strip() if v2 not in (None, "") else None
        columnas.append(ColManual(get_column_letter(cidx), cidx, h1, h2))
    if not columnas:
        raise ValueError("No se encontraron encabezados en las filas 1 y 2 del EXTRACTO.")
    # etiquetas repetidas (ej. TRANSFERENCIA en créditos y en débitos) se distinguen por la letra
    vistos = Counter(c.etiqueta for c in columnas)
    _lado_columnas(wb, ws, columnas)
    for c in columnas:
        if vistos[(c.h1 + (f" / {c.h2}" if c.h2 else ""))] > 1:
            c.h1 = f"{c.h1} ({'crédito' if c.lado == 'C' else 'débito'})"

    # Bloques de meses
    bloques, mes_actual, fila_mes = {}, None, None
    for r in range(3, ws.max_row + 1):
        a = ga.normalizar(ws.cell(r, 1).value)
        if a in ga.MESES:
            mes_actual, fila_mes = ga.MESES.index(a) + 1, r
        elif a == "TOTALES" and mes_actual:
            bloques[mes_actual] = Bloque(mes_actual, fila_mes, r)
            mes_actual = None
    if not bloques:
        raise ValueError("No se encontraron bloques de meses (fila con el mes y fila TOTALES) en el EXTRACTO.")

    p = Planilla(wb, ws, columnas, bloques)
    for wsd in wb.worksheets:
        if ga.normalizar(wsd.title) == "DATOS CUENTAS":
            p.sociedad = str(wsd["D2"].value or "").strip()
            p.cuit = re.sub(r"\D", "", str(wsd["D3"].value or ""))
            v = wsd["J5"].value
            p.saldo_anterior = float(v) if isinstance(v, (int, float)) else None
            cierre, anio = wsd["J2"].value, wsd["J4"].value
            if isinstance(cierre, datetime):
                p.cierre = cierre.date()
            elif isinstance(cierre, date):
                p.cierre = cierre
            else:
                m = re.search(r"(20\d{2})", str(anio or ""))
                if m:
                    p.cierre = date(int(m.group(1)), 12, 31)
    return p


def meses_planilla(planilla, periodos):
    """
    [(año, mes)] del ejercicio de la planilla: los 12 meses que terminan en el cierre (DATOS CUENTAS). Si la
    planilla no lo informa, los 12 meses que terminan en el último mes de los extractos.
    """
    cierre = planilla.cierre
    if not cierre:
        ult = max(p.hasta for p in periodos if not p.vacio)
        cierre = date(ult.year, ult.month, 1)
    return ga.meses_ejercicio(cierre)


# ---------------------------------------------------------------------------
# Valores de los bloques
# ---------------------------------------------------------------------------

RE_SUMA = re.compile(r"^=\+?\s*-?[\d.,]+(\s*[+\-]\s*[\d.,]+)*\s*$")


def _importes_celda(v):
    """Importes de una celda: número, o fórmula de suma simple '=1500+2300'. Otras fórmulas -> []."""
    if isinstance(v, (int, float)):
        return [float(v)]
    s = str(v or "").strip()
    if RE_SUMA.match(s):
        partes = re.findall(r"[+\-]?\s*[\d.,]+", s[1:])
        out = []
        for x in partes:
            x = x.replace(" ", "")
            if "," in x:
                x = x.replace(".", "").replace(",", ".")
            out.append(float(x))
        return out
    return []


def valores_bloque(planilla, mes):
    """{letra: [importes]} del bloque del mes."""
    b = planilla.bloques[mes]
    out = {}
    for c in planilla.columnas:
        vals = []
        for r in b.filas:
            vals += _importes_celda(planilla.ws.cell(r, c.idx).value)
        if vals:
            out[c.letra] = vals
    return out


def mes_tiene_datos(planilla, mes):
    return bool(valores_bloque(planilla, mes))


def neto_bloque(planilla, mes):
    """Créditos - débitos cargados en el bloque del mes."""
    lado = {c.letra: c.lado for c in planilla.columnas}
    return round(sum(sum(v) if lado[l] == "C" else -sum(v) for l, v in valores_bloque(planilla, mes).items()), 2)


def ya_cargados(planilla, periodos, asignaciones):
    """
    Índices de las asignaciones cuyo importe ya está en el bloque del mes (mismo lado: crédito / débito).
    Sirve para completar un mes cargado en parte (ej. del 1 al 27) sin duplicar lo que ya estaba: cada importe
    de la planilla "cubre" un solo movimiento.
    """
    lado = {c.letra: c.lado for c in planilla.columnas}
    disponibles = {}
    out = set()
    for i, a in enumerate(asignaciones):
        mes = periodos[a.mov.periodo_idx].hasta.month
        if mes not in planilla.bloques:
            continue
        if mes not in disponibles:
            cnt = Counter()
            for l, vals in valores_bloque(planilla, mes).items():
                for v in vals:
                    cnt[(lado[l], round(v, 2))] += 1
            disponibles[mes] = cnt
        k = (a.mov.lado, round(a.mov.importe, 2))
        if disponibles[mes][k] > 0:
            disponibles[mes][k] -= 1
            out.add(i)
    return out


def saldo_al_inicio(planilla, mes):
    """Saldo anterior + créditos - débitos de los meses cargados antes de `mes` (None si falta el saldo anterior)."""
    if planilla.saldo_anterior is None:
        return None
    saldo = planilla.saldo_anterior
    lado = {c.letra: c.lado for c in planilla.columnas}
    fila = planilla.bloques[mes].fila_mes
    for m, b in planilla.bloques.items():
        if b.fila_mes >= fila:
            continue
        for letra, vals in valores_bloque(planilla, m).items():
            saldo += sum(vals) if lado[letra] == "C" else -sum(vals)
    return round(saldo, 2)


# ---------------------------------------------------------------------------
# Memoria del cliente
# ---------------------------------------------------------------------------

def clave_memoria(mov):
    """
    Clave con la que se recuerda la columna de un movimiento. Si tiene contraparte identificada (CUIT o
    nombre) se recuerda SÓLO por la contraparte: el concepto ("TRANSFERENCIA A TERCEROS ...") es el mismo
    para todos los destinatarios y aplicarlo a uno nuevo lo mandaría a la columna de otro.
    """
    if mov.contraparte and mov.contraparte.cuit:
        return [f"cuit:{mov.lado}:{mov.contraparte.cuit}"]
    if mov.contraparte and mov.contraparte.nombre:
        return [f"nombre:{mov.lado}:{ga.normalizar(mov.contraparte.nombre)}"]
    return [f"concepto:{mov.lado}:{mov.concepto}"]


def ruta_memoria(planilla):
    ident = planilla.cuit or ga.normalizar(planilla.sociedad).replace(" ", "_") or "sin_nombre"
    return os.path.join(MEMORIA_DIR, f"{ident}.json")


def cargar_memoria(planilla):
    ruta = ruta_memoria(planilla)
    if os.path.exists(ruta):
        with open(ruta, encoding="utf-8") as f:
            return json.load(f)
    return {}


def guardar_memoria(planilla, memoria):
    os.makedirs(MEMORIA_DIR, exist_ok=True)
    with open(ruta_memoria(planilla), "w", encoding="utf-8") as f:
        json.dump(memoria, f, ensure_ascii=False, indent=2, sort_keys=True)


def recordar(memoria, mov, etiqueta):
    """Guarda en la memoria la columna elegida para este movimiento (por contraparte o por concepto)."""
    for k in clave_memoria(mov):
        memoria[k] = etiqueta


def aprender_de_meses(planilla, periodos_previos, movs_previos):
    """
    Compara los movimientos de meses ya cargados en la planilla con sus extractos: cada importe se busca
    en las columnas del mismo lado de ese bloque. Devuelve ({clave: etiqueta}, n_coincidencias, n_total).
    """
    votos = defaultdict(Counter)
    ok = total = 0
    lado_letra = {c.letra: c for c in planilla.columnas}
    for pi, p in enumerate(periodos_previos):
        if p.hasta.month not in planilla.bloques:
            continue
        restantes = {l: Counter(round(v, 2) for v in vals) for l, vals in valores_bloque(planilla, p.hasta.month).items()}
        for m in [x for x in movs_previos if x.periodo_idx == pi]:
            total += 1
            imp = round(m.importe, 2)
            letra = next((l for l, cnt in restantes.items() if lado_letra[l].lado == m.lado and cnt[imp] > 0), None)
            if not letra:
                continue
            restantes[letra][imp] -= 1
            ok += 1
            for k in clave_memoria(m):
                votos[k][lado_letra[letra].etiqueta] += 1
    memoria = {}
    for k, cnt in votos.items():
        etiqueta, n = cnt.most_common(1)[0]
        if n / sum(cnt.values()) >= 0.6:  # criterio claro; si está muy repartido no se aprende
            memoria[k] = etiqueta
    return memoria, ok, total


# ---------------------------------------------------------------------------
# Clasificación
# ---------------------------------------------------------------------------

# clave de regla (galicia_anual) -> posibles encabezados en la planilla del cliente: (texto en H1, texto en H2 o None)
SINONIMOS = {
    "C_EFECT": [("DEPOSITO", "EFECT"), ("DEPOSITO EFECTIVO", None), ("EFECTIVO", None), ("DEPOSITO", None)],
    "C_CHEQUES": [("DEPOSITO", "CHEQUE"), ("CHEQUES", None)],
    "C_COELSA": [("COELSA", None), ("TRANSFERENCIAS RECIBIDAS", None), ("RECIBID", None)],
    "C_TERCEROS": [("TRANSFERENCIAS RECIBIDAS", "TERCEROS"), ("RECIBID", None), ("TERCEROS", None)],
    "C_PROPIA": [("ENTRE CUENTAS", None), ("PROPIA", None)],
    "C_RESCATE": [("RESCATE", None)],
    "C_PROMO": [("REINTEGRO", None), ("PROMOCION", None)],
    "C_INTERESES": [("INTERES", None)],
    "C_DEV_LEY": [("DEVOLUCION", "25413"), ("DEVOLUCION", None)],
    "C_DEV_COM": [("DEVOLUCION", "COMISION"), ("DEVOLUCION", None)],
    "C_DEV_INT": [("DEVOLUCION", "INT"), ("DEVOLUCION", None)],
    "C_TARJ": [("TARJETA", None), ("LIQUIDACION", None)],
    "C_OTROS": [("RECIBIDAS", "OTROS"), ("OTROS CREDITOS", None), ("OTROS", None)],
    "C_CH_RECH": [("RECHAZ", None)],
    "D_LEY_DEB": [("25413", "DEB")],
    "D_LEY_CRED": [("25413", "CRED")],
    "D_EXENTO": [("GTOS BANCARIOS", "EXENTO"), ("GASTOS BANCARIOS", "EXENTO")],
    "D_GRAV21": [("GTOS BANCARIOS", "GRAV 21"), ("GASTOS BANCARIOS", "GRAV 21"), ("BANCARIOS", "GRAV")],
    "D_IVA21": [("GTOS BANCARIOS", "IVA 21"), ("GASTOS BANCARIOS", "IVA 21"), ("BANCARIOS", "IVA")],
    "D_GRAV105": [("GTOS BANCARIOS", "GRAV 10"), ("BANCARIOS", "GRAV 10")],
    "D_IVA105": [("GTOS BANCARIOS", "IVA 10"), ("BANCARIOS", "IVA 10")],
    "D_PERC_IVA": [("PERCEP I.V.A", None), ("PERCEP IVA", None), ("PERC. IVA", None), ("PERC IVA", None)],
    "D_PERC_IIBB": [("PERC. IIBB", None), ("PERC IIBB", None), ("PERCEP IIBB", None)],
    "D_SIRCREB": [("SIRCREB", None)],
    "D_AFIP": [("AFIP", None), ("ARCA", None)],
    "D_SUSC": [("SUSCRIPCION", None)],
    "D_VISA": [("VISA", None), ("PAGO TARJETA", None), ("TARJETA", None)],
    "D_MASTER": [("MASTER", None), ("PAGO TARJETA", None), ("TARJETA", None)],
    "D_AMEX": [("AMEX", None), ("AMERICAN", None)],
    "D_NARANJA": [("NARANJA", None)],
    "D_CABAL": [("CABAL", None)],
    "D_DINERS": [("DINERS", None)],
    "D_COMPENSACION": [("COMPENSACION", None)],
    "D_EMBARGO": [("EMBARGO", None)],
    "D_DEVOLUCION": [("DEVOLUC", None)],
    "C_DEV_OTRAS": [("DEVOLUC", "OTRA"), ("DEVOLUC", None)],
    "D_ECHEQ": [("ECHEQ", None), ("E-CHEQ", None)],
    "D_SERVICIOS": [("SERVICIOS", None)],
    "D_PRESTAMO": [("PRESTAMO", None)],
    "D_EXTRACCION": [("EXTRACCION", None), ("RETIRO", None)],
    "D_COMPRA_DEB": [("COMPRA T. DEB", None), ("COMPRA", "DEB"), ("COMPRA T", None)],
    "D_HABERES": [("TERCEROS", "HABERES"), ("HABERES", None), ("SUELDO", None)],
    "D_PROPIA": [("CTAS. PROPIAS", None), ("CTAS PROPIAS", None), ("PROPIA", None)],
    # Ojo: nunca "TRANSFERENCIA" solo, porque matchea primero "TRANSFERENCIA PROPIA"
    "D_OTROS": [("TERCEROS", "OTROS"), ("OTROS", None), ("TERCEROS", None)],
    "D_TER": [("TERCEROS", "OTROS"), ("TERCEROS", None), ("OTROS", None)],
    "D_CH_PAG": [("CHEQUES PAGADOS", None), ("CHEQUES", None)],
    "D_CH_RECH": [("RECHAZ", None)],
    "D_CONTRACARGO": [("CONTRACARGO", None)],
    "D_PAYWAY": [("PAYWAY", None)],
}
POR_DEFECTO = {"C": ["OTROS CREDITOS", "OTROS"], "D": ["TERCEROS / OTROS", "OTROS", "TERCEROS"]}
PALABRAS_GENERICAS = {"TRANSF", "TRANSFERENCIA", "TRANSFERENCIAS", "PAGO", "PAGOS", "DEBITO", "CREDITO", "OTROS",
                      "SERVICIOS", "VARIOS", "CUENTA", "CUENTAS", "PROPIAS", "COMPRA", "IMPUESTO", "TARJETAS",
                      "DEPOSITO", "CHEQUES", "GASTOS", "BANCARIOS", "EXTRACCION", "AUTOMATICO", "ENTRE",
                      "TERCEROS", "RECIBIDAS", "PROPIA", "HABERES"}


def _buscar_sinonimo(clave, lado, cols):
    base, _, detalle = clave.partition(":")
    if base == "D_PROPIA" and detalle:
        # Transferencia propia: la columna del banco detectado por el CBU (ej. "TRANSFERENCIA PROPIA / BBVA")
        for h1, _h2 in SINONIMOS["D_PROPIA"]:
            for c in cols:
                if c.lado == lado and ga.normalizar(h1) in ga.normalizar(c.h1) and \
                        ga.normalizar(detalle) in ga.normalizar(c.h2 or ""):
                    return c
    for h1, h2 in SINONIMOS.get(base, []):
        for c in cols:
            if c.lado != lado:
                continue
            n1, n2 = ga.normalizar(c.h1), ga.normalizar(c.h2 or "")
            if ga.normalizar(h1) in n1 and (h2 is None or ga.normalizar(h2) in n2):
                return c
    return None


# Columnas típicas de servicios: palabra del encabezado -> empresas que aparecen en la descripción
SERVICIOS_CONOCIDOS = {
    "GAS": ["NATURGY", "METROGAS", "CAMUZZI", "LITORAL GAS", "GASNOR", "ECOGAS", "GAS NATURAL BAN", "GASNEA"],
    "TELEFONIA": ["CLARO", "MOVISTAR", "PERSONAL", "TELECOM", "FIBERTEL", "TELEFONICA", "TELECENTRO", "IPLAN"],
    "TELEFONO": ["CLARO", "MOVISTAR", "PERSONAL", "TELECOM", "TELEFONICA"],
    "INTERNET": ["FIBERTEL", "TELECENTRO", "IPLAN", "PERSONAL FLOW", "FLOW"],
    "LUZ": ["EDENOR", "EDESUR", "EDELAP", "EDEA", "EPEC", "EDET", "EPE "],
    "ELECTRICIDAD": ["EDENOR", "EDESUR", "EDELAP", "EDEA", "EPEC"],
    "AGUA": ["AYSA", "AGUAS ", "ABSA", "AGUAS CORDOBESAS"],
    "SEGURO": ["MAPFRE", "SANCOR", "FEDERACION PATRONAL", "LA SEGUNDA", "ZURICH", "ALLIANZ", "RIVADAVIA SEG"],
    "CABLE": ["DIRECTV", "CABLEVISION", "TELECENTRO", "SUPERCANAL"],
}


def _buscar_por_encabezado(mov, cols):
    """Columna cuyo nombre (alguna palabra distintiva) aparece en la descripción, o columna de servicio
    (GAS, TELEFONIA, SEGURO...) cuya empresa aparece en la descripción. Sólo si hay una única candidata."""
    d = " " + re.sub(r"[^A-Z0-9 ]", " ", ga.normalizar(mov.descripcion)) + " "
    candidatas = []
    puntaje = {}
    for c in cols:
        if c.lado != mov.lado:
            continue
        # Las columnas de transferencia propia van por banco (CBU), no por nombre: "MERCADO" de "VARIOS MERCADO
        # LIBRE SRL" no significa que sea una transferencia propia a Mercado Pago.
        if "PROPIA" in ga.normalizar(c.h1):
            continue
        palabras_col = re.sub(r"[^A-Z0-9 ]", " ", c.norm).split()
        # El nombre propio de la columna está en el subtítulo (ej. "TRANSFERENCIAS A TERCEROS / GUSTAVO LISANDRO
        # SENLLE"): si se usara el encabezado completo, todas las de terceros matchearían por "TERCEROS".
        nombre = ga.normalizar(c.h2) if c.h2 else ga.normalizar(c.h1)
        palabras = [w for w in re.sub(r"[^A-Z0-9 ]", " ", nombre).split()
                    if len(w) >= 5 and w not in PALABRAS_GENERICAS]
        aciertos = sum(1 for w in palabras if f" {w} " in d)
        # 2 palabras coincidentes (o todas si el nombre tiene una sola): evita que "GUSTAVO" del titular
        # caiga en la columna de otro Gustavo
        if palabras and aciertos >= min(2, len(palabras)):
            candidatas.append(c)
            puntaje[c.letra] = aciertos
            continue
        for clave, empresas in SERVICIOS_CONOCIDOS.items():
            if clave in palabras_col and any(f" {e.strip()} " in d for e in empresas):
                candidatas.append(c)
                puntaje[c.letra] = 1
                break
    if not candidatas:
        return None
    # Varias candidatas: gana la de más palabras coincidentes (si hay empate, no se elige ninguna)
    mejor = max(puntaje[c.letra] for c in candidatas)
    top = [c for c in candidatas if puntaje[c.letra] == mejor]
    return top[0] if len(top) == 1 else None


def _por_defecto(lado, cols):
    for texto in POR_DEFECTO[lado]:
        c = next((c for c in cols if c.lado == lado and ga.normalizar(texto) in c.norm), None)
        if c:
            return c
    return next(c for c in cols if c.lado == lado)


@dataclass
class Asignacion:
    mov: object
    col: ColManual
    origen: str      # memoria | encabezado | regla | defecto | manual
    dudoso: bool
    motivo: str = ""


COLUMNAS_TERCEROS = ("C_TERCEROS", "C_COELSA", "D_OTROS")


def clasificar_mes(planilla, periodos, memoria, cuit_titular=""):
    """Clasifica los movimientos de los períodos a completar en las columnas de la planilla."""
    movs, _ = ga.clasificar(periodos, [], {}, cuit_titular, umbral=None)
    cols = planilla.columnas
    out = []
    for m in movs:
        col, origen = None, None
        for k in clave_memoria(m):
            if k in memoria and planilla.col(memoria[k]) and planilla.col(memoria[k]).lado == m.lado:
                col, origen = planilla.col(memoria[k]), "memoria"
                break
        if not col:
            col = _buscar_por_encabezado(m, cols)
            origen = "encabezado" if col else None
        if not col and m.sugerida and not m.dudoso:
            col = _buscar_sinonimo(m.columna, m.lado, cols)
            origen = "regla" if col else None
        if not col:
            col, origen = _por_defecto(m.lado, cols), "defecto"
        if origen == "defecto":
            out.append(Asignacion(m, col, origen, True, "Sin regla ni antecedente: elegí la columna"))
        elif origen == "regla" and m.columna in COLUMNAS_TERCEROS and m.contraparte and m.contraparte.clave:
            # destinatario/ordenante nuevo: se propone la columna genérica pero se pide confirmar una vez
            out.append(Asignacion(m, col, origen, True, f"Contraparte nueva: {m.contraparte.display}"))
        else:
            out.append(Asignacion(m, col, origen, False))
    return out


# ---------------------------------------------------------------------------
# Escritura
# ---------------------------------------------------------------------------

def _fmt_num(v):
    return f"{v:.2f}".rstrip("0").rstrip(".")


# ---------------------------------------------------------------------------
# Inserción de filas en el EXTRACTO actualizando las referencias de todo el libro
# (openpyxl.insert_rows mueve las celdas pero NO corrige fórmulas, combinadas, formato condicional, etc.)
# ---------------------------------------------------------------------------

# Referencia o rango: [Hoja!]$A$1[:$B$2]
RE_REF = re.compile(
    r"(?<![\w$.'!])((?:'(?:[^']|'')+'|[A-Za-z_][\w.]*)!)?"
    r"(\$?[A-Z]{1,3}\$?\d+)(?::(\$?[A-Z]{1,3}\$?\d+))?(?![\w(])")
RE_CELDA = re.compile(r"(\$?)([A-Z]{1,3})(\$?)(\d+)")


def _nombre_hoja(prefijo):
    p = prefijo[:-1]
    return p[1:-1].replace("''", "'") if p.startswith("'") else p


def _correr_ref(ref, desde, k):
    m = RE_CELDA.fullmatch(ref)
    fila = int(m.group(4))
    return f"{m.group(1)}{m.group(2)}{m.group(3)}{fila + k if fila >= desde else fila}"


def _correr_formula(formula, hoja_formula, hoja_destino, desde, k):
    """Corre k filas las referencias a `hoja_destino` con fila >= desde (fuera de textos entre comillas)."""
    partes = re.split(r'("(?:[^"]|"")*")', formula)
    for i in range(0, len(partes), 2):
        def rep(m):
            hoja = _nombre_hoja(m.group(1)) if m.group(1) else hoja_formula
            if hoja != hoja_destino:
                return m.group(0)
            out = (m.group(1) or "") + _correr_ref(m.group(2), desde, k)
            if m.group(3):
                out += ":" + _correr_ref(m.group(3), desde, k)
            return out
        partes[i] = RE_REF.sub(rep, partes[i])
    return "".join(partes)


def _correr_rango(rango, desde, k):
    """'B5:L19 N7:U19' -> filas corridas (las que empiezan antes y terminan después se agrandan)."""
    return " ".join(":".join(_correr_ref(x, desde, k) for x in parte.split(":")) for parte in str(rango).split())


def insertar_filas(wb, ws, antes_de, k):
    """Inserta k filas en `ws` antes de la fila `antes_de`, manteniendo correctas las referencias del libro."""
    from copy import copy
    from openpyxl.formatting.formatting import ConditionalFormattingList

    # Combinadas afectadas: se descombinan y se vuelven a combinar corridas
    afectadas = [str(r) for r in list(ws.merged_cells.ranges) if r.max_row >= antes_de]
    for r in afectadas:
        ws.unmerge_cells(r)
    alturas = {r: d.height for r, d in ws.row_dimensions.items() if r >= antes_de and d.height}

    ws.insert_rows(antes_de, k)

    # Fórmulas de todas las hojas
    for hoja in wb.worksheets:
        for row in hoja.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith("="):
                    c.value = _correr_formula(c.value, hoja.title, ws.title, antes_de, k)
    for r in afectadas:
        ws.merge_cells(_correr_rango(r, antes_de, k))
    # Formato y alto de las filas nuevas: copia del renglón anterior
    for r in range(antes_de, antes_de + k):
        for col in range(1, ws.max_column + 1):
            src = ws.cell(antes_de - 1, col)
            if src.has_style:
                ws.cell(r, col)._style = copy(src._style)
        if ws.row_dimensions[antes_de - 1].height:
            ws.row_dimensions[r].height = ws.row_dimensions[antes_de - 1].height
    for r in sorted(alturas, reverse=True):
        ws.row_dimensions[r + k].height = alturas[r]
    # Formato condicional y validaciones
    nueva_cf = ConditionalFormattingList()
    for cf in ws.conditional_formatting:
        for regla in cf.rules:
            regla.formula = [_correr_formula(f, ws.title, ws.title, antes_de, k) for f in (regla.formula or [])]
            nueva_cf.add(_correr_rango(cf.sqref, antes_de, k), regla)
    ws.conditional_formatting = nueva_cf
    if ws.data_validations:
        for dv in ws.data_validations.dataValidation:
            dv.sqref = type(dv.sqref)(_correr_rango(dv.sqref, antes_de, k))
    # Área de impresión y nombres definidos
    if ws.print_area:
        ws.print_area = [_correr_formula("=" + a, ws.title, ws.title, antes_de, k)[1:]
                         for a in ws.print_area.split(",")]
    nombres = list(wb.defined_names.values())
    for hoja in wb.worksheets:
        nombres += list(hoja.defined_names.values())
    for nombre in nombres:
        if nombre.attr_text:
            nombre.attr_text = _correr_formula("=" + nombre.attr_text, "", ws.title, antes_de, k)[1:]


def _ampliar_bloque(planilla, b, necesarias):
    """Agrega filas al bloque `b` para que tenga `necesarias` renglones libres. Corre los bloques siguientes."""
    k = necesarias - len(b.filas)
    if k <= 0:
        return 0
    # Se inserta antes del último renglón del bloque: así los SUM de TOTALES (que terminan ahí) se agrandan solos
    antes_de = b.fila_tot - 1 if b.fila_tot - 1 > b.fila_mes else b.fila_tot
    insertar_filas(planilla.wb, planilla.ws, antes_de, k)
    for otro in planilla.bloques.values():
        if otro.fila_mes >= antes_de:
            otro.fila_mes += k
        if otro.fila_tot >= antes_de:
            otro.fila_tot += k
    return k


def completar(planilla, periodos, asignaciones, sobrescribir=False, comentarios=True):
    """
    Escribe los importes en los bloques de los meses. Si una columna tiene más importes que renglones,
    se insertan filas en el bloque (dejando un renglón libre antes de TOTALES) y se corren las referencias
    de todo el libro (hoja del año, TOTALES, formato). Devuelve (bytes del xlsx, advertencias).
    """
    ws = planilla.ws
    adv = []
    por_mes = defaultdict(lambda: defaultdict(list))
    for a in asignaciones:
        p = periodos[a.mov.periodo_idx]
        por_mes[p.hasta.month][a.col.letra].append(a)

    for mes, por_col in por_mes.items():
        b = planilla.bloques.get(mes)
        if not b:
            adv.append(f"La planilla no tiene bloque para {ga.MESES[mes - 1]}: no se completó.")
            continue
        # sobrescribir: True (todos los meses) o conjunto de meses a reemplazar por completo
        reemplazar = sobrescribir is True or (isinstance(sobrescribir, (set, list, tuple)) and mes in sobrescribir)
        if reemplazar and mes_tiene_datos(planilla, mes):
            for r in b.filas:
                for c in planilla.columnas:
                    cell = ws.cell(r, c.idx)
                    if _importes_celda(cell.value):
                        cell.value = None
                        cell.comment = None

        def libres(col):
            return [r for r in b.filas if ws.cell(r, col.idx).value in (None, "")]

        # Se escribe en los renglones libres de cada columna (lo ya cargado no se toca). Si algún importe no
        # entra, se agregan filas al bloque (+1 renglón libre antes de TOTALES)
        cols = {c.letra: c for c in planilla.columnas}
        faltan = max(len(lista) - len(libres(cols[letra])) for letra, lista in por_col.items())
        if faltan > 0:
            antes = len(b.filas)
            agregadas = _ampliar_bloque(planilla, b, len(b.filas) + faltan + 1)
            adv.append(f"{ga.MESES[mes - 1]}: se agregaron {agregadas} fila(s) al bloque ({antes} → {len(b.filas)}) "
                       f"para que entren todos los importes.")
        for letra, lista in por_col.items():
            col = cols[letra]
            filas = libres(col)
            for i, a in enumerate(lista):
                cell = ws.cell(filas[i], col.idx, round(a.mov.importe, 2))
                if comentarios:
                    cell.comment = Comment(f"{a.mov.fecha} - {a.mov.descripcion}"[:500], "App bancos")
    planilla.wb.calculation.fullCalcOnLoad = True
    out = io.BytesIO()
    planilla.wb.save(out)
    return out.getvalue(), adv
