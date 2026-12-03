"""
Imágenes de ejemplo de cada formato de resumen bancario (para elegir el formato correcto en la app).

Generar / actualizar las imágenes (en la PC, nunca con PDFs dentro del repositorio):
    1. Poner un PDF de cada formato en la carpeta  ejemplos_pdf/  (excluida de git), con el MISMO nombre que
       la opción del selector de la app, por ej.:  "Macro (Formato 3).pdf",  "Galicia Más.pdf".
    2. Ejecutar:   python formatos_ejemplo.py
    3. Revisar las imágenes en  ejemplos_formato/  antes de subirlas.

Anonimización: de la primera página se deja visible sólo el texto genérico de un resumen (Fecha, Saldo,
Débito, Movimientos, nombre del banco, etc.). Toda otra palabra (nombres, CUIT, CBU, importes, descripciones)
se tapa con una barra gris, igual que las palabras con números. Las imágenes del PDF fuera del encabezado
(códigos de barras, QR) también se tapan. Un PDF escaneado (sin texto) NO se procesa: no se podría anonimizar.
"""
import os
import re
import sys
import unicodedata

CARPETA_PDF = "ejemplos_pdf"
CARPETA_IMG = "ejemplos_formato"

# Palabras genéricas que pueden quedar visibles (sin acentos, en mayúsculas)
VOCABULARIO = set("""
FECHA FECHAS FEC DESCRIPCION DESCRIPCIONES CONCEPTO CONCEPTOS DETALLE DETALLES REFERENCIA REF COMPROBANTE COMPROB
NRO NUMERO NUM ORIGEN DEBITO DEBITOS DEB CREDITO CREDITOS CRED DEBE HABER SALDO SALDOS IMPORTE IMPORTES MONTO
MOVIMIENTOS MOVIMIENTO MOV RESUMEN CUENTA CUENTAS CTA CORRIENTE CAJA AHORRO AHORROS PESOS DOLARES MONEDA PERIODO
DESDE HASTA ANTERIOR ACTUAL FINAL INICIAL TOTAL TOTALES PAGINA PAG HOJA DE DEL AL EN Y A LA EL LOS LAS POR PARA
CBU CVU CUIT CUIL IVA TITULAR TITULARES COTITULAR SUCURSAL SUC TIPO PRODUCTO PRODUCTOS EXTRACTO ESTADO CONSOLIDADO
VALOR OPERACION OPERACIONES CAUSAL CANAL BANCO NACION PROVINCIA ARGENTINA ARGENTINO GALICIA SANTANDER RIO MACRO
ICBC HSBC BBVA FRANCES CREDICOOP PATAGONIA SUPERVIELLE CIUDAD COMAFI HIPOTECARIO BRUBANK UALA MERCADO PAGO COCOS
SOL MAS INFORMACION CLIENTE CONDICION RESPONSABLE INSCRIPTO CONSUMIDOR MONOTRIBUTO EXENTO DOMICILIO ALIAS FIN
INICIO VENCIMIENTO EMISION EMITIDO LIQUIDACION DIA MES ANIO CHEQUE CHEQUES PLAZO FIJO INVERSIONES IMPUESTO
IMPUESTOS LEY RETENCION RETENCIONES PERCEPCION PERCEPCIONES COMISION COMISIONES GASTOS TRANSFERENCIA
TRANSFERENCIAS DEPOSITO DEPOSITOS EXTRACCION EXTRACCIONES DETALLADO DETALLADOS ULTIMO PROXIMO ESTADO $ U$S USD ARS
""".split())


def normalizar(texto):
    t = unicodedata.normalize("NFKD", str(texto or ""))
    return "".join(c for c in t if not unicodedata.combining(c)).upper()


def nombre_archivo(opcion_banco):
    """Nombre de la imagen para una opción del selector: 'Macro (Formato 3)' -> 'macro_formato_3.png'."""
    base = re.sub(r"[^a-z0-9]+", "_", normalizar(opcion_banco).lower()).strip("_")
    return base + ".png"


def ruta_imagen(opcion_banco, raiz="."):
    """Ruta de la imagen de ejemplo de un formato, o None si no hay."""
    ruta = os.path.join(raiz, CARPETA_IMG, nombre_archivo(opcion_banco))
    return ruta if os.path.exists(ruta) else None


def _palabra_visible(texto):
    limpio = re.sub(r"[^A-Z$]", "", normalizar(texto))
    if re.search(r"\d", texto):
        return False
    return bool(limpio) and limpio in VOCABULARIO


def generar_imagen(ruta_pdf, ruta_png, resolucion=110):
    """Primera página anonimizada. Devuelve (ok, mensaje)."""
    import pdfplumber
    from PIL import ImageDraw

    with pdfplumber.open(ruta_pdf) as pdf:
        pagina = pdf.pages[0]
        palabras = pagina.extract_words(keep_blank_chars=False, use_text_flow=True)
        if len(palabras) < 30:
            return False, ("parece escaneado o sin texto: no se puede anonimizar con seguridad, no se generó la "
                           "imagen")
        img = pagina.to_image(resolution=resolucion).original.convert("RGB")
        escala = resolucion / 72.0
        dibujo = ImageDraw.Draw(img)
        gris = (200, 200, 200)
        tapadas = 0
        for w in palabras:
            if _palabra_visible(w["text"]):
                continue
            x0, top, x1, bottom = (w["x0"] * escala, w["top"] * escala, w["x1"] * escala, w["bottom"] * escala)
            dibujo.rectangle([x0 - 1, top - 1, x1 + 1, bottom + 1], fill=gris)
            tapadas += 1
        # Imágenes fuera del encabezado (códigos de barras, QR, firmas): tapadas
        limite_encabezado = pagina.height * 0.15
        for im in pagina.images:
            if im["top"] > limite_encabezado:
                dibujo.rectangle([im["x0"] * escala, im["top"] * escala, im["x1"] * escala, im["bottom"] * escala],
                                 fill=gris)
        # Ancho razonable para la app
        if img.width > 1000:
            img = img.resize((1000, int(img.height * 1000 / img.width)))
        img.save(ruta_png, optimize=True)
    return True, f"{tapadas} de {len(palabras)} palabras tapadas"


def main():
    if not os.path.isdir(CARPETA_PDF):
        print(f"No existe la carpeta {CARPETA_PDF}/: creala y poné un PDF de cada formato.")
        return 1
    os.makedirs(CARPETA_IMG, exist_ok=True)
    opciones = _opciones_app()
    pdfs = sorted(f for f in os.listdir(CARPETA_PDF) if f.lower().endswith(".pdf"))
    if not pdfs:
        print(f"No hay PDFs en {CARPETA_PDF}/.")
        return 1
    for f in pdfs:
        opcion = os.path.splitext(f)[0]
        aviso = "" if not opciones or opcion in opciones else "  (OJO: no coincide con ninguna opción del selector)"
        ok, msg = generar_imagen(os.path.join(CARPETA_PDF, f), os.path.join(CARPETA_IMG, nombre_archivo(opcion)))
        print(f"{'OK ' if ok else 'NO '} {f} -> {nombre_archivo(opcion) if ok else '-'}: {msg}{aviso}")
    return 0


def _opciones_app():
    """Opciones del selector de bancos leídas de app.py (para avisar nombres de PDF mal escritos)."""
    try:
        texto = open("app.py", encoding="utf-8").read()
        bloque = re.search(r"bancos = \[(.*?)\]", texto, re.S).group(1)
        return set(re.findall(r'"([^"]+)"', bloque))
    except Exception:
        return set()


if __name__ == "__main__":
    sys.exit(main())
