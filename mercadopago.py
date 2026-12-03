import streamlit as st
import PyPDF2
import re
import pandas as pd
import io
import sys


def limpiar_nombre_hoja(nombre):
    """Limpia el nombre para que sea válido como nombre de hoja de Excel"""
    # Caracteres no permitidos en nombres de hojas de Excel
    caracteres_invalidos = ["\\", "/", "*", "[", "]", ":", "?"]
    nombre_limpio = nombre
    for char in caracteres_invalidos:
        nombre_limpio = nombre_limpio.replace(char, "_")

    # Limitar longitud a 31 caracteres (límite de Excel)
    if len(nombre_limpio) > 31:
        nombre_limpio = nombre_limpio[:31]

    return nombre_limpio


def procesar_mercadopago(archivo_pdf):
    """Procesa archivos PDF de MercadoPago"""

    try:
        # Reinicializar el archivo para lectura
        archivo_pdf.seek(0)

        # Abrir y leer el archivo PDF
        reader = PyPDF2.PdfReader(io.BytesIO(archivo_pdf.read()))
        texto = "".join(page.extract_text() + "\n" for page in reader.pages)

        # Cuentas con dólares: la sección "RESUMEN DE TENENCIAS EN DÓLARES" va en otra hoja
        texto_usd = None
        m_usd = re.search(r"RESUMEN DE TENENCIAS EN D", texto)
        if m_usd:
            texto_usd = texto[m_usd.start():]
            texto = texto[:m_usd.start()]

        lineas = texto.splitlines()

        print(
            f"[MercadoPago] file={getattr(archivo_pdf, 'name', '?')} "
            f"size={getattr(archivo_pdf, 'size', '?')} "
            f"pypdf2={PyPDF2.__version__} pages={len(reader.pages)} "
            f"text_len={len(texto)} "
            f"has_saldo_inicial={'saldo inicial' in texto.lower()} "
            f"has_saldo_final={'saldo final' in texto.lower()}",
            file=sys.stderr, flush=True,
        )

        # Variables para corte de página (descripción huérfana)
        prefijo_pendiente = ""
        just_completed_movement = False

        # Variables para almacenar la información
        saldo_inicial = None
        saldo_final = None
        movimientos = []
        nombre_titular = None
        cvu = None
        periodo = None

        # Detección de saldos sobre el texto completo (tolerante a saltos de
        # línea o espaciado raro de PyPDF2 entre containers de Streamlit Cloud).
        m_ini = re.search(r"Saldo\s+inicial\s*:\s*\$?\s*([\d.,]+)", texto, re.IGNORECASE)
        if m_ini:
            saldo_inicial = m_ini.group(1)
        m_fin = re.search(r"Saldo\s+final\s*:\s*\$?\s*([\d.,]+)", texto, re.IGNORECASE)
        if m_fin:
            saldo_final = m_fin.group(1)

        # Procesar líneas
        i = 0
        while i < len(lineas):
            linea = lineas[i].strip()
            
            # Ignorar líneas vacías
            if not linea:
                i += 1
                continue

            # Ignorar líneas vacías después de la limpieza
            if not linea:
                i += 1
                continue

            # Extraer nombre del titular (primera línea después de "RESUMEN DE CUENTA")
            # La línea anterior puede tener basura como "1/61RESUMEN DE CUENTA"
            if i > 0 and "RESUMEN DE CUENTA" in lineas[i - 1] and linea:
                # Nos aseguramos de no sobreescribir si ya lo tenemos (por si aparece otra vez más adelante)
                if not nombre_titular:
                    nombre_titular = linea

            # Extraer Período (Formato: "Del 1 al ... Periodo:")
            if "Periodo:" in linea or "Período:" in linea:
                 # Capturar lo que está ANTES de "Periodo:"
                 match_periodo = re.search(r"(.*)(Periodo:|Período:)", linea, re.IGNORECASE)
                 if match_periodo:
                     periodo = match_periodo.group(1).strip()

            # Extraer CVU
            if linea.startswith("CVU:"):
                cvu_match = re.search(r"CVU:\s*(\d+)", linea)
                if cvu_match:
                    cvu = cvu_match.group(1)

            match_fecha_inicio = re.search(r"(\d{2}-\d{2}-\d{4})", linea)
            
            # Solo consideramos que es inicio de movimiento si la fecha aparece al principio (primeros 20 chars)
            if match_fecha_inicio and match_fecha_inicio.start() < 20:
                # Limpiar basura anterior a la fecha
                linea = linea[match_fecha_inicio.start():]
                # Prefijar texto huérfano de corte de página
                if prefijo_pendiente:
                    fecha_str = linea[:10]
                    resto = linea[10:].strip()
                    linea = fecha_str + " " + prefijo_pendiente + " " + resto
                    prefijo_pendiente = ""
                just_completed_movement = False
                linea_movimiento = linea

                # Verificar si la línea actual contiene los montos
                lineas_extra = 0
                while not re.search(r"\$\s*-?[\d,]+\.?\d*", linea_movimiento) and lineas_extra < 20:
                    if i + 1 < len(lineas):
                        linea_siguiente_check = lineas[i + 1].strip()
                        
                        # Detectar y saltar encabezados de página
                        if re.match(r"^\d+/\d+\s*Fecha", linea_siguiente_check):
                            i += 1
                            continue
                        
                        if re.match(r"^\d+\s*/\s*\d+$", linea_siguiente_check):
                            i += 1
                            continue

                        # Verificar inicio nuevo movimiento
                        match_fecha_next = re.search(r"(\d{2}-\d{2}-\d{4})", linea_siguiente_check)
                        if match_fecha_next and match_fecha_next.start() < 20:
                            break 
                            
                        linea_movimiento += " " + linea_siguiente_check
                        i += 1
                        lineas_extra += 1
                    else:
                        break
                
                # Limpiar la línea: quitar saltos de línea internos y espacios extra
                linea_movimiento = " ".join(linea_movimiento.split())

                # Extraer fecha usando regex (primeros 10 caracteres en formato DD-MM-YYYY)
                fecha_match = re.match(r"^(\d{2}-\d{2}-\d{4})", linea_movimiento)
                if fecha_match:
                    fecha = fecha_match.group(1)

                    # Buscar montos con regex mejorado - incluir decimales opcionales
                    # Primero buscar todos los fragmentos de números
                    fragmentos_numericos = re.findall(r"[\d.,]+", linea_movimiento)

                    # Reconstruir montos válidos
                    montos_validos = []
                    i_frag = 0
                    while i_frag < len(fragmentos_numericos):
                        fragmento = fragmentos_numericos[i_frag]

                        # Si el fragmento termina en coma, buscar el siguiente fragmento como decimales
                        if fragmento.endswith(",") and i_frag + 1 < len(
                            fragmentos_numericos
                        ):
                            siguiente = fragmentos_numericos[i_frag + 1]
                            # Si el siguiente fragmento son solo 2 dígitos, es parte decimal
                            if re.match(r"^\d{2}$", siguiente):
                                monto_completo = fragmento + siguiente
                                montos_validos.append(monto_completo)
                                i_frag += 2  # Saltar el siguiente fragmento
                                continue

                        # Verificar si es un monto válido (formato argentino)
                        if re.match(r"^\d{1,3}(?:\.\d{3})*(?:,\d{2})?$", fragmento):
                            montos_validos.append(fragmento)

                        i_frag += 1

                    if len(montos_validos) >= 2:
                        importe = montos_validos[-2]  # Penúltimo monto válido

                        # Detectar si el importe es negativo buscando el signo - antes del monto
                        # Buscar la posición del importe en la línea
                        posicion_importe = linea_movimiento.find(importe)
                        if posicion_importe > 0:
                            # Revisar los caracteres antes del importe para buscar el signo -
                            texto_antes = linea_movimiento[:posicion_importe]
                            # Buscar el último $ seguido opcionalmente de espacios y -
                            if re.search(r"\$\s*-\s*$", texto_antes):
                                importe = "-" + importe

                        # Extraer descripción (todo después de la fecha hasta antes del ID y montos)
                        # Remover la fecha del inicio
                        resto_linea = linea_movimiento[10:].strip()  # Quitar los primeros 10 caracteres (fecha)

                        # Extraer descripción (todo después de la fecha hasta antes del ID y montos)
                        # Remover la fecha del inicio
                        resto_linea = linea_movimiento[10:].strip()  # Quitar los primeros 10 caracteres (fecha)

                        # Buscar el ID (número largo de 10 o más dígitos)
                        match_id = re.search(r"(\d{10,})", resto_linea)
                        
                        if match_id:
                            # Cortamos todo lo que está ANTES de ese ID
                            inicio_id = match_id.start()
                            descripcion = resto_linea[:inicio_id].strip()
                            # Limpieza extra: a veces quedan comas al final
                            if descripcion.endswith(","):
                                descripcion = descripcion[:-1].strip()
                        else:
                            # Fallback...
                            if importe:
                                importe_clean = importe.replace("-", "").strip()
                                idx_importe = resto_linea.find(importe_clean)
                                if idx_importe != -1: 
                                    sub = resto_linea[:idx_importe]
                                    if sub.strip().endswith("$"):
                                        sub = sub.strip()[:-1]
                                    descripcion = sub.strip()
                                else:
                                    descripcion = resto_linea
                            else:
                                descripcion = resto_linea

                        movimiento = {
                            "Fecha": fecha,
                            "Descripcion": descripcion,
                            "Importe": importe,
                        }
                        movimientos.append(movimiento)
                        just_completed_movement = True

                    elif len(montos_validos) == 1:
                        # Si solo hay un monto válido
                        importe = montos_validos[0]

                        # Detectar si el importe es negativo
                        posicion_importe = linea_movimiento.find(importe)
                        if posicion_importe > 0:
                            texto_antes = linea_movimiento[:posicion_importe]
                            if re.search(r"\$\s*-\s*$", texto_antes):
                                importe = "-" + importe

                        # Extraer descripción
                        resto_linea = linea_movimiento[10:].strip()  # Quitar los primeros 10 caracteres (fecha)

                        # Intento 1: Buscar ID de 10+ dígitos
                        match_id = re.search(r"(\d{10,})", resto_linea)
                        
                        if match_id:
                            # Cortamos todo lo que está ANTES de ese ID
                            inicio_id = match_id.start()
                            descripcion = resto_linea[:inicio_id].strip()
                            # Limpieza extra
                            if descripcion.endswith(","):
                                descripcion = descripcion[:-1].strip()
                        else:
                            # Fallback: usar el importe como corte
                            if importe:
                                importe_clean = importe.replace("-", "").strip()
                                idx_importe = resto_linea.find(importe_clean)
                                if idx_importe != -1:
                                    sub = resto_linea[:idx_importe]
                                    if sub.strip().endswith("$"):
                                        sub = sub.strip()[:-1]
                                    descripcion = sub.strip()
                                else:
                                    descripcion = resto_linea
                            else:
                                descripcion = resto_linea

                        movimiento = {
                            "Fecha": fecha,
                            "Descripcion": descripcion,
                            "Importe": importe,
                        }
                        movimientos.append(movimiento)
                        just_completed_movement = True

            else:
                # Detectar texto descriptivo huérfano por corte de página
                # Solo si acabamos de completar un movimiento
                if just_completed_movement and linea:
                    es_ignorable = (
                        re.match(r"^\d+\s*/\s*\d+", linea) or
                        re.match(r"^Fecha\s+Descripci", linea) or
                        re.match(r"^operaci", linea, re.IGNORECASE) or
                        "$" in linea or
                        "Saldo inicial:" in linea or
                        "Saldo final:" in linea or
                        "RESUMEN DE CUENTA" in linea or
                        "Periodo:" in linea or "Período:" in linea or
                        linea.startswith("CVU:") or
                        "mercadopago" in linea.lower() or
                        "Mercado Libre" in linea or
                        "Fecha de generaci" in linea or
                        re.match(r"^\d+$", linea)
                    )
                    if not es_ignorable:
                        prefijo_pendiente = (prefijo_pendiente + " " + linea).strip() if prefijo_pendiente else linea
                    else:
                        just_completed_movement = False

            i += 1

        # Crear el archivo Excel
        if saldo_inicial and saldo_final:
            try:
                from openpyxl import Workbook

                movs = [dict(m, Importe=convertir_a_numerico(m["Importe"])) for m in movimientos]
                nombre_hoja = str(cvu) if cvu else (
                    f"MercadoPago {nombre_titular[:15] if nombre_titular else 'Cuenta'}")

                usd = _parsear_usd(texto_usd) if texto_usd else None
                wb = Workbook()
                wb.remove(wb.active)
                # Con cuenta en dólares: una hoja por cuenta (ARS / USD), como Galicia Más
                hoja_ars = f"ARS {nombre_hoja}" if usd else nombre_hoja
                _escribir_hoja(wb, hoja_ars, nombre_hoja, convertir_a_numerico(saldo_inicial),
                               convertir_a_numerico(saldo_final), nombre_titular, periodo, movs, '"$ "#,##0.00')
                total = len(movs)
                if usd:
                    titulo_usd = f"USD {usd['comitente']}" if usd["comitente"] else "USD"
                    _escribir_hoja(wb, titulo_usd, titulo_usd, usd["saldo_inicial"], usd["saldo_final"],
                                   nombre_titular, usd["periodo"] or periodo, usd["movimientos"],
                                   '"US$ "#,##0.00')
                    total += len(usd["movimientos"])

                output = io.BytesIO()
                wb.save(output)
                output.seek(0)
                if usd:
                    st.success(f"Archivo Excel creado con 2 hojas (pesos: {len(movs)} movimientos, "
                               f"dólares: {len(usd['movimientos'])} movimientos)")
                else:
                    st.success(f"Archivo Excel creado con {total} movimientos")
                return output.getvalue()

            except Exception as e:
                st.error(f"Error creando archivo Excel: {str(e)}")
                return None
        else:
            falta = []
            if not saldo_inicial:
                falta.append("inicial")
            if not saldo_final:
                falta.append("final")
            menciones = re.findall(r"(?i)saldo[^\n]{0,60}", texto)[:5]
            st.warning(
                f"No se encontró saldo {' y '.join(falta)}. "
                f"Primeras menciones de 'Saldo' en el PDF extraído: {menciones}"
            )
            return None

    except Exception as e:
        st.error(f"Error al procesar el archivo: {str(e)}")
        import traceback

        st.error(f"Detalles del error: {traceback.format_exc()}")
        return None


def convertir_a_numerico(importe_str):
    """Importe argentino a número: punto = miles, coma = decimal (-1.400 -> -1400; 33.688,50 -> 33688.5)."""
    if not importe_str:
        return 0.0
    importe_str = str(importe_str).strip()
    signo = -1 if importe_str.startswith("-") else 1
    importe_str = importe_str.lstrip("-").strip()
    if "," in importe_str:
        entera, decimal = importe_str.split(",", 1)
        numero_str = f"{entera.replace('.', '')}.{decimal}"
    else:
        numero_str = importe_str.replace(".", "")
    try:
        return signo * float(numero_str)
    except ValueError:
        return 0.0


_RE_MOV_USD = re.compile(
    r"^(\d{2}-\d{2}-\d{4})\s*(.*?)\s*(\d{10,})\s*US\$\s*(-?[\d.,]+)"
    r"(?:\s*\$\s*(-?[\d.,]+)\s*\$\s*([\d.,]+))?\s*US\$\s*(-?[\d.,]+)\s*$")


def _parsear_usd(texto_usd):
    """Sección 'RESUMEN DE TENENCIAS EN DÓLARES'. Columnas: Fecha, Descripción, ID, Valor (US$),
    Pesos usados/recibidos, Cotización del dólar, Saldo (US$). Pesos y cotización se agregan a la descripción."""
    def saldo(etiqueta):
        m = re.search(etiqueta + r"\s*:\s*US\$\s*(-?[\d.,]+)", texto_usd, re.IGNORECASE)
        return convertir_a_numerico(m.group(1)) if m else 0.0

    m_com = re.search(r"Comitente:\s*(\d+)", texto_usd)
    m_per = re.search(r"^(.*?)(?:Periodo|Período):", texto_usd, re.MULTILINE)
    movimientos = []
    actual = None
    for linea in texto_usd.splitlines():
        linea = linea.strip()
        if not linea:
            continue
        if re.match(r"^\d{2}-\d{2}-\d{4}", linea):
            actual = linea
        elif actual is not None:
            actual += " " + linea
        else:
            continue
        m = _RE_MOV_USD.match(" ".join(actual.split()))
        if m:
            fecha, desc, _id, valor, pesos, cotiz, _saldo = m.groups()
            desc = " ".join(desc.split())
            if pesos:
                desc += f" (pesos $ {pesos.lstrip('-')}, cotiz. $ {cotiz})"
            movimientos.append({"Fecha": fecha, "Descripcion": desc, "Importe": convertir_a_numerico(valor)})
            actual = None
    return {
        "comitente": m_com.group(1) if m_com else "",
        "periodo": m_per.group(1).strip() if m_per else None,
        "saldo_inicial": saldo(r"Saldo\s+inicial"),
        "saldo_final": saldo(r"Saldo\s+final"),
        "movimientos": movimientos,
    }


def _escribir_hoja(wb, nombre_hoja, titulo, saldo_inicial, saldo_final, nombre_titular, periodo, movimientos,
                   formato):
    """Hoja de reporte (saldos, titular, período, control y créditos/débitos en paralelo)."""
    from openpyxl.styles import Alignment, PatternFill, Font, Border, Side
    from openpyxl.formatting.rule import CellIsRule

    creditos = [m for m in movimientos if m["Importe"] > 0]
    debitos = [dict(m, Importe=abs(m["Importe"])) for m in movimientos if m["Importe"] < 0]

    ws = wb.create_sheet(title=limpiar_nombre_hoja(nombre_hoja))
    ws.sheet_view.showGridLines = False

    thin_border = Border(left=Side(style='thin', color="A6A6A6"), right=Side(style='thin', color="A6A6A6"),
                         top=Side(style='thin', color="A6A6A6"), bottom=Side(style='thin', color="A6A6A6"))
    color_bg_main = "2C3E50"
    fill_head_deb = PatternFill(start_color="C00000", end_color="C00000", fill_type="solid")
    fill_col_deb = PatternFill(start_color="F2DCDB", end_color="F2DCDB", fill_type="solid")
    fill_row_deb = PatternFill(start_color="FDE9D9", end_color="FDE9D9", fill_type="solid")
    fill_head_cred = PatternFill(start_color="00B050", end_color="00B050", fill_type="solid")
    fill_col_cred = PatternFill(start_color="EBF1DE", end_color="EBF1DE", fill_type="solid")
    fill_row_cred = PatternFill(start_color="F2F9F1", end_color="F2F9F1", fill_type="solid")

    # Encabezado
    ws.merge_cells("A1:G1")
    ws["A1"].value = f"REPORTE MERCADO PAGO - {titulo}"
    ws["A1"].font = Font(size=14, bold=True, color="FFFFFF")
    ws["A1"].fill = PatternFill(start_color=color_bg_main, end_color=color_bg_main, fill_type="solid")
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 25

    # Saldos
    for r, etiqueta, valor in ((3, "SALDO INICIAL", saldo_inicial), (4, "SALDO FINAL", saldo_final)):
        ws[f"A{r}"] = etiqueta
        ws[f"A{r}"].font = Font(bold=True, size=10, color="666666")
        ws[f"B{r}"] = valor
        ws[f"B{r}"].number_format = formato
        ws[f"B{r}"].font = Font(bold=True, size=11)
        ws[f"B{r}"].border = Border(bottom=Side(style='thin', color="DDDDDD"))

    # Titular / Período
    for r, etiqueta, valor in ((3, "TITULAR", nombre_titular), (4, "PERÍODO", periodo)):
        ws[f"D{r}"] = etiqueta
        ws[f"D{r}"].font = Font(bold=True, size=10, color="666666")
        ws[f"D{r}"].alignment = Alignment(horizontal='right')
        ws[f"E{r}"] = valor if valor else "Desconocido"
        ws[f"E{r}"].font = Font(bold=True, size=11)
        ws[f"E{r}"].alignment = Alignment(horizontal='center')
        ws.merge_cells(f"E{r}:G{r}")
        for c in ["E", "F", "G"]:
            ws[f"{c}{r}"].border = Border(bottom=Side(style='thin', color="DDDDDD"))

    # Control de saldos
    ws["D6"] = "CONTROL DE SALDOS"
    ws["D6"].font = Font(bold=True, size=10, color="666666")
    ws["D6"].alignment = Alignment(horizontal='center', vertical='bottom')
    ws["D7"].font = Font(bold=True, size=12)
    ws["D7"].alignment = Alignment(horizontal='center', vertical='center')
    ws["D7"].border = thin_border

    # Tablas
    f_header = 10
    f_sub = f_header + 1
    headers = ["Fecha", "Descripción", "Importe"]

    def tabla(cols, titulo_tabla, fill_head, fill_col, fill_row, filas, etiqueta_total):
        ws.merge_cells(f"{cols[0]}{f_header}:{cols[2]}{f_header}")
        c = ws[f"{cols[0]}{f_header}"]
        c.value = titulo_tabla
        c.fill = fill_head
        c.font = Font(bold=True, color="FFFFFF")
        c.alignment = Alignment(horizontal='center')
        c.border = thin_border
        for col, h in zip(cols, headers):
            c = ws[f"{col}{f_sub}"]
            c.value = h
            c.fill = fill_col
            c.font = Font(bold=True)
            c.alignment = Alignment(horizontal='center')
            c.border = thin_border
        f = f_sub + 1
        if not filas:
            ws.merge_cells(f"{cols[0]}{f}:{cols[2]}{f}")
            ws[f"{cols[0]}{f}"] = "SIN MOVIMIENTOS"
            ws[f"{cols[0]}{f}"].font = Font(italic=True, color="666666")
            ws[f"{cols[0]}{f}"].alignment = Alignment(horizontal='center')
            ws[f"{cols[0]}{f}"].border = thin_border
            return None
        inicio = f
        for m in filas:
            ws[f"{cols[0]}{f}"] = m["Fecha"]
            ws[f"{cols[0]}{f}"].alignment = Alignment(horizontal='center')
            ws[f"{cols[1]}{f}"] = str(m["Descripcion"])
            ws[f"{cols[2]}{f}"] = m["Importe"]
            ws[f"{cols[2]}{f}"].number_format = formato
            for col in cols:
                ws[f"{col}{f}"].fill = fill_row
                ws[f"{col}{f}"].border = thin_border
            f += 1
        ws.merge_cells(f"{cols[0]}{f}:{cols[1]}{f}")
        ws[f"{cols[0]}{f}"] = etiqueta_total
        ws[f"{cols[0]}{f}"].font = Font(bold=True)
        ws[f"{cols[0]}{f}"].alignment = Alignment(horizontal='right')
        ws[f"{cols[0]}{f}"].fill = fill_col
        ws[f"{cols[0]}{f}"].border = thin_border
        ws[f"{cols[2]}{f}"] = f"=SUM({cols[2]}{inicio}:{cols[2]}{f - 1})"
        ws[f"{cols[2]}{f}"].number_format = formato
        ws[f"{cols[2]}{f}"].font = Font(bold=True)
        ws[f"{cols[2]}{f}"].fill = fill_col
        ws[f"{cols[2]}{f}"].border = thin_border
        return f"{cols[2]}{f}"

    tot_cred = tabla(["A", "B", "C"], "CRÉDITOS", fill_head_cred, fill_col_cred, fill_row_cred, creditos,
                     "TOTAL CRÉDITOS") or "0"
    tot_deb = tabla(["E", "F", "G"], "DÉBITOS", fill_head_deb, fill_col_deb, fill_row_deb, debitos,
                    "TOTAL DÉBITOS") or "0"

    ws["D7"] = f"=B3+{tot_cred}-{tot_deb}-B4"
    ws["D7"].number_format = formato
    red_fill = PatternFill(start_color='FFC7CE', end_color='FFC7CE', fill_type='solid')
    red_font = Font(color='9C0006', bold=True)
    ws.conditional_formatting.add('D7', CellIsRule(operator='notEqual', formula=['0'], stopIfTrue=True,
                                                   fill=red_fill, font=red_font))

    for col, ancho in zip("ABCDEFG", (12, 45, 18, 25, 12, 45, 18)):
        ws.column_dimensions[col].width = ancho
    return ws
