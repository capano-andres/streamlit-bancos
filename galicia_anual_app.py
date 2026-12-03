"""Interfaz Streamlit del resumen anual / multi-período (Galicia, Credicoop)."""
import hashlib
import io
import re
from collections import OrderedDict
from datetime import date

import pandas as pd
import streamlit as st

import galicia_anual as ga

TIPOS = ["Socio", "Empresa", "Propia", "Otro"]
TIPOS_CUENTA = {"Caja de Ahorro": 2, "Cuenta Corriente": 1, "Mercado Pago": 3}  # valor de DATOS CUENTAS!L2
SIN_CAMBIO = "(dejar sugerida)"
COLS_IDENT = ["CUIT", "Nombre", "Columna", "Tipo"]


@st.cache_data(show_spinner=False)
def _clientes_estudio():
    """Lista privada de clientes del estudio: Secrets de Streamlit (.streamlit/secrets.toml en la PC).
    Sin caché de Streamlit: leer st.secrets dentro de st.cache_data bloquea la app (y parsear es instantáneo)."""
    try:
        return ga.parsear_clientes_estudio(st.secrets.get("clientes_estudio", ""))
    except Exception:  # sin archivo de secrets
        return {}


@st.cache_data(show_spinner=False)
def _leer(nombre, contenido, banco):
    """[Periodo] (uno por cuenta del Excel mensual), error. Con caché: abrir los Excel es lo más lento y no
    debe repetirse en cada clic (sin caché, 'Aplicar asignaciones' tardaba minutos con clientes grandes)."""
    try:
        return ga.leer_excel_mensual_cuentas(nombre, contenido, banco), None
    except ValueError as e:
        return [], str(e)


def _pdfs_a_excel(pdfs, procesar_pdf, cache_key="an_pdf_cache"):
    """
    Convierte los PDF subidos al Excel mensual con el lector del banco. Cada PDF se procesa UNA vez por sesión
    (caché en session_state por nombre + contenido): los clics siguientes no vuelven a leer los PDF.
    Devuelve [(nombre, xlsx_bytes | None, error | None)].
    """
    cache = st.session_state.setdefault(cache_key, {})
    claves = [(f.name, hashlib.sha1(f.getvalue()).hexdigest()) for f in pdfs]
    pendientes = [(f, k) for f, k in zip(pdfs, claves) if k not in cache]
    if pendientes:
        barra = st.progress(0.0)
        for i, (f, k) in enumerate(pendientes):
            barra.progress(i / len(pendientes), text=f"Leyendo {f.name} ({i + 1} de {len(pendientes)})…")
            contenido = f.getvalue()
            if ga.pdf_sin_texto(contenido):
                cache[k] = (None, f"{f.name}: no se pudo leer, {ga.MSG_PDF_IMAGEN} Ese mes queda vacío (en 0).")
                continue
            buf = io.BytesIO(contenido)
            buf.name = f.name
            # Los mensajes del lector mensual ("Archivo Excel creado...") se descartan: acá sólo interesa el Excel
            lugar = st.empty()
            with lugar.container():
                try:
                    res = procesar_pdf(buf)
                except Exception:
                    res = None
            lugar.empty()
            cache[k] = (res, None if res else
                        f"{f.name}: no se pudo leer con el formato elegido (¿es de este banco / formato?). "
                        "Ese mes queda vacío (en 0).")
        barra.empty()
    # sólo se guardan los PDF subidos ahora (no acumular memoria)
    st.session_state[cache_key] = {k: cache[k] for k in claves}
    return [(f.name,) + cache[k] for f, k in zip(pdfs, claves)]


CAMPOS_POR_CUENTA = ("nro_cuenta", "cbu", "tipo_cuenta", "moneda", "subtitulo")


def _control_cuenta(cuenta, moneda):
    """
    Al cambiar de cuenta (resúmenes con varias cuentas) guarda las asignaciones y los datos propios de la cuenta
    anterior y recupera los de la elegida. Las contrapartes identificadas son del cliente y se comparten.
    """
    ss = st.session_state
    guardadas = ss.setdefault("an_por_cuenta", {})
    actual = ss.get("an_cuenta_activa")
    if actual == cuenta:
        return
    if actual is not None:
        guardadas[actual] = {"asign": dict(ss["an_asign"]),
                             **{k: ss.get(f"an_dc_{k}") for k in CAMPOS_POR_CUENTA}}
        previo = guardadas.get(cuenta, {})
        ss["an_asign"] = dict(previo.get("asign", {}))
        ss["an_dud_ver"] += 1
        for k in CAMPOS_POR_CUENTA:
            if previo.get(k) is not None:
                ss[f"an_dc_{k}"] = previo[k]
            else:
                ss.pop(f"an_dc_{k}", None)
    ss["an_cuenta_activa"] = cuenta
    if cuenta:
        ss.setdefault("an_dc_nro_cuenta", cuenta)
    ss.setdefault("an_dc_moneda", "USD" if moneda == "USD" else "$")


@st.cache_data(show_spinner=False)
def _leer_anual(nombre, contenido):
    return ga.leer_anual_app(nombre, contenido)


def _restaurar_config(datos_anual):
    """Carga en la pantalla la configuración y los datos de la cuenta guardados en el anual."""
    ss = st.session_state
    cfg = datos_anual["config"] or {}
    ss["an_ident_base"] = pd.DataFrame(cfg.get("identificados", []), columns=COLS_IDENT)
    ss["an_ident_ver"] += 1
    ss.pop("an_ident_df", None)
    ss["an_asign"] = dict(cfg.get("asignaciones", {}))
    ss["an_dud_ver"] += 1
    if "por_fecha" in cfg:
        ss["an_por_fecha"] = bool(cfg["por_fecha"])
    if cfg.get("umbral"):
        ss["an_umbral"] = int(cfg["umbral"])
    dc = datos_anual["datos_cuenta"] or {}
    tipo_txt = {v: k for k, v in TIPOS_CUENTA.items()}.get(dc.get("tipo_cuenta"))
    for k, v in (("sociedad", dc.get("sociedad")), ("cuit", dc.get("cuit")), ("nro_cuenta", dc.get("nro_cuenta")),
                 ("cbu", dc.get("cbu")), ("tipo_cuenta", tipo_txt), ("moneda", dc.get("moneda")),
                 ("ejercicio_nro", dc.get("ejercicio_nro")), ("subtitulo", dc.get("subtitulo")),
                 ("fecha_cierre", dc.get("fecha_cierre"))):
        if v not in (None, ""):
            ss[f"an_dc_{k}"] = v if k == "fecha_cierre" else str(v)
    ss["an_titular_cargado"] = re.sub(r"\D", "", str(dc.get("cuit") or "")) or ss.get("an_titular_cargado")
    ss["an_cliente_adoptar"] = True  # la configuración restaurada es del cliente que se está cargando


CAMPOS_CUENTA = ("sociedad", "cuit", "nro_cuenta", "cbu", "tipo_cuenta", "moneda", "ejercicio_nro", "subtitulo",
                 "fecha_cierre")


def _control_cliente(clave):
    """
    Si cambió el cliente (titular de los Excel subidos), limpia lo cargado para el anterior: contrapartes
    identificadas, asignaciones manuales y datos de la cuenta. Una configuración recién restaurada
    (anual generado por la app) se adopta para el cliente actual. Devuelve True si se limpió algo.
    """
    ss = st.session_state
    if ss.pop("an_cliente_adoptar", False):
        ss["an_cliente"] = clave
        return False
    if ss.get("an_cliente") == clave:
        return False
    habia_datos = bool(len(ss["an_ident_base"]) or ss["an_asign"] or ss.get("an_dc_sociedad"))
    ss["an_cliente"] = clave
    ss["an_ident_base"] = pd.DataFrame(columns=COLS_IDENT)
    ss["an_ident_ver"] += 1
    ss.pop("an_ident_df", None)
    ss["an_asign"] = {}
    ss["an_dud_ver"] += 1
    ss["an_titular_cargado"] = None
    for k in CAMPOS_CUENTA:
        ss.pop(f"an_dc_{k}", None)
    ss["an_por_cuenta"] = {}
    ss["an_cuenta_activa"] = None
    return habia_datos


def _estado_inicial():
    ss = st.session_state
    ss.setdefault("an_ident_base", pd.DataFrame(columns=COLS_IDENT))
    ss.setdefault("an_ident_ver", 0)
    ss.setdefault("an_asign", {})
    ss.setdefault("an_titular_cargado", None)
    ss.setdefault("an_dud_ver", 0)


def _ident_actual():
    """Lista de identificados según el editor (o la base si el editor aún no existe)."""
    df = st.session_state.get("an_ident_df", st.session_state["an_ident_base"])
    filas = []
    for _, r in df.iterrows():
        d = {k: ("" if pd.isna(r.get(k)) else str(r.get(k)).strip()) for k in COLS_IDENT}
        if d["CUIT"] or d["Nombre"]:
            filas.append(d)
    return filas


def _agregar_identificados(nuevos):
    base = st.session_state.get("an_ident_df", st.session_state["an_ident_base"])
    existentes = {(str(r["CUIT"]), str(r["Nombre"]).upper()) for _, r in base.iterrows()}
    nuevos = [n for n in nuevos if (n["CUIT"], n["Nombre"].upper()) not in existentes]
    if nuevos:
        base = pd.concat([base, pd.DataFrame(nuevos, columns=COLS_IDENT)], ignore_index=True)
    st.session_state["an_ident_base"] = base.reset_index(drop=True)
    st.session_state["an_ident_ver"] += 1


def _fmt(v):
    return f"{v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def render(banco="GALICIA", procesar_pdf=None):
    """banco: clave de ga.BANCOS_INFO (GALICIA, CREDICOOP, MERCADO PAGO).
    procesar_pdf: lector mensual del formato elegido (PDF -> bytes del Excel mensual); permite subir los PDF."""
    # Usar todo el ancho de la pantalla en este modo (tablas con muchas columnas)
    st.markdown("<style>.block-container{max-width:100%;padding-left:2rem;padding-right:2rem;}</style>",
                unsafe_allow_html=True)
    _estado_inicial()
    ss = st.session_state
    nombre_banco = banco.title()

    st.markdown("---")
    if procesar_pdf:
        st.caption(f"Subí los PDF de {nombre_banco} tal como los descarga el banco, o los Excel mensuales que genera "
                   "esta app (modo 'Resumen mensual'). Se pueden mezclar.")
    else:
        st.caption(f"Subí los Excel mensuales de {nombre_banco} que genera esta app (modo 'Resumen mensual').")

    # ------------------------------------------------------------------ Paso 1
    st.header("1. Carga de resúmenes")
    archivos = st.file_uploader(f"Resúmenes de {nombre_banco} (PDF o Excel mensual)" if procesar_pdf else
                                f"Excel mensuales de {nombre_banco}",
                                type=["xlsx", "pdf"] if procesar_pdf else ["xlsx"], accept_multiple_files=True,
                                key=f"an_archivos_{banco}")
    anual = st.file_uploader("Anual generado por la app (opcional): para agregarle los meses de arriba",
                             type=["xlsx"], key=f"an_anual_{banco}")

    previos = []
    if anual is not None:
        try:
            datos_anual = _leer_anual(anual.name, anual.getvalue())
        except ValueError as e:
            st.error(str(e))
            return
        previos = datos_anual["periodos"]
        for a in datos_anual["advertencias"]:
            st.warning(a)
        if ss.get("an_anual_cargado") != (anual.name, anual.size):
            _restaurar_config(datos_anual)
            ss["an_anual_cargado"] = (anual.name, anual.size)

    if not archivos and not previos:
        st.info("Subí uno o más Excel mensuales para empezar.")
        return

    periodos, errores = [], []
    archivos = archivos or []
    pdfs = [f for f in archivos if f.name.lower().endswith(".pdf")]
    leidos = [(f.name, f.getvalue(), None) for f in archivos if not f.name.lower().endswith(".pdf")]
    if pdfs and procesar_pdf:
        leidos += _pdfs_a_excel(pdfs, procesar_pdf)
    for nombre, contenido, err in leidos:
        if not err:
            ps, err = _leer(nombre, contenido, banco)
        if err:
            errores.append(err)
        else:
            periodos.extend(ps)
    for e in errores:
        st.error(e)

    # Resúmenes con varias cuentas: un anual por cuenta, de a una
    cuentas = list(dict.fromkeys(p.cuenta for p in periodos + previos))
    cuenta = cuentas[0] if cuentas else ""
    if len(cuentas) > 1:
        etiquetas = {f"{c or 'Cuenta principal'} ({next((p.moneda for p in periodos + previos if p.cuenta == c), '$')})": c
                     for c in cuentas}
        if previos and ss.get("an_cuenta_sel") not in etiquetas:
            # el anual subido es de esta cuenta
            ss["an_cuenta_sel"] = next(e for e, c in etiquetas.items() if c == previos[0].cuenta)
        st.info(f"Los resúmenes traen {len(cuentas)} cuentas: se genera un anual por cuenta. Elegí con cuál trabajar; "
                "lo que asignes en cada una se conserva al cambiar.")
        cuenta = etiquetas[st.selectbox("Cuenta", list(etiquetas), key="an_cuenta_sel")]
    periodos = [p for p in periodos if p.cuenta == cuenta]
    previos = [p for p in previos if p.cuenta == cuenta]

    if ss.get("an_por_fecha", True):
        # Por fecha, los movimientos repetidos entre el anual y los resúmenes se descartan al reagrupar
        # (conservando la columna que tenían en el anual, aunque se haya corregido a mano)
        periodos = previos + periodos
    else:
        # Por resumen: si se subió de nuevo el mismo mes, manda el Excel mensual nuevo
        nuevos = {(p.hasta.year, p.hasta.month) for p in periodos}
        reemplazados = [p for p in previos if (p.hasta.year, p.hasta.month) in nuevos]
        if reemplazados:
            st.info("Se reemplazan con el Excel mensual subido: " + ", ".join(ga.MESES[p.hasta.month - 1] for p in reemplazados))
        periodos = [p for p in previos if (p.hasta.year, p.hasta.month) not in nuevos] + periodos
    if not periodos:
        return

    periodos, advertencias = ga.preparar_periodos(periodos)
    for a in advertencias:
        st.warning(a)

    # Cliente nuevo: no arrastrar identificados / asignaciones / datos de la cuenta del cliente anterior
    titular_archivos = next((p.titular for p in periodos if not p.vacio and p.titular), "")
    if _control_cliente(ga.normalizar(titular_archivos)):
        st.info(f"Cliente nuevo ({titular_archivos}): se limpiaron las contrapartes, asignaciones y datos de la "
                "cuenta del cliente anterior.")
    _control_cuenta(cuenta, next((p.moneda for p in periodos), "$"))

    # Ejercicio: 12 meses que terminan en el mes de cierre (puede no ser año calendario)
    ultimo_real = max((p for p in periodos if not p.vacio), key=lambda p: p.hasta)
    if not isinstance(ss.get("an_dc_fecha_cierre"), date):
        ss["an_dc_fecha_cierre"] = date(ultimo_real.hasta.year, 12, 31)
    c1, c2 = st.columns([1, 2])
    with c1:
        cierre = st.date_input("Cierre del ejercicio", key="an_dc_fecha_cierre", format="DD/MM/YYYY",
                               help="Ej.: 31/10/2026 = ejercicio de noviembre 2025 a octubre 2026.")
    with c2:
        por_fecha = st.checkbox("Asignar cada movimiento al mes de su fecha (no al mes de cierre del resumen)",
                                value=True, key="an_por_fecha",
                                help="Un resumen del 26/12 al 30/01 reparte sus movimientos entre diciembre y enero.")
        completar = st.checkbox("Completar en 0 los meses del ejercicio sin resumen", value=True, key="an_completar")
        meses = ga.meses_ejercicio(cierre)
        st.caption(f"Ejercicio {ga.nombre_ejercicio(cierre)}: {ga.MESES[meses[0][1] - 1].capitalize()} {meses[0][0]} "
                   f"a {ga.MESES[meses[-1][1] - 1].capitalize()} {meses[-1][0]}.")
    if por_fecha:
        periodos, adv_fecha = ga.reagrupar_por_fecha(periodos)
        for a in adv_fecha:
            st.warning(a)
        ventana = set(meses)
        fuera_ej = [p for p in periodos if (p.hasta.year, p.hasta.month) not in ventana]
        if fuera_ej:
            st.info("Movimientos de meses fuera del ejercicio (" + ", ".join(p.etiqueta for p in fuera_ej) + "): no se "
                    "muestran; su efecto ya está incluido en el saldo inicial del primer mes del ejercicio.")
        periodos = [p for p in periodos if p not in fuera_ej]
        if not periodos:
            st.error("Ningún movimiento cae dentro del ejercicio: revisá la fecha de cierre.")
            return
    if completar:
        periodos, agregados, fuera = ga.completar_ejercicio(periodos, cierre)
        if agregados:
            st.info("Meses sin resumen que se cargan en 0: " + ", ".join(p.etiqueta for p in agregados))
        if fuera:
            st.warning("Resúmenes fuera del ejercicio (revisá la fecha de cierre): " + ", ".join(p.etiqueta for p in fuera))
    else:
        periodos = [p for p in periodos if not p.vacio]
        ga._etiquetar(periodos)

    st.dataframe(pd.DataFrame([{
        "Período": p.etiqueta, "Archivo": p.archivo,
        "Desde": p.desde.strftime("%d/%m/%Y"), "Hasta": p.hasta.strftime("%d/%m/%Y"),
        "Saldo inicial": _fmt(p.saldo_inicial), "Créditos": _fmt(p.total_creditos),
        "Débitos": _fmt(p.total_debitos), "Saldo final": _fmt(p.saldo_final),
        "Control": "— sin resumen (en 0)" if p.vacio else ("✅" if abs(p.control) <= 0.01 else f"❌ {_fmt(p.control)}"),
    } for p in periodos]), hide_index=True, use_container_width=True)

    cuit_titular = ga.detectar_cuit_titular(periodos)
    titular = periodos[0].titular

    # Precarga del titular como cuenta propia (una sola vez por titular)
    if cuit_titular and ss["an_titular_cargado"] != cuit_titular:
        _agregar_identificados([{"CUIT": cuit_titular, "Nombre": "", "Columna": "", "Tipo": "Propia"}])
        ss["an_titular_cargado"] = cuit_titular

    ss.setdefault("an_dc_sociedad", titular)
    ss.setdefault("an_dc_cuit", _cuit_guiones(cuit_titular))
    with st.expander("Datos de la cuenta (hoja DATOS CUENTAS)", expanded=False):
        c1, c2 = st.columns(2)
        with c1:
            sociedad = st.text_input("Sociedad / Titular", key="an_dc_sociedad")
            cuit = st.text_input("CUIT", key="an_dc_cuit")
            nro_cuenta = st.text_input("N° de cuenta", key="an_dc_nro_cuenta")
            cbu = st.text_input("CBU", key="an_dc_cbu")
        with c2:
            if ss.get("an_dc_tipo_cuenta") not in TIPOS_CUENTA:
                ss.pop("an_dc_tipo_cuenta", None)
            tipo_txt = st.selectbox("Tipo de cuenta", list(TIPOS_CUENTA), key="an_dc_tipo_cuenta")
            tipo_cuenta = TIPOS_CUENTA[tipo_txt]
            moneda = st.selectbox("Moneda", ["$", "USD"], key="an_dc_moneda")
            ejercicio = st.text_input("Ejercicio económico N°", key="an_dc_ejercicio_nro")
            subtitulo = st.text_input("Subtítulo de la hoja del año (ej. CUENTA SUELDO)", key="an_dc_subtitulo",
                                      placeholder="Vacío = según el tipo de cuenta")

    # ------------------------------------------------------------------ Paso 2
    st.header("2. Revisión antes de generar")

    st.subheader("Contrapartes a identificar sí o sí")
    st.caption("Socios, empresas conocidas o cuentas propias. Todo movimiento que coincida por CUIT o por nombre "
               "(coincidencia parcial, admite nombres truncados) va a su propia columna, sin importar el monto. "
               "Tipo 'Propia' = transferencia entre cuentas propias.")
    ident_df = st.data_editor(
        ss["an_ident_base"], num_rows="dynamic", use_container_width=True, hide_index=True,
        key=f"an_ident_editor_{ss['an_ident_ver']}",
        column_config={
            "CUIT": st.column_config.TextColumn("CUIT", help="Sólo números o con guiones"),
            "Nombre": st.column_config.TextColumn("Razón social / nombre"),
            "Columna": st.column_config.TextColumn("Nombre de columna", help="Si queda vacío se usa el nombre o CUIT"),
            "Tipo": st.column_config.SelectboxColumn("Tipo", options=TIPOS, default="Otro"),
        })
    ss["an_ident_df"] = ident_df
    identificados = _ident_actual()

    ss.setdefault("an_umbral", 0)
    umbral_txt = st.number_input(
        "Columna propia en el resumen para terceros cuyo total supere $ (0 = todos en una sola columna, "
        "desplegados en la hoja TERCEROS)", min_value=0, step=100000, key="an_umbral")
    umbral = umbral_txt or None

    clientes_estudio = _clientes_estudio()
    movs, cols = ga.clasificar(periodos, identificados, ss["an_asign"], cuit_titular, umbral=umbral,
                               clientes_estudio=clientes_estudio)
    if clientes_estudio:
        con_cliente = [m for m in movs if m.origen == "estudio"]
        nombres_cli = sorted({m.columna.split(":", 1)[1] for m in con_cliente})
        st.caption(f"Clientes del estudio: {len(clientes_estudio)} en la lista · {len(con_cliente)} movimiento(s) con "
                   f"{len(nombres_cli)} cliente(s)" + (": " + ", ".join(nombres_cli) if nombres_cli else "") +
                   " (columna propia para cada uno).")
    else:
        st.caption("Lista de clientes del estudio no configurada (Secrets de Streamlit → 'clientes_estudio').")
    col_por_clave = {c.clave: c for c in cols}

    with st.expander("Contrapartes detectadas en transferencias", expanded=False):
        st.caption("Las transferencias de/a terceros van a una sola columna por lado y se despliegan, una fila por "
                   "contraparte, en la hoja TERCEROS. Marcá las que quieras en su propia columna y agregalas "
                   "a la tabla de arriba.")
        filas = ga.resumen_contrapartes(movs)
        if filas:
            df_cp = pd.DataFrame(filas)
            df_cp.insert(0, "Agregar", False)
            df_cp["Columnas"] = df_cp["Columnas"].map(lambda s: ", ".join(
                col_por_clave[k].etiqueta if k in col_por_clave else k for k in s.split(", ")))
            ed = st.data_editor(df_cp, hide_index=True, use_container_width=True, key="an_detectadas",
                                disabled=[c for c in df_cp.columns if c != "Agregar"],
                                column_config={"Total": st.column_config.NumberColumn(format="%.2f")})
            if st.button("Agregar seleccionadas a 'Contrapartes a identificar'"):
                nuevos = [{"CUIT": r["CUIT"], "Nombre": r["Nombre"], "Columna": r["Nombre"] or f"CUIT {r['CUIT']}",
                           "Tipo": "Otro"} for _, r in ed[ed["Agregar"]].iterrows()]
                _agregar_identificados(nuevos)
                st.rerun()
        else:
            st.write("No se detectaron transferencias con contraparte.")

    st.subheader("Movimientos a revisar")
    ver_todos = st.checkbox("Mostrar todos los movimientos (para reasignar cualquiera)", key="an_ver_todos")
    lista = [m for m in movs if ver_todos or m.dudoso or m.origen == "manual"]
    if lista:
        def etiqueta(clave):
            return col_por_clave[clave].etiqueta if clave in col_por_clave else clave

        def nombre_corto(c):
            # Sin el prefijo "C · " / "D · ": cada tabla ya es de un solo lado
            return c.etiqueta.split(" · ", 1)[-1]

        detalle = st.checkbox("Ver de a un movimiento (por defecto se agrupan por descripción)", key="an_ver_detalle")
        if detalle:
            st.caption("Elegí una columna existente o escribí el nombre de una columna nueva. 'Iguales' asigna todos "
                       "los movimientos con la misma descripción (sin números). Tip: Shift + rueda del mouse para "
                       "desplazarte a los costados.")
        else:
            st.caption("Cada fila agrupa los movimientos con la misma descripción (sin números): elegí la columna o "
                       "escribí una nueva y se asigna a todos. Tip: Shift + rueda del mouse para desplazarte.")
        # Filtro por texto + marcar todas las filtradas (para no tildar miles de filas a mano)
        f1, f2 = st.columns([3, 1])
        with f1:
            filtro = st.text_input("Filtrar descripciones que contengan",
                                   placeholder="Ej.: NAVE   ·   varios separados por coma: NAVE, PAYWAY, PRISMA",
                                   key="an_filtro_desc")
        with f2:
            st.write("")
            marcar_todas = st.checkbox("Marcar todas las filtradas", key="an_marcar_filtradas")
        terminos = [ga.normalizar(t) for t in filtro.split(",") if t.strip()]
        if terminos:
            lista = [m for m in lista if any(t in ga.normalizar(m.descripcion) for t in terminos)]
            st.caption(f"Filtro aplicado: {len(lista)} movimiento(s) coinciden.")
            if not lista:
                st.info("Ninguna descripción coincide con el filtro.")
        sel_inicial = bool(marcar_todas)
        clave_vista = f"{abs(hash((filtro, marcar_todas))) % 10**8}"
        ediciones = []  # (DataFrame editado, {etiqueta: clave})
        with st.form("an_form_dudosos"):
            for lado, titulo in (("C", "Créditos"), ("D", "Débitos")):
                movs_lado = [m for m in lista if m.lado == lado]
                if not movs_lado:
                    continue
                # Columnas del anual + las fijas que todavía no tienen movimientos (si se asigna a una, aparece)
                claves_lado = {c.clave for c in cols}
                cols_lado = [c for c in cols if c.lado == lado] +                     [c for c in ga._columnas_conocidas().values() if c.lado == lado and c.clave not in claves_lado]
                clave_por_nombre = {nombre_corto(c): c.clave for c in cols_lado}
                opciones = [SIN_CAMBIO] + list(clave_por_nombre)
                comunes = {
                    "Sel": st.column_config.CheckboxColumn("✓", width="small",
                                                           help="Marcá varias y asignalas juntas con los campos de abajo"),
                    "ID": None,
                    "Descripción": st.column_config.TextColumn(width="large"),
                    "Asignar a": st.column_config.SelectboxColumn(options=opciones, width="medium"),
                    "Nueva columna": st.column_config.TextColumn(width="small"),
                    "Columna actual": st.column_config.TextColumn(width="medium"),
                    "Motivo": st.column_config.TextColumn(width="medium"),
                }
                if detalle:
                    df_d = pd.DataFrame([{
                        "Sel": sel_inicial, "ID": f"id:{m.id}", "Concepto": f"concepto:{m.lado}:{m.concepto}",
                        "Período": periodos[m.periodo_idx].etiqueta, "Fecha": m.fecha,
                        "Descripción": m.descripcion, "Importe": m.importe,
                        "Columna actual": etiqueta(m.columna).split(" · ", 1)[-1], "Motivo": m.motivo,
                        "Asignar a": SIN_CAMBIO, "Nueva columna": "", "Aplicar a iguales": True,
                    } for m in movs_lado])
                    orden = ["Sel", "Período", "Fecha", "Descripción", "Importe", "Asignar a", "Nueva columna",
                             "Aplicar a iguales", "Columna actual", "Motivo"]
                    config = {**comunes, "Concepto": None,
                              "Período": st.column_config.TextColumn(width="small"),
                              "Fecha": st.column_config.TextColumn(width="small"),
                              "Importe": st.column_config.NumberColumn(format="%.2f", width="small"),
                              "Aplicar a iguales": st.column_config.CheckboxColumn(
                                  "Iguales", width="small", help="Aplicar a todos los de igual descripción")}
                    st.markdown(f"**{titulo}** ({len(movs_lado)})")
                else:
                    grupos = OrderedDict()
                    for m in movs_lado:
                        grupos.setdefault(m.concepto, []).append(m)
                    filas_g = []
                    for concepto, ms in grupos.items():
                        actuales = {etiqueta(m.columna).split(" · ", 1)[-1] for m in ms}
                        meses = list(dict.fromkeys(periodos[m.periodo_idx].etiqueta for m in ms))
                        filas_g.append({
                            "Sel": sel_inicial, "ID": f"concepto:{lado}:{concepto}", "Descripción": ms[0].descripcion,
                            "Cantidad": len(ms), "Total": round(sum(m.importe for m in ms), 2),
                            "Meses": ", ".join(meses) if len(meses) <= 3 else f"{len(meses)} meses",
                            "Columna actual": actuales.pop() if len(actuales) == 1 else "(varias)",
                            "Motivo": ms[0].motivo, "Asignar a": SIN_CAMBIO, "Nueva columna": "",
                        })
                    filas_g.sort(key=lambda f: -f["Total"])
                    df_d = pd.DataFrame(filas_g)
                    orden = ["Sel", "Descripción", "Cantidad", "Total", "Asignar a", "Nueva columna", "Columna actual",
                             "Meses", "Motivo"]
                    config = {**comunes,
                              "Cantidad": st.column_config.NumberColumn(width="small"),
                              "Total": st.column_config.NumberColumn(format="%.2f", width="small"),
                              "Meses": st.column_config.TextColumn(width="small")}
                    st.markdown(f"**{titulo}** ({len(movs_lado)} movimientos en {len(filas_g)} descripciones)")
                ed = st.data_editor(
                    df_d, hide_index=True, use_container_width=True,
                    key=f"an_dud_editor_{lado}_{'det' if detalle else 'grp'}_{ss['an_dud_ver']}_{clave_vista}",
                    disabled=[c for c in df_d.columns
                              if c not in ("Sel", "Asignar a", "Nueva columna", "Aplicar a iguales")],
                    # Primero lo que se edita, al final lo informativo: así no hace falta desplazarse
                    column_order=orden, column_config=config)
                # Asignación en bloque de las filas marcadas con ✓
                c1, c2 = st.columns(2)
                with c1:
                    masivo = st.selectbox(f"Asignar las marcadas ({titulo.lower()}) a", opciones,
                                          key=f"an_masivo_{lado}_{ss['an_dud_ver']}")
                with c2:
                    masivo_nueva = st.text_input("…o a una columna nueva", key=f"an_masivo_nueva_{lado}_{ss['an_dud_ver']}",
                                                 placeholder="Nombre de la columna nueva")
                ediciones.append((ed, clave_por_nombre, masivo, masivo_nueva))
            aplicar = st.form_submit_button("Aplicar asignaciones")
        if aplicar:
            antes = dict(ss["an_asign"])
            for ed, clave_por_nombre, masivo, masivo_nueva in ediciones:
                for _, r in ed.iterrows():
                    nueva = str(r["Nueva columna"] or "").strip()
                    elegido = r["Asignar a"]
                    if r["Sel"]:  # marcada: manda lo elegido abajo (si se eligió algo)
                        if str(masivo_nueva or "").strip():
                            nueva, elegido = str(masivo_nueva).strip(), SIN_CAMBIO
                        elif masivo and masivo != SIN_CAMBIO:
                            nueva, elegido = "", masivo
                    if nueva:
                        destino = "NEW:" + nueva
                    elif elegido and elegido != SIN_CAMBIO and elegido in clave_por_nombre:
                        destino = clave_por_nombre[elegido]
                    else:
                        continue
                    # Agrupado: la fila ya es el concepto. Detalle: concepto si 'Iguales', si no sólo ese movimiento
                    clave = r["ID"] if not detalle or not r["Aplicar a iguales"] else r["Concepto"]
                    ss["an_asign"][clave] = destino
            # Recargar sólo si cambió algo: evita un bucle de recargas (cada una reclasifica todo)
            if ss["an_asign"] != antes:
                ss["an_dud_ver"] += 1
                st.rerun()
            st.info("No había cambios para aplicar: elegí una columna (fila o marcadas) o escribí una nueva.")
        if ss["an_asign"] and st.button("Borrar todas las asignaciones manuales"):
            ss["an_asign"] = {}
            ss["an_dud_ver"] += 1
            st.rerun()
    else:
        st.success("No hay movimientos para revisar.")

    st.subheader("Vista previa de columnas")
    tot = ga.totales_por_columna(movs, cols, periodos)
    filas = []
    for c in cols:  # las mismas columnas que va a tener el Excel (las fijas aparecen aunque estén en 0)
        valores = tot[c.clave]
        fila = {"Columna": c.etiqueta}
        for p, v in zip(periodos, valores):
            fila[p.etiqueta] = v
        fila["TOTAL"] = round(sum(valores), 2)
        filas.append(fila)
    if filas:
        df_prev = pd.DataFrame(filas)
        num = [k for k in df_prev.columns if k != "Columna"]
        st.dataframe(df_prev.style.format(_fmt, subset=num), hide_index=True, use_container_width=True)
    saldo = periodos[0].saldo_inicial
    descuadres = []
    for pi, p in enumerate(periodos):
        cred = sum(m.importe for m in movs if m.periodo_idx == pi and m.lado == "C")
        deb = sum(m.importe for m in movs if m.periodo_idx == pi and m.lado == "D")
        saldo = round(saldo + cred - deb, 2)
        if abs(saldo - p.saldo_final) > 0.01:
            descuadres.append(f"{p.etiqueta}: saldo calculado {_fmt(saldo)} vs. resumen {_fmt(p.saldo_final)}")
    if descuadres:
        st.warning("La columna SALDO S/BCO no coincidirá con el banco en: " + "; ".join(descuadres))
    else:
        st.success("La columna SALDO S/BCO coincide con el saldo final de cada resumen.")

    # ------------------------------------------------------------------ Paso 3
    st.header("3. Generar Excel")
    datos_cuenta = dict(sociedad=sociedad, cuit=cuit, nro_cuenta=nro_cuenta, cbu=cbu, tipo_cuenta=tipo_cuenta,
                        moneda=moneda, ejercicio_nro=ejercicio, fecha_cierre=cierre,
                        saldo_anterior=periodos[0].saldo_inicial, banco=banco, subtitulo=subtitulo.strip().upper())
    config = {"identificados": identificados, "asignaciones": ss["an_asign"], "umbral": umbral, "por_fecha": por_fecha}
    sufijo_cuenta = f" {re.sub(r'[^A-Za-z0-9 $._-]', '-', cuenta)}" if cuenta else ""
    nombre = f"{nombre_banco}{sufijo_cuenta} Resumen {periodos[0].hasta:%m-%Y} a {periodos[-1].hasta:%m-%Y}.xlsx"
    # Armar el Excel es lo más lento (varios segundos con miles de movimientos): sólo se genera al pedirlo, y
    # se reutiliza mientras no cambie nada (si se cambia una asignación o un dato, hay que volver a generarlo)
    firma = hashlib.sha1(repr((
        sorted(datos_cuenta.items(), key=str), repr(config), [c.clave for c in cols],
        [(p.etiqueta, p.saldo_inicial, p.saldo_final, p.vacio) for p in periodos],
        [(m.periodo_idx, m.lado, m.fecha, m.descripcion, m.importe, m.columna, m.detalle) for m in movs],
    )).encode("utf-8")).hexdigest()
    generado = ss.get("an_excel")
    if not generado or generado[0] != firma:
        if generado:
            st.info("Hubo cambios desde la última vez: volvé a generar el Excel.")
        if st.button("Generar Excel anual", type="primary"):
            with st.spinner("Armando el Excel…"):
                ss["an_excel"] = (firma, ga.generar_excel_anual(periodos, movs, cols, datos_cuenta, config=config))
            generado = ss["an_excel"]
    if generado and generado[0] == firma:
        st.download_button("Descargar Excel anual", data=generado[1], file_name=nombre, type="primary",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    st.caption("El anual guarda los identificados, las asignaciones y los datos de la cuenta: para seguir con este "
               "cliente, subilo en 'Anual generado por la app'.")


def _cuit_guiones(c):
    return f"{c[:2]}-{c[2:10]}-{c[10:]}" if c and len(c) == 11 else (c or "")
