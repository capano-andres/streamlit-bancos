"""Interfaz Streamlit del resumen anual / multi-período (Galicia, Credicoop)."""
import json
import re

import pandas as pd
import streamlit as st

import galicia_anual as ga

TIPOS = ["Socio", "Empresa", "Propia", "Otro"]
TIPOS_CUENTA = {"Caja de Ahorro": 2, "Cuenta Corriente": 1, "Mercado Pago": 3}  # valor de DATOS CUENTAS!L2
SIN_CAMBIO = "(dejar sugerida)"
COLS_IDENT = ["CUIT", "Nombre", "Columna", "Tipo"]


@st.cache_data(show_spinner=False)
def _leer(nombre, contenido, banco):
    try:
        return ga.leer_excel_mensual(nombre, contenido, banco), None
    except ValueError as e:
        return None, str(e)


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


def _estado_inicial():
    ss = st.session_state
    ss.setdefault("an_ident_base", pd.DataFrame(columns=COLS_IDENT))
    ss.setdefault("an_ident_ver", 0)
    ss.setdefault("an_asign", {})
    ss.setdefault("an_titular_cargado", None)
    ss.setdefault("an_cfg_cargada", None)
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


def render(banco="GALICIA"):
    """banco: clave de ga.BANCOS_INFO (GALICIA, CREDICOOP)."""
    _estado_inicial()
    ss = st.session_state
    nombre_banco = banco.title()

    st.markdown("---")
    st.caption(f"Subí los Excel mensuales de {nombre_banco} que genera esta app (modo 'Resumen mensual').")

    # ------------------------------------------------------------------ Paso 1
    st.header("1. Carga de resúmenes")
    archivos = st.file_uploader(f"Excel mensuales de {nombre_banco}", type=["xlsx"], accept_multiple_files=True,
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

    with st.expander("Configuración guardada (CUITs identificados y asignaciones)"):
        cfg = st.file_uploader("Cargar configuración (.json)", type=["json"], key="an_cfg")
        if cfg is not None and ss["an_cfg_cargada"] != (cfg.name, cfg.size):
            try:
                data = json.loads(cfg.getvalue().decode("utf-8"))
                ss["an_ident_base"] = pd.DataFrame(data.get("identificados", []), columns=COLS_IDENT)
                ss["an_ident_ver"] += 1
                ss.pop("an_ident_df", None)
                ss["an_asign"] = dict(data.get("asignaciones", {}))
                ss["an_dud_ver"] += 1
                for k, v in (data.get("datos_cuenta") or {}).items():
                    ss[f"an_dc_{k}"] = v
                ss["an_cfg_cargada"] = (cfg.name, cfg.size)
                st.success("Configuración cargada.")
            except Exception as e:
                st.error(f"No se pudo leer la configuración: {e}")

    if not archivos and not previos:
        st.info("Subí uno o más Excel mensuales para empezar.")
        return

    periodos, errores = [], []
    for f in archivos or []:
        p, err = _leer(f.name, f.getvalue(), banco)
        if err:
            errores.append(err)
        else:
            periodos.append(p)
    for e in errores:
        st.error(e)
    # Meses del anual: si se subió de nuevo el mismo mes, manda el Excel mensual nuevo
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

    st.dataframe(pd.DataFrame([{
        "Período": p.etiqueta, "Archivo": p.archivo,
        "Desde": p.desde.strftime("%d/%m/%Y"), "Hasta": p.hasta.strftime("%d/%m/%Y"),
        "Saldo inicial": _fmt(p.saldo_inicial), "Créditos": _fmt(p.total_creditos),
        "Débitos": _fmt(p.total_debitos), "Saldo final": _fmt(p.saldo_final),
        "Control": "✅" if abs(p.control) <= 0.01 else f"❌ {_fmt(p.control)}",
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
            cierre = st.date_input("Ejercicio finalizado", value=None, key="an_dc_fecha_cierre", format="DD/MM/YYYY")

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

    movs, cols = ga.clasificar(periodos, identificados, ss["an_asign"], cuit_titular, umbral=umbral)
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

    st.subheader("Movimientos dudosos")
    ver_todos = st.checkbox("Mostrar todos los movimientos (para reasignar cualquiera)", key="an_ver_todos")
    lista = [m for m in movs if ver_todos or m.dudoso or m.origen == "manual"]
    if lista:
        opciones = [SIN_CAMBIO] + [c.etiqueta for c in cols]
        clave_por_etiqueta = {c.etiqueta: c.clave for c in cols}

        def etiqueta(clave):
            return col_por_clave[clave].etiqueta if clave in col_por_clave else clave

        df_d = pd.DataFrame([{
            "ID": m.id, "Período": periodos[m.periodo_idx].etiqueta, "Fecha": m.fecha,
            "Lado": "Crédito" if m.lado == "C" else "Débito", "Descripción": m.descripcion,
            "Importe": m.importe, "Columna actual": etiqueta(m.columna), "Motivo": m.motivo,
            "Asignar a": SIN_CAMBIO, "Nueva columna": "", "Aplicar a iguales": True,
        } for m in lista])
        st.caption("Elegí una columna existente o escribí el nombre de una columna nueva. "
                   "'Aplicar a iguales' asigna todos los movimientos con la misma descripción (sin números).")
        with st.form("an_form_dudosos"):
            ed = st.data_editor(
                df_d, hide_index=True, use_container_width=True, key=f"an_dud_editor_{ss['an_dud_ver']}",
                disabled=["ID", "Período", "Fecha", "Lado", "Descripción", "Importe", "Columna actual", "Motivo"],
                column_config={
                    "ID": None,
                    "Importe": st.column_config.NumberColumn(format="%.2f"),
                    "Asignar a": st.column_config.SelectboxColumn(options=opciones, width="large"),
                    "Aplicar a iguales": st.column_config.CheckboxColumn(),
                })
            aplicar = st.form_submit_button("Aplicar asignaciones")
        if aplicar:
            por_id = {m.id: m for m in movs}
            problemas = 0
            for _, r in ed.iterrows():
                m = por_id[r["ID"]]
                nueva = str(r["Nueva columna"] or "").strip()
                elegido = r["Asignar a"]
                if nueva:
                    destino = "NEW:" + nueva
                elif elegido and elegido != SIN_CAMBIO:
                    destino = clave_por_etiqueta.get(elegido)
                    if not destino or not destino.startswith(m.lado + "_"):
                        problemas += 1
                        continue
                else:
                    continue
                clave = f"concepto:{m.lado}:{m.concepto}" if r["Aplicar a iguales"] else f"id:{m.id}"
                ss["an_asign"][clave] = destino
            if problemas:
                st.warning(f"{problemas} asignación(es) ignorada(s): un crédito sólo puede ir a columnas 'C ·' "
                           "y un débito a columnas 'D ·'.")
            ss["an_dud_ver"] += 1
            st.rerun()
        if ss["an_asign"] and st.button("Borrar todas las asignaciones manuales"):
            ss["an_asign"] = {}
            ss["an_dud_ver"] += 1
            st.rerun()
    else:
        st.success("No hay movimientos dudosos.")

    st.subheader("Vista previa de columnas")
    tot = ga.totales_por_columna(movs, cols, periodos)
    filas = []
    for c in cols:
        valores = tot[c.clave]
        if not any(valores):
            continue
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
    incluir_detalle = st.checkbox("Agregar fecha y descripción como comentario en cada importe de EXTRACTO",
                                  value=True, key="an_detalle")
    datos_cuenta = dict(sociedad=sociedad, cuit=cuit, nro_cuenta=nro_cuenta, cbu=cbu, tipo_cuenta=tipo_cuenta,
                        moneda=moneda, ejercicio_nro=ejercicio, fecha_cierre=cierre,
                        saldo_anterior=periodos[0].saldo_inicial, banco=banco, subtitulo=subtitulo.strip().upper())
    config = {"identificados": identificados, "asignaciones": ss["an_asign"], "umbral": umbral}
    contenido = ga.generar_excel_anual(periodos, movs, cols, datos_cuenta, incluir_detalle, config=config)
    nombre = f"{nombre_banco} Resumen {periodos[0].hasta:%m-%Y} a {periodos[-1].hasta:%m-%Y}.xlsx"
    c1, c2 = st.columns(2)
    with c1:
        st.download_button("Descargar Excel anual", data=contenido, file_name=nombre, type="primary",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    with c2:
        cfg_out = {
            "identificados": identificados,
            "asignaciones": ss["an_asign"],
            "datos_cuenta": {"sociedad": sociedad, "cuit": cuit, "nro_cuenta": nro_cuenta, "cbu": cbu,
                             "tipo_cuenta": tipo_txt, "moneda": moneda, "ejercicio_nro": ejercicio,
                             "subtitulo": subtitulo},
        }
        st.download_button("Guardar configuración (.json)", data=json.dumps(cfg_out, ensure_ascii=False, indent=2),
                           file_name=f"config resumen {ga.normalizar(sociedad) or banco.lower()}.json",
                           mime="application/json")


def _cuit_guiones(c):
    return f"{c[:2]}-{c[2:10]}-{c[10:]}" if c and len(c) == 11 else (c or "")
