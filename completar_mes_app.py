"""Interfaz Streamlit: completar uno o más meses en una planilla anual hecha a mano."""
import json
import os

import pandas as pd
import streamlit as st

import completar_mes as cm
import galicia_anual as ga


def _fmt(v):
    return f"{v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


@st.cache_data(show_spinner=False)
def _leer_mensual(nombre, contenido, banco):
    try:
        return ga.leer_excel_mensual(nombre, contenido, banco), None
    except ValueError as e:
        return None, str(e)


def _leer_mensuales(archivos, banco):
    periodos = []
    for f in archivos or []:
        p, err = _leer_mensual(f.name, f.getvalue(), banco)
        if err:
            st.error(err)
        else:
            periodos.append(p)
    return periodos


def render(banco="GALICIA"):
    ss = st.session_state
    nombre_banco = banco.title()
    st.markdown("---")
    st.caption("Completa los meses que faltan en una planilla anual ya armada (hecha a mano o por la app), "
               "sin tocar el resto del archivo.")

    # ------------------------------------------------------------------ 1. Archivos
    st.header("1. Archivos")
    arch_planilla = st.file_uploader("Planilla anual (Excel con hoja EXTRACTO)", type=["xlsx"], key=f"cm_planilla_{banco}")
    arch_meses = st.file_uploader(f"Extracto(s) a completar: Excel mensual de {nombre_banco} generado por la app",
                                  type=["xlsx"], accept_multiple_files=True, key=f"cm_meses_{banco}")
    if not arch_planilla or not arch_meses:
        st.info("Subí la planilla anual y al menos un Excel mensual.")
        return

    try:
        planilla = cm.leer_planilla(arch_planilla.getvalue())
    except ValueError as e:
        st.error(str(e))
        return
    periodos = _leer_mensuales(arch_meses, banco)
    if not periodos:
        return
    periodos, advertencias = ga.preparar_periodos(periodos)
    for a in advertencias:
        st.warning(a)

    # Memoria del cliente (disco + sesión)
    clave_cliente = cm.ruta_memoria(planilla)
    if ss.get("cm_cliente") != clave_cliente:
        ss["cm_cliente"] = clave_cliente
        ss["cm_memoria"] = cm.cargar_memoria(planilla)
        ss["cm_ver"] = 0
    memoria = ss["cm_memoria"]

    st.write(f"**{planilla.sociedad or 'Sin nombre'}** · CUIT {planilla.cuit or '-'} · "
             f"{len(planilla.columnas)} columnas ({len(planilla.de_lado('C'))} de crédito) · "
             f"criterios recordados para este cliente: **{len(memoria)}**")

    filas = []
    sobrescribir = {}
    for p in periodos:
        mes = p.hasta.month
        if mes not in planilla.bloques:
            st.error(f"La planilla no tiene bloque para {ga.MESES[mes - 1]}.")
            continue
        ocupado = cm.mes_tiene_datos(planilla, mes)
        saldo_pl = cm.saldo_al_inicio(planilla, mes)
        empalma = saldo_pl is None or abs(saldo_pl - p.saldo_inicial) <= 0.01
        filas.append({"Mes": ga.MESES[mes - 1], "Archivo": p.archivo,
                      "Bloque en la planilla": "ya tiene importes" if ocupado else "vacío",
                      "Saldo planilla al inicio": _fmt(saldo_pl) if saldo_pl is not None else "-",
                      "Saldo inicial extracto": _fmt(p.saldo_inicial),
                      "Empalme": "✅" if empalma else "❌"})
        if ocupado:
            sobrescribir[mes] = True
        if not empalma:
            st.warning(f"{ga.MESES[mes - 1]}: el saldo de la planilla al inicio del mes ({_fmt(saldo_pl)}) no coincide "
                       f"con el saldo inicial del extracto ({_fmt(p.saldo_inicial)}). ¿Falta cargar un mes anterior?")
    st.dataframe(pd.DataFrame(filas), hide_index=True, use_container_width=True)
    pisar = False
    if sobrescribir:
        pisar = st.checkbox("Algún mes ya tiene importes: reemplazarlos con los del extracto", key="cm_pisar")

    # ------------------------------------------------------------------ Aprendizaje / memoria
    with st.expander("Primera vez con este cliente: aprender de los meses ya cargados", expanded=not memoria):
        st.caption("Subí los Excel mensuales de meses que YA están cargados en la planilla: la app compara cada "
                   "movimiento con la planilla y aprende a qué columna va cada concepto o contraparte.")
        previos_arch = st.file_uploader("Excel mensuales de meses ya cargados", type=["xlsx"],
                                        accept_multiple_files=True, key=f"cm_previos_{banco}")
        if previos_arch and st.button("Aprender"):
            previos, _ = ga.preparar_periodos(_leer_mensuales(previos_arch, banco))
            movs_prev, _ = ga.clasificar(previos, [], {}, planilla.cuit, umbral=None)
            aprendido, ok, tot = cm.aprender_de_meses(planilla, previos, movs_prev)
            nuevos = {k: v for k, v in aprendido.items() if k not in memoria}  # lo elegido a mano no se pisa
            memoria.update(nuevos)
            cm.guardar_memoria(planilla, memoria)
            ss["cm_ver"] += 1
            st.success(f"{ok} de {tot} movimientos encontrados en la planilla; {len(nuevos)} criterios nuevos aprendidos.")
    with st.expander("Memoria del cliente (para usar en otra PC)"):
        st.download_button("Descargar memoria (.json)", json.dumps(memoria, ensure_ascii=False, indent=2),
                           file_name=os.path.basename(clave_cliente), mime="application/json")
        subida = st.file_uploader("Cargar memoria (.json)", type=["json"], key=f"cm_mem_up_{ss['cm_ver']}")
        if subida is not None:
            try:
                memoria.update(json.loads(subida.getvalue().decode("utf-8")))
                cm.guardar_memoria(planilla, memoria)
                ss["cm_ver"] += 1
                st.rerun()
            except Exception as e:
                st.error(f"No se pudo leer la memoria: {e}")

    # ------------------------------------------------------------------ 2. Revisión
    asigs = cm.clasificar_mes(planilla, periodos, memoria, planilla.cuit)
    st.header("2. Revisión")
    dudosos = [a for a in asigs if a.dudoso]
    ver_todos = st.checkbox("Mostrar todos los movimientos", key="cm_ver_todos")
    lista = asigs if ver_todos else dudosos
    if lista:
        if not ver_todos:
            st.caption("Elegí la columna de cada uno (viene propuesta la más probable). Lo que confirmes queda "
                       "guardado para este cliente y no se vuelve a preguntar.")
        # Una tabla por lado: el desplegable de cada una sólo ofrece columnas de su naturaleza
        ediciones = []
        with st.form("cm_form"):
            for lado, titulo in (("C", "Créditos"), ("D", "Débitos")):
                del_lado = [a for a in lista if a.mov.lado == lado]
                if not del_lado:
                    continue
                opciones = [c.etiqueta for c in planilla.columnas if c.lado == lado]
                df = pd.DataFrame([{
                    "i": asigs.index(a), "Mes": ga.MESES[periodos[a.mov.periodo_idx].hasta.month - 1],
                    "Fecha": a.mov.fecha, "Descripción": a.mov.descripcion, "Importe": a.mov.importe,
                    "Columna": a.col.etiqueta, "Motivo": a.motivo or a.origen,
                } for a in del_lado])
                st.markdown(f"**{titulo}** ({len(del_lado)})")
                ed = st.data_editor(
                    df, hide_index=True, use_container_width=True, key=f"cm_ed_{lado}_{ss['cm_ver']}",
                    disabled=["i", "Mes", "Fecha", "Descripción", "Importe", "Motivo"],
                    column_order=["Mes", "Fecha", "Descripción", "Importe", "Columna", "Motivo"],
                    column_config={"i": None,
                                   "Mes": st.column_config.TextColumn(width="small"),
                                   "Fecha": st.column_config.TextColumn(width="small"),
                                   "Descripción": st.column_config.TextColumn(width="large"),
                                   "Importe": st.column_config.NumberColumn(format="%.2f", width="small"),
                                   "Columna": st.column_config.SelectboxColumn(options=opciones, width="medium"),
                                   "Motivo": st.column_config.TextColumn(width="medium")})
                ediciones.append(ed)
            confirmar = st.form_submit_button("Confirmar y recordar")
        if confirmar:
            for ed in ediciones:
                for _, r in ed.iterrows():
                    a = asigs[int(r["i"])]
                    col = planilla.col(r["Columna"])
                    if not col or col.lado != a.mov.lado:
                        continue
                    if a.dudoso or col.etiqueta != a.col.etiqueta:
                        cm.recordar(memoria, a.mov, col.etiqueta)
            cm.guardar_memoria(planilla, memoria)
            ss["cm_ver"] += 1
            st.rerun()
    else:
        st.success("Todos los movimientos tienen columna asignada.")

    resumen = {}
    for a in asigs:
        k = (ga.MESES[periodos[a.mov.periodo_idx].hasta.month - 1], a.col.etiqueta)
        resumen[k] = resumen.get(k, 0) + a.mov.importe
    with st.expander("Vista previa: total por columna"):
        st.dataframe(pd.DataFrame([{"Mes": m, "Columna": c, "Total": _fmt(v)} for (m, c), v in resumen.items()]),
                     hide_index=True, use_container_width=True)

    # ------------------------------------------------------------------ 3. Generar
    st.header("3. Generar")
    if dudosos:
        st.warning(f"Quedan {len(dudosos)} movimiento(s) sin confirmar: se cargan en la columna propuesta.")
    comentarios = st.checkbox("Agregar fecha y descripción como comentario en cada importe", value=True, key="cm_coment")
    planilla_w = cm.leer_planilla(arch_planilla.getvalue())  # copia limpia para escribir
    asigs_w = cm.clasificar_mes(planilla_w, periodos, memoria, planilla.cuit)
    contenido, adv = cm.completar(planilla_w, periodos, asigs_w, sobrescribir=pisar, comentarios=comentarios)
    for a in adv:
        st.warning(a)
    ultimo = ga.MESES[max(p.hasta.month for p in periodos) - 1]
    base = os.path.splitext(arch_planilla.name)[0]
    st.download_button(f"Descargar planilla completa hasta {ultimo}", data=contenido,
                       file_name=f"{base} - hasta {ultimo}.xlsx", type="primary",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
