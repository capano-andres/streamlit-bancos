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
        return ga.leer_excel_mensual_cuentas(nombre, contenido, banco), None
    except ValueError as e:
        return [], str(e)


def _leer_mensuales(archivos, banco, procesar_pdf=None, cache_key="cm_pdf_cache"):
    """Períodos (todas las cuentas) de los Excel mensuales y/o PDF subidos."""
    from galicia_anual_app import _pdfs_a_excel
    archivos = archivos or []
    pdfs = [f for f in archivos if f.name.lower().endswith(".pdf")]
    leidos = [(f.name, f.getvalue(), None) for f in archivos if not f.name.lower().endswith(".pdf")]
    if pdfs and procesar_pdf:
        leidos += _pdfs_a_excel(pdfs, procesar_pdf, cache_key=cache_key)
    periodos = []
    for nombre, contenido, err in leidos:
        ps = []
        if not err:
            ps, err = _leer_mensual(nombre, contenido, banco)
        if err:
            st.error(err)
        else:
            periodos.extend(ps)
    return periodos


def _elegir_cuenta(periodos, key):
    """Resúmenes con varias cuentas (ej. pesos y dólares): se completa la planilla de una cuenta."""
    cuentas = list(dict.fromkeys(p.cuenta for p in periodos))
    if len(cuentas) <= 1:
        return periodos
    etiquetas = {f"{c or 'Cuenta principal'} ({next(p.moneda for p in periodos if p.cuenta == c)})": c for c in cuentas}
    elegida = etiquetas[st.selectbox("Los resúmenes traen varias cuentas: ¿cuál corresponde a esta planilla?",
                                     list(etiquetas), key=key)]
    return [p for p in periodos if p.cuenta == elegida]


def render(banco="GALICIA", procesar_pdf=None):
    ss = st.session_state
    nombre_banco = banco.title()
    st.markdown("---")
    st.caption("Completa los meses que faltan en una planilla anual ya armada (hecha a mano o por la app), "
               "sin tocar el resto del archivo.")

    # ------------------------------------------------------------------ 1. Archivos
    st.header("1. Archivos")
    arch_planilla = st.file_uploader("Planilla anual (Excel con hoja EXTRACTO)", type=["xlsx"], key=f"cm_planilla_{banco}")
    tipos = ["xlsx", "pdf"] if procesar_pdf else ["xlsx"]
    arch_meses = st.file_uploader(f"Extracto(s) a completar: PDF de {nombre_banco} o Excel mensual generado por la app"
                                  if procesar_pdf else
                                  f"Extracto(s) a completar: Excel mensual de {nombre_banco} generado por la app",
                                  type=tipos, accept_multiple_files=True, key=f"cm_meses_{banco}")
    if not arch_planilla or not arch_meses:
        st.info("Subí la planilla anual y al menos un extracto (PDF o Excel mensual)." if procesar_pdf else
                "Subí la planilla anual y al menos un Excel mensual.")
        return

    try:
        planilla = cm.leer_planilla(arch_planilla.getvalue())
    except ValueError as e:
        st.error(str(e))
        return
    periodos = _elegir_cuenta(_leer_mensuales(arch_meses, banco, procesar_pdf), key="cm_cuenta")
    if not periodos:
        return
    periodos, advertencias = ga.preparar_periodos(periodos)
    for a in advertencias:
        st.warning(a)
    originales = [p for p in periodos if not p.vacio]
    # Cada movimiento va al mes de SU FECHA (un resumen del 28/08 al 01/10 aporta a agosto, septiembre y octubre)
    periodos, adv_fecha = ga.reagrupar_por_fecha(periodos)
    for a in adv_fecha:
        st.warning(a)
    ventana = set(cm.meses_planilla(planilla, originales))
    fuera = [p for p in periodos if (p.hasta.year, p.hasta.month) not in ventana and (p.creditos or p.debitos)]
    if fuera:
        st.info("Movimientos fuera del ejercicio de la planilla (no se cargan): "
                + ", ".join(f"{ga.MESES[p.hasta.month - 1]} {p.hasta.year}" for p in fuera))
    periodos = [p for p in periodos if (p.hasta.year, p.hasta.month) in ventana]
    if not periodos:
        st.error("Ningún movimiento cae dentro del ejercicio de la planilla.")
        return

    def cubierto(p):
        """El mes está entero dentro de los resúmenes subidos (si no, hay días que el extracto no trae)."""
        return any(o.desde <= p.desde and o.hasta >= p.hasta for o in originales) or (
            min(o.desde for o in originales) <= p.desde and max(o.hasta for o in originales) >= p.hasta)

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

    sin_bloque = [p for p in periodos if p.hasta.month not in planilla.bloques]
    for p in sin_bloque:
        st.error(f"La planilla no tiene bloque para {ga.MESES[p.hasta.month - 1]}.")
    periodos = [p for p in periodos if p not in sin_bloque]
    if not periodos:
        return
    ocupados = [p for p in periodos if (p.creditos or p.debitos) and cm.mes_tiene_datos(planilla, p.hasta.month)]
    pisar = set()
    if ocupados:
        nombres = {ga.MESES[p.hasta.month - 1]: p for p in ocupados}
        st.caption("En los meses que ya tienen importes se agregan sólo los movimientos que faltan (se buscan por "
                   "importe). Si el mes está cargado de otra forma (por resumen, o con importes sumados en una celda), "
                   "elegilo acá para reemplazarlo entero con los movimientos del extracto.")
        elegidos = st.multiselect("Meses a reemplazar por completo", list(nombres), key="cm_pisar_meses")
        pisar = {nombres[n].hasta.month for n in elegidos}
        parciales = [nombres[n] for n in elegidos if not cubierto(nombres[n])]
        if parciales:
            st.warning("Los resúmenes subidos no cubren el mes entero en: "
                       + ", ".join(ga.MESES[p.hasta.month - 1] for p in parciales)
                       + ". Al reemplazar se pierden los días que no trae el extracto.")

    # ------------------------------------------------------------------ Aprendizaje / memoria
    with st.expander("Primera vez con este cliente: aprender de los meses ya cargados", expanded=not memoria):
        st.caption("Subí los Excel mensuales de meses que YA están cargados en la planilla: la app compara cada "
                   "movimiento con la planilla y aprende a qué columna va cada concepto o contraparte.")
        previos_arch = st.file_uploader("PDF o Excel mensuales de meses ya cargados" if procesar_pdf else
                                        "Excel mensuales de meses ya cargados", type=tipos,
                                        accept_multiple_files=True, key=f"cm_previos_{banco}")
        if previos_arch and st.button("Aprender"):
            cuenta = periodos[0].cuenta
            previos = [p for p in _leer_mensuales(previos_arch, banco, procesar_pdf, cache_key="cm_pdf_cache_prev")
                       if p.cuenta == cuenta]
            previos, _ = ga.preparar_periodos(previos)
            previos, _ = ga.reagrupar_por_fecha(previos)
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

    # Movimientos ya cargados en la planilla (mes cargado en parte): no se vuelven a escribir
    asigs_todas = cm.clasificar_mes(planilla, periodos, memoria, planilla.cuit)
    ya = {i for i in cm.ya_cargados(planilla, periodos, asigs_todas)
          if periodos[asigs_todas[i].mov.periodo_idx].hasta.month not in pisar}
    asigs = [a for i, a in enumerate(asigs_todas) if i not in ya]
    filas = []
    ajuste = 0.0  # lo que cambia en meses anteriores de esta misma tanda (agregados / reemplazados)
    for pi, p in enumerate(periodos):
        mes = p.hasta.month
        if not (p.creditos or p.debitos):
            continue
        nuevos = [a for a in asigs if a.mov.periodo_idx == pi]
        neto_nuevos = sum(a.mov.importe if a.mov.lado == "C" else -a.mov.importe for a in nuevos)
        neto_actual = cm.neto_bloque(planilla, mes)
        saldo_ini = cm.saldo_al_inicio(planilla, mes)
        saldo_pl = None if saldo_ini is None else round(
            saldo_ini + ajuste + (0 if mes in pisar else neto_actual) + neto_nuevos, 2)
        ajuste += neto_nuevos - (neto_actual if mes in pisar else 0)
        filas.append({"Mes": f"{ga.MESES[mes - 1]} {p.hasta.year}", "Archivo": p.archivo,
                      "Movimientos": len(p.creditos) + len(p.debitos),
                      "Ya en la planilla": sum(1 for i in ya if asigs_todas[i].mov.periodo_idx == pi),
                      "A agregar": len(nuevos),
                      "Saldo planilla al cierre": _fmt(saldo_pl) if saldo_pl is not None else "-",
                      "Saldo extracto al cierre": _fmt(p.saldo_final),
                      "Control": "-" if saldo_pl is None else ("✅" if abs(saldo_pl - p.saldo_final) <= 0.01 else "❌")})
    st.dataframe(pd.DataFrame(filas), hide_index=True, use_container_width=True)
    st.caption("Cada movimiento va al mes de su fecha. 'Saldo planilla al cierre' es el saldo que va a quedar en la "
               "planilla al final del mes después de completar; si no coincide con el del extracto, falta o sobra algo "
               "(por ej. un mes anterior sin cargar, o días del mes que no trae ningún resumen subido).")

    # ------------------------------------------------------------------ 2. Revisión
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
        k = (ga.MESES[periodos[a.mov.periodo_idx].hasta.month - 1], a.col.etiqueta)  # sólo lo que se agrega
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
    ya_w = {i for i in cm.ya_cargados(planilla_w, periodos, asigs_w)
            if periodos[asigs_w[i].mov.periodo_idx].hasta.month not in pisar}
    asigs_w = [a for i, a in enumerate(asigs_w) if i not in ya_w]
    contenido, adv = cm.completar(planilla_w, periodos, asigs_w, sobrescribir=pisar, comentarios=comentarios)
    for a in adv:
        st.warning(a)
    ultimo = ga.MESES[max(p.hasta.month for p in periodos) - 1]
    base = os.path.splitext(arch_planilla.name)[0]
    st.download_button(f"Descargar planilla completa hasta {ultimo}", data=contenido,
                       file_name=f"{base} - hasta {ultimo}.xlsx", type="primary",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
