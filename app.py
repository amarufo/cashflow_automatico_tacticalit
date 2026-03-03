"""
v6_prerev ── Aplicación Streamlit – Flujo de Caja PI
=====================================================
Funcionalidad:
  1. Configuración de parámetros del proyecto.
  2. Generación de plantilla Excel guía.
  3. Carga, validación y procesamiento de datos.
  4. Visualización de resultados y gráficos.
  5. Descarga del Excel de resultados.
"""

from __future__ import annotations

import datetime
import io
from pathlib import Path

import streamlit as st
import pandas as pd

# ── Imports del proyecto ─────────────────────────────────────────────────
from config import (
    COMPONENTES_CD,
    COMPONENTES_CI,
    COMPONENTES_INGRESO,
    Parametros,
)
from loader import cargar_excel
from calculator import procesar_flujo_caja
from exporter import exportar_excel
from template_generator import generar_plantilla
from charts import generar_graficos, generar_graficos_avanzados, aplicar_filtros
from data_generator import generar_datos_demo, resumen_demo

# ╔══════════════════════════════════════════════════════════════════════════╗
# ║  CONFIGURACIÓN STREAMLIT                                                 ║
# ╚══════════════════════════════════════════════════════════════════════════╝

st.set_page_config(
    page_title="Flujo de Caja – PI",
    page_icon="📊",
    layout="wide", # Otras opciones: 
)

st.title("📊 Flujo de Caja – Proyecto de Inversión v6")

# ╔══════════════════════════════════════════════════════════════════════════╗
# ║  SIDEBAR: PARÁMETROS                                                     ║
# ╚══════════════════════════════════════════════════════════════════════════╝

with st.sidebar:
    st.header("⚙️ Parámetros del Proyecto")

    nombre = st.text_input("Nombre del Proyecto", "Proyecto de Inversión Pública")
    codigo = st.text_input("Código del Proyecto", "PI-001")

    col_a, col_b = st.columns(2)
    with col_a:
        fecha_inicio = st.date_input(
            "Fecha de inicio",
            value=datetime.date(2026, 5, 1),
        )
    with col_b:
        horizonte = st.number_input("Horizonte (meses)", 1, 60, 12)

    st.subheader("Tipo de cambio")
    tc_usd = st.number_input("USD → PEN", 0.01, 20.0, 3.70, step=0.01)
    tc_eur = st.number_input("EUR → PEN", 0.01, 20.0, 4.05, step=0.01)

    margen = st.number_input("Margen default", 0.0, 1.0, 0.15, step=0.01)

    st.subheader("Columnas de flujo")
    max_flow_eg = st.number_input("Máx. egresos por partida", 1, 20, 4)
    max_flow_ig = st.number_input("Máx. ingresos por partida", 1, 20, 4)

    # -- Componentes extra --
    st.subheader("Componentes adicionales")
    n_extra = st.number_input("N° de componentes extra", 0, 10, 0)
    comp_extra: dict = {}
    for i in range(int(n_extra)):
        ce_key = st.text_input(f"Clave #{i+1}", f"CUSTOM_{i+1}", key=f"cekey_{i}")
        ce_val = st.text_input(f"Descripción #{i+1}", f"Personalizado {i+1}", key=f"ceval_{i}")
        comp_extra[ce_key] = ce_val

    # # ── Datos de demostración ────────────────────────────────────────────
    # st.divider()
    # st.subheader("🎲 Datos de Demostración")
    # with st.expander("Configurar demo", expanded=False):
    #     demo_seed       = st.number_input("Semilla (seed)", 0, 9999, 42)
    #     demo_n_cd       = st.slider("Ítems CD por componente", 2, 15, 6)
    #     demo_n_ci       = st.slider("Ítems CI", 3, 13, 8)
    #     demo_n_ing      = st.slider("Ítems de ingreso", 3, 15, 8)
    #     demo_flujos_eg  = st.slider("Pagos por egreso", 1, 4, 3)
    #     demo_flujos_ig  = st.slider("Cobros por ingreso", 1, 4, 3)
    #     demo_mezcla     = st.checkbox("Mezcla de monedas (PEN/USD/EUR)", True)
    #     demo_horizonte  = st.slider("Horizonte demo (meses)", 6, 36, int(horizonte))
    # if st.button("⚡ Generar datos demo - NO FUNCIONA TODAVÍA - NO ROMPAS LA APP- NO CLIC", type="secondary"):
    #     buf_demo = generar_datos_demo(
    #         seed=int(demo_seed),
    #         n_items_cd_por_comp=demo_n_cd,
    #         n_items_ci=demo_n_ci,
    #         n_items_ing=demo_n_ing,
    #         n_flujos_eg=demo_flujos_eg,
    #         n_flujos_ig=demo_flujos_ig,
    #         mezcla_monedas=demo_mezcla,
    #         fecha_inicio_str=str(fecha_inicio),
    #         horizonte_meses=demo_horizonte,
    #     )
    #     info = resumen_demo(int(demo_seed), demo_n_cd, demo_n_ci, demo_n_ing)
    #     st.session_state["demo_buf"]   = buf_demo
    #     st.session_state["demo_info"]  = info
    #     st.session_state["demo_params"] = params
    #     st.success(f"Demo listo: {info['CD ítems']} CD · {info['CI ítems']} CI · {info['ING ítems']} ING")

    params = Parametros(
        nombre_proyecto=nombre,
        codigo_proyecto=codigo,
        fecha_inicio=str(fecha_inicio),
        horizonte_meses=horizonte,
        tipo_cambio={"USD_PEN": tc_usd, "EUR_PEN": tc_eur},
        moneda_reporte="PEN",
        margen_default=margen,
        max_flow_egreso=int(max_flow_eg),
        max_flow_ingreso=int(max_flow_ig),
        componentes_extra=comp_extra,
    )


# ╔══════════════════════════════════════════════════════════════════════════╗
# ║  SECCIÓN 1: GENERAR PLANTILLA                                           ║
# ╚══════════════════════════════════════════════════════════════════════════╝

st.header("1  Generar Plantilla")
st.caption(
    "Descargue una plantilla Excel con los encabezados, descripciones y "
    "validaciones configuradas según los parámetros."
)

if st.button("Generar plantilla", type="primary"):
    buf = io.BytesIO()
    generar_plantilla(destino=buf, params=params)
    buf.seek(0)
    st.download_button(
        "📥 Descargar plantilla",
        data=buf.getvalue(),
        file_name=f"plantilla_{params.codigo_proyecto}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
    st.success("Plantilla generada correctamente.")


# ╔══════════════════════════════════════════════════════════════════════════╗
# ║  SECCIÓN 2: CARGAR Y VALIDAR DATOS                                      ║
# ╚══════════════════════════════════════════════════════════════════════════╝

st.header("2  Cargar y validar datos")

# Opción A: archivo subido
uploaded = st.file_uploader(
    "Suba el archivo Excel con las hojas COSTO_DIRECTO, COSTO_INDIRECTO e INGRESO",
    type=["xlsx", "xls"],
)

# Opción B: usar datos demo generados en sidebar
if uploaded is None and "demo_buf" in st.session_state:
    st.info("ℹ️ Usando datos de demostración generados en el sidebar.")
    file_bytes = st.session_state["demo_buf"]
    params     = st.session_state.get("demo_params", params)
else:
    file_bytes = io.BytesIO(uploaded.read()) if uploaded is not None else None

if file_bytes is not None:
    datos = cargar_excel(file_bytes, params)

    # Mostrar validación
    st.subheader("Resultado de validación")
    rv = datos.validacion
    if rv.es_valido:
        st.success("✅ Datos válidos – no se encontraron errores críticos.")
    else:
        for e in rv.errores:
            st.error(e)

    for a in rv.advertencias:
        st.warning(a)

    # Vista previa (astype str evita errores Arrow por tipos mixtos)
    with st.expander("Vista previa – COSTO_DIRECTO", expanded=False):
        st.dataframe(datos.costo_directo.head(10).astype(str), width='stretch')
    with st.expander("Vista previa – COSTO_INDIRECTO", expanded=False):
        st.dataframe(datos.costo_indirecto.head(10).astype(str), width='stretch')
    with st.expander("Vista previa – INGRESO", expanded=False):
        st.dataframe(datos.ingreso.head(10).astype(str), width='stretch')

    st.info(
        f"Filas cargadas: CD={len(datos.costo_directo)}, "
        f"CI={len(datos.costo_indirecto)}, ING={len(datos.ingreso)}  |  "
        f"Flujos detectados: Egresos CD={datos.n_flow_egreso_cd}, "
        f"CI={datos.n_flow_egreso_ci}, Ingresos={datos.n_flow_ingreso}"
    )

    # ╔══════════════════════════════════════════════════════════════════════╗
    # ║  SECCIÓN 3: PROCESAR                                                  ║
    # ╚══════════════════════════════════════════════════════════════════════╝

    st.header("3  Procesar flujo de caja")

    if not rv.es_valido:
        st.warning("⚠️ Hay errores de validación. Corrija los datos antes de procesar.")

    if st.button("Procesar", type="primary",
                 disabled=not rv.es_valido):
        with st.spinner("Calculando flujo de caja…"):
            resultados = procesar_flujo_caja(datos, params)
        st.session_state["resultados"] = resultados
        st.session_state["params"] = params
        st.success("✅ Procesamiento completado.")

    # ╔══════════════════════════════════════════════════════════════════════╗
    # ║  SECCIÓN 4: VISUALIZAR RESULTADOS                                     ║
    # ╚══════════════════════════════════════════════════════════════════════╝

    if "resultados" in st.session_state:
        res = st.session_state["resultados"]
        p   = st.session_state.get("params", params)

        st.header("4  Resultados & Analítica Avanzada")

        # ── PANEL DE FILTROS ──────────────────────────────────────────────
        mov_all = res.get("movimientos", pd.DataFrame())
        flu_all = res.get("flujo_mensual", pd.DataFrame())

        with st.expander("🔽 Filtros de Análisis", expanded=True):
            col_f1, col_f2, col_f3, col_f4 = st.columns(4)

            # Componentes
            comps_disp = sorted(mov_all["componente"].dropna().unique().tolist()) if not mov_all.empty else []
            with col_f1:
                sel_comps = st.multiselect(
                    "Componentes", comps_disp, default=comps_disp,
                    key="filt_comps",
                )

            # Rango de meses
            if not flu_all.empty:
                mes_min = flu_all["mes"].min()
                mes_max = flu_all["mes"].max()
                meses_disp = sorted(flu_all["mes"].unique().tolist())
                with col_f2:
                    idx_ini = st.selectbox(
                        "Mes inicio",
                        options=range(len(meses_disp)),
                        format_func=lambda i: meses_disp[i].strftime("%b %Y"),
                        index=0, key="filt_mes_ini",
                    )
                with col_f3:
                    idx_fin = st.selectbox(
                        "Mes fin",
                        options=range(len(meses_disp)),
                        format_func=lambda i: meses_disp[i].strftime("%b %Y"),
                        index=len(meses_disp) - 1, key="filt_mes_fin",
                    )
                sel_mes_ini = meses_disp[idx_ini]
                sel_mes_fin = meses_disp[idx_fin]
            else:
                sel_mes_ini = sel_mes_fin = None

            with col_f4:
                sel_monedas = st.multiselect(
                    "Moneda orig.",
                    ["PEN", "USD", "EUR"],
                    default=["PEN", "USD", "EUR"],
                    key="filt_moneda",
                )
                sel_tipos = st.multiselect(
                    "Tipo", ["EGRESO", "INGRESO"],
                    default=["EGRESO", "INGRESO"],
                    key="filt_tipo",
                )
                moneda_viz = st.radio(
                    "Moneda visualización",
                    ["PEN", "USD"], index=0,
                    horizontal=True, key="filt_moneda_viz",
                )

        filtros = {
            "componentes":  sel_comps if sel_comps else None,
            "mes_inicio":   sel_mes_ini,
            "mes_fin":      sel_mes_fin,
            "monedas":      sel_monedas if sel_monedas else None,
            "tipos":        sel_tipos if sel_tipos else None,
        }

        # ── KPIs ─────────────────────────────────────────────────────────
        res_f = aplicar_filtros(res, filtros)
        mov_f = res_f.get("movimientos", pd.DataFrame())
        flu_f = res_f.get("flujo_mensual", pd.DataFrame())

        col_k = "monto_usd" if moneda_viz == "USD" else "monto_pen"
        eg_tot  = mov_f.loc[mov_f["tipo"] == "EGRESO",  col_k].sum() if not mov_f.empty else 0
        ig_tot  = mov_f.loc[mov_f["tipo"] == "INGRESO", col_k].sum() if not mov_f.empty else 0
        neto    = ig_tot - eg_tot
        n_mov   = len(mov_f)

        # Break-even: primer mes con neto acumulado >= 0
        col_net_acum = f"neto_{moneda_viz.lower()}_acum"
        be_mes = "–"
        if not flu_f.empty and col_net_acum in flu_f.columns:
            be_rows = flu_f[flu_f[col_net_acum] >= 0]
            if not be_rows.empty:
                be_mes = be_rows.iloc[0]["mes"].strftime("%b %Y")

        kc1, kc2, kc3, kc4, kc5 = st.columns(5)
        kc1.metric(f"Total Egresos ({moneda_viz})",  f"{eg_tot:,.0f}")
        kc2.metric(f"Total Ingresos ({moneda_viz})", f"{ig_tot:,.0f}")
        kc3.metric(f"Neto ({moneda_viz})",  f"{neto:,.0f}",
                   delta=f"{neto:,.0f}", delta_color="normal")
        kc4.metric("N° Movimientos", f"{n_mov:,}")
        kc5.metric("Break-even aprox.", be_mes)

        st.divider()

        # ── TOP N ITEMS (sidebar control) ─────────────────────────────────
        top_n = st.slider("Top N ítems en ranking", 5, 30, 15, key="top_n_slider")

        # ── TABS DE GRÁFICOS ──────────────────────────────────────────────
        tab_flu, tab_comp, tab_dist, tab_heat, tab_top, \
        tab_gantt, tab_scatter, tab_tabla = st.tabs([
            "📅 Flujo", "🏗️ Componentes", "🥧 Distribución",
            "🌡️ Heatmap", "🏆 Ranking", "📆 Timeline",
            "🔵 Dispersión", "📋 Tablas",
        ])

        # Generar todos los gráficos avanzados con filtros aplicados
        figs_av = generar_graficos_avanzados(
            res, p,
            filtros=filtros,
            moneda_display=moneda_viz,
            top_n_items=top_n,
        )

        with tab_flu:
            st.plotly_chart(figs_av["flujo_mensual"],    width='stretch')
            st.plotly_chart(figs_av["waterfall"],        width='stretch')
            st.plotly_chart(figs_av["area_comparativa"], width='stretch')

        with tab_comp:
            st.plotly_chart(figs_av["egresos_componente"], width='stretch')
            st.plotly_chart(figs_av["lineas_acum"],        width='stretch')

        with tab_dist:
            col_d1, col_d2 = st.columns(2)
            with col_d1:
                st.plotly_chart(figs_av["pie"],     width='stretch')
            with col_d2:
                st.plotly_chart(figs_av["treemap"], width='stretch')
            st.plotly_chart(figs_av["sunburst"], width='stretch')

        with tab_heat:
            st.plotly_chart(figs_av["heatmap"], width='stretch')

        with tab_top:
            st.plotly_chart(figs_av["top_items"], width='stretch')

        with tab_gantt:
            st.plotly_chart(figs_av["gantt"], width='stretch')

        with tab_scatter:
            st.plotly_chart(figs_av["scatter"], width='stretch')

        with tab_tabla:
            st.subheader("Flujo de caja mensual (horizontal)")
            flujo_h = res.get("flujo_mensual_horizontal")
            if flujo_h is not None and not flujo_h.empty:
                st.dataframe(flujo_h, width='stretch')

            piv_eg = res.get("pivot_egresos_componente")
            if piv_eg is not None and not piv_eg.empty:
                st.subheader("Egresos por componente (PEN)")
                st.dataframe(piv_eg.astype(str), width='stretch')

            piv_ig = res.get("pivot_ingresos_componente")
            if piv_ig is not None and not piv_ig.empty:
                st.subheader("Ingresos por componente (PEN)")
                st.dataframe(piv_ig.astype(str), width='stretch')

            resum = res.get("resumen_componente")
            if resum is not None and not resum.empty:
                st.subheader("Resumen por componente")
                st.dataframe(resum, width='stretch')

            if not mov_f.empty:
                st.subheader("Movimientos filtrados")
                st.dataframe(
                    mov_f[["componente", "partida_nombre", "tipo", "fecha",
                            "moneda", "monto_original", "monto_pen", "monto_usd"]]
                    .sort_values("fecha").astype(str),
                    width='stretch',
                )

        # ╔══════════════════════════════════════════════════════════════════╗
        # ║  SECCIÓN 5: EXPORTAR                                              ║
        # ╚══════════════════════════════════════════════════════════════════╝

        st.header("5  Exportar resultados")
        buf_out = io.BytesIO()
        exportar_excel(res, p, destino=buf_out)
        buf_out.seek(0)
        st.download_button(
            "📥 Descargar Excel de resultados",
            data=buf_out.getvalue(),
            file_name=f"{p.codigo_proyecto}_flujo_caja.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
        )
