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
from charts import generar_graficos

# ╔══════════════════════════════════════════════════════════════════════════╗
# ║  CONFIGURACIÓN STREAMLIT                                                 ║
# ╚══════════════════════════════════════════════════════════════════════════╝

st.set_page_config(
    page_title="Flujo de Caja – PI",
    page_icon="📊",
    layout="wide",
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
uploaded = st.file_uploader(
    "Suba el archivo Excel con las hojas COSTO_DIRECTO, COSTO_INDIRECTO e INGRESO",
    type=["xlsx", "xls"],
)

if uploaded is not None:
    # Leer en memoria (evita problemas de bloqueo de archivo en Windows)
    file_bytes = io.BytesIO(uploaded.read())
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
        st.dataframe(datos.costo_directo.head(10).astype(str), width="stretch")
    with st.expander("Vista previa – COSTO_INDIRECTO", expanded=False):
        st.dataframe(datos.costo_indirecto.head(10).astype(str), width="stretch")
    with st.expander("Vista previa – INGRESO", expanded=False):
        st.dataframe(datos.ingreso.head(10).astype(str), width="stretch")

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
        p = st.session_state.get("params", params)

        st.header("4  Resultados")

        # Flujo mensual horizontal
        st.subheader("Flujo de caja mensual")
        flujo_h = res.get("flujo_mensual_horizontal")
        if flujo_h is not None and not flujo_h.empty:
            st.dataframe(flujo_h, width="stretch")

        # Gráficos
        figs = generar_graficos(res, p)
        for name, fig in figs.items():
            st.plotly_chart(fig, use_container_width=True)

        # Pivot egresos
        piv_eg = res.get("pivot_egresos_componente")
        if piv_eg is not None and not piv_eg.empty:
            st.subheader("Egresos por componente (PEN)")
            st.dataframe(piv_eg, width="stretch")

        # Pivot ingresos
        piv_ig = res.get("pivot_ingresos_componente")
        if piv_ig is not None and not piv_ig.empty:
            st.subheader("Ingresos por componente (PEN)")
            st.dataframe(piv_ig, width="stretch")

        # Resumen
        resum = res.get("resumen_componente")
        if resum is not None and not resum.empty:
            st.subheader("Resumen por componente")
            st.dataframe(resum, width="stretch")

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
