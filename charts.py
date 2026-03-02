"""
v6_prerev ── Generación de gráficos interactivos con Plotly
============================================================
Produce figuras Plotly listas para insertar en Streamlit
o exportar como HTML / PNG.
"""

from __future__ import annotations

from typing import Dict

import pandas as pd
import plotly.graph_objects as go

from config import COLORES, PALETA, Parametros

# ═══════════════════════════════════════════════════════════════════════════
#  Función pública
# ═══════════════════════════════════════════════════════════════════════════


def generar_graficos(resultados: Dict,
                     params: Parametros) -> Dict[str, go.Figure]:
    """Genera un diccionario ``{nombre: Figure}`` con los gráficos del proyecto.

    Gráficos generados:
        1. flujo_mensual      – Barras de egresos/ingresos + línea neto acumulado.
        2. egresos_componente  – Barras apiladas de egresos por componente.
        3. distribucion_pie    – Pie chart de distribución de egresos.
    """
    figs: Dict[str, go.Figure] = {}

    flujo = resultados.get("flujo_mensual", pd.DataFrame())
    movimientos = resultados.get("movimientos", pd.DataFrame())

    # ── 1.  Flujo mensual ────────────────────────────────────────────────
    if not flujo.empty:
        fig = go.Figure()
        meses = flujo["mes"]

        fig.add_bar(
            x=meses, y=-flujo["egresos_pen"], name="Egresos",
            marker_color=COLORES["egreso"], opacity=0.85,
        )
        fig.add_bar(
            x=meses, y=flujo["ingresos_pen"], name="Ingresos",
            marker_color=COLORES["ingreso"], opacity=0.85,
        )
        fig.add_scatter(
            x=meses, y=flujo["neto_pen_acum"], name="Neto Acumulado",
            mode="lines+markers",
            line=dict(color=COLORES["primario"], width=3),
            yaxis="y2",
        )

        fig.update_layout(
            title=f"Flujo de Caja Mensual (PEN) – {params.nombre_proyecto}",
            barmode="relative",
            yaxis=dict(title="Monto mensual (PEN)"),
            yaxis2=dict(title="Neto acumulado (PEN)",
                        overlaying="y", side="right"),
            legend=dict(orientation="h", y=-0.15),
            template="plotly_white",
            height=450,
        )
        figs["flujo_mensual"] = fig

    # ── 2.  Egresos por componente (stacked bar) ────────────────────────
    pivot = resultados.get("pivot_egresos_componente", pd.DataFrame())
    if not pivot.empty:
        # Quitar filas/columnas TOTAL
        p = pivot.copy()
        if "TOTAL" in p.columns:
            p = p.drop(columns=["TOTAL"])
        if "TOTAL" in p.index:
            p = p.drop(index=["TOTAL"])

        fig = go.Figure()
        for i, comp in enumerate(p.index):
            fig.add_bar(
                x=p.columns, y=p.loc[comp],
                name=str(comp),
                marker_color=PALETA[i % len(PALETA)],
            )
        fig.update_layout(
            title="Egresos por Componente (PEN)",
            barmode="stack",
            yaxis=dict(title="Monto (PEN)"),
            legend=dict(orientation="h", y=-0.15),
            template="plotly_white",
            height=420,
        )
        figs["egresos_componente"] = fig

    # ── 3.  Pie de distribución ──────────────────────────────────────────
    if not movimientos.empty:
        eg = movimientos[movimientos["tipo"] == "EGRESO"]
        if not eg.empty:
            dist = eg.groupby("componente")["monto_pen"].sum().reset_index()
            fig = go.Figure(go.Pie(
                labels=dist["componente"], values=dist["monto_pen"],
                marker=dict(colors=PALETA[:len(dist)]),
                textinfo="label+percent",
            ))
            fig.update_layout(
                title="Distribución de Egresos por Componente",
                template="plotly_white",
                height=400,
            )
            figs["distribucion_pie"] = fig

    return figs
