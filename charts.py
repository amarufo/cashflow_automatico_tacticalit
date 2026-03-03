"""
v6_prerev ── Gráficos interactivos avanzados (Plotly)
======================================================
Todos los gráficos aceptan un subconjunto filtrado de ``movimientos``
y del ``flujo_mensual``, de modo que la app puede aplicar filtros
de componente, rango de meses, moneda y tipo antes de renderizar.

Funciones públicas:
    generar_graficos(resultados, params)                        → dict básico (compatibilidad)
    generar_graficos_avanzados(resultados, params, filtros)     → dict completo
    aplicar_filtros(resultados, filtros)                        → resultados filtrados

``filtros`` es un dict con claves opcionales:
    componentes   : List[str]          – componentes seleccionados
    mes_inicio    : pd.Timestamp
    mes_fin       : pd.Timestamp
    monedas       : List[str]          – "PEN", "USD", "EUR"
    tipos         : List[str]          – "EGRESO", "INGRESO"
"""

from __future__ import annotations

from typing import Any, Dict, List, Optional

import numpy as np
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
from plotly.subplots import make_subplots

from config import COLORES, PALETA, Parametros

# ══════════════════════════════════════════════════════════════════════════════
#  HELPERS
# ══════════════════════════════════════════════════════════════════════════════

def _col_monto(moneda_display: str) -> str:
    return "monto_usd" if moneda_display == "USD" else "monto_pen"


def _fmt_mes(ts: pd.Timestamp) -> str:
    return ts.strftime("%b %Y")


def _paleta_comp(componentes: List[str]) -> Dict[str, str]:
    return {c: PALETA[i % len(PALETA)] for i, c in enumerate(sorted(componentes))}


def _hex_to_rgba(hex_color: str, alpha: float = 0.12) -> str:
    """Convierte color hex (#RRGGBB) a string rgba(r,g,b,alpha)."""
    h = hex_color.lstrip("#")
    if len(h) == 6:
        r, g, b = int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)
        return f"rgba({r},{g},{b},{alpha})"
    return hex_color  # fallback sin conversión


def _template() -> str:
    return "plotly_white"


# ══════════════════════════════════════════════════════════════════════════════
#  APLICAR FILTROS
# ══════════════════════════════════════════════════════════════════════════════

def aplicar_filtros(resultados: Dict[str, Any],
                    filtros: Dict[str, Any]) -> Dict[str, Any]:
    """Devuelve una copia filtrada de movimientos y flujo_mensual."""
    mov: pd.DataFrame = resultados.get("movimientos", pd.DataFrame()).copy()
    flu: pd.DataFrame = resultados.get("flujo_mensual",  pd.DataFrame()).copy()

    if mov.empty:
        return resultados

    comps = filtros.get("componentes")
    if comps:
        mov = mov[mov["componente"].isin(comps)]

    tipos = filtros.get("tipos")
    if tipos:
        mov = mov[mov["tipo"].isin(tipos)]

    monedas = filtros.get("monedas")
    if monedas:
        mov = mov[mov["moneda"].isin(monedas)]

    mes_ini = filtros.get("mes_inicio")
    mes_fin = filtros.get("mes_fin")
    if mes_ini is not None:
        mov = mov[mov["mes"] >= mes_ini]
    if mes_fin is not None:
        mov = mov[mov["mes"] <= mes_fin]

    # Recalcular flujo_mensual acotado
    if not mov.empty and not flu.empty:
        flu = flu[flu["mes"].between(mov["mes"].min(), mov["mes"].max())]

    r = dict(resultados)
    r["movimientos"]  = mov
    r["flujo_mensual"] = flu
    return r


# ══════════════════════════════════════════════════════════════════════════════
#  GRÁFICO 1 – FLUJO MENSUAL (barras relativas + acumulado secundario)
# ══════════════════════════════════════════════════════════════════════════════

def _fig_flujo_mensual(flujo: pd.DataFrame,
                       params: Parametros,
                       moneda: str = "PEN") -> go.Figure:
    if flujo.empty:
        return go.Figure()

    sym      = moneda
    col_eg   = f"egresos_{moneda.lower()}"
    col_ig   = f"ingresos_{moneda.lower()}"
    col_net  = f"neto_{moneda.lower()}_acum"

    meses = flujo["mes"].apply(_fmt_mes)
    neto_acum = flujo[col_net]
    colores_neto = [COLORES["neto_pos"] if v >= 0 else COLORES["neto_neg"]
                    for v in neto_acum]

    fig = make_subplots(specs=[[{"secondary_y": True}]])

    fig.add_bar(
        x=meses, y=-flujo[col_eg], name=f"Egresos ({sym})",
        marker_color=COLORES["egreso"], opacity=0.82,
        hovertemplate="<b>%{x}</b><br>Egreso: %{y:,.0f} " + sym + "<extra></extra>",
    )
    fig.add_bar(
        x=meses, y=flujo[col_ig], name=f"Ingresos ({sym})",
        marker_color=COLORES["ingreso"], opacity=0.82,
        hovertemplate="<b>%{x}</b><br>Ingreso: %{y:,.0f} " + sym + "<extra></extra>",
    )
    fig.add_scatter(
        x=meses, y=neto_acum,
        name=f"Neto Acum. ({sym})", mode="lines+markers",
        line=dict(color=COLORES["primario"], width=3),
        marker=dict(color=colores_neto, size=8,
                    line=dict(width=1.5, color="white")),
        hovertemplate="<b>%{x}</b><br>Neto Acum: %{y:,.0f} " + sym + "<extra></extra>",
        secondary_y=True,
    )
    fig.add_hline(y=0, line_dash="dot", line_color="gray",
                  line_width=1, secondary_y=True)

    fig.update_layout(
        title=dict(text=f"📅 Flujo de Caja Mensual ({sym}) – {params.nombre_proyecto}",
                   font=dict(size=15)),
        barmode="relative",
        template=_template(),
        height=460,
        legend=dict(orientation="h", y=-0.22),
        xaxis=dict(rangeslider=dict(visible=True), title="Mes"),
        yaxis=dict(title=f"Monto mensual ({sym})", tickformat=",.0f"),
        yaxis2=dict(title=f"Neto acumulado ({sym})", tickformat=",.0f"),
        hovermode="x unified",
    )
    return fig


# ══════════════════════════════════════════════════════════════════════════════
#  GRÁFICO 2 – WATERFALL DEL NETO MENSUAL
# ══════════════════════════════════════════════════════════════════════════════

def _fig_waterfall(flujo: pd.DataFrame, moneda: str = "PEN") -> go.Figure:
    if flujo.empty:
        return go.Figure()

    col_net = f"neto_{moneda.lower()}"
    meses   = flujo["mes"].apply(_fmt_mes).tolist()
    netos   = flujo[col_net].tolist()
    total   = sum(netos)

    fig = go.Figure(go.Waterfall(
        name="Neto mensual",
        orientation="v",
        measure=["relative"] * len(netos) + ["total"],
        x=meses + ["TOTAL"],
        y=netos + [total],
        text=[f"{v:,.0f}" for v in netos] + [f"{total:,.0f}"],
        textposition="outside",
        decreasing=dict(marker=dict(color=COLORES["egreso"])),
        increasing=dict(marker=dict(color=COLORES["ingreso"])),
        totals=dict(marker=dict(color=COLORES["primario"])),
        connector=dict(line=dict(color="#aaa", dash="dot")),
        hovertemplate="<b>%{x}</b><br>Neto: %{y:,.0f} " + moneda + "<extra></extra>",
    ))
    fig.update_layout(
        title=dict(text=f"🌊 Waterfall – Neto Mensual ({moneda})", font=dict(size=15)),
        template=_template(), height=420,
        yaxis=dict(title=f"Neto ({moneda})", tickformat=",.0f"),
        showlegend=False,
    )
    return fig


# ══════════════════════════════════════════════════════════════════════════════
#  GRÁFICO 3 – EGRESOS POR COMPONENTE (stacked bar interactivo)
# ══════════════════════════════════════════════════════════════════════════════

def _fig_egresos_componente(movimientos: pd.DataFrame,
                             moneda: str = "PEN") -> go.Figure:
    col = _col_monto(moneda)
    eg  = movimientos[movimientos["tipo"] == "EGRESO"]
    if eg.empty:
        return go.Figure()

    agg = (eg.groupby(["componente", "mes"])[col]
             .sum().reset_index().sort_values("mes"))
    agg["mes_lbl"] = agg["mes"].apply(_fmt_mes)
    paleta = _paleta_comp(agg["componente"].unique().tolist())

    fig = go.Figure()
    for comp, color in paleta.items():
        sub = agg[agg["componente"] == comp]
        fig.add_bar(
            x=sub["mes_lbl"], y=sub[col], name=comp,
            marker_color=color,
            hovertemplate=f"<b>{comp}</b><br>%{{x}}: %{{y:,.0f}} {moneda}<extra></extra>",
        )
    fig.update_layout(
        title=dict(text=f"🏗️ Egresos por Componente ({moneda})", font=dict(size=15)),
        barmode="stack", template=_template(), height=430,
        legend=dict(orientation="h", y=-0.22),
        yaxis=dict(title=f"Monto ({moneda})", tickformat=",.0f"),
        xaxis=dict(title="Mes", rangeslider=dict(visible=True)),
        hovermode="x unified",
    )
    return fig


# ══════════════════════════════════════════════════════════════════════════════
#  GRÁFICO 4 – TREEMAP DE EGRESOS (componente → ítem)
# ══════════════════════════════════════════════════════════════════════════════

def _fig_treemap(movimientos: pd.DataFrame, moneda: str = "PEN") -> go.Figure:
    col = _col_monto(moneda)
    eg  = movimientos[movimientos["tipo"] == "EGRESO"]
    if eg.empty:
        return go.Figure()

    agg = (eg.groupby(["componente", "partida_nombre"])[col]
             .sum().reset_index())
    agg = agg[agg[col] > 0]

    fig = px.treemap(
        agg,
        path=["componente", "partida_nombre"],
        values=col,
        color="componente",
        color_discrete_sequence=PALETA,
    )
    fig.update_traces(
        hovertemplate="<b>%{label}</b><br>Total: %{value:,.0f} " + moneda + "<extra></extra>",
        texttemplate="<b>%{label}</b><br>%{value:,.0f}",
    )
    fig.update_layout(
        title=dict(text=f"🌳 Treemap de Egresos ({moneda})", font=dict(size=15)),
        template=_template(), height=500,
    )
    return fig


# ══════════════════════════════════════════════════════════════════════════════
#  GRÁFICO 5 – PIE DISTRIBUCIÓN DE EGRESOS (donut)
# ══════════════════════════════════════════════════════════════════════════════

def _fig_pie(movimientos: pd.DataFrame, moneda: str = "PEN") -> go.Figure:
    col = _col_monto(moneda)
    eg  = movimientos[movimientos["tipo"] == "EGRESO"]
    if eg.empty:
        return go.Figure()

    dist = eg.groupby("componente")[col].sum().reset_index()
    dist = dist[dist[col] > 0]

    fig = go.Figure(go.Pie(
        labels=dist["componente"],
        values=dist[col],
        marker=dict(colors=PALETA[:len(dist)]),
        textinfo="label+percent+value",
        texttemplate="%{label}<br>%{percent}<br>%{value:,.0f}",
        hovertemplate="<b>%{label}</b><br>Total: %{value:,.0f} " + moneda +
                      "<br>Part.: %{percent}<extra></extra>",
        hole=0.38,
    ))
    fig.update_layout(
        title=dict(text=f"🥧 Distribución de Egresos ({moneda})", font=dict(size=15)),
        template=_template(), height=430,
        legend=dict(orientation="h", y=-0.15),
        annotations=[dict(text="Egresos", x=0.5, y=0.5,
                          font_size=14, showarrow=False)],
    )
    return fig


# ══════════════════════════════════════════════════════════════════════════════
#  GRÁFICO 6 – HEATMAP COMPONENTE × MES
# ══════════════════════════════════════════════════════════════════════════════

def _fig_heatmap(movimientos: pd.DataFrame, moneda: str = "PEN") -> go.Figure:
    col = _col_monto(moneda)
    eg  = movimientos[movimientos["tipo"] == "EGRESO"]
    if eg.empty:
        return go.Figure()

    piv = (eg.groupby(["componente", "mes"])[col]
             .sum()
             .unstack(level="mes", fill_value=0))
    piv.columns = [_fmt_mes(c) for c in piv.columns]

    z        = piv.values
    y_labels = piv.index.tolist()
    x_labels = piv.columns.tolist()
    text     = [[f"{v:,.0f}" for v in row] for row in z]

    fig = go.Figure(go.Heatmap(
        z=z, x=x_labels, y=y_labels,
        text=text, texttemplate="%{text}",
        colorscale="Blues",
        colorbar=dict(title=f"Monto ({moneda})"),
        hovertemplate="<b>%{y}</b> – %{x}<br>Monto: %{z:,.0f} " + moneda + "<extra></extra>",
    ))
    fig.update_layout(
        title=dict(text=f"🌡️ Heatmap de Egresos ({moneda})", font=dict(size=15)),
        template=_template(),
        height=max(300, 80 * len(y_labels) + 130),
        xaxis=dict(title="Mes"),
        yaxis=dict(title="Componente"),
    )
    return fig


# ══════════════════════════════════════════════════════════════════════════════
#  GRÁFICO 7 – LÍNEAS ACUMULADAS POR COMPONENTE
# ══════════════════════════════════════════════════════════════════════════════

def _fig_lineas_acum(movimientos: pd.DataFrame, moneda: str = "PEN") -> go.Figure:
    col = _col_monto(moneda)
    eg  = movimientos[movimientos["tipo"] == "EGRESO"]
    if eg.empty:
        return go.Figure()

    agg = (eg.groupby(["componente", "mes"])[col]
             .sum().reset_index()
             .sort_values(["componente", "mes"]))
    paleta = _paleta_comp(agg["componente"].unique().tolist())

    fig = go.Figure()
    for comp, color in paleta.items():
        sub = agg[agg["componente"] == comp].copy()
        sub["acum"] = sub[col].cumsum()
        fig.add_scatter(
            x=sub["mes"].apply(_fmt_mes),
            y=sub["acum"],
            name=comp,
            mode="lines+markers",
            line=dict(color=color, width=2.5),
            marker=dict(size=7, color=color),
            fill="tozeroy",
            fillcolor=_hex_to_rgba(color, 0.10),
            hovertemplate=f"<b>{comp}</b><br>%{{x}}<br>Acum: %{{y:,.0f}} {moneda}<extra></extra>",
        )
    fig.update_layout(
        title=dict(text=f"📈 Egresos Acumulados por Componente ({moneda})",
                   font=dict(size=15)),
        template=_template(), height=430,
        legend=dict(orientation="h", y=-0.22),
        yaxis=dict(title=f"Monto acumulado ({moneda})", tickformat=",.0f"),
        xaxis=dict(title="Mes"),
        hovermode="x unified",
    )
    return fig


# ══════════════════════════════════════════════════════════════════════════════
#  GRÁFICO 8 – SCATTER ÍTEMS (monto vs mes, por componente y tipo)
# ══════════════════════════════════════════════════════════════════════════════

def _fig_scatter_items(movimientos: pd.DataFrame,
                        moneda: str = "PEN") -> go.Figure:
    col = _col_monto(moneda)
    if movimientos.empty:
        return go.Figure()

    agg = (movimientos.groupby(
               ["partida_nombre", "componente", "tipo", "mes"])[col]
             .sum().reset_index())
    paleta = _paleta_comp(agg["componente"].unique().tolist())

    fig = go.Figure()
    for tipo, sym in [("EGRESO", "circle"), ("INGRESO", "diamond")]:
        sub = agg[agg["tipo"] == tipo]
        for comp, color in paleta.items():
            s = sub[sub["componente"] == comp]
            if s.empty:
                continue
            fig.add_scatter(
                x=s["mes"].apply(_fmt_mes),
                y=s[col],
                mode="markers",
                name=f"{comp} / {tipo}",
                marker=dict(color=color, size=10, symbol=sym,
                            line=dict(width=1, color="white"), opacity=0.85),
                text=s["partida_nombre"],
                hovertemplate="<b>%{text}</b><br>Mes: %{x}<br>"
                              f"Monto: %{{y:,.0f}} {moneda}<extra></extra>",
            )
    fig.update_layout(
        title=dict(text=f"🔵 Dispersión de Pagos por Ítem ({moneda})",
                   font=dict(size=15)),
        template=_template(), height=440,
        xaxis=dict(title="Mes"),
        yaxis=dict(title=f"Monto ({moneda})", tickformat=",.0f"),
        legend=dict(orientation="h", y=-0.3),
        hovermode="closest",
    )
    return fig


# ══════════════════════════════════════════════════════════════════════════════
#  GRÁFICO 9 – TIMELINE / GANTT DE PAGOS
# ══════════════════════════════════════════════════════════════════════════════

def _fig_gantt(movimientos: pd.DataFrame) -> go.Figure:
    if movimientos.empty:
        return go.Figure()

    agg = (movimientos.groupby(["partida_nombre", "componente", "tipo"])
                      .agg(inicio=("fecha", "min"), fin=("fecha", "max"),
                           total_pen=("monto_pen", "sum"))
                      .reset_index()
                      .sort_values(["tipo", "componente", "inicio"]))

    paleta_d = _paleta_comp(agg["componente"].unique().tolist())

    fig = go.Figure()
    for _, row in agg.iterrows():
        color   = paleta_d.get(row["componente"], PALETA[0])
        dash    = "solid" if row["tipo"] == "EGRESO" else "dash"
        fig.add_scatter(
            x=[row["inicio"], row["fin"]],
            y=[row["partida_nombre"], row["partida_nombre"]],
            mode="lines+markers",
            line=dict(color=color, width=12, dash=dash),
            marker=dict(symbol="line-ew", size=12, color=color),
            name=row["componente"],
            showlegend=False,
            hovertemplate=(
                f"<b>{row['partida_nombre']}</b><br>"
                f"Comp: {row['componente']} | Tipo: {row['tipo']}<br>"
                f"Inicio: {row['inicio'].strftime('%d-%b-%Y')}<br>"
                f"Fin:    {row['fin'].strftime('%d-%b-%Y')}<br>"
                f"Total:  {row['total_pen']:,.0f} PEN<extra></extra>"
            ),
        )

    for comp, color in paleta_d.items():
        fig.add_scatter(x=[None], y=[None], mode="markers",
                        marker=dict(size=12, color=color),
                        name=comp, showlegend=True)

    fig.update_layout(
        title=dict(text="📆 Timeline de Pagos por Ítem", font=dict(size=15)),
        template=_template(),
        height=max(420, 26 * len(agg) + 130),
        xaxis=dict(title="Fecha", type="date"),
        yaxis=dict(title="Ítem / Partida", autorange="reversed"),
        legend=dict(orientation="h", y=-0.12),
        hovermode="closest",
    )
    return fig


# ══════════════════════════════════════════════════════════════════════════════
#  GRÁFICO 10 – BARRAS HORIZONTALES TOP ÍTEMS
# ══════════════════════════════════════════════════════════════════════════════

def _fig_top_items(movimientos: pd.DataFrame,
                   moneda: str = "PEN",
                   top_n: int = 15) -> go.Figure:
    col = _col_monto(moneda)
    eg  = movimientos[movimientos["tipo"] == "EGRESO"]
    if eg.empty:
        return go.Figure()

    agg = (eg.groupby(["partida_nombre", "componente"])[col]
             .sum().reset_index()
             .nlargest(top_n, col)
             .sort_values(col))
    paleta_d = _paleta_comp(agg["componente"].unique().tolist())
    colors   = [paleta_d.get(c, PALETA[0]) for c in agg["componente"]]

    fig = go.Figure(go.Bar(
        x=agg[col],
        y=agg["partida_nombre"],
        orientation="h",
        marker_color=colors,
        text=agg[col].apply(lambda v: f"{v:,.0f}"),
        textposition="outside",
        hovertemplate="<b>%{y}</b><br>Total: %{x:,.0f} " + moneda + "<extra></extra>",
    ))
    fig.update_layout(
        title=dict(text=f"🏆 Top {top_n} Ítems por Egreso ({moneda})",
                   font=dict(size=15)),
        template=_template(),
        height=max(350, 30 * top_n + 130),
        xaxis=dict(title=f"Monto ({moneda})", tickformat=",.0f"),
        yaxis=dict(title=""),
        showlegend=False,
    )
    return fig


# ══════════════════════════════════════════════════════════════════════════════
#  GRÁFICO 11 – ÁREA COMPARATIVA ACUMULADA (Egresos vs Ingresos)
# ══════════════════════════════════════════════════════════════════════════════

def _fig_area_comparativa(flujo: pd.DataFrame, moneda: str = "PEN") -> go.Figure:
    if flujo.empty:
        return go.Figure()

    col_eg = f"egresos_{moneda.lower()}_acum"
    col_ig = f"ingresos_{moneda.lower()}_acum"
    meses  = flujo["mes"].apply(_fmt_mes)

    fig = go.Figure()
    fig.add_scatter(
        x=meses, y=flujo[col_eg],
        name=f"Egresos Acum. ({moneda})",
        fill="tozeroy", mode="lines",
        line=dict(color=COLORES["egreso"], width=2),
        fillcolor="rgba(231,76,60,0.18)",
        hovertemplate="<b>Egresos Acum.</b><br>%{x}: %{y:,.0f} " + moneda + "<extra></extra>",
    )
    fig.add_scatter(
        x=meses, y=flujo[col_ig],
        name=f"Ingresos Acum. ({moneda})",
        fill="tozeroy", mode="lines",
        line=dict(color=COLORES["ingreso"], width=2),
        fillcolor="rgba(39,174,96,0.18)",
        hovertemplate="<b>Ingresos Acum.</b><br>%{x}: %{y:,.0f} " + moneda + "<extra></extra>",
    )
    fig.update_layout(
        title=dict(text=f"📊 Comparativa Acumulada: Egresos vs Ingresos ({moneda})",
                   font=dict(size=15)),
        template=_template(), height=420,
        yaxis=dict(title=f"Monto acumulado ({moneda})", tickformat=",.0f"),
        xaxis=dict(title="Mes"),
        legend=dict(orientation="h", y=-0.15),
        hovermode="x unified",
    )
    return fig


# ══════════════════════════════════════════════════════════════════════════════
#  GRÁFICO 12 – SUNBURST (componente → mes → ítem)
# ══════════════════════════════════════════════════════════════════════════════

def _fig_sunburst(movimientos: pd.DataFrame, moneda: str = "PEN") -> go.Figure:
    col = _col_monto(moneda)
    eg  = movimientos[movimientos["tipo"] == "EGRESO"].copy()
    if eg.empty:
        return go.Figure()

    eg["mes_lbl"] = eg["mes"].apply(_fmt_mes)
    agg = (eg.groupby(["componente", "mes_lbl", "partida_nombre"])[col]
             .sum().reset_index())
    agg = agg[agg[col] > 0]

    fig = px.sunburst(
        agg,
        path=["componente", "mes_lbl", "partida_nombre"],
        values=col,
        color="componente",
        color_discrete_sequence=PALETA,
    )
    fig.update_traces(
        hovertemplate="<b>%{label}</b><br>Total: %{value:,.0f} " + moneda +
                      "<br>%{percentParent:.1%} del padre<extra></extra>",
        texttemplate="%{label}<br>%{value:,.0f}",
    )
    fig.update_layout(
        title=dict(text=f"☀️ Sunburst de Egresos ({moneda})", font=dict(size=15)),
        template=_template(), height=520,
    )
    return fig


# ══════════════════════════════════════════════════════════════════════════════
#  FUNCIÓN DE COMPATIBILIDAD (API anterior)
# ══════════════════════════════════════════════════════════════════════════════

def generar_graficos(resultados: Dict[str, Any],
                     params: Parametros) -> Dict[str, go.Figure]:
    """API de compatibilidad – produce los 3 gráficos originales."""
    figs: Dict[str, go.Figure] = {}
    flujo       = resultados.get("flujo_mensual",  pd.DataFrame())
    movimientos = resultados.get("movimientos",    pd.DataFrame())

    if not flujo.empty:
        figs["flujo_mensual"] = _fig_flujo_mensual(flujo, params, "PEN")

    pivot = resultados.get("pivot_egresos_componente", pd.DataFrame())
    if not pivot.empty:
        p = pivot.copy()
        if "TOTAL" in p.columns:
            p = p.drop(columns=["TOTAL"])
        if "TOTAL" in p.index:
            p = p.drop(index=["TOTAL"])
        fig = go.Figure()
        for i, comp in enumerate(p.index):
            fig.add_bar(
                x=[c.strftime("%b %Y") if hasattr(c, "strftime") else str(c)
                   for c in p.columns],
                y=p.loc[comp], name=str(comp),
                marker_color=PALETA[i % len(PALETA)],
            )
        fig.update_layout(title="Egresos por Componente (PEN)",
                          barmode="stack", template=_template(), height=420)
        figs["egresos_componente"] = fig

    if not movimientos.empty:
        eg = movimientos[movimientos["tipo"] == "EGRESO"]
        if not eg.empty:
            dist = eg.groupby("componente")["monto_pen"].sum().reset_index()
            fig = go.Figure(go.Pie(
                labels=dist["componente"], values=dist["monto_pen"],
                marker=dict(colors=PALETA[:len(dist)]),
                textinfo="label+percent",
            ))
            fig.update_layout(title="Distribución de Egresos",
                              template=_template(), height=400)
            figs["distribucion_pie"] = fig

    return figs


# ══════════════════════════════════════════════════════════════════════════════
#  FUNCIÓN PRINCIPAL AVANZADA
# ══════════════════════════════════════════════════════════════════════════════

def generar_graficos_avanzados(
    resultados: Dict[str, Any],
    params: Parametros,
    filtros: Optional[Dict[str, Any]] = None,
    moneda_display: str = "PEN",
    top_n_items: int = 15,
) -> Dict[str, go.Figure]:
    """Genera todos los gráficos avanzados con filtros ya aplicados.

    Parameters
    ----------
    resultados     : dict de procesar_flujo_caja()
    params         : Parametros del proyecto
    filtros        : dict de filtros (componentes, mes_inicio, mes_fin,
                     monedas, tipos)
    moneda_display : "PEN" | "USD"
    top_n_items    : ítems a mostrar en el gráfico ranking

    Returns
    -------
    dict {nombre: Figure}
        flujo_mensual, waterfall, egresos_componente, treemap, pie,
        heatmap, lineas_acum, scatter, gantt, top_items,
        area_comparativa, sunburst
    """
    res = aplicar_filtros(resultados, filtros) if filtros else resultados

    flujo = res.get("flujo_mensual", pd.DataFrame())
    mov   = res.get("movimientos",   pd.DataFrame())
    m     = moneda_display

    return {
        "flujo_mensual":      _fig_flujo_mensual(flujo, params, m),
        "waterfall":          _fig_waterfall(flujo, m),
        "egresos_componente": _fig_egresos_componente(mov, m),
        "treemap":            _fig_treemap(mov, m),
        "pie":                _fig_pie(mov, m),
        "heatmap":            _fig_heatmap(mov, m),
        "lineas_acum":        _fig_lineas_acum(mov, m),
        "scatter":            _fig_scatter_items(mov, m),
        "gantt":              _fig_gantt(mov),
        "top_items":          _fig_top_items(mov, m, top_n_items),
        "area_comparativa":   _fig_area_comparativa(flujo, m),
        "sunburst":           _fig_sunburst(mov, m),
    }

