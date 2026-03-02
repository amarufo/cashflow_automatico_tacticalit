"""
v6_prerev ── Motor de cálculo del flujo de caja
=================================================
1. Resuelve montos de flujo (monto directo o porcentaje del total).
2. Expande cada flujo a un movimiento individual con fecha, monto, moneda.
3. Genera el flujo de caja mensual consolidado.
4. Crea pivots por componente (egresos / ingresos × meses).
5. Genera resumen agregado por componente.
"""

from __future__ import annotations

from typing import Callable, Dict, List, Optional

import numpy as np
import pandas as pd

from config import Parametros
from loader import DatosCargados

# ╔══════════════════════════════════════════════════════════════════════════╗
# ║  TOTALES DE LÍNEA                                                       ║
# ╚══════════════════════════════════════════════════════════════════════════╝


def _total_linea_cd(row: pd.Series) -> float:
    """Total de línea para Costo Directo = precio × max(cantidad, 1)."""
    precio = float(row.get("coti1_precio", 0) or 0)
    cant   = float(row.get("partida_cantidad", 0) or 0)
    return precio * cant if cant > 0 else precio


def _total_linea_ci(row: pd.Series) -> float:
    """Total de línea para Costo Indirecto = precio × max(cantidad, 1)."""
    precio = float(row.get("precio", 0) or 0)
    cant   = float(row.get("partida_cantidad", 0) or 0)
    return precio * cant if cant > 0 else precio


def _total_linea_ing(row: pd.Series) -> float:
    """Total de línea para Ingreso = monto_total (si existe)."""
    return float(row.get("monto_total", 0) or 0)


# ╔══════════════════════════════════════════════════════════════════════════╗
# ║  RESOLUCIÓN DE MONTOS DE FLUJO                                          ║
# ╚══════════════════════════════════════════════════════════════════════════╝


def _resolver_montos(df: pd.DataFrame, prefijo: str, n_flow: int,
                     fn_total: Callable[[pd.Series], float]) -> pd.DataFrame:
    """Para cada flujo, resuelve el monto final:
       - Si hay monto directo → usar monto.
       - Si hay porcentaje → monto = total_linea × perc.
       Añade columna ``{prefijo}_{idx}_monto_resuelto``.
    """
    df = df.copy()
    df["_total_linea"] = df.apply(fn_total, axis=1)

    for i in range(1, n_flow + 1):
        idx = f"{i:02d}"
        cm = f"{prefijo}_{idx}_monto"
        cp = f"{prefijo}_{idx}_perc"
        cr = f"{prefijo}_{idx}_monto_resuelto"

        col_m = df[cm] if cm in df.columns else pd.Series(np.nan, index=df.index)
        col_p = df[cp] if cp in df.columns else pd.Series(np.nan, index=df.index)

        df[cr] = np.where(
            col_m.notna(),
            col_m,
            np.where(col_p.notna(), df["_total_linea"] * col_p, np.nan),
        )
    return df


# ╔══════════════════════════════════════════════════════════════════════════╗
# ║  EXPANSIÓN DE MOVIMIENTOS                                               ║
# ╚══════════════════════════════════════════════════════════════════════════╝


def _expandir(df: pd.DataFrame, prefijo: str, n_flow: int,
              tipo: str, moneda_col: Optional[str],
              moneda_default: str, params: Parametros) -> pd.DataFrame:
    """Expande flujos a registros individuales de movimiento."""

    registros: List[dict] = []

    for _, row in df.iterrows():
        n = int(row.get(f"{prefijo}_n", 0) or 0)

        # Moneda del ítem
        if moneda_col and moneda_col in df.columns:
            moneda = str(row.get(moneda_col, moneda_default) or moneda_default)
        else:
            moneda = moneda_default

        componente = row.get("componente", "")
        item       = row.get("item", "")
        nombre     = row.get("partida_nombre", "")

        for i in range(1, min(n, n_flow) + 1):
            idx = f"{i:02d}"
            fecha = row.get(f"{prefijo}_{idx}_fecha")
            monto = row.get(f"{prefijo}_{idx}_monto_resuelto", 0)

            if pd.isna(fecha) or pd.isna(monto) or float(monto) == 0:
                continue

            monto = float(monto)
            fecha = pd.Timestamp(fecha)
            mes   = fecha.to_period("M").to_timestamp()

            # Conversión a PEN y USD
            monto_pen = monto
            monto_usd = monto
            try:
                if moneda == "USD":
                    monto_pen = monto * params.tc("USD", "PEN")
                    monto_usd = monto
                elif moneda == "PEN":
                    monto_pen = monto
                    monto_usd = monto * params.tc("PEN", "USD")
                elif moneda == "EUR":
                    monto_pen = monto * params.tc("EUR", "PEN")
                    monto_usd = monto_pen * params.tc("PEN", "USD")
            except ValueError:
                pass  # TC no definido, mantener valor original

            registros.append({
                "componente":     componente,
                "item":           item,
                "partida_nombre": nombre,
                "tipo":           tipo,   # EGRESO / INGRESO
                "fecha":          fecha,
                "mes":            mes,
                "monto_original": monto,
                "moneda":         moneda,
                "monto_pen":      monto_pen,
                "monto_usd":      monto_usd,
                "pago_n":         i,
                "total_pagos":    n,
            })

    cols = [
        "componente", "item", "partida_nombre", "tipo", "fecha", "mes",
        "monto_original", "moneda", "monto_pen", "monto_usd",
        "pago_n", "total_pagos",
    ]
    return pd.DataFrame(registros, columns=cols) if registros else pd.DataFrame(columns=cols)


# ╔══════════════════════════════════════════════════════════════════════════╗
# ║  FLUJO DE CAJA MENSUAL                                                  ║
# ╚══════════════════════════════════════════════════════════════════════════╝


def _flujo_mensual(movimientos: pd.DataFrame) -> pd.DataFrame:
    """Genera tabla del flujo mensual consolidado con acumulados."""
    if movimientos.empty:
        return pd.DataFrame()

    eg = movimientos[movimientos["tipo"] == "EGRESO"].groupby("mes").agg(
        egresos_pen=("monto_pen", "sum"),
        egresos_usd=("monto_usd", "sum"),
        n_egresos=("monto_pen", "count"),
    )
    ig = movimientos[movimientos["tipo"] == "INGRESO"].groupby("mes").agg(
        ingresos_pen=("monto_pen", "sum"),
        ingresos_usd=("monto_usd", "sum"),
        n_ingresos=("monto_pen", "count"),
    )

    todos_meses = pd.date_range(
        movimientos["mes"].min(), movimientos["mes"].max(), freq="MS",
    )
    flujo = pd.DataFrame(index=todos_meses)
    flujo.index.name = "mes"
    flujo = flujo.join(eg).join(ig).fillna(0)

    flujo["neto_pen"] = flujo["ingresos_pen"] - flujo["egresos_pen"]
    flujo["neto_usd"] = flujo["ingresos_usd"] - flujo["egresos_usd"]

    for base in ("egresos_pen", "ingresos_pen", "neto_pen",
                 "egresos_usd", "ingresos_usd", "neto_usd"):
        flujo[f"{base}_acum"] = flujo[base].cumsum()

    return flujo.reset_index()


# ╔══════════════════════════════════════════════════════════════════════════╗
# ║  PIVOTS POR COMPONENTE                                                  ║
# ╚══════════════════════════════════════════════════════════════════════════╝


def _pivot_componente(movimientos: pd.DataFrame,
                      tipo: str, col_valor: str) -> pd.DataFrame:
    """Pivot: componente (filas) × mes (columnas), con fila/col TOTAL."""
    sub = movimientos[movimientos["tipo"] == tipo]
    if sub.empty:
        return pd.DataFrame()

    piv = sub.pivot_table(
        values=col_valor, index="componente", columns="mes",
        aggfunc="sum", fill_value=0,
    )
    piv["TOTAL"] = piv.sum(axis=1)
    piv.loc["TOTAL"] = piv.sum()
    return piv


def _resumen_componente(movimientos: pd.DataFrame) -> pd.DataFrame:
    """Resumen de totales por componente y tipo."""
    if movimientos.empty:
        return pd.DataFrame()
    return (
        movimientos
        .groupby(["componente", "tipo"])
        .agg(
            total_pen=("monto_pen", "sum"),
            total_usd=("monto_usd", "sum"),
            n_movimientos=("monto_pen", "count"),
        )
        .reset_index()
    )


# ╔══════════════════════════════════════════════════════════════════════════╗
# ║  FUNCIÓN PRINCIPAL                                                       ║
# ╚══════════════════════════════════════════════════════════════════════════╝


def procesar_flujo_caja(datos: DatosCargados,
                        params: Parametros) -> Dict[str, object]:
    """Procesamiento completo del flujo de caja.

    Returns
    -------
    dict con claves:
        df_cd, df_ci, df_ing          → DataFrames con montos resueltos
        movimientos                   → Todos los movimientos expandidos
        flujo_mensual                 → Flujo mensual consolidado
        flujo_mensual_horizontal      → Flujo mensual transpuesto (conceptos × meses)
        pivot_egresos_componente      → Pivot egresos
        pivot_ingresos_componente     → Pivot ingresos
        resumen_componente            → Resumen agregado
    """

    # 1. Resolver montos ──────────────────────────────────────────────────
    df_cd = _resolver_montos(
        datos.costo_directo, "flow_egreso",
        datos.n_flow_egreso_cd, _total_linea_cd,
    )
    df_ci = _resolver_montos(
        datos.costo_indirecto, "flow_egreso",
        datos.n_flow_egreso_ci, _total_linea_ci,
    )

    if "monto_total" in datos.ingreso.columns:
        df_ing = _resolver_montos(
            datos.ingreso, "flow_ingreso",
            datos.n_flow_ingreso, _total_linea_ing,
        )
    else:
        # Sin monto_total → copiar montos directos como resueltos
        df_ing = datos.ingreso.copy()
        for i in range(1, datos.n_flow_ingreso + 1):
            idx = f"{i:02d}"
            col_m = f"flow_ingreso_{idx}_monto"
            col_r = f"flow_ingreso_{idx}_monto_resuelto"
            df_ing[col_r] = df_ing[col_m] if col_m in df_ing.columns else np.nan
        df_ing["_total_linea"] = 0  # placeholder

    # 2. Expandir movimientos ─────────────────────────────────────────────
    mov_cd = _expandir(
        df_cd, "flow_egreso", datos.n_flow_egreso_cd,
        tipo="EGRESO", moneda_col="coti1_moneda",
        moneda_default="PEN", params=params,
    )
    mov_ci = _expandir(
        df_ci, "flow_egreso", datos.n_flow_egreso_ci,
        tipo="EGRESO", moneda_col="moneda",
        moneda_default="PEN", params=params,
    )
    mov_ing = _expandir(
        df_ing, "flow_ingreso", datos.n_flow_ingreso,
        tipo="INGRESO", moneda_col="moneda",
        moneda_default="PEN", params=params,
    )

    movimientos = (
        pd.concat([mov_cd, mov_ci, mov_ing], ignore_index=True)
        .sort_values("fecha")
        .reset_index(drop=True)
    )

    # 3. Flujo mensual ────────────────────────────────────────────────────
    flujo = _flujo_mensual(movimientos)
    flujo_h = _transponer_flujo(flujo)

    # 4. Pivots ───────────────────────────────────────────────────────────
    piv_eg  = _pivot_componente(movimientos, "EGRESO",  "monto_pen")
    piv_ing = _pivot_componente(movimientos, "INGRESO", "monto_pen")

    # 5. Resumen ──────────────────────────────────────────────────────────
    resumen = _resumen_componente(movimientos)

    return {
        "df_cd":                     df_cd,
        "df_ci":                     df_ci,
        "df_ing":                    df_ing,
        "movimientos":               movimientos,
        "flujo_mensual":             flujo,
        "flujo_mensual_horizontal":  flujo_h,
        "pivot_egresos_componente":  piv_eg,
        "pivot_ingresos_componente": piv_ing,
        "resumen_componente":        resumen,
    }


# ╔══════════════════════════════════════════════════════════════════════════╗
# ║  TRANSPOSICIÓN A LAYOUT HORIZONTAL                                       ║
# ╚══════════════════════════════════════════════════════════════════════════╝

_ETIQUETAS_FLUJO = {
    "egresos_pen":       "Egresos (PEN)",
    "ingresos_pen":      "Ingresos (PEN)",
    "neto_pen":          "Neto (PEN)",
    "egresos_usd":       "Egresos (USD)",
    "ingresos_usd":      "Ingresos (USD)",
    "neto_usd":          "Neto (USD)",
    "egresos_pen_acum":  "Egresos Acum (PEN)",
    "ingresos_pen_acum": "Ingresos Acum (PEN)",
    "neto_pen_acum":     "Neto Acum (PEN)",
    "egresos_usd_acum":  "Egresos Acum (USD)",
    "ingresos_usd_acum": "Ingresos Acum (USD)",
    "neto_usd_acum":     "Neto Acum (USD)",
    "n_egresos":         "N° Egresos",
    "n_ingresos":        "N° Ingresos",
}

_CONCEPTOS_SUMA = {
    "egresos_pen", "ingresos_pen", "neto_pen",
    "egresos_usd", "ingresos_usd", "neto_usd",
    "n_egresos", "n_ingresos",
}


def _transponer_flujo(flujo: pd.DataFrame) -> pd.DataFrame:
    """Transpone el flujo mensual a formato horizontal (conceptos × meses).

    - Meses como columnas con etiqueta 'May-2026', etc.
    - Conceptos como filas.
    - Columna TOTAL: suma para flujos, último valor para acumulados.
    """
    if flujo.empty:
        return pd.DataFrame()

    meses = flujo["mes"].tolist()
    labels = [m.strftime("%b-%Y") for m in meses]

    metricas = [c for c in flujo.columns if c != "mes"]
    filas: List[dict] = []

    for met in metricas:
        fila: dict = {"Concepto": _ETIQUETAS_FLUJO.get(met, met)}
        vals = flujo[met].tolist()
        for lbl, v in zip(labels, vals):
            fila[lbl] = v
        # TOTAL
        if met in _CONCEPTOS_SUMA:
            fila["TOTAL"] = sum(vals)
        else:
            fila["TOTAL"] = vals[-1] if vals else 0
        filas.append(fila)

    return pd.DataFrame(filas)
