"""
v6_prerev ── Exportación de resultados a Excel
================================================
Genera un archivo Excel formateado con múltiples hojas de análisis.
Toda la data mensual se presenta en **disposición horizontal**
(meses como columnas) para facilitar la lectura.
"""

from __future__ import annotations

from io import BytesIO
from pathlib import Path
from typing import Dict, Optional, Union

import numpy as np
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side, numbers
from openpyxl.utils import get_column_letter

from config import COLORES, DIR_OUTPUT, Parametros

# ═══════════════════════════════════════════════════════════════════════════
#  Estilos reutilizables
# ═══════════════════════════════════════════════════════════════════════════

_HEADER_FILL = PatternFill(start_color="1B3A5C", fill_type="solid")
_HEADER_FONT = Font(color="FFFFFF", bold=True, size=10)
_TOTAL_FILL  = PatternFill(start_color="D6EAF8", fill_type="solid")
_TOTAL_FONT  = Font(bold=True, size=10)
_EG_FONT     = Font(color="E74C3C")
_IG_FONT     = Font(color="27AE60")
_BORDER      = Border(
    left=Side("thin"), right=Side("thin"),
    top=Side("thin"), bottom=Side("thin"),
)
_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
_LEFT   = Alignment(horizontal="left", vertical="center", wrap_text=True)
_NUM_FMT = '#,##0.00'


def _fmt(ws, row, col, value, *, fill=None, font=None, alignment=None,
         num_fmt=None, border=True):
    """Escribe *value* en (row, col) con formato opcional."""
    cell = ws.cell(row=row, column=col, value=value)
    if fill:
        cell.fill = fill
    if font:
        cell.font = font
    if alignment:
        cell.alignment = alignment
    else:
        cell.alignment = _CENTER
    if num_fmt:
        cell.number_format = num_fmt
    if border:
        cell.border = _BORDER
    return cell


def _auto_width(ws, min_width: int = 12, max_width: int = 30):
    """Ajusta ancho de columnas al contenido (heurístico)."""
    for col_cells in ws.columns:
        lengths = []
        for cell in col_cells:
            if cell.value is not None:
                lengths.append(len(str(cell.value)))
        if lengths:
            best = min(max(max(lengths) + 2, min_width), max_width)
            ws.column_dimensions[
                get_column_letter(col_cells[0].column)
            ].width = best


# ═══════════════════════════════════════════════════════════════════════════
#  Hojas individuales
# ═══════════════════════════════════════════════════════════════════════════


def _hoja_resumen(wb: Workbook, resultados: Dict, params: Parametros):
    """A_Resumen: parámetros del proyecto y resumen de totales."""
    ws = wb.active
    ws.title = "A_Resumen"

    r = 1
    _fmt(ws, r, 1, "RESUMEN EJECUTIVO", font=Font(bold=True, size=14, color="1B3A5C"),
         fill=None, border=False)
    r += 2

    info = [
        ("Proyecto",            params.nombre_proyecto),
        ("Código",              params.codigo_proyecto),
        ("Fecha inicio",        params.fecha_inicio),
        ("Horizonte (meses)",   params.horizonte_meses),
        ("Moneda de reporte",   params.moneda_reporte),
        ("TC USD→PEN",          params.tipo_cambio.get("USD_PEN", "-")),
        ("Margen default",      f"{params.margen_default:.0%}"),
    ]
    for label, val in info:
        _fmt(ws, r, 1, label, font=Font(bold=True), alignment=_LEFT)
        _fmt(ws, r, 2, val, alignment=_LEFT)
        r += 1

    r += 2
    # --- Resumen por componente ---
    resumen = resultados.get("resumen_componente")
    if resumen is not None and not resumen.empty:
        _fmt(ws, r, 1, "RESUMEN POR COMPONENTE",
             font=Font(bold=True, size=12, color="1B3A5C"),
             fill=None, border=False)
        r += 1
        headers = ["Componente", "Tipo", "Total PEN", "Total USD", "N° Mov."]
        for j, h in enumerate(headers, 1):
            _fmt(ws, r, j, h, fill=_HEADER_FILL, font=_HEADER_FONT)
        r += 1
        for _, row in resumen.iterrows():
            _fmt(ws, r, 1, row["componente"], alignment=_LEFT)
            _fmt(ws, r, 2, row["tipo"])
            _fmt(ws, r, 3, row["total_pen"], num_fmt=_NUM_FMT)
            _fmt(ws, r, 4, row["total_usd"], num_fmt=_NUM_FMT)
            _fmt(ws, r, 5, int(row["n_movimientos"]))
            r += 1

    _auto_width(ws)
    ws.freeze_panes = "A2"


def _hoja_flujo_horizontal(wb: Workbook, resultados: Dict):
    """B_Flujo_Mensual: flujo mensual en disposición horizontal."""
    ws = wb.create_sheet("B_Flujo_Mensual")
    flujo_h = resultados.get("flujo_mensual_horizontal")
    if flujo_h is None or flujo_h.empty:
        ws.cell(1, 1, "Sin datos de flujo mensual.")
        return

    cols = list(flujo_h.columns)  # Concepto, mes-labels…, TOTAL

    # Header
    for j, col_name in enumerate(cols, 1):
        _fmt(ws, 1, j, col_name, fill=_HEADER_FILL, font=_HEADER_FONT)

    # Datos
    for i, (_, row) in enumerate(flujo_h.iterrows(), 2):
        concepto = row["Concepto"]
        is_eg  = "Egreso" in str(concepto)
        is_ig  = "Ingreso" in str(concepto)
        is_net = "Neto" in str(concepto)
        font = _EG_FONT if is_eg else (_IG_FONT if is_ig else None)
        bold_font = Font(bold=True, color=font.color) if font else Font(bold=True) if is_net else None

        _fmt(ws, i, 1, concepto, alignment=_LEFT,
             font=bold_font or font)
        for j, col_name in enumerate(cols[1:], 2):
            val = row[col_name]
            is_total_col = col_name == "TOTAL"
            _fmt(ws, i, j, val,
                 num_fmt=_NUM_FMT,
                 font=_TOTAL_FONT if is_total_col else (bold_font or font),
                 fill=_TOTAL_FILL if is_total_col else None)

    _auto_width(ws)
    ws.freeze_panes = "B2"


def _hoja_pivot(wb: Workbook, pivot_df: pd.DataFrame,
                nombre_hoja: str, titulo: str):
    """Escribe un pivot (componente × mes) con formato."""
    ws = wb.create_sheet(nombre_hoja)
    if pivot_df is None or pivot_df.empty:
        ws.cell(1, 1, f"Sin datos para {titulo}.")
        return

    # Preparar etiquetas de mes
    mes_cols = [c for c in pivot_df.columns if c != "TOTAL"]
    all_cols = mes_cols + (["TOTAL"] if "TOTAL" in pivot_df.columns else [])
    labels = []
    for c in all_cols:
        if isinstance(c, pd.Timestamp):
            labels.append(c.strftime("%b-%Y"))
        else:
            labels.append(str(c))

    # Header
    _fmt(ws, 1, 1, titulo, fill=_HEADER_FILL, font=_HEADER_FONT)
    for j, lbl in enumerate(labels, 2):
        _fmt(ws, 1, j, lbl, fill=_HEADER_FILL, font=_HEADER_FONT)

    # Datos
    for i, (comp, row) in enumerate(pivot_df.iterrows(), 2):
        is_total = comp == "TOTAL"
        fill = _TOTAL_FILL if is_total else None
        font = _TOTAL_FONT if is_total else None
        _fmt(ws, i, 1, str(comp), alignment=_LEFT, fill=fill, font=font)
        for j, c in enumerate(all_cols, 2):
            _fmt(ws, i, j, row[c], num_fmt=_NUM_FMT, fill=fill, font=font)

    _auto_width(ws)
    ws.freeze_panes = "B2"


def _hoja_movimientos(wb: Workbook, movimientos: pd.DataFrame):
    """E_Movimientos: detalle de todos los movimientos expandidos."""
    ws = wb.create_sheet("E_Movimientos")
    if movimientos is None or movimientos.empty:
        ws.cell(1, 1, "Sin movimientos.")
        return

    cols_show = [
        "componente", "item", "partida_nombre", "tipo",
        "fecha", "mes", "monto_original", "moneda",
        "monto_pen", "monto_usd", "pago_n", "total_pagos",
    ]
    cols_present = [c for c in cols_show if c in movimientos.columns]

    for j, c in enumerate(cols_present, 1):
        _fmt(ws, 1, j, c, fill=_HEADER_FILL, font=_HEADER_FONT)

    for i, (_, row) in enumerate(movimientos.iterrows(), 2):
        if i > 5002:
            break  # Limitar filas
        for j, c in enumerate(cols_present, 1):
            val = row[c]
            fmt = None
            if isinstance(val, pd.Timestamp):
                val = val.strftime("%Y-%m-%d")
            if c in ("monto_original", "monto_pen", "monto_usd"):
                fmt = _NUM_FMT
            is_eg = row.get("tipo") == "EGRESO"
            font = _EG_FONT if is_eg else _IG_FONT
            _fmt(ws, i, j, val, num_fmt=fmt, font=font)

    _auto_width(ws)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(cols_present))}{min(len(movimientos)+1, 5002)}"


def _hoja_datos_originales(wb: Workbook, resultados: Dict):
    """Escribe las hojas de datos originales con montos resueltos."""
    for key, nombre in [("df_cd", "Datos_CD"), ("df_ci", "Datos_CI"),
                         ("df_ing", "Datos_ING")]:
        df = resultados.get(key)
        if df is None or df.empty:
            continue
        ws = wb.create_sheet(nombre)
        # Filtrar columnas internas
        cols = [c for c in df.columns if not c.startswith("_")]
        for j, c in enumerate(cols, 1):
            _fmt(ws, 1, j, c, fill=_HEADER_FILL, font=_HEADER_FONT)
        for i, (_, row) in enumerate(df.iterrows(), 2):
            if i > 5002:
                break
            for j, c in enumerate(cols, 1):
                val = row[c]
                if isinstance(val, pd.Timestamp):
                    val = val.strftime("%Y-%m-%d")
                elif isinstance(val, float) and np.isnan(val):
                    val = None
                _fmt(ws, i, j, val, font=None, fill=None)
        _auto_width(ws)
        ws.freeze_panes = "A2"


# ═══════════════════════════════════════════════════════════════════════════
#  FUNCIÓN PRINCIPAL DE EXPORTACIÓN
# ═══════════════════════════════════════════════════════════════════════════


def exportar_excel(resultados: Dict, params: Parametros,
                   destino: Union[str, Path, BytesIO, None] = None
                   ) -> Union[Path, BytesIO]:
    """Exporta todos los resultados a un archivo Excel formateado.

    Parameters
    ----------
    resultados : dict
        Salida de ``procesar_flujo_caja()``.
    params : Parametros
        Parámetros del proyecto.
    destino : str | Path | BytesIO | None
        Ruta de archivo o buffer. Si *None*, se usa la ruta por defecto en
        ``output/``.

    Returns
    -------
    Path o BytesIO — la ubicación donde se guardó el archivo.
    """
    wb = Workbook()

    _hoja_resumen(wb, resultados, params)
    _hoja_flujo_horizontal(wb, resultados)
    _hoja_pivot(wb, resultados.get("pivot_egresos_componente"),
                "C_Egresos_Componente", "Egresos por Componente (PEN)")
    _hoja_pivot(wb, resultados.get("pivot_ingresos_componente"),
                "D_Ingresos_Componente", "Ingresos por Componente (PEN)")
    _hoja_movimientos(wb, resultados.get("movimientos"))
    _hoja_datos_originales(wb, resultados)

    # Eliminar hoja "Sheet" por defecto si existe
    if "Sheet" in wb.sheetnames and len(wb.sheetnames) > 1:
        del wb["Sheet"]

    if destino is None:
        destino = DIR_OUTPUT / f"{params.codigo_proyecto}_flujo_caja.xlsx"

    wb.save(destino)
    return destino
