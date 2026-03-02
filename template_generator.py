"""
v6_prerev ── Generador de plantilla Excel
==========================================
Crea un archivo Excel «guía» con las 3 hojas (COSTO_DIRECTO,
COSTO_INDIRECTO, INGRESO), encabezados formateados por colores
según grupo de columnas, validaciones y hoja de instrucciones.
La plantilla es orientativa — no restrictiva.
"""

from __future__ import annotations

from io import BytesIO
from pathlib import Path
from typing import Union

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from config import (
    COLS_CD_BASE,
    COLS_CD_HITOS,
    COLS_CI_BASE,
    COLS_CI_HITOS,
    COLS_ING_BASE,
    COLS_ING_HITOS,
    COMPONENTES_CD,
    COMPONENTES_CI,
    COMPONENTES_INGRESO,
    DIR_TEMPLATES,
    MONEDAS_VALIDAS,
    Parametros,
    cols_flow,
)

# ═══════════════════════════════════════════════════════════════════════════
#  PALETA DE COLORES POR GRUPO DE COLUMNAS
# ═══════════════════════════════════════════════════════════════════════════

# Fondos de encabezado (oscuros) por grupo
_GRP_ID      = PatternFill(start_color="1B3A5C", fill_type="solid")   # Azul oscuro  – componente, item
_GRP_PARTIDA = PatternFill(start_color="2E86AB", fill_type="solid")   # Azul medio   – partida_*
_GRP_COTI    = PatternFill(start_color="6C3483", fill_type="solid")   # Púrpura      – coti1_*
_GRP_HITO    = PatternFill(start_color="7D6608", fill_type="solid")   # Dorado osc.  – hito_*
_GRP_FLOW    = PatternFill(start_color="C0392B", fill_type="solid")   # Rojo oscuro  – flow_*
_GRP_MONEY   = PatternFill(start_color="1E8449", fill_type="solid")   # Verde oscuro – moneda, precio

# Fondos claros (para fila de descripción)
_GRP_ID_L      = PatternFill(start_color="D6EAF8", fill_type="solid") # Celeste
_GRP_PARTIDA_L = PatternFill(start_color="D4E6F1", fill_type="solid") # Celeste claro
_GRP_COTI_L    = PatternFill(start_color="E8DAEF", fill_type="solid") # Lavanda
_GRP_HITO_L    = PatternFill(start_color="FEF9E7", fill_type="solid") # Amarillo pálido
_GRP_FLOW_L    = PatternFill(start_color="FADBD8", fill_type="solid") # Rosa claro
_GRP_MONEY_L   = PatternFill(start_color="D5F5E3", fill_type="solid") # Verde pálido

_H_FONT    = Font(color="FFFFFF", bold=True, size=10)
_DESC_FONT = Font(size=9, italic=True, color="333333")
_BORDER    = Border(
    left=Side("thin"), right=Side("thin"),
    top=Side("thin"), bottom=Side("thin"),
)
_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
_LEFT   = Alignment(horizontal="left", vertical="center", wrap_text=True)


def _grupo(col_name: str):
    """Retorna (fill_header, fill_desc) según el grupo de la columna."""
    if col_name in ("componente", "item"):
        return _GRP_ID, _GRP_ID_L
    if col_name.startswith("partida_"):
        return _GRP_PARTIDA, _GRP_PARTIDA_L
    if col_name.startswith("coti1_") or col_name.startswith("coti2_"):
        return _GRP_COTI, _GRP_COTI_L
    if col_name.startswith("hito_"):
        return _GRP_HITO, _GRP_HITO_L
    if col_name.startswith("flow_"):
        return _GRP_FLOW, _GRP_FLOW_L
    if col_name in ("moneda", "precio", "monto_total"):
        return _GRP_MONEY, _GRP_MONEY_L
    return _GRP_ID, _GRP_ID_L


# ── Descripciones de columnas ────────────────────────────────────────────

_DESC_CD = {
    "componente":              "Componente al que pertenece (ej: CD_equipamiento)",
    "item":                    "Código jerárquico WBS (ej: 1.2.3.4)",
    "partida_etiqueta":        "Etiqueta de la partida (SERVICIO, GABINETE, etc.)",
    "partida_titulo1":         "Título nivel 1",
    "partida_titulo2":         "Título nivel 2",
    "partida_titulo3":         "Título nivel 3",
    "partida_nombre":          "Nombre descriptivo de la partida",
    "partida_descripcion":     "Descripción detallada",
    "partida_insumo":          "Nombre del insumo",
    "partida_insumo_descripcion": "Descripción del insumo",
    "partida_um":              "Unidad de medida (UND, GLB, ML, M2…)",
    "partida_cantidad":        "Cantidad requerida",
    "partida_margen":          "Margen (decimal, ej: 0.15 = 15 %)",
    "partida_clave":           "Clave de la partida",
    "coti1_marca":             "Marca cotizada",
    "coti1_modelo":            "Modelo cotizado",
    "coti1_descripcion":       "Descripción de la cotización",
    "coti1_proveedor":         "Proveedor de la cotización",
    "coti1_numerocoti":        "Número de cotización",
    "coti1_link":              "Enlace a documento de cotización",
    "coti1_estado":            "Estado (ACTUALIZADO, PENDIENTE, etc.)",
    "coti1_moneda":            "Moneda de la cotización (PEN, USD, EUR)",
    "coti1_precio":            "Precio unitario cotizado",
    "hito_oc_inicio":          "Fecha inicio – Orden de Compra",
    "hito_oc_fin":             "Fecha fin – Orden de Compra",
    "hito_eta_inicio":         "Fecha inicio – Entrega (ETA)",
    "hito_eta_fin":            "Fecha fin – Entrega (ETA)",
    "hito_liq_inicio":         "Fecha inicio – Liquidación",
    "hito_liq_fin":            "Fecha fin – Liquidación",
    "hito_pago_inicio":        "Fecha inicio – Pago",
    "hito_pago_fin":           "Fecha fin – Pago",
    "flow_egreso_n":           "Número total de pagos/egresos de esta partida",
}

_DESC_CI = {
    "componente":              "Componente (ej: CI_gastos_generales)",
    "item":                    "Código jerárquico WBS",
    "partida_etiqueta":        "Etiqueta de la partida",
    "partida_titulo1":         "Título nivel 1",
    "partida_titulo2":         "Título nivel 2",
    "partida_titulo3":         "Título nivel 3",
    "partida_nombre":          "Nombre de la partida",
    "partida_descripcion":     "Descripción",
    "partida_um":              "Unidad de medida",
    "partida_cantidad":        "Cantidad",
    "partida_clave":           "Clave de la partida",
    "moneda":                  "Moneda (PEN, USD, EUR)",
    "precio":                  "Precio unitario",
    "hito_eta_inicio":         "Fecha inicio – Entrega",
    "hito_eta_fin":            "Fecha fin – Entrega",
    "hito_liq_inicio":         "Fecha inicio – Liquidación",
    "hito_liq_fin":            "Fecha fin – Liquidación",
    "hito_pago_inicio":        "Fecha inicio – Pago",
    "hito_pago_fin":           "Fecha fin – Pago",
    "flow_egreso_n":           "Número total de egresos",
}

_DESC_ING = {
    "componente":              "Componente de ingreso (ej: INGRESO_valorizaciones)",
    "item":                    "Código jerárquico WBS",
    "partida_etiqueta":        "Etiqueta",
    "partida_nombre":          "Nombre del ingreso",
    "partida_descripcion":     "Descripción",
    "moneda":                  "Moneda (PEN, USD, EUR)",
    "monto_total":             "Monto total del ingreso (para calcular % si aplica)",
    "hito_oc_inicio":          "Fecha inicio – OC",
    "hito_oc_fin":             "Fecha fin – OC",
    "hito_eta_inicio":         "Fecha inicio – Entrega",
    "hito_eta_fin":            "Fecha fin – Entrega",
    "hito_liq_inicio":         "Fecha inicio – Liquidación",
    "hito_liq_fin":            "Fecha fin – Liquidación",
    "hito_pago_inicio":        "Fecha inicio – Pago",
    "hito_pago_fin":           "Fecha fin – Pago",
    "flow_ingreso_n":          "Número total de ingresos",
}


def _flow_desc(prefijo: str, idx: str) -> dict:
    tipo = "egreso" if "egreso" in prefijo else "ingreso"
    return {
        f"{prefijo}_{idx}_fecha": f"Fecha del {tipo} #{idx}",
        f"{prefijo}_{idx}_monto": f"Monto directo del {tipo} #{idx} (excluyente con %)",
        f"{prefijo}_{idx}_perc":  f"% del total para {tipo} #{idx} (excluyente con monto)",
    }


# ═══════════════════════════════════════════════════════════════════════════
#  Función pública
# ═══════════════════════════════════════════════════════════════════════════


def generar_plantilla(destino: Union[str, Path, BytesIO, None] = None,
                      params: Parametros | None = None) -> Union[Path, BytesIO]:
    """Genera la plantilla Excel con las 3 hojas y la hoja de instrucciones.

    Parameters
    ----------
    destino : str | Path | BytesIO | None
        Ruta de archivo o buffer en memoria.  Si *None*, se genera en
        ``templates/plantilla_{codigo}.xlsx``.
    params : Parametros | None
        Parámetros del proyecto para configurar n° de columnas de flujo.

    Returns
    -------
    Path o BytesIO con la plantilla generada.
    """
    if params is None:
        params = Parametros()

    wb = Workbook()

    # ── Hoja de instrucciones ────────────────────────────────────────────
    ws_inst = wb.active
    ws_inst.title = "INSTRUCCIONES"
    _escribir_instrucciones(ws_inst, params)

    # ── Hoja COSTO_DIRECTO ───────────────────────────────────────────────
    cols_cd = (
        COLS_CD_BASE + COLS_CD_HITOS +
        cols_flow("flow_egreso", params.max_flow_egreso)
    )
    desc_cd = {**_DESC_CD}
    for i in range(1, params.max_flow_egreso + 1):
        desc_cd.update(_flow_desc("flow_egreso", f"{i:02d}"))
    _crear_hoja_datos(wb, "COSTO_DIRECTO", cols_cd, desc_cd, params,
                      componentes=list(COMPONENTES_CD.keys()))

    # ── Hoja COSTO_INDIRECTO ─────────────────────────────────────────────
    cols_ci = (
        COLS_CI_BASE + COLS_CI_HITOS +
        cols_flow("flow_egreso", params.max_flow_egreso)
    )
    desc_ci = {**_DESC_CI}
    for i in range(1, params.max_flow_egreso + 1):
        desc_ci.update(_flow_desc("flow_egreso", f"{i:02d}"))
    _crear_hoja_datos(wb, "COSTO_INDIRECTO", cols_ci, desc_ci, params,
                      componentes=list(COMPONENTES_CI.keys()))

    # ── Hoja INGRESO ─────────────────────────────────────────────────────
    cols_ing = (
        COLS_ING_BASE + COLS_ING_HITOS +
        cols_flow("flow_ingreso", params.max_flow_ingreso)
    )
    desc_ing = {**_DESC_ING}
    for i in range(1, params.max_flow_ingreso + 1):
        desc_ing.update(_flow_desc("flow_ingreso", f"{i:02d}"))
    _crear_hoja_datos(wb, "INGRESO", cols_ing, desc_ing, params,
                      componentes=list(COMPONENTES_INGRESO.keys()) +
                                  list(params.componentes_extra.keys()))

    # ── Guardar ──────────────────────────────────────────────────────────
    if destino is None:
        destino = DIR_TEMPLATES / f"plantilla_{params.codigo_proyecto}.xlsx"

    wb.save(destino)
    return destino


# ═══════════════════════════════════════════════════════════════════════════
#  Funciones internas
# ═══════════════════════════════════════════════════════════════════════════


def _crear_hoja_datos(wb: Workbook, nombre: str, columnas: list,
                      descripciones: dict, params: Parametros,
                      componentes: list):
    """Crea una hoja con encabezados coloreados por grupo, descripciones y
    validaciones dropdown."""
    ws = wb.create_sheet(nombre)

    # ── Fila 1: Descripciones con fondo claro del grupo ──────────────────
    for j, col in enumerate(columnas, 1):
        _, desc_fill = _grupo(col)
        desc = descripciones.get(col, "")
        cell = ws.cell(row=1, column=j, value=desc)
        cell.fill = desc_fill
        cell.font = _DESC_FONT
        cell.alignment = _LEFT
        cell.border = _BORDER

    # ── Fila 2: Encabezados con color oscuro del grupo ───────────────────
    for j, col in enumerate(columnas, 1):
        hdr_fill, _ = _grupo(col)
        cell = ws.cell(row=2, column=j, value=col)
        cell.fill = hdr_fill
        cell.font = _H_FONT
        cell.alignment = _CENTER
        cell.border = _BORDER

    # ── Validaciones (dropdown) ──────────────────────────────────────────
    # Componente
    if componentes:
        all_comps = componentes + list(params.componentes_extra.keys())
        dv_comp = DataValidation(
            type="list",
            formula1=f'"{",".join(all_comps)}"',
            allow_blank=True,
        )
        dv_comp.error = "Seleccione un componente válido"
        dv_comp.errorTitle = "Componente inválido"
        col_idx = columnas.index("componente") + 1 if "componente" in columnas else None
        if col_idx:
            letter = get_column_letter(col_idx)
            dv_comp.add(f"{letter}3:{letter}1000")
            ws.add_data_validation(dv_comp)

    # Moneda
    moneda_col = None
    for cname in ("coti1_moneda", "moneda"):
        if cname in columnas:
            moneda_col = cname
            break
    if moneda_col:
        dv_mon = DataValidation(
            type="list",
            formula1='"PEN,USD,EUR"',
            allow_blank=True,
        )
        col_idx = columnas.index(moneda_col) + 1
        letter = get_column_letter(col_idx)
        dv_mon.add(f"{letter}3:{letter}1000")
        ws.add_data_validation(dv_mon)

    # ── Anchos de columna contextuales ───────────────────────────────────
    for j, col in enumerate(columnas, 1):
        if col.startswith("flow_") and ("monto" in col or "perc" in col):
            w = 14
        elif col.startswith("flow_") and "fecha" in col:
            w = 14
        elif col.startswith("hito_"):
            w = 14
        elif "descripcion" in col or "titulo" in col:
            w = 28
        elif col in ("componente", "partida_nombre"):
            w = 24
        else:
            w = 18
        ws.column_dimensions[get_column_letter(j)].width = w

    # Freeze panes (fija columnas A-B y filas 1-2)
    ws.freeze_panes = "C3"

    # Color de pestaña según hoja
    ws.sheet_properties.tabColor = {
        "COSTO_DIRECTO":   "2E86AB",
        "COSTO_INDIRECTO": "1E8449",
        "INGRESO":         "D4AC0D",
    }.get(nombre, "1B3A5C")


def _escribir_instrucciones(ws, params: Parametros):
    """Escribe la hoja de instrucciones con leyenda de colores y formato profesional."""
    ws.column_dimensions["A"].width = 90
    ws.sheet_properties.tabColor = "1B3A5C"

    # ── Título ───────────────────────────────────────────────────────────
    title_fill = PatternFill(start_color="1B3A5C", fill_type="solid")
    title_font = Font(bold=True, size=16, color="FFFFFF")
    cell = ws.cell(row=1, column=1,
                   value=f"PLANTILLA DE DATOS  -  {params.nombre_proyecto}")
    cell.fill = title_fill
    cell.font = title_font
    cell.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 36

    # ── Contenido de instrucciones ───────────────────────────────────────
    # Formato: (texto, Font | None, PatternFill | None)
    lines = [
        ("", None, None),
        ("LEYENDA DE COLORES EN LOS ENCABEZADOS", Font(bold=True, size=12, color="1B3A5C"), None),
        ("", None, None),
        ("  Identificacion (componente, item)", Font(size=10, bold=True, color="1B3A5C"), _GRP_ID_L),
        ("  Datos de Partida (partida_*)", Font(size=10, bold=True, color="2E86AB"), _GRP_PARTIDA_L),
        ("  Cotizacion (coti1_*)", Font(size=10, bold=True, color="6C3483"), _GRP_COTI_L),
        ("  Moneda / Precio", Font(size=10, bold=True, color="1E8449"), _GRP_MONEY_L),
        ("  Hitos contractuales (hito_*)", Font(size=10, bold=True, color="7D6608"), _GRP_HITO_L),
        ("  Flujos de pago (flow_*)", Font(size=10, bold=True, color="C0392B"), _GRP_FLOW_L),
        ("", None, None),
        ("HOJAS DE DATOS", Font(bold=True, size=12, color="1B3A5C"), None),
        ("", None, None),
        ("  COSTO_DIRECTO   ->  Partidas de costo directo del proyecto.", Font(size=10), None),
        ("                      Componentes: CD_infraestructura, CD_equipamiento,", Font(size=10, italic=True, color="555555"), None),
        ("                      CD_mobiliario, CD_intangible.", Font(size=10, italic=True, color="555555"), None),
        ("", None, None),
        ("  COSTO_INDIRECTO ->  Gastos generales, supervision, gestion, exp. tecnico.", Font(size=10), None),
        ("                      Componente: CI_gastos_generales.", Font(size=10, italic=True, color="555555"), None),
        ("", None, None),
        ("  INGRESO         ->  Ingresos del proyecto (valorizaciones, etc.).", Font(size=10), None),
        ("                      Componente: INGRESO_valorizaciones.", Font(size=10, italic=True, color="555555"), None),
        ("", None, None),
        ("REGLAS IMPORTANTES", Font(bold=True, size=12, color="E74C3C"), None),
        ("", None, None),
        ("  1. Cada fila = una partida / item del proyecto.", Font(bold=True, size=10), None),
        ("  2. Columna 'item': codigo jerarquico WBS (1.2.3.4). Opcional.", Font(bold=True, size=10), None),
        ("  3. Columnas de flujo (flow_egreso_XX / flow_ingreso_XX):", Font(bold=True, size=10), None),
        (f"     - flow_*_n = cuantos pagos tiene la partida (max: {params.max_flow_egreso} egresos, {params.max_flow_ingreso} ingresos).", Font(size=10), None),
        ("     - Para cada flujo llene SOLO monto O porcentaje (son excluyentes).", Font(size=10, bold=True, color="E74C3C"), None),
        ("       monto: valor directo en la moneda de la partida.", Font(size=10, color="555555"), None),
        ("       perc:  fraccion del total (ej: 0.25 = 25%).", Font(size=10, color="555555"), None),
        ("  4. Fechas en formato YYYY-MM-DD o DD/MM/YYYY.", Font(bold=True, size=10), None),
        ("  5. Fila 1 = descripciones de referencia. Fila 2 = encabezados reales.", Font(bold=True, size=10), None),
        ("", None, None),
        ("NOTA: Esta plantilla es una guia. Puede agregar columnas adicionales.", Font(bold=True, size=11, color="2E86AB"), None),
        ("      El sistema procesara solo las columnas reconocidas.", Font(size=10, italic=True, color="555555"), None),
    ]

    for i, (text, font, fill) in enumerate(lines, 2):
        cell = ws.cell(row=i, column=1, value=text)
        if font:
            cell.font = font
        if fill:
            cell.fill = fill
            cell.border = _BORDER
