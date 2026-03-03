"""
v6_prerev ── Configuración central del Flujo de Caja
====================================================
Centraliza rutas, catálogos de componentes, definiciones de columnas
por hoja, parámetros del proyecto y estilos de formato.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path
from typing import Dict, List

# ╔══════════════════════════════════════════════════════════════════════════╗
# ║  RUTAS                                                                  ║
# ╚══════════════════════════════════════════════════════════════════════════╝

DIR_BASE = Path(__file__).parent
DIR_OUTPUT = DIR_BASE / "output"
DIR_TEMPLATES = DIR_BASE / "templates"
DIR_INPUTS = DIR_BASE / "inputs"
DIR_GRAFICOS = DIR_OUTPUT / "graficos"

for _d in (DIR_OUTPUT, DIR_TEMPLATES, DIR_INPUTS, DIR_GRAFICOS):
    _d.mkdir(parents=True, exist_ok=True)

# ╔══════════════════════════════════════════════════════════════════════════╗
# ║  HOJAS ESPERADAS EN EL EXCEL DE ENTRADA                                ║
# ╚══════════════════════════════════════════════════════════════════════════╝

HOJAS_ENTRADA: List[str] = ["COSTO_DIRECTO", "COSTO_INDIRECTO", "INGRESO"]

# ╔══════════════════════════════════════════════════════════════════════════╗
# ║  CATÁLOGO DE COMPONENTES  (extensible vía Parametros.componentes_extra) ║
# ╚══════════════════════════════════════════════════════════════════════════╝

COMPONENTES_CD: Dict[str, str] = {
    "CD_infraestructura": "Costo Directo – Infraestructura",
    "CD_equipamiento":    "Costo Directo – Equipamiento",
    "CD_mobiliario":      "Costo Directo – Mobiliario",
    "CD_intangible":      "Costo Directo – Intangible",
}

COMPONENTES_CI: Dict[str, str] = {
    "CI_gastos_generales": "Costo Indirecto – Gastos Generales",
}

COMPONENTES_INGRESO: Dict[str, str] = {
    "INGRESO_valorizaciones": "Ingreso – Valorizaciones",
}

MONEDAS_VALIDAS: List[str] = ["PEN", "USD", "EUR"]

# -- Mapa de normalización de nombres legados --------------------------------
NORM_COMPONENTES: Dict[str, str] = {
    "CD_Equipamiento":         "CD_equipamiento",
    "CD_Infraestructura":      "CD_infraestructura",
    "CD_Mobiliario":           "CD_mobiliario",
    "CD_Intangible":           "CD_intangible",
    "CI_GG":                   "CI_gastos_generales",
    "CI_gastos generales":     "CI_gastos_generales",
    "INGRESO_VALORIZACIONES":  "INGRESO_valorizaciones",
}

# ╔══════════════════════════════════════════════════════════════════════════╗
# ║  DEFINICIÓN DE COLUMNAS POR HOJA                                        ║
# ╚══════════════════════════════════════════════════════════════════════════╝

COLS_CD_BASE: List[str] = [
    "componente", "item",
    "partida_etiqueta", "partida_titulo1", "partida_titulo2", "partida_titulo3",
    "partida_nombre", "partida_descripcion",
    "partida_insumo", "partida_insumo_descripcion",
    "partida_um", "partida_cantidad", "partida_margen", "partida_clave",
    "coti1_marca", "coti1_modelo", "coti1_descripcion",
    "coti1_proveedor", "coti1_numerocoti", "coti1_link",
    "coti1_estado", "coti1_moneda", "coti1_precio",
]

COLS_CD_HITOS: List[str] = [
    "hito_oc_inicio", "hito_oc_fin",
    "hito_eta_inicio", "hito_eta_fin",
    "hito_liq_inicio", "hito_liq_fin",
    "hito_pago_inicio", "hito_pago_fin",
]

COLS_CI_BASE: List[str] = [
    "componente", "item",
    "partida_etiqueta", "partida_titulo1", "partida_titulo2", "partida_titulo3",
    "partida_nombre", "partida_descripcion",
    "partida_um", "partida_cantidad", "partida_clave",
    "moneda", "precio",
]

COLS_CI_HITOS: List[str] = [
    "hito_eta_inicio", "hito_eta_fin",
    "hito_liq_inicio", "hito_liq_fin",
    "hito_pago_inicio", "hito_pago_fin",
]

COLS_ING_BASE: List[str] = [
    "componente", "item",
    "partida_etiqueta", "partida_nombre", "partida_descripcion",
    "moneda", "monto_total",
]

COLS_ING_HITOS: List[str] = [
    "hito_oc_inicio", "hito_oc_fin",
    "hito_eta_inicio", "hito_eta_fin",
    "hito_liq_inicio", "hito_liq_fin",
    "hito_pago_inicio", "hito_pago_fin",
]

# Columnas mínimas requeridas para que el cálculo funcione
COLS_CD_REQUERIDAS: List[str] = [
    "componente", "partida_nombre", "coti1_moneda", "coti1_precio",
]
COLS_CI_REQUERIDAS: List[str] = [
    "componente", "partida_nombre", "moneda", "precio",
]
COLS_ING_REQUERIDAS: List[str] = [
    "componente",
]


def cols_flow(prefijo: str, n: int) -> List[str]:
    """Genera lista de columnas de flujo dinámicas.

    Ejemplo con prefijo='flow_egreso' y n=2:
        ['flow_egreso_n',
         'flow_egreso_01_fecha', 'flow_egreso_01_monto', 'flow_egreso_01_perc',
         'flow_egreso_02_fecha', 'flow_egreso_02_monto', 'flow_egreso_02_perc']
    """
    cols: List[str] = [f"{prefijo}_n"]
    for i in range(1, n + 1):
        idx = f"{i:02d}"
        cols += [
            f"{prefijo}_{idx}_fecha",
            f"{prefijo}_{idx}_monto",
            f"{prefijo}_{idx}_perc",
        ]
    return cols


# ╔══════════════════════════════════════════════════════════════════════════╗
# ║  PARÁMETROS DEL PROYECTO                                                ║
# ╚══════════════════════════════════════════════════════════════════════════╝

@dataclass
class Parametros:
    """Parámetros configurables del proyecto de inversión."""

    nombre_proyecto: str = "Proyecto de Inversión Pública"
    codigo_proyecto: str = "PI-001"
    fecha_inicio: str = "2026-05-01"
    horizonte_meses: int = 12

    tipo_cambio: Dict[str, float] = field(default_factory=lambda: {
        "USD_PEN": 3.70,
        "EUR_PEN": 4.05,
    })
    moneda_reporte: str = "PEN"
    margen_default: float = 0.15

    max_flow_egreso: int = 4
    max_flow_ingreso: int = 4

    componentes_extra: Dict[str, str] = field(default_factory=dict)

    # ── helpers ──────────────────────────────────────────────────────────
    def tc(self, de: str, a: str) -> float:
        """Tipo de cambio de *de* → *a* (ej. tc('USD','PEN') → 3.70)."""
        if de == a:
            return 1.0
        clave = f"{de}_{a}"
        if clave in self.tipo_cambio:
            return self.tipo_cambio[clave]
        inv = f"{a}_{de}"
        if inv in self.tipo_cambio:
            return 1.0 / self.tipo_cambio[inv]
        raise ValueError(f"Tipo de cambio {de} → {a} no configurado")

    @property
    def todos_componentes(self) -> Dict[str, str]:
        return {
            **COMPONENTES_CD,
            **COMPONENTES_CI,
            **COMPONENTES_INGRESO,
            **self.componentes_extra,
        }


# ╔══════════════════════════════════════════════════════════════════════════╗
# ║  COLORES Y ESTILOS CORPORATIVOS                                         ║
# ╚══════════════════════════════════════════════════════════════════════════╝

COLORES: Dict[str, str] = {
    "primario":    "#6594C7",
    "secundario":  "#E1E441",
    "egreso":      "#E74C3C",
    "ingreso":     "#27AE60",
    "neto_pos":    "#27AE60",
    "neto_neg":    "#E74C3C",
    "total_bg":    "#D6EAF8",
    "header_bg":   "#749DC9",
    "header_font": "#FFFFFF",
}

PALETA: List[str] = [
    "#2E86AB", "#A23B72", "#F18F01", "#C73E1D",
    "#3B1F2B", "#44BBA4", "#E94F37", "#393E41",
    "#8AAAE5", "#FFD166",
]
