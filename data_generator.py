"""
v6_prerev ── Generador de datos de demostración
================================================
Crea un archivo Excel (BytesIO) con las 3 hojas (COSTO_DIRECTO,
COSTO_INDIRECTO, INGRESO) rellenas con datos aleatorios ricos y
configurables, listos para ser cargados por loader.cargar_excel.

Parámetros externos controlables desde la app:
    seed                – semilla de aleatoriedad (reproducibilidad)
    n_items_cd_por_comp – ítems por componente de CD (2-15)
    n_items_ci          – ítems CI totales (3-20)
    n_items_ing         – ítems de ingresos (3-20)
    n_flujos_eg         – cuántos pagos de egreso por ítem (1-4)
    n_flujos_ig         – cuántos cobros de ingreso por ítem (1-4)
    mezcla_monedas      – True → mezcla PEN/USD/EUR ; False → todo PEN
    fecha_inicio_str    – "YYYY-MM-DD" origen del cronograma
    horizonte_meses     – duración máxima en meses
"""

from __future__ import annotations

import random
from io import BytesIO
from typing import Any, Dict, List, Optional

import numpy as np
import pandas as pd

# ══════════════════════════════════════════════════════════════════════════════
#  CATÁLOGOS DE NOMBRES REALISTAS
# ══════════════════════════════════════════════════════════════════════════════

_PROVEEDORES_CD = [
    "Constructora Andina SAC", "Equipos del Sur EIRL", "TechBuild Peru SA",
    "Soluciones Civiles JV", "Global Infraestructura SRL", "InduPeru SAC",
    "Maquinaria Lima SA", "Servicios Integrados del Norte EIRL",
    "Consorcio Vial Andino", "Importadora Industrial Corp",
]

_MARCAS = ["Caterpillar", "Volvo", "CASE", "JCB", "Komatsu", "Liebherr",
           "Atlas Copco", "Bosch", "Makita", "Siemens", "ABB", "Schneider",
           "Mitsubishi", "Samsung", "LG", "Honeywell", "3M", "Parker"]

_UM = ["GLB", "m²", "m³", "Kg", "ML", "UND", "m", "HH", "Ha", "ton", "lt", "GAL"]

_ESTADOS_COTI = ["Vigente", "En revisión", "Aprobada", "Pendiente", "Expirada"]

# Partidas típicas de obra
_PARTIDAS_CD: Dict[str, List[str]] = {
    "CD_infraestructura": [
        "Excavación masiva", "Relleno y compactación", "Concreto fc=210 kg/cm²",
        "Acero de refuerzo fy=4200", "Encofrado y desencofrado",
        "Muros de albañilería", "Tarrajeo interior/exterior",
        "Solados y pisos", "Cobertura metálica", "Instalaciones sanitarias",
        "Instalaciones eléctricas", "Cimentación profunda", "Pilotaje",
        "Pavimento flexible", "Cunetas de drenaje",
    ],
    "CD_equipamiento": [
        "Grupo electrógeno 150 KVA", "Tablero eléctrico principal",
        "UPS 40 KVA", "Sistema de bombeo", "Aire acondicionado central",
        "Compresor de tornillo", "Montacargas 3 ton", "Balanza industrial",
        "Caldera industrial", "Banco de capacitores",
    ],
    "CD_mobiliario": [
        "Escritorios ejecutivos", "Sillas ergonómicas", "Estantes metálicos",
        "Archivadores de seguridad", "Sillones de espera", "Mesas de reunión",
        "Tabiques divisorios", "Persianas y cortinas", "Iluminación LED",
        "Pizarras interactivas",
    ],
    "CD_intangible": [
        "Licencia de software ERP", "Consultoría de implementación",
        "Capacitación del personal", "Diseño arquitectónico",
        "Expediente técnico", "Estudios de impacto ambiental",
        "Estudio de suelos", "Asesoría legal", "Auditoría técnica",
        "Gestión del proyecto (PMO)",
    ],
}

_PARTIDAS_CI: Dict[str, List[str]] = {
    "CI_gastos_generales": [
        "Gastos administrativos de oficina", "Seguros de obra (CAR + SOAT)",
        "Gastos notariales y legales", "Servicios de seguridad y vigilancia",
        "Comunicaciones y telefonía", "Servicios de limpieza",
        "Alquiler de containers/oficina temporal", "Combustible y lubricantes vehículos",
        "Material de escritorio y consumibles", "Gastos de representación y protocolo",
        "Costos de supervisión externa", "Gastos de licitación y contratación",
        "Reclutamiento y selección de personal",
    ],
}

_PARTIDAS_ING: List[str] = [
    "Valorización N°1 – Avance obras civiles",
    "Valorización N°2 – Avance equipamiento",
    "Valorización N°3 – Avance mobiliario y acabados",
    "Valorización N°4 – Avance intangibles",
    "Valorización N°5 – Regularización y complementos",
    "Anticipo de contrato – Inicio de obra",
    "Cobro por hitos – Entrega de expediente",
    "Cobro por hitos – Pruebas y puesta en marcha",
    "Cobro por hitos – Liquidación de obra",
    "Cobro adicional – Adicionales aprobados",
    "Cobro adicional – Deductivos netos positivos",
    "Fondo de garantía – Devolución a liquidación",
    "Adelanto de materiales", "Cobro por servicios técnicos",
    "Ingreso por arrendamiento de equipos",
]

# ══════════════════════════════════════════════════════════════════════════════
#  HELPERS INTERNOS
# ══════════════════════════════════════════════════════════════════════════════

def _rng(seed: int) -> np.random.Generator:
    return np.random.default_rng(seed)


def _fecha_aleatoria(inicio: pd.Timestamp,
                     horizonte: int,
                     offset_min: int,
                     offset_max: int,
                     rng: np.random.Generator) -> pd.Timestamp:
    """Fecha aleatoria dentro del horizonte, en días."""
    max_dias = horizonte * 30
    offset = int(rng.integers(
        min(offset_min, max_dias),
        min(max_dias, max(offset_max, offset_min + 1)),
    ))
    return inicio + pd.Timedelta(days=offset)


def _moneda_aleatoria(mezcla: bool, rng: np.random.Generator) -> str:
    if not mezcla:
        return "PEN"
    return rng.choice(["PEN", "PEN", "PEN", "USD", "USD", "EUR"])  # PEN más frecuente


def _precio_cd(componente: str, rng: np.random.Generator) -> float:
    """Rango de precio según tipo de componente."""
    rangos = {
        "CD_infraestructura": (5_000, 250_000),
        "CD_equipamiento":    (8_000, 500_000),
        "CD_mobiliario":      (1_000,  80_000),
        "CD_intangible":      (3_000, 150_000),
    }
    lo, hi = rangos.get(componente, (1_000, 100_000))
    return round(float(rng.uniform(lo, hi)), 2)


# ══════════════════════════════════════════════════════════════════════════════
#  CONSTRUCTORES DE HOJAS
# ══════════════════════════════════════════════════════════════════════════════

def _build_costo_directo(
    seed: int,
    n_por_comp: int,
    n_flujos: int,
    mezcla: bool,
    inicio: pd.Timestamp,
    horizonte: int,
) -> pd.DataFrame:
    rng = _rng(seed)
    r = random.Random(seed)
    filas: List[dict] = []
    item_global = 1

    componentes = list(_PARTIDAS_CD.keys())

    for comp in componentes:
        partidas_pool = _PARTIDAS_CD[comp][:]
        r.shuffle(partidas_pool)
        n = min(n_por_comp, len(partidas_pool))

        for j in range(n):
            nombre = partidas_pool[j]
            moneda = _moneda_aleatoria(mezcla, rng)
            precio = _precio_cd(comp, rng)
            cantidad = float(int(rng.integers(1, 20)))
            marca = r.choice(_MARCAS)
            proveedor = r.choice(_PROVEEDORES_CD)
            um = r.choice(_UM)
            margen = round(float(rng.uniform(0.05, 0.25)), 3)
            estado = r.choice(_ESTADOS_COTI)

            fila: dict[str, Any] = {
                "componente":              comp,
                "item":                    item_global,
                "partida_etiqueta":        f"{comp[:2].upper()}-{item_global:03d}",
                "partida_titulo1":         "Componente Principal",
                "partida_titulo2":         comp.replace("_", " ").title(),
                "partida_titulo3":         f"Sub-grupo {j // 3 + 1}",
                "partida_nombre":          nombre,
                "partida_descripcion":     f"Suministro e instalación de {nombre.lower()}",
                "partida_insumo":          f"INS-{item_global:04d}",
                "partida_insumo_descripcion": f"Insumo principal para {nombre.lower()}",
                "partida_um":              um,
                "partida_cantidad":        cantidad,
                "partida_margen":          margen,
                "partida_clave":           f"CL-{comp[:3].upper()}-{j+1:02d}",
                "coti1_marca":             marca,
                "coti1_modelo":            f"MOD-{r.randint(100, 9999)}",
                "coti1_descripcion":       f"{marca} para {nombre}",
                "coti1_proveedor":         proveedor,
                "coti1_numerocoti":        f"COT-{r.randint(10000, 99999)}",
                "coti1_link":              f"https://proveedor.pe/cot/{r.randint(1000,9999)}",
                "coti1_estado":            estado,
                "coti1_moneda":            moneda,
                "coti1_precio":            precio,
                # hitos
                "hito_oc_inicio":  _fecha_aleatoria(inicio, horizonte, 0, 30, rng),
                "hito_oc_fin":     _fecha_aleatoria(inicio, horizonte, 30, 60, rng),
                "hito_eta_inicio": _fecha_aleatoria(inicio, horizonte, 60, 90, rng),
                "hito_eta_fin":    _fecha_aleatoria(inicio, horizonte, 90, 120, rng),
                "hito_liq_inicio": _fecha_aleatoria(inicio, horizonte, 120, 150, rng),
                "hito_liq_fin":    _fecha_aleatoria(inicio, horizonte, 150, 180, rng),
                "hito_pago_inicio":_fecha_aleatoria(inicio, horizonte, 30, 90, rng),
                "hito_pago_fin":   _fecha_aleatoria(inicio, horizonte, 90, 180, rng),
                # flow
                "flow_egreso_n": n_flujos,
            }

            total = precio * cantidad
            # Pagos distribuidos con variación
            porcentajes = _distribuir_porcentajes(n_flujos, rng)
            base_offset = int(rng.integers(15, 45))
            for k in range(1, n_flujos + 1):
                idx = f"{k:02d}"
                fecha_pago = _fecha_aleatoria(
                    inicio, horizonte,
                    base_offset + (k - 1) * 30,
                    base_offset + k * 50,
                    rng,
                )
                fila[f"flow_egreso_{idx}_fecha"] = fecha_pago
                # 50% usa monto directo, 50% porcentaje
                if rng.random() < 0.5:
                    fila[f"flow_egreso_{idx}_monto"] = round(total * porcentajes[k-1], 2)
                    fila[f"flow_egreso_{idx}_perc"]  = np.nan
                else:
                    fila[f"flow_egreso_{idx}_monto"] = np.nan
                    fila[f"flow_egreso_{idx}_perc"]  = round(porcentajes[k-1], 4)

            filas.append(fila)
            item_global += 1

    return pd.DataFrame(filas)


def _build_costo_indirecto(
    seed: int,
    n_items: int,
    n_flujos: int,
    mezcla: bool,
    inicio: pd.Timestamp,
    horizonte: int,
) -> pd.DataFrame:
    rng = _rng(seed + 100)
    r = random.Random(seed + 100)
    filas: List[dict] = []
    partidas_pool = _PARTIDAS_CI["CI_gastos_generales"][:]
    r.shuffle(partidas_pool)
    n = min(n_items, len(partidas_pool))

    for j in range(n):
        nombre = partidas_pool[j]
        moneda = _moneda_aleatoria(mezcla, rng)
        precio = round(float(rng.uniform(2_000, 80_000)), 2)
        cantidad = float(int(rng.integers(1, 12)))

        fila: dict[str, Any] = {
            "componente":           "CI_gastos_generales",
            "item":                 j + 1,
            "partida_etiqueta":     f"CI-{j+1:03d}",
            "partida_titulo1":      "Costos Indirectos",
            "partida_titulo2":      "Gastos Generales",
            "partida_titulo3":      f"Rubro {j // 4 + 1}",
            "partida_nombre":       nombre,
            "partida_descripcion":  f"Gasto: {nombre.lower()}",
            "partida_um":           r.choice(_UM),
            "partida_cantidad":     cantidad,
            "partida_clave":        f"CL-CI-{j+1:02d}",
            "moneda":               moneda,
            "precio":               precio,
            "hito_eta_inicio": _fecha_aleatoria(inicio, horizonte, 0, 30, rng),
            "hito_eta_fin":    _fecha_aleatoria(inicio, horizonte, 30, 90, rng),
            "hito_liq_inicio": _fecha_aleatoria(inicio, horizonte, 60, 120, rng),
            "hito_liq_fin":    _fecha_aleatoria(inicio, horizonte, 90, 150, rng),
            "hito_pago_inicio":_fecha_aleatoria(inicio, horizonte, 30, 60, rng),
            "hito_pago_fin":   _fecha_aleatoria(inicio, horizonte, 60, 120, rng),
            "flow_egreso_n": n_flujos,
        }

        total = precio * cantidad
        porcentajes = _distribuir_porcentajes(n_flujos, rng)
        base_offset = int(rng.integers(10, 40))
        for k in range(1, n_flujos + 1):
            idx = f"{k:02d}"
            fecha_pago = _fecha_aleatoria(
                inicio, horizonte,
                base_offset + (k - 1) * 35,
                base_offset + k * 55,
                rng,
            )
            fila[f"flow_egreso_{idx}_fecha"] = fecha_pago
            if rng.random() < 0.5:
                fila[f"flow_egreso_{idx}_monto"] = round(total * porcentajes[k-1], 2)
                fila[f"flow_egreso_{idx}_perc"]  = np.nan
            else:
                fila[f"flow_egreso_{idx}_monto"] = np.nan
                fila[f"flow_egreso_{idx}_perc"]  = round(porcentajes[k-1], 4)

        filas.append(fila)

    return pd.DataFrame(filas)


def _build_ingreso(
    seed: int,
    n_items: int,
    n_flujos: int,
    inicio: pd.Timestamp,
    horizonte: int,
) -> pd.DataFrame:
    rng = _rng(seed + 200)
    r = random.Random(seed + 200)
    filas: List[dict] = []
    partidas_pool = _PARTIDAS_ING[:]
    r.shuffle(partidas_pool)
    n = min(n_items, len(partidas_pool))

    for j in range(n):
        nombre = partidas_pool[j]
        monto_total = round(float(rng.uniform(50_000, 1_500_000)), 2)

        fila: dict[str, Any] = {
            "componente":        "INGRESO_valorizaciones",
            "item":              j + 1,
            "partida_etiqueta":  f"ING-{j+1:03d}",
            "partida_nombre":    nombre,
            "partida_descripcion": f"Cobro por concepto: {nombre.lower()}",
            "moneda":            "PEN",
            "monto_total":       monto_total,
            "hito_oc_inicio":  _fecha_aleatoria(inicio, horizonte, 0, 20, rng),
            "hito_oc_fin":     _fecha_aleatoria(inicio, horizonte, 20, 50, rng),
            "hito_eta_inicio": _fecha_aleatoria(inicio, horizonte, 50, 80, rng),
            "hito_eta_fin":    _fecha_aleatoria(inicio, horizonte, 80, 110, rng),
            "hito_liq_inicio": _fecha_aleatoria(inicio, horizonte, 100, 140, rng),
            "hito_liq_fin":    _fecha_aleatoria(inicio, horizonte, 130, 170, rng),
            "hito_pago_inicio":_fecha_aleatoria(inicio, horizonte, 30, 80, rng),
            "hito_pago_fin":   _fecha_aleatoria(inicio, horizonte, 80, 160, rng),
            "flow_ingreso_n": n_flujos,
        }

        porcentajes = _distribuir_porcentajes(n_flujos, rng)
        base_offset = int(rng.integers(20, 60))
        for k in range(1, n_flujos + 1):
            idx = f"{k:02d}"
            fecha_cobro = _fecha_aleatoria(
                inicio, horizonte,
                base_offset + (k - 1) * 40,
                base_offset + k * 60,
                rng,
            )
            fila[f"flow_ingreso_{idx}_fecha"] = fecha_cobro
            # Ingresos prefieren porcentaje
            if rng.random() < 0.6:
                fila[f"flow_ingreso_{idx}_monto"] = np.nan
                fila[f"flow_ingreso_{idx}_perc"]  = round(porcentajes[k-1], 4)
            else:
                fila[f"flow_ingreso_{idx}_monto"] = round(monto_total * porcentajes[k-1], 2)
                fila[f"flow_ingreso_{idx}_perc"]  = np.nan

        filas.append(fila)

    return pd.DataFrame(filas)


def _distribuir_porcentajes(n: int, rng: np.random.Generator) -> List[float]:
    """Genera n porcentajes que suman 1.0, con cierta aleatoriedad."""
    raw = rng.dirichlet(np.ones(n) * 2.0)   # distribución Dirichlet → suma=1
    return [round(float(v), 4) for v in raw]


# ══════════════════════════════════════════════════════════════════════════════
#  FUNCIÓN PÚBLICA
# ══════════════════════════════════════════════════════════════════════════════

def generar_datos_demo(
    seed: int = 42,
    n_items_cd_por_comp: int = 6,
    n_items_ci: int = 8,
    n_items_ing: int = 8,
    n_flujos_eg: int = 3,
    n_flujos_ig: int = 3,
    mezcla_monedas: bool = True,
    fecha_inicio_str: str = "2026-05-01",
    horizonte_meses: int = 18,
) -> BytesIO:
    """Genera un Excel BytesIO con datos de demostración ricos.

    Returns
    -------
    BytesIO
        Buffer listo para pasar a ``loader.cargar_excel``.
    """
    inicio = pd.Timestamp(fecha_inicio_str)

    df_cd  = _build_costo_directo(seed, n_items_cd_por_comp, n_flujos_eg,
                                   mezcla_monedas, inicio, horizonte_meses)
    df_ci  = _build_costo_indirecto(seed, n_items_ci, n_flujos_eg,
                                     mezcla_monedas, inicio, horizonte_meses)
    df_ing = _build_ingreso(seed, n_items_ing, n_flujos_ig,
                             inicio, horizonte_meses)

    buf = BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl", date_format="YYYY-MM-DD",
                        datetime_format="YYYY-MM-DD") as writer:
        df_cd.to_excel(writer,  sheet_name="COSTO_DIRECTO",   index=False)
        df_ci.to_excel(writer,  sheet_name="COSTO_INDIRECTO", index=False)
        df_ing.to_excel(writer, sheet_name="INGRESO",         index=False)

    buf.seek(0)
    return buf


# ── Resumen estadístico para mostrar en la sidebar ───────────────────────────

def resumen_demo(
    seed: int = 42,
    n_items_cd_por_comp: int = 6,
    n_items_ci: int = 8,
    n_items_ing: int = 8,
) -> Dict[str, int]:
    return {
        "CD ítems": n_items_cd_por_comp * 4,
        "CI ítems": n_items_ci,
        "ING ítems": n_items_ing,
        "Componentes CD": 4,
        "Componentes CI": 1,
        "Componentes ING": 1,
        "Semilla": seed,
    }
