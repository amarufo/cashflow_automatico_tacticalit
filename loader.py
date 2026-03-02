"""
v6_prerev ── Carga y validación de datos Excel
===============================================
Lee las 3 hojas (COSTO_DIRECTO, COSTO_INDIRECTO, INGRESO),
detecta dinámicamente columnas de flujo, normaliza componentes
y devuelve un contenedor con los DataFrames y un reporte de validación.
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from io import BytesIO
from pathlib import Path
from typing import List, Optional, Union

import numpy as np
import pandas as pd

from config import (
    COLS_CD_REQUERIDAS,
    COLS_CI_REQUERIDAS,
    COLS_ING_REQUERIDAS,
    COMPONENTES_CD,
    COMPONENTES_CI,
    COMPONENTES_INGRESO,
    HOJAS_ENTRADA,
    MONEDAS_VALIDAS,
    NORM_COMPONENTES,
    Parametros,
)

# ╔══════════════════════════════════════════════════════════════════════════╗
# ║  CLASES DE RESULTADO                                                    ║
# ╚══════════════════════════════════════════════════════════════════════════╝


@dataclass
class ResultadoValidacion:
    """Acumula errores y advertencias encontrados durante la carga."""

    errores: List[str] = field(default_factory=list)
    advertencias: List[str] = field(default_factory=list)

    @property
    def es_valido(self) -> bool:
        return len(self.errores) == 0

    def resumen(self) -> str:
        lineas: List[str] = []
        if self.errores:
            lineas.append(f"❌ {len(self.errores)} error(es):")
            lineas += [f"   • {e}" for e in self.errores]
        if self.advertencias:
            lineas.append(f"⚠️ {len(self.advertencias)} advertencia(s):")
            lineas += [f"   • {a}" for a in self.advertencias]
        if not self.errores and not self.advertencias:
            lineas.append("✅ Datos válidos – sin observaciones.")
        return "\n".join(lineas)


@dataclass
class DatosCargados:
    """Contenedor inmutable de los DataFrames cargados de las 3 hojas."""

    costo_directo: pd.DataFrame
    costo_indirecto: pd.DataFrame
    ingreso: pd.DataFrame
    validacion: ResultadoValidacion
    n_flow_egreso_cd: int = 0
    n_flow_egreso_ci: int = 0
    n_flow_ingreso: int = 0


# ╔══════════════════════════════════════════════════════════════════════════╗
# ║  FUNCIONES INTERNAS                                                     ║
# ╚══════════════════════════════════════════════════════════════════════════╝

_PAT_FLOW = re.compile(r"^(.+?)_(\d+)_fecha$")


def _detectar_n_flow(df: pd.DataFrame, prefijo: str) -> int:
    """Detecta cuántas columnas de flujo existen (basándose en *_XX_fecha*)."""
    indices: List[int] = []
    for col in df.columns:
        m = _PAT_FLOW.match(col)
        if m and m.group(1) == prefijo:
            indices.append(int(m.group(2)))
    return max(indices) if indices else 0


def _normalizar_componentes(df: pd.DataFrame) -> pd.DataFrame:
    """Normaliza nombres de componentes según el mapa NORM_COMPONENTES."""
    if "componente" in df.columns:
        df["componente"] = df["componente"].map(
            lambda v: NORM_COMPONENTES.get(v, v) if isinstance(v, str) else v
        )
    return df


def _convertir_fechas(df: pd.DataFrame, prefijo: str, n_flow: int) -> None:
    """Convierte columnas de fecha de flujo a datetime (in-place)."""
    for i in range(1, n_flow + 1):
        col = f"{prefijo}_{i:02d}_fecha"
        if col in df.columns:
            df[col] = pd.to_datetime(df[col], errors="coerce")


def _convertir_hitos(df: pd.DataFrame) -> None:
    """Convierte columnas hito_*_inicio / hito_*_fin a datetime (in-place)."""
    for col in df.columns:
        if col.startswith("hito_") and ("inicio" in col or "fin" in col):
            df[col] = pd.to_datetime(df[col], errors="coerce")


# ── Validaciones ────────────────────────────────────────────────────────


def _validar_cols(df: pd.DataFrame, requeridas: List[str],
                  hoja: str, rv: ResultadoValidacion) -> bool:
    faltantes = [c for c in requeridas if c not in df.columns]
    if faltantes:
        rv.errores.append(
            f"[{hoja}] Columnas requeridas faltantes: {', '.join(faltantes)}"
        )
        return False
    return True


def _validar_flow_exclusivo(df: pd.DataFrame, hoja: str,
                            prefijo: str, n_flow: int,
                            rv: ResultadoValidacion) -> None:
    for i in range(1, n_flow + 1):
        idx = f"{i:02d}"
        cm = f"{prefijo}_{idx}_monto"
        cp = f"{prefijo}_{idx}_perc"
        if cm in df.columns and cp in df.columns:
            ambos = df[cm].notna() & df[cp].notna()
            filas = df.index[ambos].tolist()
            if filas:
                rv.errores.append(
                    f"[{hoja}] Flow {idx}: filas {filas[:5]}… tienen MONTO y "
                    f"PORCENTAJE simultáneamente. Solo uno es permitido."
                )


def _validar_cd(df: pd.DataFrame, params: Parametros,
                rv: ResultadoValidacion) -> None:
    comps_ok = set(params.todos_componentes.keys())
    if "componente" in df.columns:
        inv = df.loc[
            ~df["componente"].isin(comps_ok) & df["componente"].notna(),
            "componente",
        ].unique().tolist()
        if inv:
            rv.advertencias.append(
                f"[COSTO_DIRECTO] Componentes no reconocidos: {inv}"
            )
    if "coti1_precio" in df.columns:
        neg = (df["coti1_precio"].fillna(0) < 0).sum()
        if neg:
            rv.errores.append(f"[COSTO_DIRECTO] {neg} filas con precio negativo.")
    if "partida_cantidad" in df.columns:
        neg = (df["partida_cantidad"].fillna(0) < 0).sum()
        if neg:
            rv.errores.append(f"[COSTO_DIRECTO] {neg} filas con cantidad negativa.")
    if "coti1_moneda" in df.columns:
        inv = [m for m in df["coti1_moneda"].dropna().unique()
               if m not in MONEDAS_VALIDAS]
        if inv:
            rv.advertencias.append(
                f"[COSTO_DIRECTO] Monedas no reconocidas: {inv}"
            )


def _validar_ci(df: pd.DataFrame, _params: Parametros,
                rv: ResultadoValidacion) -> None:
    if "precio" in df.columns:
        neg = (df["precio"].fillna(0) < 0).sum()
        if neg:
            rv.errores.append(f"[COSTO_INDIRECTO] {neg} filas con precio negativo.")
    if "moneda" in df.columns:
        inv = [m for m in df["moneda"].dropna().unique()
               if m not in MONEDAS_VALIDAS]
        if inv:
            rv.advertencias.append(
                f"[COSTO_INDIRECTO] Monedas no reconocidas: {inv}"
            )


def _validar_ing(df: pd.DataFrame, n_flow: int,
                 rv: ResultadoValidacion) -> None:
    for i in range(1, n_flow + 1):
        idx = f"{i:02d}"
        cf = f"flow_ingreso_{idx}_fecha"
        cm = f"flow_ingreso_{idx}_monto"
        cp = f"flow_ingreso_{idx}_perc"
        if cf in df.columns:
            sin_fecha = df[cf].isna()
            tiene_dato = pd.Series(False, index=df.index)
            if cm in df.columns:
                tiene_dato = tiene_dato | df[cm].notna()
            if cp in df.columns:
                tiene_dato = tiene_dato | df[cp].notna()
            n = (sin_fecha & tiene_dato).sum()
            if n:
                rv.advertencias.append(
                    f"[INGRESO] Flow {idx}: {n} filas con monto/perc sin fecha."
                )
    # Verificar monto_total cuando hay porcentajes
    tiene_perc = False
    for i in range(1, n_flow + 1):
        cp = f"flow_ingreso_{i:02d}_perc"
        if cp in df.columns and df[cp].notna().any():
            tiene_perc = True
            break
    if tiene_perc and "monto_total" not in df.columns:
        rv.advertencias.append(
            "[INGRESO] Hay porcentajes pero no existe columna 'monto_total'. "
            "Los porcentajes no podrán resolverse a montos."
        )


# ╔══════════════════════════════════════════════════════════════════════════╗
# ║  MAPEO FLEXIBLE DE HOJAS                                                ║
# ╚══════════════════════════════════════════════════════════════════════════╝

_ALIAS = {
    "COSTO_DIRECTO":   ["COSTO_DIRECTO", "COSTOS_DIRECTO", "CD"],
    "COSTO_INDIRECTO": ["COSTO_INDIRECTO", "COSTOS_INDIRECTO", "CI", "COSTOS_INDIRECTOS"],
    "INGRESO":         ["INGRESO", "INGRESOS", "ING"],
}


def _mapear_hojas(hojas_existentes: List[str],
                  rv: ResultadoValidacion) -> dict[str, str]:
    mapa: dict[str, str] = {}
    for esperada, alias in _ALIAS.items():
        alias_upper = [a.upper() for a in alias]
        encontrada: Optional[str] = None
        for h in hojas_existentes:
            if h.upper() in alias_upper:
                encontrada = h
                break
        if encontrada is None:
            rv.errores.append(
                f"Hoja '{esperada}' no encontrada. "
                f"Hojas disponibles: {hojas_existentes}"
            )
        else:
            if encontrada != esperada:
                rv.advertencias.append(
                    f"Hoja '{encontrada}' mapeada a '{esperada}'."
                )
            mapa[esperada] = encontrada
    return mapa


# ╔══════════════════════════════════════════════════════════════════════════╗
# ║  FUNCIÓN PRINCIPAL DE CARGA                                              ║
# ╚══════════════════════════════════════════════════════════════════════════╝


def cargar_excel(fuente: Union[str, Path, BytesIO],
                 params: Parametros) -> DatosCargados:
    """Carga y valida un archivo Excel con las 3 hojas del proyecto.

    Parameters
    ----------
    fuente : str | Path | BytesIO
        Ruta al archivo .xlsx o un buffer en memoria (BytesIO).
    params : Parametros
        Parámetros del proyecto (componentes, monedas, etc.).

    Returns
    -------
    DatosCargados
        Contiene los DataFrames de cada hoja, conteos de columnas de flujo
        y el resultado de la validación.
    """
    rv = ResultadoValidacion()

    empty = DatosCargados(
        costo_directo=pd.DataFrame(),
        costo_indirecto=pd.DataFrame(),
        ingreso=pd.DataFrame(),
        validacion=rv,
    )

    # ── Abrir archivo ────────────────────────────────────────────────────
    if isinstance(fuente, BytesIO):
        fuente.seek(0)
        src = fuente
    else:
        ruta = Path(fuente)
        if not ruta.exists():
            rv.errores.append(f"Archivo no encontrado: {ruta}")
            return empty
        src = ruta

    try:
        xls = pd.ExcelFile(src)
    except Exception as exc:
        rv.errores.append(f"Error al abrir Excel: {exc}")
        return empty

    # ── Mapear hojas ─────────────────────────────────────────────────────
    hojas_str = [str(h) for h in xls.sheet_names]
    mapa = _mapear_hojas(hojas_str, rv)
    if not rv.es_valido:
        return empty

    # ── Leer DataFrames ──────────────────────────────────────────────────
    df_cd  = pd.read_excel(xls, sheet_name=mapa["COSTO_DIRECTO"])
    df_ci  = pd.read_excel(xls, sheet_name=mapa["COSTO_INDIRECTO"])
    df_ing = pd.read_excel(xls, sheet_name=mapa["INGRESO"])

    # ── Normalizar componentes ───────────────────────────────────────────
    df_cd  = _normalizar_componentes(df_cd)
    df_ci  = _normalizar_componentes(df_ci)
    df_ing = _normalizar_componentes(df_ing)

    # ── Detectar columnas de flujo ───────────────────────────────────────
    n_fc = _detectar_n_flow(df_cd,  "flow_egreso")
    n_fi = _detectar_n_flow(df_ci,  "flow_egreso")
    n_fg = _detectar_n_flow(df_ing, "flow_ingreso")

    # ── Validar columnas requeridas ──────────────────────────────────────
    _validar_cols(df_cd,  COLS_CD_REQUERIDAS,  "COSTO_DIRECTO",   rv)
    _validar_cols(df_ci,  COLS_CI_REQUERIDAS,  "COSTO_INDIRECTO", rv)
    _validar_cols(df_ing, COLS_ING_REQUERIDAS, "INGRESO",         rv)

    # ── Validar exclusividad monto / perc ────────────────────────────────
    _validar_flow_exclusivo(df_cd,  "COSTO_DIRECTO",   "flow_egreso",  n_fc, rv)
    _validar_flow_exclusivo(df_ci,  "COSTO_INDIRECTO", "flow_egreso",  n_fi, rv)
    _validar_flow_exclusivo(df_ing, "INGRESO",         "flow_ingreso", n_fg, rv)

    # ── Validaciones específicas por hoja ────────────────────────────────
    _validar_cd(df_cd, params, rv)
    _validar_ci(df_ci, params, rv)
    _validar_ing(df_ing, n_fg, rv)

    # ── Conversión de fechas ─────────────────────────────────────────────
    _convertir_fechas(df_cd,  "flow_egreso",  n_fc)
    _convertir_fechas(df_ci,  "flow_egreso",  n_fi)
    _convertir_fechas(df_ing, "flow_ingreso", n_fg)

    _convertir_hitos(df_cd)
    _convertir_hitos(df_ci)
    _convertir_hitos(df_ing)

    return DatosCargados(
        costo_directo=df_cd,
        costo_indirecto=df_ci,
        ingreso=df_ing,
        validacion=rv,
        n_flow_egreso_cd=n_fc,
        n_flow_egreso_ci=n_fi,
        n_flow_ingreso=n_fg,
    )
