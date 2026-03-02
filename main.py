"""
v6_prerev ── Punto de entrada CLI
==================================
Permite ejecutar el pipeline completo desde la terminal:

    python main.py --input ejemplo_datos.xlsx
    python main.py --generar-plantilla
    python main.py --fix-input ejemplo_datos.xlsx

Opciones:
    --input FILE        Archivo Excel de entrada
    --output FILE       Ruta de salida (default: output/<codigo>_flujo_caja.xlsx)
    --generar-plantilla Genera plantilla vacía en templates/
    --fix-input FILE    Lee un Excel, normaliza nombres y genera versión corregida
    --tc FLOAT          Tipo de cambio USD→PEN (default: 3.70)
    --horizonte INT     Horizonte en meses (default: 12)
    --nombre STR        Nombre del proyecto
    --codigo STR        Código del proyecto
"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

from config import DIR_OUTPUT, DIR_TEMPLATES, NORM_COMPONENTES, Parametros
from loader import cargar_excel
from calculator import procesar_flujo_caja
from exporter import exportar_excel
from template_generator import generar_plantilla


def _build_params(args) -> Parametros:
    return Parametros(
        nombre_proyecto=args.nombre,
        codigo_proyecto=args.codigo,
        fecha_inicio=args.fecha_inicio,
        horizonte_meses=args.horizonte,
        tipo_cambio={"USD_PEN": args.tc, "EUR_PEN": 4.05},
        margen_default=args.margen,
        max_flow_egreso=args.max_flow,
        max_flow_ingreso=args.max_flow,
    )


def _fix_input(ruta_in: Path, ruta_out: Path, params: Parametros):
    """Lee un Excel, normaliza y guarda una versión corregida."""
    import pandas as pd

    xls = pd.ExcelFile(ruta_in)
    hojas = xls.sheet_names

    # Mapeo de hojas
    hoja_map = {}
    rename_map = {
        "COSTOS_INDIRECTO": "COSTO_INDIRECTO",
        "COSTOS_INDIRECTOS": "COSTO_INDIRECTO",
    }
    for h in hojas:
        target = rename_map.get(h.upper(), h) if h.upper() in rename_map else h
        hoja_map[h] = target

    with pd.ExcelWriter(ruta_out, engine="openpyxl") as writer:
        for orig, nuevo in hoja_map.items():
            df = pd.read_excel(ruta_in, sheet_name=orig)

            # Normalizar componentes
            if "componente" in df.columns:
                df["componente"] = df["componente"].map(
                    lambda v: NORM_COMPONENTES.get(v, v) if isinstance(v, str) else v
                )

            # Agregar columnas faltantes para INGRESO
            if nuevo == "INGRESO":
                if "moneda" not in df.columns:
                    df.insert(
                        df.columns.get_loc("partida_descripcion") + 1
                        if "partida_descripcion" in df.columns else len(df.columns),
                        "moneda", "PEN",
                    )
                if "monto_total" not in df.columns:
                    # Calcular monto_total como suma de montos existentes
                    monto_cols = [c for c in df.columns if "monto" in c and "flow" in c]
                    if monto_cols:
                        df["monto_total"] = df[monto_cols].sum(axis=1)
                    else:
                        df["monto_total"] = 0

            # Limpiar hitos que sean texto en lugar de fechas
            for col in df.columns:
                if col.startswith("hito_"):
                    df[col] = pd.to_datetime(df[col], errors="coerce")

            df.to_excel(writer, sheet_name=nuevo, index=False)

    print(f"✅ Archivo corregido guardado en: {ruta_out}")


def main():
    parser = argparse.ArgumentParser(
        description="Flujo de Caja – Proyecto de Inversión v6",
    )
    parser.add_argument("--input", type=str, default=None,
                        help="Archivo Excel de entrada")
    parser.add_argument("--output", type=str, default=None,
                        help="Ruta de salida del Excel de resultados")
    parser.add_argument("--generar-plantilla", action="store_true",
                        help="Genera plantilla vacía")
    parser.add_argument("--fix-input", type=str, default=None,
                        help="Genera versión corregida del Excel de entrada")

    parser.add_argument("--tc", type=float, default=3.70,
                        help="TC USD→PEN")
    parser.add_argument("--horizonte", type=int, default=12)
    parser.add_argument("--nombre", type=str, default="Proyecto de Inversión Pública")
    parser.add_argument("--codigo", type=str, default="PI-001")
    parser.add_argument("--fecha-inicio", type=str, default="2026-05-01")
    parser.add_argument("--margen", type=float, default=0.15)
    parser.add_argument("--max-flow", type=int, default=4)

    args = parser.parse_args()
    params = _build_params(args)

    # ── Generar plantilla ────────────────────────────────────────────────
    if args.generar_plantilla:
        ruta = generar_plantilla(params=params)
        print(f"✅ Plantilla generada: {ruta}")
        return

    # ── Corregir input ───────────────────────────────────────────────────
    if args.fix_input:
        ruta_in = Path(args.fix_input)
        ruta_out = ruta_in.parent / f"{ruta_in.stem}_corregido{ruta_in.suffix}"
        _fix_input(ruta_in, ruta_out, params)
        return

    # ── Pipeline completo ────────────────────────────────────────────────
    if not args.input:
        print("Error: especifique --input o --generar-plantilla o --fix-input")
        sys.exit(1)

    ruta_input = Path(args.input)
    print(f"📂 Cargando datos de: {ruta_input}")

    datos = cargar_excel(ruta_input, params)
    print(datos.validacion.resumen())

    if not datos.validacion.es_valido:
        print("\n❌ No se puede procesar. Corrija los errores y reintente.")
        sys.exit(1)

    print("\n⚙️  Procesando flujo de caja…")
    resultados = procesar_flujo_caja(datos, params)

    mov = resultados["movimientos"]
    flujo = resultados["flujo_mensual"]
    print(f"   • Movimientos expandidos: {len(mov)}")
    print(f"   • Meses con actividad:    {len(flujo)}")

    if not flujo.empty:
        total_eg = flujo["egresos_pen"].sum()
        total_ig = flujo["ingresos_pen"].sum()
        print(f"   • Total egresos PEN:  {total_eg:,.2f}")
        print(f"   • Total ingresos PEN: {total_ig:,.2f}")
        print(f"   • Neto PEN:           {total_ig - total_eg:,.2f}")

    # Exportar
    ruta_out = Path(args.output) if args.output else None
    ruta_final = exportar_excel(resultados, params, destino=ruta_out)
    print(f"\n📁 Resultados exportados: {ruta_final}")


if __name__ == "__main__":
    main()
