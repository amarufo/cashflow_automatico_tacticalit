"""
Test de integración completo – v6_prerev
========================================
Ejecutar desde la raíz del proyecto:
    python test_pipeline.py

Caso principal : inputs/caso_cusco.xlsx  (archivo real de producción)
Caso ejemplo   : ejemplo_datos_corregido.xlsx (fixture mínimo de referencia)
Caso generador : datos sintéticos via data_generator (100 % cobertura)
"""

import sys
from io import BytesIO
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent))

from config import Parametros
from loader import cargar_excel
from calculator import procesar_flujo_caja
from exporter import exportar_excel
from template_generator import generar_plantilla
from charts import generar_graficos, generar_graficos_avanzados, aplicar_filtros
from data_generator import generar_datos_demo


# ─────────────────────────────────────────────────────────────────────────────
#  Helpers
# ─────────────────────────────────────────────────────────────────────────────

def _run_full(archivo: str, params: Parametros, tag: str) -> dict:
    """Carga → procesa → exporta. Imprime resumen. Devuelve resultados."""
    datos = cargar_excel(archivo, params)
    assert datos.validacion.es_valido, \
        f"[{tag}] Validación falló:\n{datos.validacion.resumen()}"

    res = procesar_flujo_caja(datos, params)
    mov = res["movimientos"]
    flu = res["flujo_mensual"]

    assert len(mov) > 0,             f"[{tag}] Sin movimientos"
    assert not flu.empty,            f"[{tag}] Flujo mensual vacío"
    assert not res["flujo_mensual_horizontal"].empty
    assert not res["pivot_egresos_componente"].empty

    fh = res["flujo_mensual_horizontal"]
    assert "Concepto" in fh.columns and "TOTAL" in fh.columns
    mes_cols = [c for c in fh.columns if c not in ("Concepto", "TOTAL")]
    assert len(mes_cols) > 0 and all("-" in str(c) for c in mes_cols)

    buf = BytesIO()
    exportar_excel(res, params, destino=buf)
    assert buf.tell() > 0

    print(f"  ✅ [{tag}]  mov={len(mov)}  meses={len(flu)}"
          f"  xlsx={buf.tell():,} bytes")
    return res


# ─────────────────────────────────────────────────────────────────────────────
#  Suite de pruebas
# ─────────────────────────────────────────────────────────────────────────────

def test_pipeline():
    separador = "─" * 55
    print(separador)
    print("  v6_prerev – Test de integración")
    print(separador)

    # 1. Importaciones
    print("\n[1] Importaciones … OK")

    # 2. Caso Cusco (archivo real de producción)
    print("\n[2] Caso real: inputs/caso_cusco.xlsx")
    params_cusco = Parametros(
        nombre_proyecto="Caso Cusco",
        codigo_proyecto="PI-CUSCO",
    )
    res_cusco = _run_full("inputs/caso_cusco.xlsx", params_cusco, "CUSCO")

    # 3. Fixture mínimo de referencia
    print("\n[3] Fixture mínimo: ejemplo_datos_corregido.xlsx")
    params_base = Parametros()
    res_base = _run_full("ejemplo_datos_corregido.xlsx", params_base, "EJEMPLO")

    # 4. Datos sintéticos del generador
    print("\n[4] Datos sintéticos (data_generator)")
    buf_demo = generar_datos_demo(
        seed=99, n_items_cd_por_comp=4, n_items_ci=5,
        n_items_ing=5, n_flujos_eg=3, n_flujos_ig=3,
        mezcla_monedas=True,
    )
    params_demo = Parametros(nombre_proyecto="Demo Sintético")
    res_demo = _run_full(buf_demo, params_demo, "DEMO")

    # 5. Plantilla Excel
    print("\n[5] Generación de plantilla …")
    buf_tmpl = BytesIO()
    generar_plantilla(destino=buf_tmpl, params=params_base)
    assert buf_tmpl.tell() > 0
    print(f"  ✅ Plantilla OK  ({buf_tmpl.tell():,} bytes)")

    # 6. Gráficos básicos (API de compatibilidad)
    print("\n[6] Gráficos interactivos básicos …")
    figs = generar_graficos(res_cusco, params_cusco)
    assert len(figs) >= 2
    print(f"  ✅ {list(figs.keys())}")

    # 7. Gráficos avanzados con filtros
    print("\n[7] Gráficos avanzados + filtros …")
    comps = res_cusco["movimientos"]["componente"].unique().tolist()
    figs_av = generar_graficos_avanzados(
        res_cusco, params_cusco,
        filtros={"componentes": comps, "tipos": ["EGRESO", "INGRESO"]},
        moneda_display="PEN",
        top_n_items=10,
    )
    assert set(figs_av.keys()) >= {
        "flujo_mensual", "waterfall", "egresos_componente",
        "treemap", "pie", "heatmap", "lineas_acum",
        "gantt", "top_items", "area_comparativa", "sunburst",
    }
    print(f"  ✅ {len(figs_av)} gráficos avanzados OK")

    # 8. aplicar_filtros
    print("\n[8] Filtros en movimientos …")
    res_f = aplicar_filtros(res_cusco, {"tipos": ["EGRESO"]})
    tipos = res_f["movimientos"]["tipo"].unique().tolist() if not res_f["movimientos"].empty else []
    assert tipos == ["EGRESO"] or tipos == []
    print(f"  ✅ Filtro EGRESO → {len(res_f['movimientos'])} movimientos")

    print(f"\n{separador}")
    print("  TODAS LAS PRUEBAS PASARON ✅")
    print(separador)


if __name__ == "__main__":
    test_pipeline()
