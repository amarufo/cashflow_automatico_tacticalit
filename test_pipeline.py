"""Test completo del pipeline v6_prerev."""
import sys
from io import BytesIO
from pathlib import Path

# Asegurar que estamos en el directorio correcto
sys.path.insert(0, str(Path(__file__).parent))

from config import Parametros, COMPONENTES_CD, COLORES
from loader import cargar_excel, DatosCargados, ResultadoValidacion
from calculator import procesar_flujo_caja
from exporter import exportar_excel
from template_generator import generar_plantilla
from charts import generar_graficos


def test_pipeline():
    print("1. Importaciones OK")

    # Test: pipeline completo
    params = Parametros()
    datos = cargar_excel("ejemplo_datos_corregido.xlsx", params)
    assert datos.validacion.es_valido, datos.validacion.resumen()
    print("2. Carga y validación OK")

    res = procesar_flujo_caja(datos, params)
    n_mov = len(res["movimientos"])
    assert n_mov > 0
    assert not res["flujo_mensual"].empty
    assert not res["flujo_mensual_horizontal"].empty
    assert not res["pivot_egresos_componente"].empty
    assert not res["pivot_ingresos_componente"].empty
    print(f"3. Procesamiento OK (movimientos={n_mov})")

    cols_h = list(res["flujo_mensual_horizontal"].columns)
    print(f"   Flujo horizontal cols: {cols_h}")
    print(f"   Pivot egresos shape: {res['pivot_egresos_componente'].shape}")

    # Test: exportar a BytesIO
    buf = BytesIO()
    exportar_excel(res, params, destino=buf)
    assert buf.tell() > 0
    print(f"4. Exportación Excel OK ({buf.tell()} bytes)")

    # Test: generar plantilla a BytesIO
    buf2 = BytesIO()
    generar_plantilla(destino=buf2, params=params)
    assert buf2.tell() > 0
    print(f"5. Generación plantilla OK ({buf2.tell()} bytes)")

    # Test: gráficos
    figs = generar_graficos(res, params)
    print(f"6. Gráficos generados: {list(figs.keys())}")

    # Test: archivo original (con inconsistencias)
    datos_orig = cargar_excel("ejemplo_datos.xlsx", params)
    assert datos_orig.validacion.es_valido
    res_orig = procesar_flujo_caja(datos_orig, params)
    assert len(res_orig["movimientos"]) == n_mov
    print("7. Tolerancia de archivo original OK")

    # Test: flujo horizontal tiene disposición correcta
    fh = res["flujo_mensual_horizontal"]
    assert "Concepto" in fh.columns
    assert "TOTAL" in fh.columns
    mes_cols = [c for c in fh.columns if c not in ("Concepto", "TOTAL")]
    assert len(mes_cols) > 0
    assert all("-" in str(c) for c in mes_cols)  # formato Mon-YYYY
    print(f"8. Layout horizontal verificado ({len(mes_cols)} meses)")

    print("\n=== TODAS LAS PRUEBAS PASARON ===")


if __name__ == "__main__":
    test_pipeline()
