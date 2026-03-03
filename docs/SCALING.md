# Guía de Escalamiento — v6_prerev

Esta guía describe **cómo extender el sistema** para nuevos casos de uso.  
Para entender la arquitectura interna, ver [ARCHITECTURE.md](ARCHITECTURE.md).  
Para instrucciones de uso diario, ver [README.md](../README.md).

---

## 1. Agregar un nuevo componente estándar

Los componentes estándar están declarados en `config.py`. Hay tres catálogos:

```python
COMPONENTES_CD      = {"CD_obras_civiles": "Obras Civiles", ...}
COMPONENTES_CI      = {"CI_gastos_generales": "Gastos Generales", ...}
COMPONENTES_INGRESO = {"INGRESO_valorizaciones": "Valorizaciones", ...}
```

**Pasos:**

1. Editar `config.py` y agregar la clave en el catálogo correspondiente:

```python
# Ejemplo: nuevo componente de Costo Directo
COMPONENTES_CD["CD_mobiliario"] = "Mobiliario y Equipamiento de Oficina"
```

2. Si el Excel histórico usa nombres alternativos (alias), registrarlos en `NORM_COMPONENTES`:

```python
NORM_COMPONENTES["Mobiliario"] = "CD_mobiliario"
NORM_COMPONENTES["MOB"]        = "CD_mobiliario"
```

3. Agregar el color correspondiente en `COLORES` para que los gráficos lo distingan:

```python
COLORES["CD_mobiliario"] = "#E76F51"
```

No se requieren cambios en loader, calculator ni exporter. Todo el pipeline lee
`COMPONENTES_*` dinámicamente.

---

## 2. Agregar componentes en tiempo de ejecución (sin editar config.py)

`Parametros` tiene el campo `componentes_extra` para proyectos que requieren
componentes únicos no estándar:

```python
params = Parametros(
    componentes_extra={
        "CD_prototipo": "Prototipado Rápido",
        "CI_auditorias": "Auditorías Externas",
    }
)
```

En `app.py`, el usuario puede agregar componentes extra desde el sidebar
(sección "Parámetros avanzados →  Componentes extra").  
En `main.py`, se pasan via `--extra CLAVE=Descripcion`.

---

## 3. Extender el número de cuotas por ítem

**No requiere ningún cambio de código.** El loader descubre automáticamente
cuántas columnas `flow_*_XX_fecha` existen en el Excel mediante regex y ajusta
`DatosCargados.n_flow_egreso_cd`, `n_flow_egreso_ci` y `n_flow_ingreso`.

Para habilitar, por ejemplo, 8 cuotas de pago:

1. En la plantilla (`template_generator.py`) ajustar el parámetro `n_flujos`:

```python
generar_plantilla(params, n_flujos_eg=8, n_flujos_ig=8)
```

2. Llenar las columnas `flow_egreso_05_fecha` … `flow_egreso_08_fecha` en el Excel.

El sistema procesa automáticamente todos los flujos encontrados.

---

## 4. Agregar una nueva moneda

1. En `config.py`, agregar la moneda a `MONEDAS_VALIDAS`:

```python
MONEDAS_VALIDAS = ["PEN", "USD", "EUR", "GBP"]   # GBP añadida
```

2. En `config.py` o en `Parametros.tipo_cambio`, agregar el tipo de cambio:

```python
tipo_cambio = {"USD_PEN": 3.70, "EUR_PEN": 4.05, "GBP_PEN": 4.70}
```

3. En `calculator.py`, función `_expandir()`, agregar la rama de conversión:

```python
elif moneda == "GBP":
    tc = params.tipo_cambio.get("GBP_PEN", 4.70)
    monto_pen = monto * tc
    monto_usd = monto_pen / params.tipo_cambio.get("USD_PEN", 3.70)
```

4. En `template_generator.py`, agregar `"GBP"` a la validación de lista de monedas.

---

## 5. Agregar columnas de cotización adicionales

El sistema soporta `coti1_*` de fábrica. Para agregar `coti2_*` (segunda cotización):

1. En `config.py`, extender `COLS_CD_BASE`:

```python
COLS_CD_BASE += [
    "coti2_proveedor", "coti2_precio", "coti2_moneda", "coti2_estado",
]
```

2. En `calculator.py`, función `_total_linea_cd()`, agregar lógica para seleccionar
   la cotización activa (ej: la de menor precio, o la marcada como "APROBADA"):

```python
# Selección de cotización mínima entre coti1 y coti2
precios = [row.get("coti1_precio"), row.get("coti2_precio")]
precio  = min(p for p in precios if pd.notna(p))
```

3. La plantilla se actualiza automáticamente al correr `generar_plantilla()`.

---

## 6. Agregar un nuevo gráfico

1. En `charts.py`, crear la función privada `_fig_nuevo(df_mov, flujo_mensual, params, moneda)`:

```python
def _fig_nuevo(df_mov, flujo_mensual, params, moneda):
    fig = go.Figure()
    # … lógica Plotly …
    fig.update_layout(title="Mi nuevo gráfico", template="plotly_white")
    return fig
```

2. En `generar_graficos_avanzados()`, agregar la clave al dict de retorno:

```python
figs["nuevo"] = _fig_nuevo(df_mov, flujo_mensual, params, moneda_display)
```

3. En `app.py`, agregar el tab y renderizar:

```python
tab_nuevo, = st.tabs(["Mi Gráfico"])  # añadir al bloque de tabs
with tab_nuevo:
    st.plotly_chart(figs["nuevo"], use_container_width=True)
```

4. En `test_pipeline.py`, verificar que la clave existe en el dict devuelto:

```python
assert "nuevo" in figs, "Falta gráfico nuevo"
```

---

## 7. Agregar una nueva hoja al Excel de resultados

1. En `exporter.py`, crear la función `_hoja_nueva(ws, resultados, params)`:

```python
def _hoja_nueva(ws, resultados, params):
    # ws es un openpyxl.Worksheet ya creado
    ws.title = "Mi hoja"
    ws.append(["Columna A", "Columna B"])
    for row in resultados["movimientos"].itertuples():
        ws.append([row.fecha, row.monto_pen])
    _aplicar_estilo_header(ws)
```

2. En `exportar_excel()`, crear la hoja y llamar la función:

```python
wb = load_workbook(output_path)   # o Workbook() si es nueva
ws = wb.create_sheet("Mi hoja")
_hoja_nueva(ws, resultados, params)
wb.save(output_path)
```

3. Si se quiere disponible para descarga en Streamlit, asegurarse de que
   `exportar_excel()` escriba en `BytesIO` y que la hoja quede antes de `wb.save()`.

---

## 8. Soporte multi-proyecto

El sistema es stateless (no guarda sesión entre llamadas). Para procesar varios
proyectos en lote:

```python
from pathlib import Path
from loader import cargar_excel
from calculator import procesar_flujo_caja
from exporter import exportar_excel
from config import Parametros

proyectos = [
    ("inputs/proyecto_a.xlsx", "PI-001", "Proyecto A"),
    ("inputs/proyecto_b.xlsx", "PI-002", "Proyecto B"),
]

for ruta, codigo, nombre in proyectos:
    params = Parametros(codigo_proyecto=codigo, nombre_proyecto=nombre)
    datos  = cargar_excel(ruta, params)
    if datos.validacion.es_valido:
        res = procesar_flujo_caja(datos, params)
        exportar_excel(res, params, salida=f"output/{codigo}.xlsx")
```

Para dashboards multi-proyecto en Streamlit, usar `st.session_state` con un
dict `{codigo: resultados}` y un selector de proyecto en el sidebar.

---

## 9. Despliegue en producción

### Streamlit Community Cloud

1. Crear repositorio en GitHub (excluir `output/`, `.venv/`, `inputs/*.xlsx` con `.gitignore`).
2. En [share.streamlit.io](https://share.streamlit.io), conectar el repo y apuntar a `app.py`.
3. Agregar `requirements.txt` actualizado con versiones fijas.
4. Para datos sensibles, usar `st.secrets` en lugar de archivos Excel en el repo.

### Docker

```dockerfile
FROM python:3.12-slim

WORKDIR /app
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt

COPY . .
EXPOSE 8501
CMD ["streamlit", "run", "app.py", "--server.port=8501", "--server.address=0.0.0.0"]
```

```bash
docker build -t pi-cashflow .
docker run -p 8501:8501 pi-cashflow
```

### Reverse proxy (nginx)

```nginx
location / {
    proxy_pass         http://localhost:8501;
    proxy_http_version 1.1;
    proxy_set_header   Upgrade $http_upgrade;
    proxy_set_header   Connection "upgrade";
    proxy_set_header   Host $host;
}
```

Streamlit requiere WebSocket para actualizaciones en tiempo real — asegurarse
de que el proxy los soporte.

---

## 10. Optimización de rendimiento

| Escenario                          | Acción recomendada                                                   |
|------------------------------------|----------------------------------------------------------------------|
| Excel con > 500 ítems              | Activar paginación en `st.dataframe` con `use_container_width=True`  |
| > 5,000 movimientos                | Limitar `exportar_excel` hoja E_Movimientos con `.head(5000)`        |
| Múltiples usuarios simultáneos     | Usar `@st.cache_data` en `cargar_excel` y `procesar_flujo_caja`      |
| Generación de gráficos lenta       | Mover `generar_graficos_avanzados` a un hilo separado con `threading`|
| Archivo Excel muy grande (> 5 MB)  | Pre-procesar offline con CLI (`main.py`) y subir solo el resultado   |

**Uso de caché en Streamlit:**

```python
@st.cache_data(show_spinner="Cargando datos…")
def cargar_cached(buf_bytes, params_hash):
    buf = BytesIO(buf_bytes)
    return cargar_excel(buf, params)

# Invocar con hash del buffer para detect cambios
datos = cargar_cached(uploaded.getvalue(), hash(str(params)))
```

---

## 11. Testing al escalar

Al agregar funcionalidades, extender `test_pipeline.py` con nuevos bloques:

```python
print("\n[9] Mi nueva funcionalidad …")
# setup
resultado = nueva_funcion(datos, params)
assert condicion_esperada, "Descripción del error"
print("  ✅ OK")
```

Mantener siempre `caso_cusco.xlsx` como caso de referencia en la prueba [2] — es
el único archivo real garantizado en el repositorio.
