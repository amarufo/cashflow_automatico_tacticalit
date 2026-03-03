# Flujo de Caja – Proyectos de Inversión Pública · v6

Sistema automático de análisis financiero para la proyección de flujos de caja en proyectos de inversión pública (PI).

## Estructura del proyecto

```text
v6_prerev/
│
├── app.py                      # Aplicación Streamlit (interfaz principal)
├── main.py                     # CLI: procesamiento desde línea de comandos
│
├── config.py                   # Parámetros, catálogos, colores, rutas
├── loader.py                   # Carga y validación de datos Excel
├── calculator.py               # Motor de cálculo del flujo de caja
├── exporter.py                 # Exportación de resultados a Excel formateado
├── template_generator.py       # Generador de plantilla Excel guía
├── charts.py                   # 12 gráficos interactivos con Plotly
├── data_generator.py           # Generador de datos de demostración
│
├── test_pipeline.py            # Tests de integración (3 escenarios)
├── requirements.txt            # Dependencias Python
│
├── inputs/
│   └── caso_cusco.xlsx         # Caso real de referencia (98 CD + 26 CI + 1 ING)
├── templates/                  # Plantillas generadas por la app
├── output/                     # Resultados Excel exportados
│   └── graficos/               # Gráficos exportados (PNG/HTML)
│
├── ejemplo_datos.xlsx          # Fixture mínimo de prueba
├── ejemplo_datos_corregido.xlsx# Fixture normalizado de prueba
│
└── docs/
    ├── ARCHITECTURE.md         # Cómo funciona: flujo de datos y módulos
    └── SCALING.md              # Guía de escalamiento y extensión
```

## Requisitos

| Paquete      | Versión mínima | Uso                     |
|--------------|----------------|-------------------------|
| `pandas`     | 2.0            | Procesamiento de datos  |
| `numpy`      | 1.24           | Cálculos numéricos      |
| `openpyxl`   | 3.1            | Lectura/escritura Excel |
| `xlsxwriter` | 3.1            | Formato Excel avanzado  |
| `streamlit`  | 1.30           | Interfaz web            |
| `plotly`     | 5.18           | Gráficos interactivos   |

Python ≥ 3.10 recomendado.

### Panel de configuración (sidebar)

| Campo                   | Por defecto                   | Descripción                     |
|-------------------------|-------------------------------|---------------------------------|
| Nombre del proyecto     | Proyecto de Inversión Pública | Aparece en titulares y reportes |
| Código del proyecto     | PI-001                        | Prefijo del archivo de salida   |
| Fecha de inicio         | 2026-05-01                    | Ancla del cronograma            |
| Horizonte (meses)       | 12                            | Rango de fechas del proyecto    |
| TC USD → PEN            | 3.70                          | Tipo de cambio para conversión  |
| TC EUR → PEN            | 4.05                          | Tipo de cambio para conversión  |
| Margen default          | 15 %                          | Si la partida no define margen  |
| Máx. flujos por egreso  | 4                             | Columnas de pago detectadas     |
| Máx. flujos por ingreso | 4                             | Columnas de cobro detectadas    |

## Formato del Excel de entrada

El archivo debe contener **3 hojas obligatorias** (se toleran nombres alternativos):

| Hoja esperada     | Alias aceptados                               |
|-------------------|-----------------------------------------------|
| `COSTO_DIRECTO`   | `COSTOS_DIRECTO`, `CD`                        |
| `COSTO_INDIRECTO` | `COSTOS_INDIRECTO`, `COSTOS_INDIRECTOS`, `CI` |
| `INGRESO`         | `INGRESOS`, `ING`                             |

### Columnas requeridas por hoja

**COSTO_DIRECTO** — mínimo necesario para calcular:

```text
componente, partida_nombre, coti1_moneda, coti1_precio
```

**COSTO_INDIRECTO** — mínimo:

```text
componente, partida_nombre, moneda, precio
```

**INGRESO** — mínimo:

```text
componente
```

### Columnas de flujo (dinámicas)

Cada ítem puede tener entre 1 y N pagos/cobros:

```text
flow_egreso_n              ← cuántos pagos tiene este ítem
flow_egreso_01_fecha       ← fecha del pago 1
flow_egreso_01_monto       ─┐  Use UNO de los dos (excluyentes)
flow_egreso_01_perc        ─┘
flow_egreso_02_fecha, …    ← repetir para cada pago
```

Para ingresos: prefijo `flow_ingreso_` en lugar de `flow_egreso_`.

**Regla de exclusividad:** para cada flujo individual, llene `_monto` **o** `_perc`, nunca ambos. Si usa porcentaje en COSTO_DIRECTO, el total es `coti1_precio × partida_cantidad`.

### Componentes estándar

| Clave                    | Categoría       | Descripción             |
|--------------------------|-----------------|-------------------------|
| `CD_infraestructura`     | Costo Directo   | Obras civiles           |
| `CD_equipamiento`        | Costo Directo   | Equipos e instalaciones |
| `CD_mobiliario`          | Costo Directo   | Mobiliario y accesorios |
| `CD_intangible`          | Costo Directo   | Licencias, consultorías |
| `CI_gastos_generales`    | Costo Indirecto | GG, seguros, admin      |
| `INGRESO_valorizaciones` | Ingreso         | Valorizaciones y cobros |

Se pueden agregar componentes personalizados desde el sidebar (N° componentes extra).

## Dashboard de análisis (sección 4 de la app)

Después de procesar, la sección 4 muestra:

### KPIs en tiempo real

- Total Egresos (PEN o USD)
- Total Ingresos
- Neto del período
- N° de movimientos
- Mes estimado de break-even

### Filtros interactivos

- Componentes (multiselect)
- Rango de meses inicio / fin
- Moneda original (PEN / USD / EUR)
- Tipo (EGRESO / INGRESO)
- Moneda de visualización (PEN o USD)

### Tabs de gráficos (12 gráficos Plotly)

| Tab          | Gráficos incluidos                                                        |
|--------------|---------------------------------------------------------------------------|
| Flujo        | Barras mensuales bidireccionales + acumulado, Waterfall, Área comparativa |
| Componentes  | Stacked bar por componente, Líneas acumuladas                             |
| Distribución | Donut chart, Treemap jerárquico, Sunburst                                 |
| Heatmap      | Mapa de calor componente × mes                                            |
| Ranking      | Top N ítems por monto de egreso                                           |
| Timeline     | Gantt de pagos por ítem (fecha inicio → fin)                              |
| Dispersión   | Scatter monto vs mes por componente y tipo                                |
| Tablas       | Flujo horizontal, pivots, movimientos filtrados                           |

## Excel de resultados (output)

| Hoja                    | Descripción                                                    |
|-------------------------|----------------------------------------------------------------|
| `A_Resumen`             | Parámetros del proyecto + resumen por componente               |
| `B_Flujo_Mensual`       | Flujo horizontal: egresos/ingresos/neto/acumulados (PEN y USD) |
| `C_Egresos_Componente`  | Pivot egresos: componente × mes                                |
| `D_Ingresos_Componente` | Pivot ingresos: componente × mes                               |
| `E_Movimientos`         | Detalle de todos los movimientos expandidos                    |
| `Datos_CD`              | Costo directo con montos resueltos                             |
| `Datos_CI`              | Costo indirecto con montos resueltos                           |
| `Datos_ING`             | Ingresos con montos resueltos                                  |


## Licencia

MIT License.
