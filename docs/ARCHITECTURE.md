# Guía de Arquitectura — v6_prerev

Esta guía explica **cómo funciona internamente** el sistema de flujo de caja.  
Para instrucciones de uso, ver [README.md](../README.md).  
Para extender el sistema, ver [SCALING.md](SCALING.md).

---

## 1. Visión general

El sistema sigue un pipeline lineal de transformaciones:

```text
Excel de entrada (3 hojas)
        │
        ▼
 [loader.py]  ──────────────  Carga + validación
        │                     → DatosCargados (3 DataFrames + ResultadoValidacion)
        ▼
 [calculator.py]  ──────────  Resolución → Expansión → Agregación
        │                     → dict con movimientos, flujo, pivots, resumen
        ▼
 [exporter.py]              ← Opción A: Excel de resultados (8 hojas)
 [charts.py]                ← Opción B: 12 figuras Plotly interactivas
        │
        ▼
 [app.py / main.py]  ──────  Interfaz Streamlit ─ o ─ CLI
```

Cada módulo es independiente y testeable por separado.

---

## 2. Módulo por módulo

### `config.py` — Configuración central

Define todas las constantes y la clase `Parametros`.

**Clase `Parametros`** (dataclass):

```python
@dataclass
class Parametros:
    nombre_proyecto: str  = "Proyecto de Inversión Pública"
    codigo_proyecto: str  = "PI-001"
    fecha_inicio:    str  = "2026-05-01"
    horizonte_meses: int  = 12
    tipo_cambio:    dict  = {"USD_PEN": 3.70, "EUR_PEN": 4.05}
    moneda_reporte:  str  = "PEN"
    margen_default: float = 0.15
    max_flow_egreso: int  = 4
    max_flow_ingreso: int = 4
    componentes_extra: dict = {}
```

**Catálogos clave:**

```text
COMPONENTES_CD     → dict { clave: descripción } (Costo Directo)
COMPONENTES_CI     → dict { clave: descripción } (Costo Indirecto)
COMPONENTES_INGRESO→ dict { clave: descripción } (Ingresos)
NORM_COMPONENTES   → mapeo de alias históricos a claves actuales
MONEDAS_VALIDAS    → ["PEN", "USD", "EUR"]
COLORES            → dict de colores corporativos para gráficos
PALETA             → lista de 10 colores para series de datos
```

**Columnas definidas estáticamente** (para generación de plantilla):

```text
COLS_CD_BASE   → columnas de partida y cotización (COSTO_DIRECTO)
COLS_CD_HITOS  → columnas de fechas hito (COSTO_DIRECTO)
COLS_CI_BASE   → columnas de partida (COSTO_INDIRECTO)
COLS_CI_HITOS  → columnas de fechas hito (COSTO_INDIRECTO)
COLS_ING_BASE  → columnas de partida (INGRESO)
COLS_ING_HITOS → columnas de fechas hito (INGRESO)
```

**Función `cols_flow(prefijo, n)`:**  
Genera dinámicamente columnas `flow_*_n`, `flow_*_01_fecha`, `flow_*_01_monto`, etc.

---

### `loader.py` — Carga y validación

**Entradas:**

- Ruta a archivo `.xlsx` (string, Path) o buffer `BytesIO`
- `Parametros`

**Salida:** `DatosCargados`

```python
@dataclass
class DatosCargados:
    costo_directo:      pd.DataFrame
    costo_indirecto:    pd.DataFrame
    ingreso:            pd.DataFrame
    validacion:         ResultadoValidacion
    n_flow_egreso_cd:   int   # cuántas columnas de pago encontró en CD
    n_flow_egreso_ci:   int   # cuántas columnas de pago encontró en CI
    n_flow_ingreso:     int   # cuántas columnas de cobro encontró en ING
```

**Pipeline interno de carga:**

```
1. Abrir ExcelFile
2. _mapear_hojas()          → tolera aliases (CD, COSTOS_DIRECTO, etc.)
3. pd.read_excel()          → 3 DataFrames crudos
4. _normalizar_componentes()→ aplica NORM_COMPONENTES (ej: CI_GG → CI_gastos_generales)
5. _detectar_n_flow()       → cuenta columnas flow_*_XX_fecha por regex
6. _validar_cols()          → columnas mínimas requeridas
7. _validar_flow_exclusivo()→ monto y perc mutuamente excluyentes
8. _validar_cd / _ci / _ing → reglas específicas por hoja
9. _convertir_fechas()      → pd.to_datetime con errors="coerce"
10. _convertir_hitos()      → idem para columnas hito_*
```

**Detección dinámica de flujos:**

El regex `^(.+?)_(\d+)_fecha$` escanea todos los headers del DataFrame para
encontrar el máximo índice de flujo. Esto hace que el sistema sea **agnóstico
al número de pagos** — funciona con 1 cuota o con 20.

---

### `calculator.py` — Motor de cálculo

**Entrada:** `DatosCargados`, `Parametros`  
**Salida:** dict con las siguientes claves:

| Clave                        | Tipo           | Descripción                                   |
|------------------------------|----------------|-----------------------------------------------|
| `df_cd`                      | DataFrame      | CD con columas `*_monto_resuelto`             |
| `df_ci`                      | DataFrame      | CI con columnas `*_monto_resuelto`            |
| `df_ing`                     | DataFrame      | ING con columnas `*_monto_resuelto`           |
| `movimientos`                | DataFrame      | Todos los pagos/cobros expandidos (1 fila/mov)|
| `flujo_mensual`              | DataFrame      | Egresos/ingresos/neto agregados por mes       |
| `flujo_mensual_horizontal`   | DataFrame      | Flujo transpuesto (conceptos × meses)         |
| `pivot_egresos_componente`   | DataFrame      | componente × mes                              |
| `pivot_ingresos_componente`  | DataFrame      | componente × mes                              |
| `resumen_componente`         | DataFrame      | Totales PEN/USD por componente y tipo         |

**Etapas del cálculo:**

#### Etapa 1 — Resolución de montos (`_resolver_montos`)

Para cada flujo `flow_*_XX`:

```
Si flow_*_XX_monto no es NaN → monto_resuelto = monto
Si flow_*_XX_perc  no es NaN → monto_resuelto = total_linea × perc
Sino                         → monto_resuelto = NaN  (sin flujo)
```

Total de línea por tipo:
- **CD:** `coti1_precio × max(partida_cantidad, 1)`
- **CI:** `precio × max(partida_cantidad, 1)`
- **ING:** `monto_total` (si existe)

#### Etapa 2 — Expansión a movimientos (`_expandir`)

Transforma una fila del DataFrame con N flujos en N registros individuales:

```
Fila CD: CD_equipamiento | ítem X | 3 pagos
    → Movimiento 1: {componente, ítem, nombre, tipo=EGRESO, fecha_01, monto_01, monto_pen, monto_usd}
    → Movimiento 2: {…, fecha_02, monto_02, …}
    → Movimiento 3: {…, fecha_03, monto_03, …}
```

Conversión de moneda:
- `PEN → monto_pen = monto; monto_usd = monto / TC_USD_PEN`
- `USD → monto_pen = monto × TC_USD_PEN; monto_usd = monto`
- `EUR → monto_pen = monto × TC_EUR_PEN; monto_usd = monto_pen / TC_USD_PEN`

#### Etapa 3 — Flujo mensual (`_flujo_mensual`)

Agrupa movimientos por mes (`fecha.to_period("M").to_timestamp()`):

```
egresos_pen, egresos_usd, n_egresos   (por mes, suma de EGRESO)
ingresos_pen, ingresos_usd, n_ingresos (por mes, suma de INGRESO)
neto_pen = ingresos_pen - egresos_pen
neto_usd = ingresos_usd - egresos_usd
*_acum   = cumsum() de cada columna
```

El rango de meses cubre desde el primer al último movimiento con `pd.date_range(freq="MS")`, garantizando meses sin actividad con ceros.

#### Etapa 4 — Transposición horizontal (`_transponer_flujo`)

Rota el flujo mensual de filas=meses a filas=conceptos, con meses como columnas y columna TOTAL al final. Formato de labels: `"May-2026"`.

---

### `charts.py` — Gráficos interactivos

**API principal:**

```python
# Todos los gráficos avanzados con filtros
figs = generar_graficos_avanzados(
    resultados,
    params,
    filtros={"componentes": [...], "tipos": ["EGRESO"], "mes_inicio": ts, ...},
    moneda_display="PEN",   # o "USD"
    top_n_items=15,
)

# Aplicar filtros manualmente
res_filtrado = aplicar_filtros(resultados, filtros)
```

**`filtros` aceptados:**

| Clave          | Tipo         | Efecto                                 |
|----------------|--------------|----------------------------------------|
| `componentes`  | `list[str]`  | Filtra `movimientos.componente`        |
| `tipos`        | `list[str]`  | Filtra `movimientos.tipo` (EGRESO/ING) |
| `monedas`      | `list[str]`  | Filtra `movimientos.moneda` original   |
| `mes_inicio`   | `Timestamp`  | Corta desde este mes                   |
| `mes_fin`      | `Timestamp`  | Corta hasta este mes                   |

**Gráficos disponibles** (clave en el dict devuelto):

| Clave                 | Tipo          | Descripción                              |
|-----------------------|---------------|------------------------------------------|
| `flujo_mensual`       | Subplots      | Barras bidireccionales + línea acumulada |
| `waterfall`           | Waterfall     | Variación mensual del neto               |
| `egresos_componente`  | Stacked Bar   | Egresos apilados por componente × mes    |
| `treemap`             | Treemap       | Jerarquía componente → partida           |
| `pie`                 | Donut         | Participación de cada componente         |
| `heatmap`             | Heatmap       | Intensidad de egreso por celda           |
| `lineas_acum`         | Scatter/Area  | Egresos acumulados por componente        |
| `scatter`             | Scatter       | Dispersión de pagos por mes y tipo       |
| `gantt`               | Scatter (H)   | Timeline inicio–fin por partida          |
| `top_items`           | Bar (H)       | Top N partidas por monto total           |
| `area_comparativa`    | Area          | Egresos acum. vs Ingresos acum.          |
| `sunburst`            | Sunburst      | Componente → Mes → Partida               |

**API de compatibilidad (`generar_graficos`):** produce solo los 3 gráficos originales (flujo_mensual, egresos_componente, distribucion_pie) — usada internamente en test_pipeline.py.

---

### `data_generator.py` — Datos de demostración

Genera un Excel `BytesIO` con catálogos reales de partidas de obra, proveedores
y marcas peruanas. Los pagos/porcentajes siguen una distribución Dirichlet
para que sumen 100 % de forma realista.

```python
buf = generar_datos_demo(
    seed=42,
    n_items_cd_por_comp=6,  # × 4 componentes = 24 ítems CD
    n_items_ci=8,
    n_items_ing=8,
    n_flujos_eg=3,
    n_flujos_ig=3,
    mezcla_monedas=True,
    fecha_inicio_str="2026-05-01",
    horizonte_meses=18,
)
# buf se pasa directamente a cargar_excel(buf, params)
```

---

### `template_generator.py` — Plantilla Excel guía

Genera un Excel con:
- 3 hojas de datos (COSTO_DIRECTO, COSTO_INDIRECTO, INGRESO) con headers coloreados por grupo
- Validaciones de lista desplegable para `coti1_estado`, `coti1_moneda`, `componente`
- Hoja INSTRUCCIONES con descripción de cada columna
- Ancho de columna automático

Colores de header por grupo:
- Azul oscuro → identificadores (componente, item)
- Azul medio → datos de partida
- Púrpura → cotización (coti1_*)
- Dorado → hitos
- Rojo → flujos de pago
- Verde → moneda y precio

---

### `exporter.py` — Exportación de resultados

Genera un `.xlsx` con 8 hojas usando `openpyxl` directamente (no xlsxwriter).  
Formatea con estilos corporativos: headers azul oscuro, fuente blanca, bordes finos,
filas TOTAL en celeste, egresos en rojo, ingresos en verde.

La hoja `E_Movimientos` incluye auto-filtros de Excel y está limitada a 5000 filas para evitar archivos excesivamente grandes.

---

### `app.py` — Streamlit

Flujo de control del estado de la sesión (`st.session_state`):

```
demo_buf      → BytesIO del Excel de demo generado
demo_params   → Parametros usados en el demo
resultados    → dict de procesar_flujo_caja()
params        → Parametros del último procesamiento
```

La sección 2 (Cargar datos) tiene prioridad: si hay un archivo subido (`uploaded`),
lo usa; si no y hay un `demo_buf`, usa el demo. Esto permite intercambiar
entre Excel real y demo sin re-configurar parámetros.

---

### `main.py` — CLI

Wrapper delgado sobre el pipeline. Recibe argumentos via `argparse` y ejecuta:

1. `--generar-plantilla` → `generar_plantilla(params)`
2. `--fix-input FILE` → `_fix_input()` (normaliza nombres de hojas y componentes)
3. `--input FILE` → `cargar_excel` → `procesar_flujo_caja` → `exportar_excel`

---

## 3. Tipos de datos clave

### `ResultadoValidacion`

```python
@dataclass
class ResultadoValidacion:
    errores:      list[str]   # bloquean el procesamiento
    advertencias: list[str]   # informativas, no bloquean

    @property
    def es_valido(self) -> bool: ...   # len(errores) == 0
    def resumen(self) -> str: ...      # texto formateado
```

### DataFrame `movimientos`

Columnas garantizadas tras `procesar_flujo_caja()`:

| Columna          | Tipo            | Descripción                             |
|------------------|-----------------|-----------------------------------------|
| `componente`     | str             | Clave del componente                    |
| `item`           | str / float     | Código WBS (puede ser NaN)              |
| `partida_nombre` | str             | Nombre de la partida                    |
| `tipo`           | str             | `"EGRESO"` ó `"INGRESO"`               |
| `fecha`          | Timestamp       | Fecha exacta del movimiento             |
| `mes`            | Timestamp       | Primer día del mes (para agrupación)    |
| `monto_original` | float           | En moneda original                      |
| `moneda`         | str             | `"PEN"`, `"USD"` ó `"EUR"`             |
| `monto_pen`      | float           | Convertido a PEN                        |
| `monto_usd`      | float           | Convertido a USD                        |
| `pago_n`         | int             | Número de cuota (1-based)               |
| `total_pagos`    | int             | Total de cuotas de esa partida          |

### DataFrame `flujo_mensual`

| Columna              | Descripción                        |
|----------------------|------------------------------------|
| `mes`                | Timestamp (primer día del mes)     |
| `egresos_pen`        | Total egresos en PEN ese mes       |
| `ingresos_pen`       | Total ingresos en PEN ese mes      |
| `neto_pen`           | Ingresos – Egresos (PEN)           |
| `egresos_usd`        | Total egresos en USD ese mes       |
| `ingresos_usd`       | Total ingresos en USD ese mes      |
| `neto_usd`           | Ingresos – Egresos (USD)           |
| `*_acum`             | Versión acumulada de cada columna  |
| `n_egresos`          | N° de movimientos de egreso        |
| `n_ingresos`         | N° de movimientos de ingreso       |

---

## 4. Flujo de datos completo (ejemplo con caso_cusco.xlsx)

```
caso_cusco.xlsx
├── INSTRUCCIONES  (ignorada)
├── COSTO_DIRECTO  (98 filas × 44 cols)
│     componente: CD_equipamiento
│     flujos:     4 pagos por ítem → 392 flujos candidatos
│
├── COSTO_INDIRECTO (26 filas × 32 cols)
│     componente: CI_gastos_generales
│     flujos:     4 pagos por ítem
│
└── INGRESO (1 fila × 28 cols)
      componente: INGRESO_valorizaciones
      flujos:     4 cobros

Después de cargar:
  n_flow_egreso_cd = 4
  n_flow_egreso_ci = 4
  n_flow_ingreso   = 4

Después de calcular:
  movimientos = 206 filas
  flujo_mensual = 4 meses (May-2026 → Ago-2026)
  pivot_egresos rows = 3 (2 comps + fila TOTAL)
  pivot_egresos cols = 5 (4 meses + TOTAL)
```

---

## 5. Diagrama de dependencias de módulos

```
config.py           ← sin dependencias propias
    ▲   ▲   ▲   ▲
    │   │   │   │
loader  calc  exp  charts  data_gen  tmpl_gen
    │   └───┘
    └──────────────────────── app.py
                              main.py
```

Ningún módulo del dominio (loader, calculator, exporter, charts) importa de app.py o main.py — la interfaz no contamina el dominio.

---

## 6. Decisiones de diseño

| Decisión                                   | Razón                                                         |
|--------------------------------------------|---------------------------------------------------------------|
| N de flujos detectado dinámicamente        | Permite cualquier número de cuotas sin cambiar código         |
| `monto` y `perc` mutuamente excluyentes    | Elimina ambigüedad en el cálculo                              |
| Movimientos expandidos como DataFrame flat | Permite filtrar, agrupar y pivotar con pandas estándar        |
| `BytesIO` como destino en exporter         | Permite descargar desde Streamlit sin escribir disco          |
| `aplicar_filtros` en charts.py             | Los filtros se aplican sobre datos ya calculados (no re-corre)|
| Fecha de mes = primer día del mes          | `pd.Period("M").to_timestamp()` garantiza consistencia        |
| `TOTAL` en pivots como fila y columna      | Facilita lectura directa sin fórmulas externas                |
