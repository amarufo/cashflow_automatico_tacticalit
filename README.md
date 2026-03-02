# Flujo de Caja – Proyecto de Inversión v6 (`v6_prerev`)

## Descripción general

Sistema de análisis financiero para proyectos de inversión pública. Procesa datos de costos directos, costos indirectos e ingresos desde un archivo Excel con 3 hojas, genera un flujo de caja mensualizado y exporta resultados con disposición horizontal (meses como columnas).

Incluye una aplicación **Streamlit** para uso interactivo: generación de plantillas, carga/validación de datos, procesamiento y exportación.

---

## Estructura del proyecto

```
v6_prerev/
├── config.py                 # Configuración, parámetros y constantes
├── loader.py                 # Carga y validación de datos Excel
├── calculator.py             # Motor de cálculo del flujo de caja
├── exporter.py               # Exportación de resultados a Excel formateado
├── template_generator.py     # Generación de plantilla Excel guía
├── charts.py                 # Gráficos interactivos con Plotly
├── app.py                    # Aplicación Streamlit
├── main.py                   # Punto de entrada CLI
├── requirements.txt          # Dependencias Python
├── README.md                 # Este archivo
├── ejemplo_datos.xlsx        # Plantilla de ejemplo original
├── ejemplo_datos_corregido.xlsx  # Plantilla normalizada
├── inputs/                   # Carpeta para archivos de entrada
├── output/                   # Resultados exportados
│   └── graficos/             # Gráficos generados
└── templates/                # Plantillas generadas
```

---

## Instalación

```bash
pip install -r requirements.txt
```

Dependencias principales: `pandas`, `openpyxl`, `xlsxwriter`, `streamlit`, `plotly`, `numpy`.

---

## Uso

### Opción 1: Interfaz Streamlit (recomendado para producción)

```bash
cd v6_prerev
streamlit run app.py
```

La aplicación ofrece 5 secciones:

1. **Generar Plantilla** — Descarga una plantilla Excel configurada según los parámetros.
2. **Cargar y validar datos** — Sube un Excel y verifica consistencia.
3. **Procesar flujo de caja** — Ejecuta el cálculo completo.
4. **Resultados** — Muestra tablas, gráficos interactivos y pivots.
5. **Exportar** — Descarga el Excel de resultados.

Los parámetros se configuran en el panel lateral (sidebar).

### Opción 2: Línea de comandos

```bash
# Procesar un archivo
python main.py --input ejemplo_datos_corregido.xlsx

# Generar plantilla vacía
python main.py --generar-plantilla

# Corregir un archivo existente (normalizar nombres)
python main.py --fix-input ejemplo_datos.xlsx

# Con parámetros personalizados
python main.py --input datos.xlsx --tc 3.80 --horizonte 18 --nombre "MI PROYECTO"
```

---

## Plantilla Excel — Formato de entrada

El archivo Excel de entrada debe contener **3 hojas**:

### Hoja 1: `COSTO_DIRECTO`

Partidas de costo directo del proyecto con datos de cotización.

| Columna | Descripción | Requerida |
|---------|-------------|-----------|
| `componente` | Componente al que pertenece | ✅ |
| `item` | Código jerárquico WBS (ej: 1.2.3.4) | Opcional |
| `partida_etiqueta` | Etiqueta de clasificación | Opcional |
| `partida_titulo1` a `partida_titulo3` | Títulos jerárquicos | Opcional |
| `partida_nombre` | Nombre descriptivo de la partida | ✅ |
| `partida_descripcion` | Descripción detallada | Opcional |
| `partida_insumo` | Nombre del insumo | Opcional |
| `partida_insumo_descripcion` | Descripción del insumo | Opcional |
| `partida_um` | Unidad de medida (UND, GLB, ML…) | Opcional |
| `partida_cantidad` | Cantidad requerida | ✅ |
| `partida_margen` | Margen (decimal, ej: 0.15) | Opcional |
| `partida_clave` | Clave de la partida | Opcional |
| `coti1_marca` | Marca cotizada | Opcional |
| `coti1_modelo` | Modelo cotizado | Opcional |
| `coti1_descripcion` | Descripción de cotización | Opcional |
| `coti1_proveedor` | Proveedor | Opcional |
| `coti1_numerocoti` | Número de cotización | Opcional |
| `coti1_link` | Enlace a documento | Opcional |
| `coti1_estado` | Estado (ACTUALIZADO, PENDIENTE) | Opcional |
| `coti1_moneda` | Moneda (PEN, USD, EUR) | ✅ |
| `coti1_precio` | Precio unitario cotizado | ✅ |
| `hito_oc_inicio` a `hito_pago_fin` | Fechas de hitos contractuales | Opcional |
| `flow_egreso_n` | Número de pagos | ✅ |
| `flow_egreso_XX_fecha` | Fecha del pago #XX | ✅ |
| `flow_egreso_XX_monto` | Monto directo del pago | **Excluyente con perc** |
| `flow_egreso_XX_perc` | Porcentaje del total | **Excluyente con monto** |

**Total de línea** = `coti1_precio × partida_cantidad` (si cantidad=0, se toma como monto global).

### Hoja 2: `COSTO_INDIRECTO`

Gastos generales, supervisión, gestión, expediente técnico.

| Columna | Descripción | Requerida |
|---------|-------------|-----------|
| `componente` | Componente (ej: CI_gastos_generales) | ✅ |
| `item` | Código WBS | Opcional |
| `partida_etiqueta` a `partida_descripcion` | Datos descriptivos | Opcional |
| `partida_um`, `partida_cantidad` | Unidad y cantidad | ✅ |
| `partida_clave` | Clave | Opcional |
| `moneda` | Moneda (PEN, USD, EUR) | ✅ |
| `precio` | Precio unitario | ✅ |
| `hito_eta_inicio` a `hito_pago_fin` | Hitos (sin hito OC) | Opcional |
| `flow_egreso_n` | Número de pagos | ✅ |
| `flow_egreso_XX_fecha/monto/perc` | Flujos de egreso | ✅ |

**Total de línea** = `precio × partida_cantidad`.

### Hoja 3: `INGRESO`

Ingresos del proyecto (valorizaciones, pagos, etc.).

| Columna | Descripción | Requerida |
|---------|-------------|-----------|
| `componente` | Tipo de ingreso | ✅ |
| `item` | Código WBS | Opcional |
| `partida_etiqueta`, `partida_nombre` | Identificación | ✅ |
| `partida_descripcion` | Descripción | Opcional |
| `moneda` | Moneda del ingreso | Recomendado |
| `monto_total` | Monto total (para calcular %) | Opcional\* |
| `hito_oc_inicio` a `hito_pago_fin` | Hitos | Opcional |
| `flow_ingreso_n` | Número de cobros | ✅ |
| `flow_ingreso_XX_fecha/monto/perc` | Flujos de ingreso | ✅ |

\* `monto_total` es necesario solo si se usan porcentajes en lugar de montos directos.

---

## Regla de exclusividad: monto vs. porcentaje

Para cada flujo (egreso o ingreso), el usuario llena **SOLO UNA** de las dos columnas:

- **`flow_*_XX_monto`** — Monto directo en la moneda de la partida.
- **`flow_*_XX_perc`** — Fracción del total de la línea (ej: 0.25 = 25%).

Si ambas están llenas, el sistema reporta un **error de validación**.

---

## Componentes soportados

### Costo Directo
| Clave | Descripción |
|-------|-------------|
| `CD_infraestructura` | Costo Directo – Infraestructura |
| `CD_equipamiento` | Costo Directo – Equipamiento |
| `CD_mobiliario` | Costo Directo – Mobiliario |
| `CD_intangible` | Costo Directo – Intangible |

### Costo Indirecto
| Clave | Descripción |
|-------|-------------|
| `CI_gastos_generales` | Costo Indirecto – Gastos Generales |

### Ingreso
| Clave | Descripción |
|-------|-------------|
| `INGRESO_valorizaciones` | Ingreso – Valorizaciones |

**Se pueden agregar componentes adicionales** desde los parámetros en Streamlit o en la configuración.

---

## Columna `item` — Código jerárquico

La columna `item` acepta códigos tipo WBS con formato `1.2.3.4.5`. Es **opcional** pero permite:

- Identificar de qué costos padre hereda una partida.
- Construir análisis de integración de egresos/ingresos.
- Agregar por niveles jerárquicos.

---

## Parámetros configurables

| Parámetro | Default | Descripción |
|-----------|---------|-------------|
| Nombre del proyecto | "Proyecto de Inversión Pública" | Título en reportes |
| Código | "PI-001" | Identificador |
| Fecha de inicio | 2026-05-01 | Inicio del horizonte |
| Horizonte (meses) | 12 | Duración del proyecto |
| TC USD→PEN | 3.70 | Tipo de cambio |
| TC EUR→PEN | 4.05 | Tipo de cambio |
| Margen default | 0.15 (15%) | Margen si no se especifica |
| Máx. flujos egreso | 4 | Columnas de flujo por partida |
| Máx. flujos ingreso | 4 | Columnas de flujo por partida |
| Componentes extra | (vacío) | Componentes personalizados |

---

## Output Excel — Hojas generadas

La exportación genera un Excel con las siguientes hojas:

| Hoja | Contenido | Layout |
|------|-----------|--------|
| **A_Resumen** | Parámetros del proyecto + resumen por componente | Vertical |
| **B_Flujo_Mensual** | Flujo de caja mensual: egresos, ingresos, neto, acumulados (PEN y USD) | **Horizontal** (meses como columnas) |
| **C_Egresos_Componente** | Pivot: componentes × meses | **Horizontal** |
| **D_Ingresos_Componente** | Pivot: componentes × meses | **Horizontal** |
| **E_Movimientos** | Detalle de todos los movimientos expandidos | Tabular |
| **Datos_CD** | Datos de costo directo con montos resueltos | Tabular |
| **Datos_CI** | Datos de costo indirecto con montos resueltos | Tabular |
| **Datos_ING** | Datos de ingreso con montos resueltos | Tabular |

---

## Validación de datos

Al cargar un archivo, el sistema verifica:

- **Existencia de hojas** requeridas (con mapeo flexible de nombres).
- **Columnas requeridas** para el cálculo.
- **Exclusividad** monto/porcentaje en flujos.
- **Tipos de datos**: fechas válidas, precios no negativos, cantidades no negativas.
- **Componentes reconocidos** (advertencia si no están en el catálogo).
- **Monedas válidas** (PEN, USD, EUR).
- **Coherencia de ingresos**: porcentajes sin `monto_total` de referencia.

Los errores bloquean el procesamiento; las advertencias se muestran pero permiten continuar.

---

## Normalización automática

El sistema normaliza automáticamente:

- `COSTOS_INDIRECTO` → `COSTO_INDIRECTO` (nombre de hoja).
- `CD_Equipamiento` → `CD_equipamiento` (componentes).
- `CI_GG` → `CI_gastos_generales` (componentes).
- `INGRESO_VALORIZACIONES` → `INGRESO_valorizaciones`.
- Textos en columnas de fecha → `NaT` (descartados).

---

## Arquitectura de módulos

```
config.py        Parámetros, catálogos, rutas, estilos
     │
     ▼
loader.py        Carga Excel → 3 DataFrames + validación
     │
     ▼
calculator.py    Resolver montos → expandir movimientos → flujo mensual → pivots
     │
     ▼
exporter.py      Generar Excel de salida con formato profesional
charts.py        Generar gráficos Plotly
     │
     ▼
app.py           Streamlit: parámetros → plantilla → carga → proceso → exportar
main.py          CLI: misma funcionalidad sin interfaz gráfica
```

---

## Ejemplo rápido

```bash
# 1. Instalar dependencias
pip install -r requirements.txt

# 2. Generar plantilla
python main.py --generar-plantilla

# 3. Llenar la plantilla con datos del proyecto

# 4. Procesar
python main.py --input mi_proyecto.xlsx --tc 3.75 --nombre "Mi Proyecto"

# 5. Resultados en output/PI-001_flujo_caja.xlsx
```

O desde Streamlit:

```bash
streamlit run app.py
```
