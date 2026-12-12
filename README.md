# Conciliación Bancaria Automatizada y Reporte Ejecutivo en Excel

[![CI](https://github.com/codeuserbelike/conciliacion-bancaria-excel/actions/workflows/ci.yml/badge.svg)](https://github.com/codeuserbelike/conciliacion-bancaria-excel/actions/workflows/ci.yml)

Pipeline en Python que automatiza el cruce mensual entre el **libro contable (ERP)** y el **extracto bancario** de una empresa comercial ficticia (*Comercializadora Caribe S.A.S.*), persiste la pista de auditoría en SQLite y genera un **libro de Excel ejecutivo con fórmulas dinámicas reales** (`COUNTIF`, `SUMIF`, `SUM`, `IF`, `ABS`), formato condicional y gráficos nativos.

---

## Problema de negocio

En áreas de tesorería y contabilidad, conciliar miles de movimientos bancarios mensuales manualmente con `BUSCARV` / `VLOOKUP` suele presentar tres riesgos:
1. **Lentitud operativa**: cruzar ~3,000 registros por libro consume horas al cierre de mes.
2. **Falsos faltantes por formato o fechas**: referencias con espacios/minúsculas o pagos ACH/cheques en tránsito (1–3 días) se reportan erróneamente como descuadres.
3. **Reportes estáticos**: exportar valores quemados a Excel rompe la trazabilidad cuando un analista corrige una partida abierta.

Este proyecto resuelve el problema mediante un **motor determinista de 5 pasadas** y un reporte Excel donde todas las métricas ejecutivas se recalculan dinámicamente al editar cualquier fila del detalle.

---

## Arquitectura del motor multipaso

```mermaid
flowchart TD
    A["Libro Contable (ERP)<br/>libro_contable.csv"] --> N["Normalización<br/>(referencia, tipo, fechas, montos COP)"]
    B["Extracto Bancario<br/>extracto_bancario.csv"] --> N
    N --> P1["Pasada 1: Duplicados en Banco<br/>(referencia + tipo + monto + fecha)"]
    P1 -->|Duplicados| R1["Duplicado"]
    P1 -->|Activos| P2["Pasada 2: Coincidencia Exacta<br/>(referencia + tipo + monto + fecha)"]
    P2 -->|Match 1:1| R2["Conciliada"]
    P2 -->|Restantes| P3["Pasada 3: Ventana de Tránsito<br/>(mismo monto, |fecha_diff| ≤ 3 días)"]
    P3 -->|Match 1:1| R3["Diferencia de fecha (tránsito)"]
    P3 -->|Restantes| P4["Pasada 4: Diferencia de Monto<br/>(misma referencia + tipo, monto ≠)"]
    P4 -->|Match 1:1| R4["Diferencia de monto"]
    P4 -->|Sin cruce| P5["Pasada 5: Partidas sin Emparejar"]
    P5 -->|Solo ERP| R5["Faltante en extracto bancario"]
    P5 -->|Solo Banco| R6["Faltante en libro contable"]
    R1 & R2 & R3 & R4 & R5 & R6 --> OUT["SQLite (conciliacion.db) + JSON + Gráficos PNG + Excel Dinámico (.xlsx)"]
```

---

## Stack tecnológico

- **Python 3.14** (`pandas`, `numpy`, `sqlite3` de biblioteca estándar)
- **Excel avanzado con `openpyxl`**: fórmulas vivas (`COUNTIF`, `SUMIF`, `SUM`, `IF`, `ABS`), formato condicional, autofiltros, paneles inmovilizados, formato moneda COP y gráficos nativos `BarChart`
- **Visualización**: `matplotlib` para gráficos ejecutivos PNG
- **Calidad y CI**: `pytest` + GitHub Actions (`ubuntu-latest`)

---

## Resultados obtenidos (Marzo 2026 — Comercializadora Caribe S.A.S.)

| Estado de Conciliación | Cantidad | % | Monto ERP (COP) | Monto Banco (COP) | Diferencia Neta (COP) | Diferencia Absoluta (COP) |
| :--- | ---: | ---: | ---: | ---: | ---: | ---: |
| **Conciliada** | 2,760 | 91.09% | $4,558,297,200 | $4,558,297,200 | $0 | $0 |
| **Diferencia de fecha (tránsito)** | 90 | 2.97% | $150,735,800 | $150,735,800 | $0 | $0 |
| **Diferencia de monto** | 60 | 1.98% | $101,593,100 | $101,386,100 | $207,000 | $1,357,200 |
| **Duplicado** | 30 | 0.99% | $0 | $47,067,900 | -$47,067,900 | $47,067,900 |
| **Faltante en extracto bancario** | 45 | 1.49% | $85,405,500 | $0 | $85,405,500 | $85,405,500 |
| **Faltante en libro contable** | 45 | 1.49% | $0 | $1,986,700 | -$1,986,700 | $1,986,700 |
| **TOTAL GENERAL** | **3,030** | **100.00%** | **$4,896,031,600** | **$4,859,473,700** | **$36,557,900** | **$135,817,300** |

- **Registros procesados**: 2,955 en ERP + 2,985 en Extracto Bancario -> **3,030 partidas consolidadas**.
- **Tasa de conciliación exacta**: **91.09%** (2,760 partidas).
- **Tasa operativa (incluyendo partidas en tránsito)**: **94.06%** (2,850 partidas).
- **Partidas abiertas para gestión de tesorería**: **270 partidas** priorizadas por materialidad en la hoja `Partidas_Abiertas`.

---

## Visualizaciones generadas

### 1. Distribución de partidas por estado
![Estado de conciliación](docs/img/01_estado_conciliacion.png)

### 2. Impacto económico absoluto por tipo de discrepancia
![Discrepancias por monto](docs/img/02_discrepancias_monto.png)

### 3. Volumen diario comparado (ERP vs. Extracto Bancario)
![Flujo diario comparado](docs/img/03_flujo_diario_comparado.png)

---

## Reporte Excel con fórmulas dinámicas (`output/reporte_conciliacion_bancaria.xlsx`)

El libro generado por `src/excel_report.py` contiene **4 pestañas** diseñadas para uso directo por analistas financieros:

1. **`Resumen_Ejecutivo`**:
   - Tarjetas KPI y tabla de resumen 100% dinámicas vinculadas a `Detalle_Conciliacion`:
     - Conteo por estado: `=COUNTIF(Detalle_Conciliacion!$M$2:$M$3031,A11)`
     - Montos y diferencias por estado: `=SUMIF(Detalle_Conciliacion!$M$2:$M$3031,A11,Detalle_Conciliacion!$G$2:$G$3031)`
     - Totales y tasas: `=SUM(B11:B16)` y `=IF(B17>0,B11/B17,0)`
   - Dos gráficos nativos de Excel (`BarChart`) incrustados sobre la tabla dinámica.
2. **`Detalle_Conciliacion`**:
   - Cruce completo línea por línea con fórmulas en vivo en cada registro:
     - `Diferencia_COP`: `=G2-H2`
     - `Abs_Diferencia_COP`: `=ABS(I2)`
   - Autofiltro activo, fila de encabezados inmovilizada (`A2`), formato moneda COP y formato condicional semáforo (verde = `Conciliada`, amarillo = `tránsito`, rojo = `Duplicado` / `Diferencia de monto` / `Faltante`).
3. **`Partidas_Abiertas`**:
   - Vista filtrada de las 270 discrepancias ordenadas de mayor a menor impacto económico, con columna de prioridad calculada por fórmula:
     - `=IF(OR(J2>=1000000,K2="Duplicado"),"Alta",IF(J2>=100000,"Media","Baja"))`
4. **`Guia_Macro_VBA`**:
   - Instructivo y código VBA de referencia para conectar un botón de ejecución en 1 clic si se utiliza en Excel de escritorio (`.xlsm`).

---

## Cómo ejecutar el proyecto

```bash
# 1. Crear y activar entorno virtual
python -m venv .venv

# Windows (PowerShell)
.\.venv\Scripts\Activate.ps1
# Linux / macOS
# source .venv/bin/activate

# 2. Instalar dependencias
pip install -r requirements.txt

# 3. Ejecutar el pipeline completo (generación -> conciliación -> gráficos -> Excel)
python main.py

# 4. Ejecutar las pruebas unitarias
python -m pytest -v
```

---

## Estructura del repositorio

```text
conciliacion-bancaria-excel/
├── .github/workflows/ci.yml        # Integración continua con pytest en Python 3.14
├── docs/img/                       # Gráficos PNG generados por el pipeline
│   ├── 01_estado_conciliacion.png
│   ├── 02_discrepancias_monto.png
│   └── 03_flujo_diario_comparado.png
├── reports/
│   └── resumen_conciliacion.json   # Métricas consolidadas del último cierre
├── src/
│   ├── config.py                   # Rutas, semilla, tolerancias y categorías
│   ├── generate_data.py            # Generador sintético reproducible (ERP + Banco)
│   ├── reconcile.py                # Motor de conciliación multipaso + SQLite/JSON
│   ├── charts.py                   # Generación de gráficos ejecutivos PNG
│   └── excel_report.py             # Libro Excel con fórmulas dinámicas en openpyxl
├── tests/
│   └── test_conciliacion.py        # 5 pruebas unitarias (esquema, pasadas, totales, Excel)
├── main.py                         # Punto de entrada único del pipeline
├── requirements.txt                # Dependencias multiplataforma fijadas
├── GUIA_APRENDIZAJE.md             # Guía de estudio y preguntas de entrevista
├── LICENSE                         # Licencia MIT
└── README.md
```

---

## Nota sobre los datos

Todos los datos utilizados en este repositorio son **100% sintéticos y reproducibles** (`SEED = 42`), creados para una empresa ficticia (*Comercializadora Caribe S.A.S.*) con fines educativos y de portafolio técnico. No se utiliza información real ni marcas de ninguna entidad financiera.
