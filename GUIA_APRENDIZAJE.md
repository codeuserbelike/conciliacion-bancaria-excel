# Guía de Aprendizaje y Preparación para Entrevista — Conciliación Bancaria Automatizada

Esta guía está diseñada para que puedas estudiar el proyecto archivo por archivo, entender el **porqué** de cada decisión técnica y responder con seguridad en entrevistas técnicas o de procesos financieros.

---

## 1. Recorrido archivo por archivo

### `src/config.py`
Centraliza todas las rutas (`Path`), la semilla aleatoria (`SEED = 42`), las reglas de tolerancia (`TIMING_WINDOW_DAYS = 3`, `AMOUNT_TOLERANCE_COP = 0.0`) y las 6 categorías oficiales de conciliación.
- **Por qué importa**: evita constantes mágicas dispersas en el código. Si tesorería decide cambiar la ventana de tránsito de 3 a 5 días, solo se modifica una línea.

### `src/generate_data.py`
Genera dos archivos CSV mensuales (~3,000 filas cada uno) para *Comercializadora Caribe S.A.S.* usando `numpy.random.default_rng(SEED)`:
- `libro_contable.csv` (lo que registró la empresa en su ERP).
- `extracto_bancario.csv` (lo que efectivamente procesó el banco).
- Inyecta deliberadamente los 6 escenarios reales de una conciliación bancaria (incluyendo 5% de ruido de espacios y minúsculas en las referencias del banco para demostrar la etapa de limpieza).

### `src/reconcile.py`
Es el corazón del proyecto. Primero normaliza referencias (`strip().upper()`), tipos (`strip().lower()`), fechas (`pd.to_datetime`) y montos (`round(2)`), y luego ejecuta el **motor multipaso**:
1. **Pasada 1 — Duplicados en banco**: antes de cruzar con el ERP, detecta cargos idénticos repetidos en el extracto (`duplicated(..., keep="first")`). Deja pasar la primera ocurrencia para que concilie con el ERP y marca la copia como `Duplicado`.
2. **Pasada 2 — Coincidencia exacta**: busca emparejamiento 1-a-1 por `referencia + tipo + monto + fecha`.
3. **Pasada 3 — Partidas en tránsito**: sobre las no emparejadas, permite `|fecha_banco - fecha_erp| <= 3 días` manteniendo el mismo monto exacto.
4. **Pasada 4 — Diferencia de monto**: sobre las que aún coinciden en `referencia + tipo`, identifica descuadres de monto (por ejemplo, una comisión descontada sobre un recaudo PSE).
5. **Pasada 5 — Faltantes**: lo que quedó solo en el ERP es `Faltante en extracto bancario` (ej. cheque girado no cobrado); lo que quedó solo en el banco es `Faltante en libro contable` (ej. GMF 4x1000 o cuota de manejo no contabilizada).

Al final, persiste el detalle y el resumen en **SQLite** (`output/conciliacion.db`) como pista de auditoría y exporta `reports/resumen_conciliacion.json`.

### `src/excel_report.py`
Construye `output/reporte_conciliacion_bancaria.xlsx` con `openpyxl` sin quemar resultados calculados:
- En `Detalle_Conciliacion`, escribe fórmulas reales como `=G2-H2` y `=ABS(I2)`.
- En `Resumen_Ejecutivo`, todas las tarjetas KPI y la tabla resumen usan `=COUNTIF(...)`, `=SUMIF(...)` y `=SUM(...)` apuntando a `Detalle_Conciliacion`.
- En `Partidas_Abiertas`, filtra solo las discrepancias, las ordena por impacto absoluto y calcula la prioridad con una fórmula `=IF(OR(...))`.
- En `Guia_Macro_VBA`, documenta cómo conectar un botón VBA si un usuario de escritorio quiere disparar `main.py` con un clic.

### `src/charts.py` y `main.py`
- `src/charts.py` produce los 3 gráficos PNG en `docs/img/` con `matplotlib` (backend `Agg`, apto para servidores sin interfaz gráfica).
- `main.py` orquesta el pipeline completo en 4 pasos secuenciales con un solo comando.

### `tests/test_conciliacion.py`
Contiene 5 pruebas automatizadas con `pytest` que verifican:
1. Esquema y reproducibilidad de datos sintéticos.
2. Detección exacta de las 6 categorías en un fixture determinista pequeño.
3. Cuadre aritmético entre el detalle y los totales del resumen.
4. Existencia de las 4 pestañas de Excel y verificación de que las celdas clave empiezan con `=` (fórmulas vivas).
5. Exclusión de partidas conciliadas y orden por materialidad en `Partidas_Abiertas`.

---

## 2. Conceptos clave para dominar

- **¿Por qué un cruce multipaso y no un simple `pd.merge`?**
  Un `merge` directo falla o produce explosión cartesiana cuando hay duplicados en el extracto, y no distingue fácilmente entre una diferencia temporal (tránsito) y un descuadre de dinero real. El enfoque por pasadas ordenadas de mayor a menor certeza garantiza emparejamientos 1-a-1 limpios y auditablemente explicables.
- **Diferencia de fecha (tránsito) vs. Diferencia de monto**:
  - Una **diferencia de fecha** tiene impacto neto `$0` en el saldo una vez se compensa el pago (por ejemplo, una transferencia ACH enviada el 30 de marzo que entra al banco el 1 de abril).
  - Una **diferencia de monto** sí altera el saldo contable y exige un asiento de ajuste o reclamo (por ejemplo, comisión bancaria descontada o error de digitación).
- **¿Por qué escribir fórmulas en inglés (`COUNTIF`, `SUMIF`, `IF`, `ABS`) en `openpyxl`?**
  El formato interno estándar de los archivos `.xlsx` (OOXML) siempre almacena los nombres de funciones en inglés y con coma `,` como separador de argumentos. Cuando un usuario abre el archivo en Excel en español, Excel traduce automáticamente `COUNTIF` a `CONTAR.SI` y `SUMIF` a `SUMAR.SI`.

---

## 3. Preguntas frecuentes de entrevista (y cómo responderlas)

1. **¿Qué problema resuelve tu proyecto y qué impacto tiene en un equipo financiero?**
   > Automatiza la conciliación mensual de ~3,000 movimientos por libro en segundos, reduce errores manuales de `BUSCARV`, clasifica automáticamente las excepciones por causa raíz y entrega un Excel ejecutivo listo para gestión de tesorería.

2. **¿Por qué detectas duplicados en la Pasada 1 antes de hacer el cruce exacto?**
   > Porque si un cargo aparece dos veces en el banco y una sola vez en el ERP, aislar primero el duplicado permite que la operación legítima concilie 1-a-1 con el ERP y que solo el cobro repetido quede marcado como `Duplicado` para reclamo al banco.

3. **¿Cómo evitas que una misma transacción del banco se empareje con dos registros del ERP?**
   > Mantengo dos conjuntos de índices disponibles (`erp_unmatched` y `bank_unmatched`). Cada vez que una pasada encuentra un match válido, remueve ambos índices de los conjuntos, garantizando un emparejamiento estricto 1-a-1.

4. **¿Por qué usar `openpyxl` con fórmulas reales en vez de exportar un DataFrame con `to_excel()`?**
   > `to_excel()` exporta valores estáticos. Con `openpyxl` incrusto fórmulas vivas (`COUNTIF`, `SUMIF`, `SUM`, `ABS`), formato condicional y gráficos nativos; así, si un analista corrige un monto o cambia el estado de una partida en `Detalle_Conciliacion`, todo el `Resumen_Ejecutivo` se actualiza al instante.

5. **¿Qué pasa con el rendimiento si en vez de 3,000 filas tuvieras 300,000?**
   > El motor ya indexa los movimientos bancarios en un diccionario por `(referencia_norm, tipo_norm)`, evitando búsquedas cuadráticas $O(n^2)$ y logrando complejidad cercana a $O(n)$. Para cientos de miles de filas, además cambiaría `openpyxl` al modo `write_only=True` o entregaría el detalle en Parquet/SQLite conectado a Excel vía Power Query.

6. **¿Por qué persistir los resultados en SQLite además de Excel?**
   > Excel es ideal para análisis y presentación, pero no es una base de datos auditable. Guardar cada corrida en `conciliacion.db` permite consultar históricos con SQL, rastrear partidas que llevan varios meses abiertas y alimentar tableros de BI.

7. **¿Cómo manejas referencias que vienen sucias entre el ERP y el banco?**
   > En `normalize_ledgers()` aplico limpieza determinista (`strip().upper()` en referencias y `strip().lower()` en tipos). Como mejora futura para casos sin referencia compartida, se podría añadir una pasada adicional de cruce difuso por `monto exacto + fecha ±1 día + similitud de tercero`.

8. **¿Por qué no guardaste el archivo como `.xlsm` con la macro ya incrustada?**
   > Por seguridad corporativa y compatibilidad multiplataforma: muchos correos y repositorios bloquean archivos `.xlsm`, y `openpyxl` no crea proyectos VBA desde cero sin plantilla. Documentar la macro en `Guia_Macro_VBA` mantiene el `.xlsx` limpio y auditable, permitiendo habilitar la macro solo si el usuario lo desea.

9. **¿Cómo validas que tu código no se rompa al hacer cambios?**
   > Escribí 5 pruebas unitarias en `pytest` usando un fixture controlado que cubre las 6 categorías, verifica el cuadre matemático de montos y abre el `.xlsx` generado para confirmar que las celdas contienen fórmulas reales (prefijo `=`). Además, GitHub Actions ejecuta estas pruebas automáticamente en cada `push`.

10. **¿Qué métrica le destacarías primero a un gerente de tesorería?**
    > Separaría la **tasa de conciliación exacta (91.09%)** de la **tasa operativa incluyendo tránsito (94.06%)**, y luego enfocaría la atención en la **diferencia absoluta total ($135.8M COP)** priorizada en `Partidas_Abiertas`, porque la diferencia neta ($36.5M COP) puede ocultar errores grandes de signos opuestos que se compensan entre sí.
