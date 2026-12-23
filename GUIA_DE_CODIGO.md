# Guía de Código y Diseño — `xlclean`

Este documento explica en lenguaje directo cómo está construido cada módulo del proyecto, por qué se tomaron las decisiones técnicas y cómo puedes explicarlo o modificarlo tú mismo.

---

## Etapa 1 (2026-12-16): Detector Geométrico de Islas (`src/xlclean/islands.py`)

### 1. Qué problema resuelve este módulo
Cuando haces `pandas.read_excel("archivo.xlsx")` sobre un reporte empresarial real, Pandas asume que toda la hoja es una sola tabla que empieza en `A1`. Si la hoja tiene un título combinado arriba, dos tablas una al lado de la otra, otra tabla abajo y una nota al pie, el resultado queda inutilizable.

El módulo `islands.py` actúa como el "ojo humano" antes de leer los datos: mira la cuadrícula de Excel desde arriba, encuentra cada bloque separado por filas o columnas en blanco y distingue cuáles bloques son **tablas reales** (`kind="table"`) y cuáles son **textos sueltos o títulos** (`kind="note"`).

### 2. Archivos creados en esta etapa
* `pyproject.toml`: Configuración estándar del paquete Python con `openpyxl`, `pandas` y `pytest`.
* `src/xlclean/islands.py`: Algoritmo de detección y clasificación de bloques (`CellBlock`, `detect_blocks`, `detect_tables`).
* `tests/fixtures_builder.py`: Script que construye un archivo Excel caótico real (`tests/fixtures/reporte_trimestral_caotico.xlsx`) para que puedas abrirlo en Excel y ver las trampas.
* `tests/test_islands.py`: Pruebas automáticas con `pytest`.

### 3. Cómo funciona la lógica paso a paso

#### Paso A — Diferenciar "celdas con valor" de "celdas ocupadas visualmente" (`_collect_occupied_coords`)
En `openpyxl`, cuando alguien combina las celdas `B2:I2` para poner un título centrado, **solo `B2` guarda el texto**; las celdas `C2` hasta `I2` aparecen con valor `None`.
Por eso guardamos dos conjuntos distintos de coordenadas `(fila, columna)`:
1. `value_coords`: solo las celdas que realmente contienen un dato (ignorando `None` y espacios en blanco `"   "`).
2. `grid_coords`: las mismas celdas, pero expandiendo los rangos combinados (`ws.merged_cells.ranges`) cuyo inicio no esté vacío. Esto evita que un encabezado combinado dentro de una tabla (por ejemplo `C12:D12` encima de dos columnas de métricas) deje desconectada una parte de su tabla.

#### Paso B — Agrupar celdas vecinas con búsqueda en anchura / BFS (`_find_connected_boxes`)
Recorremos las celdas ocupadas usando una cola (`collections.deque`) para agrupar celdas vecinas dentro de un rectángulo `(min_row, max_row, min_col, max_col)`.

* **Decisión clave de diseño (por qué usamos 8 direcciones y no 4):**
  En tablas con datos faltantes (`NaN`), es común que una fila tenga vacíos justo debajo de celdas llenas, formando un patrón en "tablero de ajedrez":
  * Fila 2: `[Laptop, vacío, 950]`
  * Fila 3: `[vacío,  15,    vacío]`
  Si solo miráramos arriba/abajo/izquierda/derecha (4 direcciones), la fila 2 y la fila 3 no se tocarían y la tabla se partiría en dos por error. Al incluir las **diagonales (8 direcciones)**, esas filas siguen unidas como una sola tabla, mientras que dos tablas separadas por **al menos 1 fila vacía o 1 columna vacía** jamás se tocan ni siquiera en diagonal (distancia mínima = 2).
* Además, `_merge_overlapping_boxes` une cualquier par de cajas cuyos rectángulos se solapen por celdas muy dispersas en el interior.

#### Paso C — Distinguir una Tabla 2D de un Título Combinado (`_classify_box`)
Aquí es donde entra en juego haber separado `value_coords` en el Paso A:
* Un título gigante combinado en `B2:I2` mide 8 columnas de ancho visualmente, pero en `value_coords` **solo tiene 1 valor real en esa fila**.
* `_classify_box` cuenta cuántas celdas con valor real hay por fila. Solo clasifica el bloque como `"table"` si tiene al menos `min_rows=2` filas con datos y al menos una fila con `min_cols=2` valores independientes. Todo lo demás (banners combinados, subtítulos en una sola columna, notas al pie) queda etiquetado limpiamente como `"note"`.

### 4. Cómo probarlo manualmente
Desde la carpeta `c:/Users/kiriz/Documents/antigravity/cool-babbage/xlclean`:

```powershell
# 1. Ejecutar todas las pruebas automáticas
uv run pytest -v

# 2. Probar el detector sobre el Excel caótico de ejemplo
uv run python -c "from xlclean import detect_blocks; print(*[(b.kind, b.excel_range, b.shape) for b in detect_blocks('tests/fixtures/reporte_trimestral_caotico.xlsx')], sep='\n')"
```

Salida esperada:
* `('note', 'B2:I3', (2, 8))` -> Título combinado y subtítulo ignorados como tabla.
* `('table', 'B5:E9', (5, 4))` -> Tabla 1 (ventas regionales).
* `('table', 'G5:I8', (4, 3))` -> Tabla 2 (resumen lateral por canal).
* `('table', 'B12:D15', (4, 3))` -> Tabla 3 (devoluciones apiladas abajo con encabezado combinado).
* `('note', 'B17', (1, 1))` -> Nota de auditoría al pie ignorada como tabla.


---

## Etapa 2 (2026-12-23): Encabezados Multinivel y Filas Trampa (`src/xlclean/headers.py`, `src/xlclean/totals.py`)

### 1. Qué problema resuelven estos módulos
Una vez que `islands.py` aísla el rectángulo de cada tabla, todavía quedan dos trampas clásicas de los reportes hechos para humanos:
1. **Encabezados en varios pisos con celdas combinadas:** Por ejemplo, `Ventas 2026` combinado encima de `Enero` y `Febrero`. Si solo lees la primera fila, obtienes columnas sin nombre (`Unnamed`); si solo lees la segunda, pierdes el contexto del grupo.
2. **Filas trampa mezcladas con los datos:** Filas intermedias de `Subtotal`, filas finales de `Total` (con `=SUM(...)` o valores fijos) y notas al pie pegadas directamente debajo de la tabla sin una fila en blanco de por medio. Si entran al `DataFrame`, duplican todas las sumas.

### 2. Archivos creados y modificados en esta etapa
* `src/xlclean/headers.py`: Detección de profundidad del encabezado y aplanado de jerarquías (`HeaderResult`, `extract_headers`, `flatten_header_levels`).
* `src/xlclean/totals.py`: Clasificación y separación de filas de datos, subtotales, totales y notas adjuntas (`ClassifiedRow`, `RowSplitResult`, `split_table_rows`).
* `src/xlclean/__init__.py`: Exportación pública de las nuevas funciones y tipos.
* `tests/test_headers.py` y `tests/test_totals.py`: Batería de pruebas unitarias para casos con combinaciones, fórmulas y notas adjuntas.

### 3. Cómo funciona la lógica paso a paso

#### A. Aplanado de encabezados (`src/xlclean/headers.py`)
1. **Expansión local de celdas combinadas (`_collect_block_merges`):** Dentro de los límites del `CellBlock`, propagamos el valor de la esquina superior izquierda de cada rango combinado no vacío a todas sus celdas y registramos qué filas tienen combinaciones horizontales o verticales.
2. **Cálculo de cuántas filas son encabezado (`_infer_header_row_count`):**
   * **Decisión de diseño (por qué usamos señales estructurales y no solo "hasta el primer número"):** Si una tabla de 1 encabezado tiene una primera fila de datos incompleta (ej. `["Laptop", None, None]`), buscar "hasta el primer número" absorbería por error a `"Laptop"` dentro del nombre de la columna. En cambio, avanzamos la profundidad del encabezado solo cuando:
     * Hay una combinación **horizontal** en la fila actual (un grupo padre siempre necesita subcolumnas debajo, incluso si los subencabezados son números como años `2025` y `2026`).
     * Hay una combinación **vertical** que inicia dentro del encabezado y no cubre filas con números, fechas o fórmulas.
     * Como respaldo para encabezados de 2 pisos sin combinar, verificamos que la fila 1 tenga menos celdas llenas que la fila 2, ambas sean puro texto y la fila 3 ya contenga datos tipados.
   * Por el mismo motivo, una combinación vertical que comienza *después* del encabezado (por ejemplo, `"Norte"` combinado en varias filas de datos) nunca expande el encabezado.
3. **Unión y limpieza (`flatten_header_levels`):** Para cada columna se unen los niveles no vacíos con `" - "` (configurable con `separator`). Se omiten repeticiones consecutivas iguales (para que una celda combinada verticalmente como `A1:A2 = "Region"` dé `"Region"` y no `"Region - Region"`), se normalizan saltos de línea/espacios, las columnas vacías reciben `col_N` y los nombres duplicados reciben sufijo `_2`, `_3`, etc.

#### B. Separación de filas trampa (`src/xlclean/totals.py`)
1. **Detección de notas al pie pegadas al final (`_is_attached_footnote`):** Recorremos las filas desde abajo hacia arriba mientras sean filas de una sola celda de texto con prefijo de nota (`Nota:`, `Fuente:`, `*`, `[1]`, etc.), una nota combinada horizontalmente o una frase larga al cierre de la tabla. Si aparece una etiqueta de total o una fila de datos real, el barrido se detiene.
2. **Detección de fórmulas verticales (`_classify_formula`):**
   * **Decisión de diseño (por qué distinguimos dirección vertical vs. horizontal):** Una tabla puede tener una columna calculada por fila como `=SUM(B2:C2)` en la fila 2; esa es una fila de datos válida, no un total. Por eso `_classify_formula` inspecciona las referencias dentro de `SUM`, `SUBTOTAL`, `AGGREGATE`, `SUMIF`, `AVERAGE`, `COUNT` (y sumas simples tipo `=C4+C6`) y solo las marca como resumen cuando abarcan filas distintas a la fila actual (`r1 != r2` o `r1 != current_row`).
3. **Detección por etiqueta (`_classify_label`):** Reconoce variantes como `Subtotal`, `Sub-total`, `Total`, `Total General`, `Gran Total` o `Suma` (ignorando tildes y puntuación final).
   * **Decisión de diseño (evitar falsos positivos en nombres reales):** Para coincidencias parciales de prefijo o sufijo (`"Total ..."`), exigimos que la fila tenga como máximo una celda descriptiva de texto (o una fórmula de resumen). Así, una fila real como `["Total Energies", "Madrid", "Energia", 5000]` permanece intacta en `data_rows`.
   * Cuando una fila dice explícitamente `"Subtotal ..."` pero usa `=SUM(...)` por debajo, prevalece la etiqueta `"subtotal"`.

### 4. Cómo probarlo manualmente
Desde la carpeta `c:/Users/kiriz/Documents/antigravity/cool-babbage/xlclean`:

```powershell
# 1. Ejecutar toda la suite de pruebas
uv run pytest -v

# 2. Inspeccionar encabezados aplanados y filas separadas sobre el Excel de ejemplo
uv run python -c "from xlclean import detect_tables, extract_headers, split_table_rows; ruta = 'tests/fixtures/reporte_trimestral_caotico.xlsx'; tablas = detect_tables(ruta, 'Resumen_Q1'); print('H1:', extract_headers(ruta, tablas[0]).columns); print('H3:', extract_headers(ruta, tablas[2]).columns); s1 = split_table_rows(ruta, tablas[0]); print('Data:', [r.values[0] for r in s1.data_rows], 'Summary:', [(r.kind, r.values[0]) for r in s1.summary_rows])"
```

Salida esperada:
* `H1: ['Region', 'Enero', 'Febrero', 'Marzo']`
* `H3: ['Motivo - Motivo_Detalle', 'Metricas Devoluciones - Casos', 'Metricas Devoluciones - Monto_USD']`
* `Data: ['Norte', 'Sur', 'Este'] Summary: [('total', 'Total')]`