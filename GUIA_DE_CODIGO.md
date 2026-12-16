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
