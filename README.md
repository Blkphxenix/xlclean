# xlclean

[![CI](https://github.com/Blkphxenix/xlclean/actions/workflows/ci.yml/badge.svg)](https://github.com/Blkphxenix/xlclean/actions/workflows/ci.yml)
![Python](https://img.shields.io/badge/python-3.10%2B-3776AB?style=flat)
![License](https://img.shields.io/badge/license-MIT-E60012?style=flat)

Librería en Python para localizar y extraer tablas estructuradas (`pandas.DataFrame`) dentro de hojas de Excel diseñadas para lectura humana: reportes con títulos combinados, múltiples cuadros en la misma pestaña, columnas vacías intermedias y notas al pie.

---

## El Problema (Antes vs. Después)

Cuando un reporte financiero u operativo coloca varios cuadros en una sola hoja (`Resumen_Q1`), `pandas.read_excel()` lee toda la cuadrícula como una única tabla rota llena de columnas `Unnamed` y mezcla títulos con datos:

| Región en la Hoja (`Resumen_Q1`) | Contenido Real en Excel | Lectura Directa con `read_excel()` | Detección con `xlclean` |
| :--- | :--- | :--- | :--- |
| `B2:I3` | Título combinado del reporte | Encabezado falso + `NaN` en 7 columnas | Clasificado como `note` (ignorado en tablas) |
| `B5:E9` | Tabla principal de ventas regionales (`5 × 4`) | Mezclada con la tabla lateral y notas | Isla `table` aislada (`B5:E9`) |
| `G5:I8` | Tabla lateral de KPIs por canal (`4 × 3`) | Columnas `Unnamed: 6..8` desplazadas | Isla `table` independiente (`G5:I8`) |
| `B12:D15` | Cuadro inferior de costos (`4 × 3`) | Filas de texto apiladas bajo las ventas | Isla `table` independiente (`B12:D15`) |
| `B17` | Nota aclaratoria al pie | Fila basura al final del `DataFrame` | Clasificado como `note` |

---

## Uso Actual (`v0.1.0` — Detector Geométrico de Islas)

```python
from xlclean import detect_blocks, detect_tables

ruta = "tests/fixtures/reporte_trimestral_caotico.xlsx"

# Obtener únicamente los bloques que corresponden a tablas 2D reales
tablas = detect_tables(ruta, sheet_name="Resumen_Q1")
for t in tablas:
    print(f"{t.sheet_name}!{t.excel_range} -> shape={t.shape}")
# Resumen_Q1!B5:E9 -> shape=(5, 4)
# Resumen_Q1!G5:I8 -> shape=(4, 3)
# Resumen_Q1!B12:D15 -> shape=(4, 3)

# O inspeccionar tanto tablas como títulos/notas sueltas ('table' | 'note')
bloques = detect_blocks(ruta, sheet_name="Resumen_Q1")
```

El detector utiliza adyacencia de 8 direcciones sobre celdas ocupadas y rangos combinados no vacíos para mantener unida una tabla aunque tenga celdas internas faltantes, distinguiendo títulos anchos combinados (`B2:I3` con un solo valor real por fila) de tablas bidimensionales reales.

---

## Instalación y Pruebas Locales

Con [`uv`](https://docs.astral.sh/uv/) (recomendado):

```bash
git clone https://github.com/Blkphxenix/xlclean.git
cd xlclean
uv sync --extra dev
uv run pytest -v
```

Con `pip` estándar:

```bash
pip install -e ".[dev]"
pytest -v
```

---

## Hoja de Ruta y Arquitectura

El proyecto se desarrolla de manera incremental por etapas documentadas:

- **[`ROADMAP.md`](./ROADMAP.md):** Estado actual de las etapas (detección de islas, encabezados multinivel y filas de totales, normalización de tipos + API `xlclean.extract()`, y notebook demostrativo).
- **[`GUIA_DE_CODIGO.md`](./GUIA_DE_CODIGO.md):** Explicación técnica paso a paso de las decisiones de diseño y algoritmos internos.

---

## Licencia

Distribuido bajo licencia [MIT](./LICENSE).
