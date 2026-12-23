# Roadmap de Desarrollo — `xlclean`

Librería en Python para detectar y limpiar tablas reales dentro de hojas de Excel diseñadas para lectura humana (varias tablas por hoja, títulos flotantes, celdas combinadas y filas de totales).

## Estado de Etapas Semanales

- [x] **Etapa 1 — Base y Detector de Islas (`src/xlclean/islands.py`)** *(Completada: 2026-12-16)*
  - Estructura del paquete Python, configuración de pruebas con `pytest` y generador de Excels de prueba.
  - Algoritmo geométrico de detección de bloques rectangulares separados por filas y columnas vacías, filtrando títulos sueltos y notas al pie.
- [x] **Etapa 2 — Encabezados Combinados y Filas Trampa (`src/xlclean/headers.py`, `src/xlclean/totals.py`)** *(Completada: 2026-12-23)*
  - Aplanado de encabezados multinivel con celdas combinadas (ej. `Ventas 2026` + `Enero` -> `Ventas 2026 - Enero`).
  - Separación automática de filas `Subtotal`, `Total` y fórmulas `SUM(...)` para evitar duplicar cifras.
- [ ] **Etapa 3 — Limpieza de Tipos, API Pública y Radiografía Visual (`src/xlclean/cleaning.py`, `src/xlclean/preview.py`)**
  - Normalización de monedas en texto y fechas mixtas.
  - Función principal `xlclean.extract("archivo.xlsx")` y reporte HTML coloreado de diagnóstico de celdas.
- [ ] **Etapa 4 — Empaque Open-Source para GitHub**
  - Documentación principal con comparativa antes/después, notebook interactivo para Google Colab y suite final de validación.
