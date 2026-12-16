"""Helper to generate realistic messy Excel files for testing and manual inspection."""

from __future__ import annotations

from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Font


def build_messy_quarterly_report(output_path: str | Path) -> Path:
    """Create an Excel workbook with floating titles, 3 separate tables, and footnotes.

    Layout on sheet 'Resumen_Q1':
    - B2:I2 (merged) + B3: Decorative report title and subtitle -> 'note'
    - B5:E9: Regional sales table (with a missing value inside) -> 'table'
    - G5:I8: Side-by-side channel summary table -> 'table'
    - B12:D15: Stacked returns table with a merged top header -> 'table'
    - B17: Loose audit footnote -> 'note'
    """
    path = Path(output_path)
    path.parent.mkdir(parents=True, exist_ok=True)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Resumen_Q1"

    # 1. Floating merged banner title + subtitle (separated from tables by row 4)
    ws["B2"] = "REPORTE CONSOLIDADO DE OPERACIONES - Q1 2026"
    ws.merge_cells("B2:I2")
    ws["B2"].font = Font(bold=True, size=13)
    ws["B2"].alignment = Alignment(horizontal="center")
    ws["B3"] = "Departamento de Finanzas (cifras expresadas en USD)"

    # 2. Table 1 (B5:E9) - Regional sales with a missing value in C7
    table1 = [
        ["Region", "Enero", "Febrero", "Marzo"],
        ["Norte", 14500, 15200, 16100],
        ["Sur", None, 9800, 10450],
        ["Este", 11200, 11900, 12300],
        ["Total", "=SUM(C6:C8)", "=SUM(D6:D8)", "=SUM(E6:E8)"],
    ]
    for r_offset, row_values in enumerate(table1):
        for c_offset, val in enumerate(row_values):
            ws.cell(row=5 + r_offset, column=2 + c_offset, value=val)

    # 3. Table 2 (G5:I8) - Side-by-side channel summary (column F is empty)
    table2 = [
        ["Canal", "Pedidos", "Ticket_Prom"],
        ["Web", 420, 85.5],
        ["Tienda", 310, 112.0],
        ["Mayorista", 45, 940.0],
    ]
    for r_offset, row_values in enumerate(table2):
        for c_offset, val in enumerate(row_values):
            ws.cell(row=5 + r_offset, column=7 + c_offset, value=val)

    # 4. Table 3 (B12:D15) - Stacked below Table 1 (rows 10-11 empty), with merged header
    ws["B12"] = "Motivo"
    ws["C12"] = "Metricas Devoluciones"
    ws.merge_cells("C12:D12")
    sub_rows = [
        ["Motivo_Detalle", "Casos", "Monto_USD"],
        ["Defecto fabrica", 14, 1260],
        ["Retraso envio", 23, 890],
    ]
    for r_offset, row_values in enumerate(sub_rows):
        for c_offset, val in enumerate(row_values):
            ws.cell(row=13 + r_offset, column=2 + c_offset, value=val)

    # 5. Loose footnote at the bottom (row 16 is empty)
    ws["B17"] = "Nota: cifras preliminares sujetas a cierre contable."

    wb.save(path)
    wb.close()
    return path


if __name__ == "__main__":
    target = Path(__file__).parent / "fixtures" / "reporte_trimestral_caotico.xlsx"
    created = build_messy_quarterly_report(target)
    print(f"Created sample fixture at: {created}")
