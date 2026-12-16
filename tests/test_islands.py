"""Unit tests for geometric island detection on messy Excel worksheets."""

from __future__ import annotations

from pathlib import Path

import openpyxl

from fixtures_builder import build_messy_quarterly_report
from xlclean import detect_blocks, detect_tables


def test_detects_three_tables_and_ignores_titles_and_footnotes(tmp_path: Path) -> None:
    xlsx_path = build_messy_quarterly_report(tmp_path / "caotico.xlsx")

    all_blocks = detect_blocks(xlsx_path, sheet_name="Resumen_Q1")
    tables = detect_tables(xlsx_path, sheet_name="Resumen_Q1")

    assert [b.excel_range for b in tables] == ["B5:E9", "G5:I8", "B12:D15"]

    notes = [b for b in all_blocks if b.kind == "note"]
    assert [b.excel_range for b in notes] == ["B2:I3", "B17"]


def test_sparse_table_with_missing_interior_cells_stays_single_island() -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Datos_Incompletos"

    # Header connects columns B..D, while interior rows have missing cells
    ws.append([None, "Producto", "Stock", "Precio"])
    ws.append([None, "Laptop", None, 950])
    ws.append([None, None, 15, None])
    ws.append([None, "Monitor", 8, 220])

    tables = detect_tables(ws)
    assert len(tables) == 1
    assert tables[0].excel_range == "B1:D4"
    assert tables[0].shape == (4, 3)


def test_empty_worksheet_returns_no_blocks() -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"] = "   "  # whitespace-only cell should be treated as empty

    assert detect_blocks(ws) == []
    assert detect_tables(ws) == []
