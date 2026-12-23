"""Unit tests for separating subtotal/total rows and attached footnotes."""

from __future__ import annotations

from pathlib import Path

import openpyxl

from fixtures_builder import build_messy_quarterly_report
from xlclean import detect_tables, split_table_rows


def test_quarterly_fixture_separates_total_sum_row(tmp_path: Path) -> None:
    xlsx_path = build_messy_quarterly_report(tmp_path / "caotico.xlsx")
    tables = detect_tables(xlsx_path, sheet_name="Resumen_Q1")

    split = split_table_rows(xlsx_path, tables[0])
    assert [r.values[0] for r in split.data_rows] == ["Norte", "Sur", "Este"]
    assert len(split.summary_rows) == 1
    assert split.summary_rows[0].kind == "total"
    assert split.summary_rows[0].row_index == 9
    assert split.footnote_rows == []


def test_separates_subtotals_and_grand_total_with_and_without_formulas() -> None:
    wb = openpyxl.Workbook()
    ws = wb.active

    ws.append(["Region", "Producto", "Monto"])
    ws.append(["Norte", "A", 100])
    ws.append(["Norte", "B", 200])
    ws.append(["Subtotal Norte", None, "=SUM(C2:C3)"])
    ws.append(["Sur", "A", 150])
    ws.append(["Sub-total Sur", None, 150])
    ws.append(["Total General", None, "=C4+C6"])

    tables = detect_tables(ws)
    split = split_table_rows(ws, tables[0])

    assert [r.values[:2] for r in split.data_rows] == [
        ("Norte", "A"),
        ("Norte", "B"),
        ("Sur", "A"),
    ]
    assert [(r.kind, r.values[0]) for r in split.summary_rows] == [
        ("subtotal", "Subtotal Norte"),
        ("subtotal", "Sub-total Sur"),
        ("total", "Total General"),
    ]
    assert split.footnote_rows == []


def test_unlabeled_vertical_formulas_are_detected() -> None:
    wb = openpyxl.Workbook()
    ws = wb.active

    ws.append(["Item", "Q1", "Q2"])
    ws.append(["Laptop", 100, 120])
    ws.append(["Monitor", 50, 80])
    ws.append([None, "=SUBTOTAL(9, B2:B3)", "=SUBTOTAL(9, C2:C3)"])
    ws.append([None, "=SUM(B2:B3)", "=SUM(C2:C3)"])

    tables = detect_tables(ws)
    split = split_table_rows(ws, tables[0])

    assert len(split.data_rows) == 2
    assert [r.kind for r in split.summary_rows] == ["subtotal", "total"]


def test_horizontal_row_formulas_remain_in_data_rows() -> None:
    wb = openpyxl.Workbook()
    ws = wb.active

    ws.append(["Producto", "Ene", "Feb", "Total_Linea"])
    ws.append(["Laptop", 10, 20, "=SUM(B2:C2)"])
    ws.append(["Monitor", 5, 15, "=B3+C3"])
    ws.append(["Total", "=SUM(B2:B3)", "=SUM(C2:C3)", "=SUM(D2:D3)"])

    tables = detect_tables(ws)
    split = split_table_rows(ws, tables[0])

    assert [r.values[0] for r in split.data_rows] == ["Laptop", "Monitor"]
    assert len(split.summary_rows) == 1
    assert split.summary_rows[0].values[0] == "Total"


def test_separates_attached_footnotes_directly_below_table() -> None:
    wb = openpyxl.Workbook()
    ws = wb.active

    ws.append(["Region", "Enero", "Febrero"])
    ws.append(["Norte", 100, 200])
    ws.append(["Total", "=SUM(B2:B2)", "=SUM(C2:C2)"])
    ws.append(["Nota: cifras expresadas en miles de pesos.", None, None])
    ws.append(["Fuente: ERP corporativo Q1.", None, None])

    tables = detect_tables(ws)
    split = split_table_rows(ws, tables[0])

    assert [r.values[0] for r in split.data_rows] == ["Norte"]
    assert [r.values[0] for r in split.summary_rows] == ["Total"]
    assert len(split.footnote_rows) == 2
    assert all(r.kind == "footnote" for r in split.footnote_rows)


def test_merged_trailing_note_is_separated_as_footnote() -> None:
    wb = openpyxl.Workbook()
    ws = wb.active

    ws.append(["Canal", "Pedidos", "Monto"])
    ws.append(["Web", 40, 1200])
    ws.append(["Observaciones de cierre contable", None, None])
    ws.merge_cells("A3:C3")

    tables = detect_tables(ws)
    split = split_table_rows(ws, tables[0])

    assert [r.values[0] for r in split.data_rows] == ["Web"]
    assert len(split.footnote_rows) == 1
    assert split.footnote_rows[0].reason == "horizontally merged trailing note"


def test_does_not_drop_company_names_containing_total_or_short_sparse_rows() -> None:
    wb = openpyxl.Workbook()
    ws = wb.active

    ws.append(["Cliente", "Ciudad", "Sector", "Monto"])
    ws.append(["Total Energies", "Madrid", "Energia", 5000])
    ws.append(["Otro", None, None, None])

    tables = detect_tables(ws)
    split = split_table_rows(ws, tables[0])

    assert len(split.data_rows) == 2
    assert split.summary_rows == []
    assert split.footnote_rows == []
