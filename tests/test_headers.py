"""Unit tests for multi-level and merged header flattening."""

from __future__ import annotations

from pathlib import Path

import openpyxl
import pytest

from fixtures_builder import build_messy_quarterly_report
from xlclean import detect_tables, extract_headers


def test_single_and_merged_headers_on_quarterly_fixture(tmp_path: Path) -> None:
    xlsx_path = build_messy_quarterly_report(tmp_path / "caotico.xlsx")
    tables = detect_tables(xlsx_path, sheet_name="Resumen_Q1")

    h1 = extract_headers(xlsx_path, tables[0])
    assert h1.header_rows == 1
    assert h1.data_start_row == 6
    assert h1.columns == ["Region", "Enero", "Febrero", "Marzo"]

    h3 = extract_headers(xlsx_path, tables[2])
    assert h3.header_rows == 2
    assert h3.data_start_row == 14
    assert h3.columns == [
        "Motivo - Motivo_Detalle",
        "Metricas Devoluciones - Casos",
        "Metricas Devoluciones - Monto_USD",
    ]


def test_vertical_and_horizontal_merges_deduplicate_same_label() -> None:
    wb = openpyxl.Workbook()
    ws = wb.active

    ws["A1"] = "Region"
    ws.merge_cells("A1:A2")
    ws["B1"] = "Ventas 2026"
    ws.merge_cells("B1:C1")
    ws["B2"] = "Enero"
    ws["C2"] = "Febrero"
    ws.append(["Norte", 14500, 15200])
    ws.append(["Sur", 9800, 10450])

    tables = detect_tables(ws)
    assert len(tables) == 1

    res = extract_headers(ws, tables[0])
    assert res.header_rows == 2
    assert res.data_start_row == 3
    assert res.columns == [
        "Region",
        "Ventas 2026 - Enero",
        "Ventas 2026 - Febrero",
    ]


def test_three_level_nested_merged_headers() -> None:
    wb = openpyxl.Workbook()
    ws = wb.active

    ws["A1"] = "Pais"
    ws.merge_cells("A1:A3")
    ws["B1"] = "2026"
    ws.merge_cells("B1:E1")
    ws["B2"] = "Q1"
    ws.merge_cells("B2:C2")
    ws["D2"] = "Q2"
    ws.merge_cells("D2:E2")
    ws["B3"], ws["C3"], ws["D3"], ws["E3"] = "Ene", "Feb", "Mar", "Abr"
    ws.append(["MX", 10, 20, 30, 40])

    tables = detect_tables(ws)
    res = extract_headers(ws, tables[0])
    assert res.header_rows == 3
    assert res.data_start_row == 4
    assert res.columns == [
        "Pais",
        "2026 - Q1 - Ene",
        "2026 - Q1 - Feb",
        "2026 - Q2 - Mar",
        "2026 - Q2 - Abr",
    ]


def test_numeric_subheaders_under_horizontal_merge() -> None:
    wb = openpyxl.Workbook()
    ws = wb.active

    ws["A1"] = "Producto"
    ws.merge_cells("A1:A2")
    ws["B1"] = "Ventas"
    ws.merge_cells("B1:C1")
    ws["B2"] = 2025
    ws["C2"] = 2026
    ws.append(["Laptop", 500, 620])

    tables = detect_tables(ws)
    res = extract_headers(ws, tables[0])
    assert res.header_rows == 2
    assert res.columns == ["Producto", "Ventas - 2025", "Ventas - 2026"]


def test_unmerged_two_row_group_header() -> None:
    wb = openpyxl.Workbook()
    ws = wb.active

    ws.append([None, "Q1", None])
    ws.append(["Item", "Ene", "Feb"])
    ws.append(["A", 100, 200])

    tables = detect_tables(ws)
    res = extract_headers(ws, tables[0])
    assert res.header_rows == 2
    assert res.columns == ["Item", "Q1 - Ene", "Feb"]


def test_sparse_first_data_row_is_not_absorbed_into_header() -> None:
    wb = openpyxl.Workbook()
    ws = wb.active

    ws.append(["Producto", "Stock", "Precio"])
    ws.append(["Laptop", None, None])
    ws.append(["Monitor", 8, 220])

    tables = detect_tables(ws)
    res = extract_headers(ws, tables[0])
    assert res.header_rows == 1
    assert res.data_start_row == 2
    assert res.columns == ["Producto", "Stock", "Precio"]


def test_vertical_merge_in_data_rows_does_not_expand_header() -> None:
    wb = openpyxl.Workbook()
    ws = wb.active

    ws.append(["Region", "Producto", "Monto"])
    ws.append(["Norte", "Laptop", 1000])
    ws.append([None, "Monitor", 400])
    ws.merge_cells("A2:A3")

    tables = detect_tables(ws)
    res = extract_headers(ws, tables[0])
    assert res.header_rows == 1
    assert res.data_start_row == 2
    assert res.columns == ["Region", "Producto", "Monto"]


def test_whitespace_cleanup_blank_and_duplicate_column_names() -> None:
    wb = openpyxl.Workbook()
    ws = wb.active

    ws.append([None, "  Ventas\n   2026  ", "Monto", "Monto"])
    ws.append(["a", 1, 2, 3])

    tables = detect_tables(ws)
    res = extract_headers(ws, tables[0])
    assert res.columns == ["col_1", "Ventas 2026", "Monto", "Monto_2"]


def test_custom_separator_and_explicit_header_rows() -> None:
    wb = openpyxl.Workbook()
    ws = wb.active

    ws["A1"] = "Grupo"
    ws.merge_cells("A1:B1")
    ws["A2"] = "X"
    ws["B2"] = "Y"
    ws.append([1, 2])

    tables = detect_tables(ws)
    res = extract_headers(ws, tables[0], separator=".", header_rows=2)
    assert res.columns == ["Grupo.X", "Grupo.Y"]

    with pytest.raises(ValueError):
        extract_headers(ws, tables[0], header_rows=0)
    with pytest.raises(ValueError):
        extract_headers(ws, tables[0], header_rows=5)
