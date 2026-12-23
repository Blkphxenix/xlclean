"""Multi-level and merged header extraction for detected Excel table blocks.

Human-formatted spreadsheets often spread column names across 2 or more rows
using merged category banners (e.g. ``Ventas 2026`` over ``Enero``, ``Febrero``).
This module detects the header depth of a ``CellBlock`` and flattens each
column's hierarchy into clean, unique column names.
"""

from __future__ import annotations

import datetime as dt
import re
from dataclasses import dataclass
from pathlib import Path

import openpyxl
from openpyxl.worksheet.worksheet import Worksheet

from xlclean.islands import CellBlock, _is_non_empty

_WHITESPACE_RE = re.compile(r"\s+")


@dataclass(frozen=True)
class HeaderResult:
    """Resolved column names and row boundaries for a table block."""

    columns: list[str]
    header_rows: int
    data_start_row: int
    raw_levels: list[tuple[str | None, ...]]


def _clean_label(value: object) -> str | None:
    """Normalize a cell value into a single-line header label, or None if blank."""
    if not _is_non_empty(value):
        return None
    text = _WHITESPACE_RE.sub(" ", str(value)).strip()
    return text if text else None


def _is_typed_data_value(value: object) -> bool:
    """Return True for numbers, dates, booleans, or formulas typical of data rows."""
    if isinstance(value, (bool, int, float, dt.date, dt.datetime, dt.time)):
        return True
    if isinstance(value, str) and value.lstrip().startswith("="):
        return True
    return False


def _collect_block_merges(
    ws: Worksheet,
    block: CellBlock,
) -> tuple[dict[tuple[int, int], object], set[int], dict[int, int]]:
    """Inspect merged ranges inside a block.

    Returns:
        merged_values: mapping of (row, col) -> top-left value for every cell
            inside a non-empty merged range intersecting the block.
        horizontal_merge_rows: rows that contain a horizontal merge (span >= 2 cols),
            which strongly signals a group header with sub-headers underneath.
        vertical_merge_end: mapping from a merge's start row to its max end row
            within the block when it spans >= 2 rows.
    """
    merged_values: dict[tuple[int, int], object] = {}
    horizontal_merge_rows: set[int] = set()
    vertical_merge_end: dict[int, int] = {}

    for mrange in ws.merged_cells.ranges:
        if (
            mrange.max_row < block.min_row
            or mrange.min_row > block.max_row
            or mrange.max_col < block.min_col
            or mrange.min_col > block.max_col
        ):
            continue

        top_left_val = ws.cell(row=mrange.min_row, column=mrange.min_col).value
        if not _is_non_empty(top_left_val):
            continue

        r_start = max(mrange.min_row, block.min_row)
        r_end = min(mrange.max_row, block.max_row)
        c_start = max(mrange.min_col, block.min_col)
        c_end = min(mrange.max_col, block.max_col)

        for r in range(r_start, r_end + 1):
            for c in range(c_start, c_end + 1):
                merged_values[(r, c)] = top_left_val

        if c_end > c_start:
            for r in range(r_start, r_end + 1):
                horizontal_merge_rows.add(r)

        if r_end > r_start:
            prev = vertical_merge_end.get(r_start, r_start)
            if r_end > prev:
                vertical_merge_end[r_start] = r_end

    return merged_values, horizontal_merge_rows, vertical_merge_end


def _read_raw_row(
    ws: Worksheet,
    block: CellBlock,
    row_idx: int,
    merged_values: dict[tuple[int, int], object],
) -> list[object]:
    """Read row values within block bounds, expanding merged header cells."""
    row: list[object] = []
    for c in range(block.min_col, block.max_col + 1):
        if (row_idx, c) in merged_values:
            row.append(merged_values[(row_idx, c)])
        else:
            row.append(ws.cell(row=row_idx, column=c).value)
    return row


def _row_has_typed_data(raw_row: list[object]) -> bool:
    """Return True if any cell in the row holds numeric, date, bool, or formula data."""
    return any(_is_typed_data_value(v) for v in raw_row)


def _infer_header_row_count(
    ws: Worksheet,
    block: CellBlock,
    merged_values: dict[tuple[int, int], object],
    horizontal_merge_rows: set[int],
    vertical_merge_end: dict[int, int],
) -> int:
    """Determine how many top rows of the block belong to the column header.

    Heuristics:
    - A horizontal merge in a header row (e.g. ``Ventas 2026`` across C12:D12)
      requires at least one sub-header row underneath it, even if that sub-row
      uses numeric labels like years (``2025``, ``2026``).
    - A vertical merge starting inside the header extends the header down to
      the merge's bottom row, as long as at least one data row remains below.
    - Without merges, if row 1 is sparser than row 2, both are pure text, and
      row 3 contains typed data, treat rows 1-2 as a two-level unmerged header.
    """
    if block.num_rows <= 1:
        return 1

    header_end = block.min_row
    max_possible_header_end = block.max_row - 1

    while header_end < max_possible_header_end:
        extended = False

        if header_end in horizontal_merge_rows:
            header_end += 1
            extended = True

        v_end = vertical_merge_end.get(header_end)
        if v_end is not None and v_end > header_end and v_end <= max_possible_header_end:
            span_rows = [
                _read_raw_row(ws, block, r, merged_values)
                for r in range(header_end + 1, v_end + 1)
            ]
            if not any(_row_has_typed_data(r) for r in span_rows):
                header_end = v_end
                extended = True

        if not extended:
            break

    # Fallback for unmerged two-row group headers (e.g. ["", "Q1", ""] / ["Item", "Ene", "Feb"])
    if header_end == block.min_row and block.num_rows >= 3:
        row1 = _read_raw_row(ws, block, block.min_row, merged_values)
        row2 = _read_raw_row(ws, block, block.min_row + 1, merged_values)
        row3 = _read_raw_row(ws, block, block.min_row + 2, merged_values)

        row1_filled = sum(1 for v in row1 if _is_non_empty(v))
        row2_filled = sum(1 for v in row2 if _is_non_empty(v))

        if (
            0 < row1_filled < row2_filled
            and not _row_has_typed_data(row1)
            and not _row_has_typed_data(row2)
            and _row_has_typed_data(row3)
        ):
            header_end = block.min_row + 1

    return header_end - block.min_row + 1


def _deduplicate_names(names: list[str]) -> list[str]:
    """Ensure every column name is unique without colliding with existing names."""
    used: set[str] = set()
    result: list[str] = []

    for name in names:
        candidate = name
        if candidate in used:
            suffix = 2
            while f"{name}_{suffix}" in used:
                suffix += 1
            candidate = f"{name}_{suffix}"
        used.add(candidate)
        result.append(candidate)

    return result


def flatten_header_levels(
    levels: list[list[str | None]],
    *,
    separator: str = " - ",
) -> list[str]:
    """Join multi-row header labels per column, skipping blanks and consecutive repeats."""
    if not levels:
        return []

    num_cols = len(levels[0])
    flattened: list[str] = []

    for col_idx in range(num_cols):
        parts: list[str] = []
        for row_levels in levels:
            label = row_levels[col_idx]
            if label is None:
                continue
            # Avoid "Motivo - Motivo" when a cell is merged vertically across header rows
            if parts and parts[-1].casefold() == label.casefold():
                continue
            parts.append(label)

        if parts:
            flattened.append(separator.join(parts))
        else:
            flattened.append(f"col_{col_idx + 1}")

    return _deduplicate_names(flattened)


def extract_headers(
    source: str | Path | Worksheet,
    block: CellBlock,
    *,
    separator: str = " - ",
    header_rows: int | None = None,
) -> HeaderResult:
    """Detect and flatten multi-level / merged headers for a detected table block.

    Args:
        source: Path to an `.xlsx` file or an already-loaded openpyxl Worksheet.
        block: Table ``CellBlock`` whose top rows contain the headers.
        separator: String used to join parent and child header levels.
        header_rows: Optional explicit number of header rows. When ``None``,
            header depth is inferred from merged ranges and cell types.

    Returns:
        ``HeaderResult`` with flattened column names and the 1-based Excel row
        where table data begins.
    """
    if header_rows is not None and header_rows < 1:
        raise ValueError("header_rows must be >= 1")
    if header_rows is not None and header_rows > block.num_rows:
        raise ValueError("header_rows cannot exceed the number of rows in the block")

    workbook = None
    if isinstance(source, Worksheet):
        ws = source
    else:
        workbook = openpyxl.load_workbook(source, data_only=False)
        ws = workbook[block.sheet_name]

    try:
        merged_values, horiz_rows, vert_end = _collect_block_merges(ws, block)

        if header_rows is None:
            resolved_rows = _infer_header_row_count(
                ws, block, merged_values, horiz_rows, vert_end
            )
        else:
            resolved_rows = header_rows

        raw_levels: list[tuple[str | None, ...]] = []
        level_lists: list[list[str | None]] = []

        for offset in range(resolved_rows):
            row_idx = block.min_row + offset
            raw_row = _read_raw_row(ws, block, row_idx, merged_values)
            cleaned = [_clean_label(v) for v in raw_row]
            raw_levels.append(tuple(cleaned))
            level_lists.append(cleaned)

        columns = flatten_header_levels(level_lists, separator=separator)
        data_start_row = block.min_row + resolved_rows

        return HeaderResult(
            columns=columns,
            header_rows=resolved_rows,
            data_start_row=data_start_row,
            raw_levels=raw_levels,
        )
    finally:
        if workbook is not None:
            workbook.close()
