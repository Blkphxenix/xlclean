"""Geometric detection of table islands inside messy Excel worksheets.

Human-formatted spreadsheets often place several independent tables, report
titles, and footnotes on the same sheet, separated by blank rows or columns.
This module locates each contiguous rectangular block and classifies whether
it is a 2D data table or a loose text note/title.
"""

from __future__ import annotations

from collections import deque
from dataclasses import dataclass
from pathlib import Path
from typing import Literal

import openpyxl
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

BlockKind = Literal["table", "note"]
Coord = tuple[int, int]


@dataclass(frozen=True)
class CellBlock:
    """A rectangular region of occupied cells detected on a worksheet.

    Coordinates are 1-based (matching Excel and openpyxl conventions).
    """

    sheet_name: str
    min_row: int
    max_row: int
    min_col: int
    max_col: int
    kind: BlockKind

    @property
    def num_rows(self) -> int:
        return self.max_row - self.min_row + 1

    @property
    def num_cols(self) -> int:
        return self.max_col - self.min_col + 1

    @property
    def shape(self) -> tuple[int, int]:
        return (self.num_rows, self.num_cols)

    @property
    def excel_range(self) -> str:
        start = f"{get_column_letter(self.min_col)}{self.min_row}"
        end = f"{get_column_letter(self.max_col)}{self.max_row}"
        if start == end:
            return start
        return f"{start}:{end}"


def _is_non_empty(value: object) -> bool:
    """Return True when a cell holds meaningful content (ignoring blank strings)."""
    if value is None:
        return False
    if isinstance(value, str) and value.strip() == "":
        return False
    return True


def _collect_occupied_coords(ws: Worksheet) -> tuple[set[Coord], set[Coord]]:
    """Collect coordinates of occupied cells and merged-range spans.

    Returns:
        value_coords: cells that directly contain a non-empty value.
        grid_coords: value_coords expanded across non-empty merged ranges so
            headers merged across columns stay connected to their table.
    """
    value_coords: set[Coord] = set()
    for row in ws.iter_rows(values_only=False):
        for cell in row:
            if _is_non_empty(cell.value):
                value_coords.add((cell.row, cell.column))

    grid_coords = set(value_coords)
    for merged_range in ws.merged_cells.ranges:
        top_left = (merged_range.min_row, merged_range.min_col)
        if top_left in value_coords:
            for r in range(merged_range.min_row, merged_range.max_row + 1):
                for c in range(merged_range.min_col, merged_range.max_col + 1):
                    grid_coords.add((r, c))

    return value_coords, grid_coords


def _find_connected_boxes(grid_coords: set[Coord]) -> list[tuple[int, int, int, int]]:
    """Group adjacent coordinates (including diagonals) into bounding boxes.

    Using 8-directional adjacency keeps a single table intact even when interior
    missing values create a checkerboard pattern across consecutive rows, while
    still separating any two blocks divided by at least one blank row or column.
    """
    visited: set[Coord] = set()
    boxes: list[tuple[int, int, int, int]] = []
    neighbor_offsets = (
        (-1, -1), (-1, 0), (-1, 1),
        (0, -1),           (0, 1),
        (1, -1),  (1, 0),  (1, 1),
    )

    for start in grid_coords:
        if start in visited:
            continue

        queue: deque[Coord] = deque([start])
        visited.add(start)

        min_r = max_r = start[0]
        min_c = max_c = start[1]

        while queue:
            r, c = queue.popleft()
            if r < min_r:
                min_r = r
            if r > max_r:
                max_r = r
            if c < min_c:
                min_c = c
            if c > max_c:
                max_c = c

            for dr, dc in neighbor_offsets:
                neighbor = (r + dr, c + dc)
                if neighbor in grid_coords and neighbor not in visited:
                    visited.add(neighbor)
                    queue.append(neighbor)

        boxes.append((min_r, max_r, min_c, max_c))

    return _merge_overlapping_boxes(boxes)


def _boxes_overlap(
    a: tuple[int, int, int, int],
    b: tuple[int, int, int, int],
) -> bool:
    """Return True if two (min_row, max_row, min_col, max_col) boxes intersect."""
    a_min_r, a_max_r, a_min_c, a_max_c = a
    b_min_r, b_max_r, b_min_c, b_max_c = b
    rows_intersect = a_min_r <= b_max_r and b_min_r <= a_max_r
    cols_intersect = a_min_c <= b_max_c and b_min_c <= a_max_c
    return rows_intersect and cols_intersect


def _merge_overlapping_boxes(
    boxes: list[tuple[int, int, int, int]],
) -> list[tuple[int, int, int, int]]:
    """Consolidate bounding boxes that overlap due to sparse interior cells."""
    merged = list(boxes)
    changed = True

    while changed:
        changed = False
        next_pass: list[tuple[int, int, int, int]] = []

        while merged:
            current = merged.pop(0)
            i = 0
            while i < len(merged):
                other = merged[i]
                if _boxes_overlap(current, other):
                    current = (
                        min(current[0], other[0]),
                        max(current[1], other[1]),
                        min(current[2], other[2]),
                        max(current[3], other[3]),
                    )
                    merged.pop(i)
                    changed = True
                else:
                    i += 1
            next_pass.append(current)

        merged = next_pass

    return sorted(merged, key=lambda box: (box[0], box[2]))


def _classify_box(
    box: tuple[int, int, int, int],
    value_coords: set[Coord],
    min_rows: int,
    min_cols: int,
) -> BlockKind:
    """Classify a bounding box as 'table' or 'note'.

    A merged banner title (e.g. B2:F2) spans 5 columns visually, but only holds
    a single underlying value cell in row 2. Counting actual value cells per row
    reliably distinguishes true 2D tables from wide merged titles or footnotes.
    """
    min_r, max_r, min_c, max_c = box
    if (max_r - min_r + 1) < min_rows:
        return "note"

    populated_rows = 0
    max_values_in_row = 0

    for r in range(min_r, max_r + 1):
        row_count = sum(1 for c in range(min_c, max_c + 1) if (r, c) in value_coords)
        if row_count > 0:
            populated_rows += 1
        if row_count > max_values_in_row:
            max_values_in_row = row_count

    if populated_rows >= min_rows and max_values_in_row >= min_cols:
        return "table"
    return "note"


def detect_blocks(
    source: str | Path | Worksheet,
    sheet_name: str | None = None,
    *,
    min_rows: int = 2,
    min_cols: int = 2,
) -> list[CellBlock]:
    """Detect all contiguous cell islands (tables and notes) on a worksheet.

    Args:
        source: Path to an `.xlsx` file or an already-loaded openpyxl Worksheet.
        sheet_name: Sheet to inspect when `source` is a file path (defaults to
            the active worksheet).
        min_rows: Minimum populated rows required to classify a block as a table.
        min_cols: Minimum populated columns in at least one row for a table.

    Returns:
        Blocks sorted top-to-bottom, left-to-right.
    """
    workbook = None
    if isinstance(source, Worksheet):
        ws = source
    else:
        workbook = openpyxl.load_workbook(source, data_only=False)
        ws = workbook[sheet_name] if sheet_name is not None else workbook.active

    try:
        value_coords, grid_coords = _collect_occupied_coords(ws)
        if not grid_coords:
            return []

        boxes = _find_connected_boxes(grid_coords)
        blocks: list[CellBlock] = []
        for box in boxes:
            kind = _classify_box(box, value_coords, min_rows=min_rows, min_cols=min_cols)
            blocks.append(
                CellBlock(
                    sheet_name=ws.title,
                    min_row=box[0],
                    max_row=box[1],
                    min_col=box[2],
                    max_col=box[3],
                    kind=kind,
                )
            )
        return blocks
    finally:
        if workbook is not None:
            workbook.close()


def detect_tables(
    source: str | Path | Worksheet,
    sheet_name: str | None = None,
    *,
    min_rows: int = 2,
    min_cols: int = 2,
) -> list[CellBlock]:
    """Return only blocks classified as 2D data tables on a worksheet."""
    all_blocks = detect_blocks(
        source,
        sheet_name=sheet_name,
        min_rows=min_rows,
        min_cols=min_cols,
    )
    return [block for block in all_blocks if block.kind == "table"]
