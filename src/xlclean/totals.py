"""Separate summary/total rows and attached footnotes from table data rows.

Human-formatted Excel tables often include intermediate ``Subtotal`` rows,
bottom ``Total`` rows (with ``=SUM(...)`` formulas or static values), and
footnotes placed immediately below the table with no blank separator row.
Filtering these out prevents double-counting when loading tables into DataFrames.
"""

from __future__ import annotations

import re
import unicodedata
from dataclasses import dataclass
from pathlib import Path
from typing import Literal

import openpyxl
from openpyxl.worksheet.worksheet import Worksheet

from xlclean.headers import extract_headers
from xlclean.islands import CellBlock, _is_non_empty

RowKind = Literal["data", "subtotal", "total", "footnote"]

_SUBTOTAL_EXACT = frozenset({
    "subtotal",
    "sub-total",
    "sub total",
    "subtotals",
    "subtotales",
})
_TOTAL_EXACT = frozenset({
    "total",
    "totales",
    "gran total",
    "grand total",
    "total general",
    "suma",
    "suma total",
    "sum",
})
_SUBTOTAL_PREFIXES = ("subtotal ", "sub-total ", "sub total ")
_SUBTOTAL_SUFFIXES = (" subtotal", " sub-total", " sub total")
_TOTAL_PREFIXES = (
    "total ",
    "totales ",
    "gran total ",
    "grand total ",
    "total general ",
    "suma ",
)
_TOTAL_SUFFIXES = (" total", " totales")

_AGG_FUNC_RE = re.compile(
    r"\b(SUBTOTAL|AGGREGATE|SUM|SUMA|SUMIF|SUMIFS|AVERAGE|PROMEDIO|COUNT|COUNTA)\s*\(([^()]*)\)",
    re.IGNORECASE,
)
_RANGE_RE = re.compile(
    r"(?:[A-Z0-9_'\s]+!)?\$?([A-Z]{1,3})\$?(\d+)\s*:\s*\$?([A-Z]{1,3})\$?(\d+)",
    re.IGNORECASE,
)
_CELL_REF_RE = re.compile(
    r"(?:[A-Z0-9_'\s]+!)?\$?([A-Z]{1,3})\$?(\d+)",
    re.IGNORECASE,
)
_FOOTNOTE_PREFIX_RE = re.compile(
    r"^(?:\*+|†|\[\d+\]|\(\d+\)|(?:nota|notas|note|notes|fuente|fuentes|"
    r"source|sources|obs|observacion|observaciones|aclaracion|aclaraciones|"
    r"disclaimer)\s*[:\-])",
    re.IGNORECASE,
)


@dataclass(frozen=True)
class ClassifiedRow:
    """A table row with its 1-based Excel row index and semantic role."""

    row_index: int
    kind: RowKind
    values: tuple[object, ...]
    reason: str | None = None


@dataclass(frozen=True)
class RowSplitResult:
    """Data rows separated from summary/total rows and attached footnotes."""

    data_rows: list[ClassifiedRow]
    summary_rows: list[ClassifiedRow]
    footnote_rows: list[ClassifiedRow]


def _strip_accents(text: str) -> str:
    """Fold accented characters to ASCII equivalents for keyword matching."""
    normalized = unicodedata.normalize("NFKD", text)
    return "".join(ch for ch in normalized if not unicodedata.combining(ch))


def _normalize_label(text: str) -> str:
    """Lowercase, fold accents, collapse spaces, and trim trailing punctuation."""
    folded = _strip_accents(text).lower()
    collapsed = " ".join(folded.split())
    return collapsed.rstrip(":.- ").strip()


def _is_formula(value: object) -> bool:
    return isinstance(value, str) and value.lstrip().startswith("=")


def _classify_formula(value: object, current_row: int) -> tuple[RowKind, str] | None:
    """Detect vertical aggregation formulas while ignoring row-level formulas.

    A horizontal formula such as ``=SUM(B6:D6)`` on row 6 computes a row total
    column and belongs to a valid data record. Only vertical formulas that span
    other rows (e.g. ``=SUM(C6:C8)`` or ``=C4+C6``) mark a summary row.
    """
    if not _is_formula(value):
        return None

    formula = str(value).lstrip()

    for match in _AGG_FUNC_RE.finditer(formula):
        func_name = match.group(1).upper()
        args = match.group(2)

        for rng in _RANGE_RE.finditer(args):
            r1, r2 = int(rng.group(2)), int(rng.group(4))
            if r1 != r2 or r1 != current_row:
                kind: RowKind = "subtotal" if func_name == "SUBTOTAL" else "total"
                return kind, f"vertical {func_name} formula"

        col_rows: dict[str, set[int]] = {}
        for cell_ref in _CELL_REF_RE.finditer(args):
            col = cell_ref.group(1).upper()
            row_num = int(cell_ref.group(2))
            if row_num != current_row:
                col_rows.setdefault(col, set()).add(row_num)

        if any(len(rows) >= 2 for rows in col_rows.values()):
            kind = "subtotal" if func_name == "SUBTOTAL" else "total"
            return kind, f"vertical {func_name} formula"

    # Handle explicit column additions like "=C4+C6" (exclude row-level *, /, -)
    expr = formula[1:].strip()
    if "+" in expr and not any(op in expr for op in ("*", "/", "-", "(")):
        col_rows = {}
        for cell_ref in _CELL_REF_RE.finditer(expr):
            col = cell_ref.group(1).upper()
            row_num = int(cell_ref.group(2))
            if row_num != current_row:
                col_rows.setdefault(col, set()).add(row_num)
        if any(len(rows) >= 2 for rows in col_rows.values()):
            return "total", "vertical addition formula"

    return None


def _classify_label(values: tuple[object, ...], has_summary_formula: bool) -> tuple[RowKind, str] | None:
    """Detect subtotal/total keywords in descriptive text cells of a row."""
    text_cells: list[str] = []
    for v in values:
        if _is_non_empty(v) and isinstance(v, str) and not _is_formula(v):
            text_cells.append(v)

    if not text_cells:
        return None

    # Requiring a single text cell (or a summary formula) for prefix/suffix matches
    # avoids misclassifying real names like ["Total Energies", "Madrid", 5000].
    single_text_row = len(text_cells) == 1

    for raw_text in text_cells:
        norm = _normalize_label(raw_text)
        if not norm:
            continue

        if norm in _SUBTOTAL_EXACT:
            return "subtotal", f"label '{raw_text.strip()}'"
        if single_text_row or has_summary_formula:
            if norm.startswith(_SUBTOTAL_PREFIXES) or norm.endswith(_SUBTOTAL_SUFFIXES):
                return "subtotal", f"label '{raw_text.strip()}'"

    for raw_text in text_cells:
        norm = _normalize_label(raw_text)
        if not norm:
            continue

        if norm in _TOTAL_EXACT:
            return "total", f"label '{raw_text.strip()}'"
        if single_text_row or has_summary_formula:
            if norm.startswith(_TOTAL_PREFIXES) or norm.endswith(_TOTAL_SUFFIXES):
                return "total", f"label '{raw_text.strip()}'"

    return None


def _horizontally_merged_rows_in_block(ws: Worksheet, block: CellBlock) -> set[int]:
    """Return 1-based row indices inside the block that have a horizontal merge."""
    merged_rows: set[int] = set()
    for mrange in ws.merged_cells.ranges:
        if (
            mrange.max_row < block.min_row
            or mrange.min_row > block.max_row
            or mrange.max_col < block.min_col
            or mrange.min_col > block.max_col
        ):
            continue
        c_start = max(mrange.min_col, block.min_col)
        c_end = min(mrange.max_col, block.max_col)
        if c_end > c_start:
            for r in range(max(mrange.min_row, block.min_row), min(mrange.max_row, block.max_row) + 1):
                merged_rows.add(r)
    return merged_rows


def _is_attached_footnote(
    values: tuple[object, ...],
    row_index: int,
    horiz_merged_rows: set[int],
) -> str | None:
    """Return a reason string if a trailing row is an attached footnote."""
    non_empty = [v for v in values if _is_non_empty(v)]
    if len(non_empty) != 1:
        return None

    val = non_empty[0]
    if not isinstance(val, str) or _is_formula(val):
        return None

    text = " ".join(val.split())
    folded = _strip_accents(text)

    if _FOOTNOTE_PREFIX_RE.match(folded):
        return "footnote prefix"
    if len(values) < 2:
        return None
    if row_index in horiz_merged_rows:
        return "horizontally merged trailing note"
    if len(text.split()) >= 4 and (":" in text or text.endswith(".")):
        return "trailing prose note"

    return None


def split_table_rows(
    source: str | Path | Worksheet,
    block: CellBlock,
    *,
    data_start_row: int | None = None,
) -> RowSplitResult:
    """Separate data rows from subtotal/total rows and attached footnotes.

    Args:
        source: Path to an `.xlsx` file or an already-loaded openpyxl Worksheet.
        block: Table ``CellBlock`` returned by ``detect_tables``.
        data_start_row: Optional 1-based Excel row where data begins. When
            omitted, ``extract_headers`` infers the header boundary.

    Returns:
        ``RowSplitResult`` containing ``data_rows``, ``summary_rows``, and
        ``footnote_rows`` in top-to-bottom order.
    """
    workbook = None
    if isinstance(source, Worksheet):
        ws = source
    else:
        workbook = openpyxl.load_workbook(source, data_only=False)
        ws = workbook[block.sheet_name]

    try:
        start_row = (
            data_start_row
            if data_start_row is not None
            else extract_headers(ws, block).data_start_row
        )
        horiz_merged_rows = _horizontally_merged_rows_in_block(ws, block)

        raw_rows: list[tuple[int, tuple[object, ...]]] = []
        for r in range(start_row, block.max_row + 1):
            values = tuple(
                ws.cell(row=r, column=c).value
                for c in range(block.min_col, block.max_col + 1)
            )
            if any(_is_non_empty(v) for v in values):
                raw_rows.append((r, values))

        # Detect trailing attached footnotes bottom-up before classifying body rows
        footnote_row_reasons: dict[int, str] = {}
        for r, values in reversed(raw_rows):
            reason = _is_attached_footnote(values, r, horiz_merged_rows)
            if reason is None:
                break
            if reason != "footnote prefix" and _classify_label(values, has_summary_formula=False) is not None:
                break
            footnote_row_reasons[r] = reason

        data_rows: list[ClassifiedRow] = []
        summary_rows: list[ClassifiedRow] = []
        footnote_rows: list[ClassifiedRow] = []

        for r, values in raw_rows:
            if r in footnote_row_reasons:
                footnote_rows.append(
                    ClassifiedRow(
                        row_index=r,
                        kind="footnote",
                        values=values,
                        reason=footnote_row_reasons[r],
                    )
                )
                continue

            formula_match: tuple[RowKind, str] | None = None
            for v in values:
                formula_match = _classify_formula(v, current_row=r)
                if formula_match is not None:
                    break

            label_match = _classify_label(
                values, has_summary_formula=formula_match is not None
            )

            # Label wins over generic SUM when a row is explicitly named "Subtotal"
            if label_match is not None:
                kind, reason = label_match
                summary_rows.append(
                    ClassifiedRow(row_index=r, kind=kind, values=values, reason=reason)
                )
            elif formula_match is not None:
                kind, reason = formula_match
                summary_rows.append(
                    ClassifiedRow(row_index=r, kind=kind, values=values, reason=reason)
                )
            else:
                data_rows.append(
                    ClassifiedRow(row_index=r, kind="data", values=values)
                )

        return RowSplitResult(
            data_rows=data_rows,
            summary_rows=summary_rows,
            footnote_rows=footnote_rows,
        )
    finally:
        if workbook is not None:
            workbook.close()
