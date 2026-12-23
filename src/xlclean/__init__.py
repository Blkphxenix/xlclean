"""xlclean: extract clean tables from human-formatted Excel sheets."""

from xlclean.headers import HeaderResult, extract_headers, flatten_header_levels
from xlclean.islands import CellBlock, detect_blocks, detect_tables
from xlclean.totals import ClassifiedRow, RowKind, RowSplitResult, split_table_rows

__version__ = "0.1.0"
__all__ = [
    "CellBlock",
    "ClassifiedRow",
    "HeaderResult",
    "RowKind",
    "RowSplitResult",
    "detect_blocks",
    "detect_tables",
    "extract_headers",
    "flatten_header_levels",
    "split_table_rows",
]