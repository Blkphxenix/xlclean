"""xlclean: extract clean tables from human-formatted Excel sheets."""

from xlclean.islands import CellBlock, detect_blocks, detect_tables

__version__ = "0.1.0"
__all__ = [
    "CellBlock",
    "detect_blocks",
    "detect_tables",
]
