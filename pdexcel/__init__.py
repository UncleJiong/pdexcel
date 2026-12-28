"""pdexcel: Export pandas DataFrames as formatted Excel tables, charts, and reports."""

from __future__ import annotations

from pdexcel.chart import Chart
from pdexcel.geometry import CellRange
from pdexcel.layout import LayoutManager
from pdexcel.sheet import Sheet
from pdexcel.shortcuts import to_excel
from pdexcel.styles import BUILTIN_PALETTES, ColorMap
from pdexcel.table import Table
from pdexcel.themes import BUILTIN_THEMES, Theme
from pdexcel.writer import ExcelWriter

__version__ = "0.2.0"

__all__ = [
    "BUILTIN_PALETTES",
    "BUILTIN_THEMES",
    "CellRange",
    "Chart",
    "ColorMap",
    "ExcelWriter",
    "LayoutManager",
    "Sheet",
    "Table",
    "Theme",
    "to_excel",
    "__version__",
]