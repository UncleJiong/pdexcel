"""Backwards-compatibility re-exports for ``pdexcel.core``.

All functionality now lives in dedicated modules (:mod:`pdexcel.geometry`,
:mod:`pdexcel.styles`, :mod:`pdexcel.themes`, :mod:`pdexcel.layout`,
:mod:`pdexcel.table`, :mod:`pdexcel.chart`, :mod:`pdexcel.sheet`,
:mod:`pdexcel.writer`, :mod:`pdexcel.shortcuts`).
"""

from __future__ import annotations

from pdexcel.chart import Chart
from pdexcel.geometry import (
    CellRange,
    col_to_name,
    fill_none as _fillnone_,
    num2row,
    range_to_py,
    range_to_xl,
    unique_name as _add_suffix_,
)
from pdexcel.layout import LayoutManager
from pdexcel.sheet import Sheet
from pdexcel.shortcuts import to_excel
from pdexcel.styles import BUILTIN_PALETTES, ColorMap, FormatRegistry
from pdexcel.table import Table
from pdexcel.themes import BUILTIN_THEMES, Theme
from pdexcel.writer import ExcelWriter

__all__ = [
    "BUILTIN_PALETTES",
    "BUILTIN_THEMES",
    "CellRange",
    "Chart",
    "ColorMap",
    "ExcelWriter",
    "FormatRegistry",
    "LayoutManager",
    "Sheet",
    "Table",
    "Theme",
    "col_to_name",
    "num2row",
    "range_to_py",
    "range_to_xl",
    "to_excel",
    "_add_suffix_",
    "_fillnone_",
]