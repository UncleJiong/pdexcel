"""ExcelWriter wrapper managing workbook lifecycle, themes, pandas 1.x–3.x compatibility, and Sheets."""

from __future__ import annotations

import io
import os
from collections.abc import Mapping
from typing import TYPE_CHECKING, Any
from warnings import warn

import pandas as pd

from pdexcel.sheet import Sheet
from pdexcel.styles import FormatRegistry
from pdexcel.themes import Theme, resolve_theme

if TYPE_CHECKING:
    from pdexcel.chart import Chart
    from pdexcel.table import Table


class ExcelWriter:
    """High-level Excel workbook writer backed by ``pandas.ExcelWriter`` and ``xlsxwriter``."""

    def __init__(
        self,
        file_path: (
            str
            | os.PathLike[str]
            | io.BytesIO
            | pd.ExcelWriter
            | Sheet
            | Table
            | Chart
            | ExcelWriter
        ),
        date_format: str | None = None,
        datetime_format: str | None = None,
        sheetname: str | None = None,
        kwargs_sheet: Mapping[str, Any] | None = None,
        *,
        theme: str | Theme | None = None,
        engine_kwargs: Mapping[str, Any] | None = None,
        **kwargs: Any,
    ) -> None:
        """Create or wrap an Excel workbook writer.

        Parameters
        ----------
        file_path:
            Output path (``str`` / ``PathLike``), in-memory ``io.BytesIO``, or an existing
            ``pandas.ExcelWriter``, :class:`ExcelWriter`, :class:`Sheet`, :class:`Table`, or :class:`Chart`.
        date_format:
            Default Excel number format for ``datetime.date`` cells (e.g. ``'yyyy-mm-dd'``).
        datetime_format:
            Default Excel number format for ``datetime.datetime`` cells.
        sheetname:
            Optional initial worksheet name to create immediately.
        kwargs_sheet:
            Keyword arguments forwarded to :meth:`add_sheet` when *sheetname* is given.
        theme:
            Built-in theme name (``'modern_blue'``, ``'slate'``, ``'forest'``, ``'warm'``)
            or custom :class:`~pdexcel.themes.Theme` instance.
        engine_kwargs:
            Keyword arguments passed to ``xlsxwriter.Workbook`` via ``pandas.ExcelWriter``.
        """
        from pdexcel.chart import Chart as ChartCls
        from pdexcel.table import Table as TableCls

        self._owns_writer: bool = False
        self._closed: bool = False
        self.theme: Theme | None = resolve_theme(theme)

        if isinstance(file_path, pd.ExcelWriter):
            self.pdwriter: pd.ExcelWriter = file_path
        elif isinstance(file_path, Sheet):
            self.pdwriter = file_path.pdwriter
            if self.theme is None:
                self.theme = file_path.theme
        elif isinstance(file_path, (TableCls, ChartCls)):
            if file_path.sheet is None:
                raise ValueError("Cannot derive ExcelWriter from a detached Table or Chart.")
            self.pdwriter = file_path.sheet.pdwriter
            if self.theme is None:
                self.theme = file_path.sheet.theme
        elif isinstance(file_path, ExcelWriter):
            self.pdwriter = file_path.pdwriter
            if self.theme is None:
                self.theme = file_path.theme
        else:
            # Route legacy `options=...` into `engine_kwargs` for pandas 2.x/3.x compatibility
            eff_engine_kwargs: dict[str, Any] = dict(engine_kwargs) if engine_kwargs else {}
            if "options" in kwargs:
                opts = dict(eff_engine_kwargs.get("options", {}))
                opts.update(kwargs.pop("options"))
                eff_engine_kwargs["options"] = opts

            writer_kwargs: dict[str, Any] = {
                "engine": "xlsxwriter",
                "date_format": date_format,
                "datetime_format": datetime_format,
            }
            if eff_engine_kwargs:
                writer_kwargs["engine_kwargs"] = eff_engine_kwargs
            writer_kwargs.update(kwargs)

            self.pdwriter = pd.ExcelWriter(file_path, **writer_kwargs)
            self._owns_writer = True

        self.date_format: str | None = date_format or getattr(self.pdwriter, "date_format", None)
        self.datetime_format: str | None = datetime_format or getattr(
            self.pdwriter, "datetime_format", None
        )
        self.workbook: Any = self.pdwriter.book
        self.formats: FormatRegistry = FormatRegistry(self.workbook)
        self._sheet_objects: dict[str, Sheet] = {}
        self.sheets: dict[str, Any] = self.pdwriter.sheets
        self.active_sheet: Sheet | None = None

        if sheetname is not None:
            sheet_opts = dict(kwargs_sheet) if kwargs_sheet is not None else {}
            created = self.add_sheet(sheetname=sheetname, **sheet_opts)
            self.active_sheet = created
            self.sheetname: Sheet = created

    def __getitem__(self, sheetname: str) -> Sheet:
        """Retrieve a registered :class:`~pdexcel.sheet.Sheet` by name (``writer['Sheet1']``)."""
        return self._sheet_objects[sheetname]

    def _register_sheet(self, sheet: Sheet) -> None:
        self._sheet_objects[sheet.sheetname] = sheet
        self.active_sheet = sheet

    def get_sheet(self, sheetname: str) -> Sheet:
        """Retrieve a previously created :class:`~pdexcel.sheet.Sheet` by name."""
        return self._sheet_objects[sheetname]

    def add_sheet(self, *args: Any, **kwargs: Any) -> Sheet:
        """Create and register a new :class:`~pdexcel.sheet.Sheet` in this workbook."""
        return Sheet(self, *args, **kwargs)

    def __enter__(self) -> ExcelWriter:
        return self

    def __exit__(self, exc_type: Any, exc_value: Any, exc_tb: Any) -> None:
        self.close()

    def close(self) -> None:
        """Finalize and save the workbook (safe to call multiple times)."""
        if not self._closed:
            self._closed = True
            self.pdwriter.close()

    def save(self) -> None:
        """Deprecated alias for :meth:`close` (kept for pandas 1.x callers)."""
        warn(
            "ExcelWriter.save() is deprecated; use ExcelWriter.close() or a `with` statement.",
            DeprecationWarning,
            stacklevel=2,
        )
        self.close()
