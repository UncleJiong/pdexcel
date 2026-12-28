"""High-level convenience functions for quick DataFrame/Chart export."""

from __future__ import annotations

import io
import os
from collections.abc import Mapping, Sequence
from typing import Any

import pandas as pd
from pandas import DataFrame, Series

from pdexcel.sheet import Sheet
from pdexcel.themes import Theme
from pdexcel.writer import ExcelWriter


def _write_tables_to_sheet(
    writer: ExcelWriter | pd.ExcelWriter,
    tables: DataFrame | Series | Sequence[DataFrame | Series] | Mapping[str, DataFrame | Series],
    *,
    sheet: str | Sheet | None,
    chart: bool,
    chart_type: str,
    sheet_opts: dict[str, Any],
    table_opts: dict[str, Any],
    chart_opts: dict[str, Any],
    skip_empty: bool,
    extra_kwargs: dict[str, Any],
) -> Sheet:
    if isinstance(tables, (Series, DataFrame)):
        normalized_tables: list[tuple[str | None, DataFrame | Series]] = [(None, tables)]
    elif isinstance(tables, Mapping):
        normalized_tables = [(str(k), v) for k, v in tables.items()]
    elif isinstance(tables, (list, tuple)):
        normalized_tables = [(None, t) for t in tables]
    else:
        raise TypeError(
            "Argument 'tables' must be a DataFrame, Series, list/tuple of DataFrames, or "
            f"dict mapping table names to DataFrames, got {type(tables).__name__}"
        )

    if isinstance(sheet, Sheet):
        target_sheet = sheet
    elif isinstance(writer, ExcelWriter):
        target_sheet = writer.add_sheet(sheetname=sheet, **sheet_opts)
    elif isinstance(writer, pd.ExcelWriter):
        target_sheet = Sheet(writer, sheetname=sheet, **sheet_opts)
    else:
        raise TypeError(
            f"Argument 'writer' must be an ExcelWriter, pd.ExcelWriter, file path, or BytesIO, "
            f"got {type(writer).__name__}"
        )

    merged_table_kwargs: dict[str, Any] = dict(extra_kwargs)
    merged_table_kwargs.update(table_opts)

    for tbl_name, df in normalized_tables:
        if skip_empty and len(df) == 0:
            continue
        per_table_kwargs = dict(merged_table_kwargs)
        kw_table_name = per_table_kwargs.pop("table_name", None)
        effective_name = tbl_name if tbl_name is not None else kw_table_name
        table = target_sheet.add_table(df, table_name=effective_name, **per_table_kwargs)
        if chart and len(df) > 0:
            per_chart_opts = dict(chart_opts)
            if effective_name is not None and "title" not in per_chart_opts:
                per_chart_opts["title"] = effective_name
            table.add_chart(chart_type=chart_type, **per_chart_opts)

    return target_sheet


def to_excel(
    writer: ExcelWriter | pd.ExcelWriter | str | os.PathLike[str] | io.BytesIO,
    tables: (
        DataFrame
        | Series
        | Sequence[DataFrame | Series]
        | Mapping[str, Any]
    ),
    sheet: str | Sheet | None = None,
    chart: bool = True,
    chart_type: str = "line",
    kwargs_sheet: Mapping[str, Any] | None = None,
    kwargs_table: Mapping[str, Any] | None = None,
    kwargs_cell: Mapping[str, Any] | None = None,
    kwargs_chart: Mapping[str, Any] | None = None,
    *,
    multi_sheet: bool = False,
    skip_empty: bool = True,
    theme: str | Theme | None = None,
    date_format: str | None = None,
    datetime_format: str | None = None,
    **kwargs: Any,
) -> Any:
    """Write one or more DataFrames/Series (with optional charts) to an Excel workbook.

    Supports both:
    - **Existing writer mode**: pass an open :class:`~pdexcel.writer.ExcelWriter` or
      ``pandas.ExcelWriter`` and receive the created/updated :class:`~pdexcel.sheet.Sheet`
      (or ``dict[str, Sheet]`` when ``multi_sheet=True``).
    - **One-liner export mode**: pass a file path (``str``/``Path``) or ``io.BytesIO`` directly;
      ``to_excel`` opens, writes, and closes the workbook automatically and returns the path/buffer.
    - **Multi-sheet mode** (``multi_sheet=True``): pass a mapping ``{sheet_name: df_or_tables}``
      to export each key onto its own worksheet.

    Parameters
    ----------
    writer:
        Open :class:`~pdexcel.writer.ExcelWriter` / ``pandas.ExcelWriter``, or a file path /
        ``io.BytesIO`` for one-liner export.
    tables:
        A single ``DataFrame``/``Series``, a list/tuple of them, a ``{table_name: df}`` dict,
        or (when ``multi_sheet=True``) a ``{sheet_name: tables}`` dict.
    sheet:
        Target :class:`~pdexcel.sheet.Sheet`, new sheet name, or ``None`` for auto-naming.
    chart:
        If ``True``, automatically insert a chart for each non-empty table.
    chart_type:
        Chart type string (e.g. ``'line'``, ``'column'``, ``'bar'``, ``'area'``, ``'pie'``).
    kwargs_sheet, kwargs_table, kwargs_cell, kwargs_chart:
        Optional keyword dicts forwarded to sheet creation, table creation, cell formatting,
        and chart creation respectively.
    multi_sheet:
        When ``True``, interpret *tables* as ``{sheet_name: tables}`` and create one sheet per key.
    skip_empty:
        When ``True`` (default), skip 0-row tables.
    theme:
        Optional theme name or :class:`~pdexcel.themes.Theme` (used in one-liner export mode).
    date_format, datetime_format:
        Optional default date/datetime formats (used in one-liner export mode).
    **kwargs:
        Additional keyword arguments forwarded to :meth:`~pdexcel.sheet.Sheet.add_table`.

    Returns
    -------
    Sheet | dict[str, Sheet] | str | os.PathLike | io.BytesIO
        The target :class:`Sheet` (or ``{sheet_name: Sheet}`` dict) when given an open writer,
        or the output path/buffer when called in one-liner export mode.
    """
    sheet_opts: dict[str, Any] = dict(kwargs_sheet) if kwargs_sheet is not None else {}
    table_opts: dict[str, Any] = dict(kwargs_table) if kwargs_table is not None else {}
    chart_opts: dict[str, Any] = dict(kwargs_chart) if kwargs_chart is not None else {}

    if kwargs_cell is not None:
        table_opts.setdefault("dicformat", dict(kwargs_cell))

    is_path_or_buffer = isinstance(writer, (str, os.PathLike, io.BytesIO))

    def _run(active_writer: ExcelWriter | pd.ExcelWriter) -> Sheet | dict[str, Sheet]:
        if multi_sheet:
            if not isinstance(tables, Mapping):
                raise TypeError(
                    "multi_sheet=True requires 'tables' to be a mapping of {sheet_name: data}, "
                    f"got {type(tables).__name__}"
                )
            result_sheets: dict[str, Sheet] = {}
            for s_name, s_tables in tables.items():
                result_sheets[str(s_name)] = _write_tables_to_sheet(
                    active_writer,
                    s_tables,
                    sheet=str(s_name),
                    chart=chart,
                    chart_type=chart_type,
                    sheet_opts=sheet_opts,
                    table_opts=table_opts,
                    chart_opts=chart_opts,
                    skip_empty=skip_empty,
                    extra_kwargs=kwargs,
                )
            return result_sheets

        return _write_tables_to_sheet(
            active_writer,
            tables,
            sheet=sheet,
            chart=chart,
            chart_type=chart_type,
            sheet_opts=sheet_opts,
            table_opts=table_opts,
            chart_opts=chart_opts,
            skip_empty=skip_empty,
            extra_kwargs=kwargs,
        )

    if is_path_or_buffer:
        with ExcelWriter(
            writer,
            date_format=date_format,
            datetime_format=datetime_format,
            theme=theme,
        ) as owned_writer:
            _run(owned_writer)
        return writer

    return _run(writer)
