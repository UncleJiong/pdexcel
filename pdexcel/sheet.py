"""Worksheet wrapper managing 2D layout, report blocks, tables, charts, images, and print setup."""

from __future__ import annotations

import io
import os
from collections.abc import Mapping, Sequence
from typing import TYPE_CHECKING, Any

import pandas as pd
import xlsxwriter.utility as xu
from pandas import DataFrame, MultiIndex, Series
from xlsxwriter.format import Format

from pdexcel.geometry import CellRange, fill_none, range_to_py, unique_name
from pdexcel.layout import LayoutManager, estimate_chart_grid_size
from pdexcel.styles import FormatRegistry, read_image_dimensions, sanitize_cell_value
from pdexcel.table import Table
from pdexcel.themes import BUILTIN_THEMES, Theme, resolve_theme

if TYPE_CHECKING:
    from pdexcel.chart import Chart
    from pdexcel.writer import ExcelWriter

_FALLBACK_THEME = BUILTIN_THEMES["modern_blue"]


class Sheet:
    """Wrapper around an ``xlsxwriter`` worksheet with collision-aware layout management."""

    def __init__(
        self,
        pdwriter: ExcelWriter | pd.ExcelWriter | Sheet | Table | Chart | str | os.PathLike[str],
        sheetname: str | None = None,
        df: DataFrame | Series | None = None,
        table_name: str | None = None,
        index: bool = True,
        tbl_style: str | bool | None = None,
        width: str | int | float | Mapping[Any, int | float] | None = "auto",
        dicformat: Mapping[str, Any] | None = None,
        *,
        theme: str | Theme | None = None,
        **kwargs: Any,
    ) -> None:
        """Create and register a new worksheet on an ``xlsxwriter`` workbook.

        Parameters
        ----------
        pdwriter:
            Parent :class:`~pdexcel.writer.ExcelWriter`, ``pandas.ExcelWriter``, existing
            :class:`Sheet`/:class:`Table`/:class:`Chart`, or an output file path.
        sheetname:
            Worksheet tab name; auto-generated (``Sheet1``, ``Sheet2``, ...) when ``None``.
        df:
            Optional initial ``DataFrame`` or ``Series`` to write immediately via :meth:`add_table`.
        table_name, index, tbl_style, width, dicformat:
            Forwarded to :meth:`add_table` when *df* is provided.
        theme:
            Optional sheet-level theme override; inherits parent writer's theme when ``None``.
        **kwargs:
            Additional keyword arguments forwarded to :meth:`add_table` when *df* is provided.
        """
        from pdexcel.chart import Chart as ChartCls
        from pdexcel.writer import ExcelWriter as ExcelWriterCls

        self._owned_writer: ExcelWriter | None = None
        parent_writer: ExcelWriter | None = None

        if isinstance(pdwriter, ExcelWriterCls):
            self.pdwriter: pd.ExcelWriter = pdwriter.pdwriter
            parent_writer = pdwriter
        elif isinstance(pdwriter, pd.ExcelWriter):
            self.pdwriter = pdwriter
        elif isinstance(pdwriter, Sheet):
            self.pdwriter = pdwriter.pdwriter
            parent_writer = pdwriter._parent_writer
        elif isinstance(pdwriter, (Table, ChartCls)):
            if pdwriter.sheet is None:
                raise ValueError("Cannot derive ExcelWriter from a detached Table or Chart.")
            self.pdwriter = pdwriter.sheet.pdwriter
            parent_writer = pdwriter.sheet._parent_writer
        elif isinstance(pdwriter, (str, os.PathLike)):
            owned = ExcelWriterCls(pdwriter, theme=theme)
            self._owned_writer = owned
            parent_writer = owned
            self.pdwriter = owned.pdwriter
        else:
            raise TypeError(
                "The argument 'pdwriter' must be an ExcelWriter, pd.ExcelWriter, Sheet, "
                f"Table, Chart, or file path, got {type(pdwriter).__name__}"
            )

        engine = getattr(self.pdwriter, "engine", None)
        if engine != "xlsxwriter":
            raise ValueError(f"pdexcel requires the 'xlsxwriter' engine, got {engine!r}.")

        self._parent_writer: ExcelWriter | None = parent_writer
        self.theme: Theme | None = (
            resolve_theme(theme)
            if theme is not None
            else (parent_writer.theme if parent_writer is not None else None)
        )
        self.workbook: Any = self.pdwriter.book
        self.formats: FormatRegistry = (
            parent_writer.formats
            if parent_writer is not None
            else FormatRegistry(self.workbook)
        )
        self.date_format: str | None = (
            parent_writer.date_format
            if parent_writer is not None
            else getattr(self.pdwriter, "date_format", None)
        )
        self.datetime_format: str | None = (
            parent_writer.datetime_format
            if parent_writer is not None
            else getattr(self.pdwriter, "datetime_format", None)
        )

        self.sheetname: str = self._resolve_sheetname(sheetname)
        self.worksheet: Any = self._add_worksheet()
        self.layout: LayoutManager = LayoutManager()

        self.tables: dict[str, Table] = {}
        self.charts: dict[str, Chart] = {}
        self.width: dict[int, float] = {}
        self.worktable: Table | None = None

        if self.theme is not None and self.theme.hide_gridlines:
            self.hide_gridlines()

        if parent_writer is not None:
            parent_writer._register_sheet(self)

        if df is not None:
            self.df: DataFrame | Series = df.copy()
            self.worktable = self.add_table(
                df,
                table_name=table_name,
                index=index,
                tbl_style=tbl_style,
                width=width,
                dicformat=dicformat,
                **kwargs,
            )

    def __getitem__(self, table_name: str) -> Table:
        """Retrieve a registered :class:`~pdexcel.table.Table` by name (``sheet['Table_1']``)."""
        return self.tables[table_name]

    @property
    def loc_table_next(self) -> list[int]:
        """Next table cursor ``[row, 0, col, max_col]``."""
        return self.layout.loc_table_next

    @property
    def loc_chart_next(self) -> list[int]:
        """Next chart cursor ``[row, 0, col, col]``."""
        return self.layout.loc_chart_next

    def _resolve_sheetname(self, sheetname: str | None) -> str:
        existing = self.pdwriter.sheets
        if sheetname is None:
            return unique_name(prefix="Sheet", existing=existing)
        if sheetname in existing:
            raise ValueError(f"Sheetname {sheetname!r} already exists.")
        return sheetname

    def _add_worksheet(self) -> Any:
        worksheet = self.workbook.add_worksheet(self.sheetname)
        self.pdwriter.sheets[self.sheetname] = worksheet
        return worksheet

    def _resolve_block_origin(
        self,
        start_loc: Sequence[int | None] | CellRange | None,
        height: int,
        width: int,
        row_space: int,
    ) -> tuple[int, int]:
        if start_loc is None:
            return self.layout.next_block_origin(height, width, row_space=row_space)
        if isinstance(start_loc, CellRange):
            return start_loc.row_start, start_loc.col_start
        if len(start_loc) == 2:
            r = 0 if start_loc[0] is None else int(start_loc[0])
            c = 0 if start_loc[1] is None else int(start_loc[1])
            return r, c
        if len(start_loc) >= 4:
            r = 0 if start_loc[0] is None else int(start_loc[0])
            c = 0 if start_loc[2] is None else int(start_loc[2])
            return r, c
        raise ValueError(f"Unsupported start_loc format: {start_loc!r}")

    # ------------------------------------------------------------------
    # Report building blocks (all registered with LayoutManager)
    # ------------------------------------------------------------------
    def add_title(
        self,
        title: str,
        subtitle: str | None = None,
        *,
        span_cols: int = 8,
        title_format: Mapping[str, Any] | None = None,
        subtitle_format: Mapping[str, Any] | None = None,
        start_loc: Sequence[int | None] | CellRange | None = None,
        row_space: int = 1,
    ) -> CellRange:
        """Insert a banner title (and optional subtitle) tracked by the layout manager.

        Parameters
        ----------
        title:
            Main title text.
        subtitle:
            Optional secondary subtitle line rendered directly beneath the title.
        span_cols:
            Number of columns merged across for the banner (default ``8``).
        title_format, subtitle_format:
            Optional ``xlsxwriter`` format overrides merged over the active theme.
        start_loc:
            Optional explicit anchor ``(row, col)`` or :class:`CellRange`; auto-placed when ``None``.
        row_space:
            Blank rows reserved below the banner.

        Returns
        -------
        CellRange
            Occupied bounding range of the title banner.
        """
        width_cols = max(1, int(span_cols))
        height_rows = 2 if subtitle else 1
        row, col = self._resolve_block_origin(start_loc, height_rows, width_cols, row_space)
        col_end = col + width_cols - 1

        base_theme = self.theme or _FALLBACK_THEME
        t_dict = dict(base_theme.title_format)
        if title_format:
            t_dict.update(title_format)
        t_fmt = self.formats.get(t_dict)

        if width_cols == 1:
            self.worksheet.write(row, col, title, t_fmt)
        else:
            self.worksheet.merge_range(row, col, row, col_end, title, t_fmt)
        self.worksheet.set_row(row, 30)

        end_row = row
        if subtitle:
            s_dict = dict(base_theme.subtitle_format)
            if subtitle_format:
                s_dict.update(subtitle_format)
            s_fmt = self.formats.get(s_dict)
            end_row = row + 1
            if width_cols == 1:
                self.worksheet.write(end_row, col, subtitle, s_fmt)
            else:
                self.worksheet.merge_range(end_row, col, end_row, col_end, subtitle, s_fmt)
            self.worksheet.set_row(end_row, 20)

        region = CellRange(row, end_row, col, col_end)
        self.layout.register_block(region, row_space=row_space)
        return region

    def add_text(
        self,
        text: str,
        *,
        width_cols: int = 6,
        height_rows: int | None = None,
        text_format: Mapping[str, Any] | None = None,
        start_loc: Sequence[int | None] | CellRange | None = None,
        row_space: int = 1,
    ) -> CellRange:
        """Insert a wrapped note/callout box tracked by the layout manager.

        Parameters
        ----------
        text:
            Text content (supports newlines).
        width_cols:
            Number of columns merged horizontally for the note box.
        height_rows:
            Number of rows merged vertically; estimated automatically from *text* when ``None``.
        text_format:
            Optional ``xlsxwriter`` format overrides merged over the active theme.
        start_loc:
            Optional explicit anchor; auto-placed when ``None``.
        row_space:
            Blank rows reserved below the block.

        Returns
        -------
        CellRange
            Occupied bounding range of the text block.
        """
        w_cols = max(1, int(width_cols))
        if height_rows is None:
            line_count = max(1, len(text.splitlines()))
            # Estimate wrapped lines conservatively (~10 chars per default col)
            est_wrapped = max(line_count, (len(text) // max(1, w_cols * 10)) + 1)
            h_rows = max(2, min(12, est_wrapped))
        else:
            h_rows = max(1, int(height_rows))

        row, col = self._resolve_block_origin(start_loc, h_rows, w_cols, row_space)
        end_row = row + h_rows - 1
        end_col = col + w_cols - 1

        base_theme = self.theme or _FALLBACK_THEME
        fmt_dict = dict(base_theme.text_format)
        if text_format:
            fmt_dict.update(text_format)
        fmt = self.formats.get(fmt_dict)

        region = CellRange(row, end_row, col, end_col)
        if region.is_single_cell:
            self.worksheet.write(row, col, text, fmt)
        else:
            self.worksheet.merge_range(row, col, end_row, end_col, text, fmt)

        self.layout.register_block(region, row_space=row_space, advance_chart_row=True)
        return region

    def add_kpi(
        self,
        items: Sequence[Mapping[str, Any] | Sequence[Any]],
        *,
        card_width: int = 2,
        card_gap: int = 1,
        start_loc: Sequence[int | None] | CellRange | None = None,
        row_space: int = 1,
    ) -> CellRange:
        """Insert a horizontal row of styled KPI cards tracked by the layout manager.

        Parameters
        ----------
        items:
            Sequence of KPI descriptors. Each item may be a dict with keys ``label``, ``value``,
            optional ``num_format``, ``delta``, ``delta_positive`` (bool), or a 2/3-tuple
            ``(label, value[, delta])``.
        card_width:
            Number of worksheet columns spanned by each KPI card.
        card_gap:
            Number of blank columns separating adjacent KPI cards.
        start_loc:
            Optional explicit anchor; auto-placed when ``None``.
        row_space:
            Blank rows reserved below the KPI row.

        Returns
        -------
        CellRange
            Occupied bounding range covering the entire KPI card strip.
        """
        if not items:
            raise ValueError("add_kpi requires at least one KPI item.")

        parsed: list[dict[str, Any]] = []
        for item in items:
            if isinstance(item, Mapping):
                parsed.append(dict(item))
            elif isinstance(item, Sequence) and not isinstance(item, (str, bytes)):
                if len(item) == 2:
                    parsed.append({"label": item[0], "value": item[1]})
                elif len(item) >= 3:
                    parsed.append({"label": item[0], "value": item[1], "delta": item[2]})
                else:
                    raise ValueError(f"KPI tuple must have 2 or 3 elements, got {item!r}")
            else:
                raise TypeError(f"Unsupported KPI item type: {type(item).__name__}")

        has_any_delta = any("delta" in p and p["delta"] is not None for p in parsed)
        c_width = max(1, int(card_width))
        c_gap = max(0, int(card_gap))
        h_rows = 3 if has_any_delta else 2
        total_cols = len(parsed) * c_width + (len(parsed) - 1) * c_gap

        row, col = self._resolve_block_origin(start_loc, h_rows, total_cols, row_space)
        base_theme = self.theme or _FALLBACK_THEME
        label_fmt = self.formats.get(base_theme.kpi_label_format)

        self.worksheet.set_row(row, 18)
        self.worksheet.set_row(row + 1, 28)
        if has_any_delta:
            self.worksheet.set_row(row + 2, 18)

        for idx, card in enumerate(parsed):
            c1 = col + idx * (c_width + c_gap)
            c2 = c1 + c_width - 1

            label_text = str(card.get("label", ""))
            if c1 == c2:
                self.worksheet.write(row, c1, label_text, label_fmt)
            else:
                self.worksheet.merge_range(row, c1, row, c2, label_text, label_fmt)

            val_dict = dict(base_theme.kpi_value_format)
            if "num_format" in card and card["num_format"]:
                val_dict["num_format"] = card["num_format"]
            if has_any_delta:
                val_dict.pop("bottom", None)
                val_dict.pop("bottom_color", None)
            val_fmt = self.formats.get(val_dict)

            val, kind = sanitize_cell_value(card.get("value"))
            val_write = "" if kind == "blank" else val
            if c1 == c2:
                self.worksheet.write(row + 1, c1, val_write, val_fmt)
            else:
                self.worksheet.merge_range(row + 1, c1, row + 1, c2, val_write, val_fmt)

            if has_any_delta:
                delta_val = card.get("delta")
                delta_text = "" if delta_val is None else str(delta_val)
                is_pos = card.get("delta_positive")
                if is_pos is None:
                    is_pos = not delta_text.strip().startswith("-")
                d_fmt = self.formats.get(
                    base_theme.kpi_delta_pos_format
                    if is_pos
                    else base_theme.kpi_delta_neg_format
                )
                if c1 == c2:
                    self.worksheet.write(row + 2, c1, delta_text, d_fmt)
                else:
                    self.worksheet.merge_range(row + 2, c1, row + 2, c2, delta_text, d_fmt)

        region = CellRange(row, row + h_rows - 1, col, col + total_cols - 1)
        self.layout.register_block(region, row_space=row_space)
        return region

    def add_image(
        self,
        image: str | os.PathLike[str] | io.BytesIO,
        *,
        start_loc: Sequence[int | None] | CellRange | None = None,
        width: float | None = None,
        height: float | None = None,
        x_scale: float = 1.0,
        y_scale: float = 1.0,
        x_offset: int = 0,
        y_offset: int = 0,
        url: str | None = None,
        placement: str = "right",
        row_space: int = 1,
        col_space: int = 1,
        name: str = "image.png",
    ) -> CellRange:
        """Insert a PNG/JPEG/GIF image from file path or ``BytesIO`` with collision-free placement.

        Parameters
        ----------
        image:
            Path to an image file on disk or an in-memory ``io.BytesIO`` stream.
        start_loc:
            Optional explicit anchor; auto-placed via :class:`LayoutManager` when ``None``.
        width, height:
            Target pixel dimensions (automatically converted into ``x_scale`` / ``y_scale``
            when image header dimensions can be detected).
        x_scale, y_scale:
            Explicit scale factors (default ``1.0``).
        x_offset, y_offset:
            Pixel offsets from the anchor cell.
        url:
            Optional clickable hyperlink attached to the image.
        placement:
            ``'right'`` (default, stacks in the chart column) or ``'below'`` (stacks under tables).
        row_space, col_space:
            Blank rows/columns separating adjacent elements.
        name:
            Filename hint used by ``xlsxwriter`` when *image* is an ``io.BytesIO`` stream.

        Returns
        -------
        CellRange
            Estimated bounding range occupied by the image.
        """
        detected = read_image_dimensions(image)
        eff_x_scale = float(x_scale)
        eff_y_scale = float(y_scale)

        if detected is not None:
            nat_w, nat_h = detected
            if width is not None and nat_w > 0:
                eff_x_scale = float(width) / nat_w
            if height is not None and nat_h > 0:
                eff_y_scale = float(height) / nat_h
            est_w, est_h = float(nat_w), float(nat_h)
        else:
            est_w = float(width) if width is not None else 480.0
            est_h = float(height) if height is not None else 288.0

        grid_rows, grid_cols = estimate_chart_grid_size(
            x_scale=eff_x_scale,
            y_scale=eff_y_scale,
            x_offset=float(x_offset),
            y_offset=float(y_offset),
            width=est_w,
            height=est_h,
        )

        if start_loc is None:
            row, col = self.layout.next_chart_origin(
                grid_rows,
                grid_cols,
                row_space=row_space,
                col_space=col_space,
                placement=placement,
            )
        else:
            row, col = self._resolve_block_origin(start_loc, grid_rows, grid_cols, row_space)

        options: dict[str, Any] = {
            "x_scale": eff_x_scale,
            "y_scale": eff_y_scale,
            "x_offset": int(x_offset),
            "y_offset": int(y_offset),
        }
        if url is not None:
            options["url"] = url

        if isinstance(image, io.BytesIO):
            image.seek(0)
            options["image_data"] = image
            self.worksheet.insert_image(row, col, name, options)
        else:
            self.worksheet.insert_image(row, col, os.fspath(image), options)

        region = CellRange(row, row + grid_rows - 1, col, col + grid_cols - 1)
        self.layout.register_image(region, row_space=row_space, placement=placement)
        return region

    # ------------------------------------------------------------------
    # Tables
    # ------------------------------------------------------------------
    def add_table(
        self,
        df: DataFrame | Series,
        table_name: str | None = None,
        index: bool = True,
        start_loc: Sequence[int | None] | CellRange | None = None,
        tbl_style: str | bool | None = None,
        total_func: Mapping[Any, Mapping[str, Any]] | None = None,
        tbl_pars: Mapping[str, Any] | None = None,
        row_space: int = 1,
        width: str | int | float | Mapping[Any, int | float] | None = "auto",
        dicformat: Mapping[str, Any] | None = None,
        dicformat_header: Mapping[str, Any] | None = None,
        show_tablename: bool | None = None,
        *,
        col_formats: Mapping[Any, Mapping[str, Any]] | None = None,
        index_format: Mapping[str, Any] | None = None,
        na_rep: str | None = None,
        inf_rep: str | None = None,
        merge_index: bool = True,
        auto_format: bool = False,
        formula_columns: Sequence[Any] | None = None,
        url_columns: Sequence[Any] | None = None,
        header_height: float | str | None = "auto",
        row_height: float | None = None,
        maxwidth: float = 40.0,
        col_space: int = 1,
        direction: str = "vertical",
        avoid_overlap: bool = True,
        **kwargs: Any,
    ) -> Table:
        """Write a DataFrame or Series as a formatted :class:`~pdexcel.table.Table` on this sheet.

        Parameters
        ----------
        df:
            Data to write (supports ``DataFrame``, ``Series``, MultiIndex rows, and MultiIndex columns).
        table_name:
            Optional title and registry key for the table.
        index:
            If ``True`` (default), include the DataFrame index columns.
        start_loc:
            Explicit top-left anchor ``(row, col)``, ``(row, None, col, None)``, or :class:`CellRange`.
            Auto-placed via :class:`LayoutManager` when ``None``.
        tbl_style:
            Excel Table style name (default ``'Table Style Medium 6'`` or theme default),
            or ``False`` to write plain cells without an Excel ListObject table wrapper.
        total_func:
            Mapping of column names to Excel total row specs, e.g.
            ``{'Quarter': {'total_string': 'Total'}, 'Sales': {'total_function': 'sum'}}``.
        tbl_pars:
            Extra options passed to ``xlsxwriter.worksheet.add_table``.
        row_space, col_space:
            Blank rows/columns reserved around the table in the layout manager.
        width:
            Column width mode: ``'auto'``, fixed numeric scalar, per-column ``{col: width}`` dict,
            or ``None`` to skip setting column widths.
        dicformat, dicformat_header, col_formats, index_format:
            Cell-level ``xlsxwriter`` format dicts for data cells, headers, specific columns, and index.
        show_tablename:
            Whether to render a merged title banner row above the table (defaults to ``table_name is not None``).
        na_rep, inf_rep:
            Optional display placeholders for missing values and ``±inf``.
        merge_index:
            If ``True`` (default), vertically merge repeated outer labels in a MultiIndex row index.
        auto_format:
            If ``True``, infer default ``num_format`` from column dtypes (e.g. ``#,##0``, ``#,##0.00``).
        formula_columns:
            Column labels whose leading-``=`` strings (or ``(formula, cached_value)`` tuples) are
            written as live Excel formulas.
        url_columns:
            Column labels whose URLs (or ``(url, display_text)`` tuples) are written as clickable hyperlinks.
        header_height, row_height:
            Header height (``'auto'`` or points) and optional uniform data row height in points.
        maxwidth:
            Maximum column width cap when auto-fitting.
        direction:
            ``'vertical'`` (default) or ``'horizontal'`` side-by-side table placement.
        avoid_overlap:
            If ``True``, automatically avoid colliding with previously placed charts, tables, or blocks.

        Returns
        -------
        Table
            The created :class:`~pdexcel.table.Table` instance.
        """
        if not isinstance(df, (DataFrame, Series)):
            raise TypeError(
                f"The argument 'df' must be a pandas DataFrame or Series, got {type(df).__name__}"
            )

        tbl_key = unique_name(table_name, prefix="table", existing=self.tables)
        resolved_show_title = (
            table_name is not None if show_tablename is None else bool(show_tablename)
        )
        display_title = table_name if table_name is not None else tbl_key

        n_rows = len(df)
        n_cols = 1 if isinstance(df, Series) else df.shape[1]
        n_header_rows = (
            df.columns.nlevels
            if isinstance(df, DataFrame) and isinstance(df.columns, MultiIndex)
            else 1
        )
        if index:
            n_idx = df.index.nlevels if isinstance(df.index, MultiIndex) else 1
        else:
            n_idx = 0
        has_total = bool(
            total_func
            and not isinstance(df.index, MultiIndex)
            and n_header_rows == 1
            and tbl_style is not False
            and tbl_style != ""
            and n_rows > 0
        )
        est_height = (
            n_header_rows
            + n_rows
            + (1 if resolved_show_title else 0)
            + (1 if has_total else 0)
        )
        est_width = max(1, n_idx + n_cols)

        resolved_loc: Sequence[int | None] | CellRange
        if start_loc is None:
            r, c = self.layout.next_table_origin(
                est_height,
                est_width,
                row_space=row_space,
                col_space=col_space,
                direction=direction,
                avoid_overlap=avoid_overlap,
            )
            resolved_loc = (r, None, c, None)
        elif isinstance(start_loc, CellRange):
            resolved_loc = start_loc
        else:
            fallback = self.loc_table_next
            if len(start_loc) == 2:
                resolved_loc = (
                    fallback[0] if start_loc[0] is None else start_loc[0],
                    None,
                    fallback[2] if start_loc[1] is None else start_loc[1],
                    None,
                )
            else:
                resolved_loc = fill_none(start_loc, fallback)

        table = Table(
            df,
            table_name=display_title,
            index=index,
            loc_table=resolved_loc,
            sheet=self,
            show_tablename=resolved_show_title,
            tbl_style=tbl_style,
            total_func=total_func,
            tbl_pars=tbl_pars,
            dicformat=dicformat,
            dicformat_header=dicformat_header,
            col_formats=col_formats,
            index_format=index_format,
            na_rep=na_rep,
            inf_rep=inf_rep,
            merge_index=merge_index,
            auto_format=auto_format,
            formula_columns=formula_columns,
            url_columns=url_columns,
            header_height=header_height,
            row_height=row_height,
            **kwargs,
        )

        table.format_width(width=width, maxwidth=maxwidth)
        self.layout.register_table(
            table.bounding_range, row_space=row_space, col_space=col_space
        )
        self.tables[tbl_key] = table
        return table

    # ------------------------------------------------------------------
    # Worksheet view, print delivery & formatting helpers
    # ------------------------------------------------------------------
    def freeze_panes(self, row: int, col: int = 0) -> Sheet:
        """Freeze worksheet panes above *row* and to the left of *col*.

        Parameters
        ----------
        row:
            0-indexed row below the frozen horizontal split.
        col:
            0-indexed column to the right of the frozen vertical split.

        Returns
        -------
        Sheet
            ``self`` for method chaining.
        """
        self.worksheet.freeze_panes(row, col)
        return self

    def hide_gridlines(self, option: int = 2) -> Sheet:
        """Hide screen and/or printed gridlines (default 2 hides screen gridlines)."""
        self.worksheet.hide_gridlines(option)
        return self

    def set_zoom(self, scale: int) -> Sheet:
        """Set worksheet zoom percentage (10–400)."""
        self.worksheet.set_zoom(scale)
        return self

    def page_setup(
        self,
        *,
        landscape: bool = False,
        paper_size: int | None = 9,
        fit_to_width: int | None = None,
        fit_to_height: int | None = None,
        header: str | None = None,
        footer: str | None = None,
        repeat_rows: int | tuple[int, int] | None = None,
        repeat_cols: int | tuple[int, int] | None = None,
        margins: Mapping[str, float] | None = None,
    ) -> Sheet:
        """Configure print/PDF layout options (orientation, fit-to-page, headers/footers, repeat rows).

        Parameters
        ----------
        landscape:
            ``True`` for landscape orientation, ``False`` for portrait.
        paper_size:
            Excel paper size code (``9`` = A4, ``1`` = US Letter), or ``None`` to leave default.
        fit_to_width, fit_to_height:
            Target pages wide/tall when scaling to fit (e.g. ``fit_to_width=1, fit_to_height=0``).
        header, footer:
            Excel print header/footer format strings (e.g. ``'&RPage &P of &N'``).
        repeat_rows, repeat_cols:
            0-indexed row/column index (or ``(first, last)`` tuple) repeated on every printed page.
        margins:
            Optional dict of page margins in inches (``left``, ``right``, ``top``, ``bottom``).

        Returns
        -------
        Sheet
            ``self`` for method chaining.
        """
        if landscape:
            self.worksheet.set_landscape()
        else:
            self.worksheet.set_portrait()
        if paper_size is not None:
            self.worksheet.set_paper(int(paper_size))
        if fit_to_width is not None or fit_to_height is not None:
            w = 1 if fit_to_width is None else int(fit_to_width)
            h = 0 if fit_to_height is None else int(fit_to_height)
            self.worksheet.fit_to_pages(w, h)
        if header is not None:
            self.worksheet.set_header(header)
        if footer is not None:
            self.worksheet.set_footer(footer)
        if repeat_rows is not None:
            if isinstance(repeat_rows, int):
                self.worksheet.repeat_rows(repeat_rows)
            else:
                self.worksheet.repeat_rows(repeat_rows[0], repeat_rows[1])
        if repeat_cols is not None:
            if isinstance(repeat_cols, int):
                self.worksheet.repeat_columns(repeat_cols)
            else:
                self.worksheet.repeat_columns(repeat_cols[0], repeat_cols[1])
        if margins is not None:
            self.worksheet.set_margins(**margins)
        return self

    def autofilter(self, target: Table | CellRange | str | None = None) -> Sheet:
        """Enable Excel autofilter on a Table, CellRange, A1 string, or the latest table."""
        if target is None:
            if not self.tables:
                raise ValueError("No tables registered on sheet for autofilter.")
            tbl = list(self.tables.values())[-1]
            tr = tbl.table_range
            self.worksheet.autofilter(tr.row_start, tr.col_start, tr.row_end, tr.col_end)
        elif isinstance(target, Table):
            tr = target.table_range
            self.worksheet.autofilter(tr.row_start, tr.col_start, tr.row_end, tr.col_end)
        elif isinstance(target, CellRange):
            self.worksheet.autofilter(
                target.row_start, target.col_start, target.row_end, target.col_end
            )
        elif isinstance(target, str):
            self.worksheet.autofilter(target)
        else:
            raise TypeError(f"Unsupported autofilter target: {type(target).__name__}")
        return self

    def hide_columns(self, cols: Sequence[int | str] | int | str) -> Sheet:
        """Hide one or more columns by 0-based index or Excel column letters (e.g. ``['C', 'AA']``)."""
        col_list = [cols] if isinstance(cols, (int, str)) else list(cols)
        for c in col_list:
            if isinstance(c, str):
                _, col_idx = xu.xl_cell_to_rowcol(f"{c.upper()}1")
            else:
                col_idx = int(c)
            self.worksheet.set_column(col_idx, col_idx, None, None, {"hidden": True})
        return self

    def protect(self, password: str = "", options: Mapping[str, Any] | None = None) -> Sheet:
        """Protect the worksheet against unintended edits.

        Parameters
        ----------
        password:
            Optional protection password string.
        options:
            Optional ``xlsxwriter`` worksheet protection flags dict.

        Returns
        -------
        Sheet
            ``self`` for method chaining.
        """
        self.worksheet.protect(password, dict(options) if options is not None else None)
        return self

    def format_cells(
        self,
        start: int,
        end: int,
        dicformat: Mapping[str, Any] | Format | None = None,
        width: float | None = None,
        axis: int | str = 0,
    ) -> Sheet:
        """Format whole rows (``axis=0``/``'row'``) or columns (``axis=1``/``'column'``).

        Parameters
        ----------
        start, end:
            0-indexed inclusive start and end row/column numbers.
        dicformat:
            Optional ``xlsxwriter`` format dict or :class:`Format` object.
        width:
            Row height (for rows) or column width (for columns).
        axis:
            ``0``/``'row'`` for rows, or ``1``/``'column'`` for columns.

        Returns
        -------
        Sheet
            ``self`` for method chaining.
        """
        fm = self.formats.get(dicformat) if dicformat is not None else None
        for idx in range(start, end + 1):
            if axis in (0, "row"):
                self.worksheet.set_row(idx, width, fm)
            elif axis in (1, "column"):
                self.worksheet.set_column(idx, idx, width, fm)
            else:
                raise ValueError(f"axis must be 0/'row' or 1/'column', got {axis!r}")
        return self

    def _lookup_table_cell(self, row: int, col: int) -> tuple[bool, Any]:
        """Look up the written cell value from registered tables for safe public re-writing."""
        for tbl in self.tables.values():
            br = tbl.bounding_range
            if not (br.row_start <= row <= br.row_end and br.col_start <= col <= br.col_end):
                continue
            if tbl.title_row is not None and row == tbl.title_row:
                return True, tbl.table_name
            if tbl.header_row <= row <= tbl.header_row_end:
                c_off = col - tbl.table_range.col_start
                if not tbl._has_multiindex_cols:
                    return True, tbl.headings[c_off]
                lvl = row - tbl.header_row
                if c_off < tbl.n_index_cols:
                    return True, tbl._index_headings[c_off]
                return True, tbl.columns_df[c_off - tbl.n_index_cols][lvl]
            data_r = row - tbl.data_row_start
            if 0 <= data_r < len(tbl.df):
                c_off = col - tbl.table_range.col_start
                if c_off < tbl.n_index_cols:
                    return True, tbl.df.index.get_level_values(c_off)[data_r]
                val_pos = c_off - tbl.n_index_cols
                if 0 <= val_pos < len(tbl.columns_df):
                    return True, tbl.df.iloc[data_r, val_pos]
        return False, None

    def format_cell(self, *args: Any) -> Sheet:
        """Re-apply a format to a cell region using public ``xlsxwriter`` APIs.

        Supported call forms:
        - ``sheet.format_cell("A1:C3", cellformat)``
        - ``sheet.format_cell(CellRange(...), cellformat)``
        - ``sheet.format_cell(row_start, row_end, col_start, col_end, cellformat)``
        """
        if len(args) == 2:
            target, cellformat = args
            if isinstance(target, CellRange):
                row_start, row_end, column_start, column_end = target.as_tuple()
            elif isinstance(target, str):
                parsed = range_to_py(target)
                if not parsed:
                    raise ValueError(f"Invalid A1 range: {target!r}")
                r1, r2, c1, c2 = parsed[0]
                if r1 is None or c1 is None:
                    raise ValueError(f"Range must specify concrete row and column: {target!r}")
                row_start = r1
                row_end = r1 if r2 is None else r2
                column_start = c1
                column_end = c1 if c2 is None else c2
            else:
                raise TypeError(
                    f"First argument must be an A1 range str or CellRange, got {type(target).__name__}"
                )
        elif len(args) == 5:
            row_start, row_end, column_start, column_end, cellformat = args
        else:
            raise TypeError(
                "format_cell expects either (range_or_a1, cellformat) or "
                "(row_start, row_end, column_start, column_end, cellformat)."
            )

        fm = self.formats.get(cellformat)
        for row in range(row_start, row_end + 1):
            for col in range(column_start, column_end + 1):
                found, raw_val = self._lookup_table_cell(row, col)
                if found:
                    val, kind = sanitize_cell_value(raw_val)
                    if kind == "blank":
                        self.worksheet.write_blank(row, col, None, fm)
                    else:
                        self.worksheet.write(row, col, val, fm)
                else:
                    self.worksheet.write_blank(row, col, None, fm)
        return self

    def add_format(self, cellformat: Mapping[str, Any] | Format) -> Any:
        """Return a cached ``xlsxwriter.format.Format`` for *cellformat*."""
        return self.formats.get(cellformat)

    def close(self) -> None:
        """Close the owned workbook if this Sheet was constructed directly from a file path."""
        if self._owned_writer is not None:
            self._owned_writer.close()

    def __enter__(self) -> Sheet:
        return self

    def __exit__(self, exc_type: Any, exc_value: Any, exc_tb: Any) -> None:
        self.close()
