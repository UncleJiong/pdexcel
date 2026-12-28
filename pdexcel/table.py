"""DataFrame-to-Excel Table renderer with cell-level formatting, MultiIndex, auto-width, and charting."""

from __future__ import annotations

from collections.abc import Hashable, Mapping, Sequence
from copy import deepcopy
from numbers import Number
from typing import TYPE_CHECKING, Any
from warnings import warn

from pandas import DataFrame, MultiIndex, Series

from pdexcel.chart import Chart
from pdexcel.geometry import CellRange, fill_none, unique_name
from pdexcel.layout import estimate_chart_grid_size
from pdexcel.styles import (
    infer_dtype_num_format,
    sanitize_cell_value,
    suggest_column_width,
)

if TYPE_CHECKING:
    from pdexcel.sheet import Sheet

_DEFAULT_HEADER_FORMAT: dict[str, Any] = {
    "bold": True,
    "align": "center",
    "valign": "vcenter",
    "text_wrap": True,
}
_DEFAULT_TITLE_FORMAT: dict[str, Any] = {
    "bold": True,
    "align": "center",
    "valign": "vcenter",
}
_DEFAULT_CELL_FORMAT: dict[str, Any] = {
    "valign": "vcenter",
}
_DEFAULT_URL_FORMAT: dict[str, Any] = {
    "font_color": "#2563EB",
    "underline": 1,
    "valign": "vcenter",
}
_HIGHLIGHT_MAX_FORMAT: dict[str, Any] = {
    "bg_color": "#C6EFCE",
    "font_color": "#006100",
    "bold": True,
}
_HIGHLIGHT_MIN_FORMAT: dict[str, Any] = {
    "bg_color": "#FFC7CE",
    "font_color": "#9C0006",
    "bold": True,
}


def _normalize_start_loc(
    loc_table: Sequence[int | None] | CellRange | None,
) -> tuple[int, int]:
    if loc_table is None:
        return 0, 0
    if isinstance(loc_table, CellRange):
        return loc_table.row_start, loc_table.col_start
    if len(loc_table) == 2:
        row = 0 if loc_table[0] is None else int(loc_table[0])
        col = 0 if loc_table[1] is None else int(loc_table[1])
        return row, col
    if len(loc_table) >= 4:
        row = 0 if loc_table[0] is None else int(loc_table[0])
        col = 0 if loc_table[2] is None else int(loc_table[2])
        return row, col
    raise ValueError(f"Unsupported loc_table format: {loc_table!r}")


def _col_label_str(col: Any) -> str:
    if isinstance(col, tuple):
        return " / ".join(str(part) for part in col if part is not None and str(part) != "")
    return str(col)


class Table:
    """Represents a DataFrame or Series rendered as a formatted table on a :class:`~pdexcel.sheet.Sheet`."""

    def __init__(
        self,
        df: DataFrame | Series,
        table_name: str | None = None,
        index: bool = True,
        loc_table: Sequence[int | None] | CellRange | None = None,
        sheet: Sheet | None = None,
        show_tablename: bool = True,
        *,
        tbl_style: str | bool | None = None,
        total_func: Mapping[Any, Mapping[str, Any]] | None = None,
        tbl_pars: Mapping[str, Any] | None = None,
        merge_format: Mapping[str, Any] | None = None,
        dicformat: Mapping[str, Any] | None = None,
        dicformat_header: Mapping[str, Any] | None = None,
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
        **kwargs: Any,
    ) -> None:
        """Render a pandas ``DataFrame`` or ``Series`` onto a worksheet as a formatted table.

        Parameters
        ----------
        df:
            Input ``DataFrame`` or ``Series`` (supports single-level and MultiIndex rows/columns).
        table_name:
            Title text and registry identifier for the table.
        index:
            If ``True`` (default), write the DataFrame index columns.
        loc_table:
            Top-left anchor ``(row, col)``, ``(row, None, col, None)``, or :class:`CellRange`.
        sheet:
            Target :class:`~pdexcel.sheet.Sheet`; if ``None``, creates a detached geometry-only Table.
        show_tablename:
            If ``True``, render a merged title banner row above the table header.
        tbl_style:
            Excel Table style name (e.g. ``'Table Style Medium 6'``), or ``False`` for plain cells.
        total_func:
            Mapping of column names to Excel total row options (``total_string`` / ``total_function``).
            Standard functions (``sum``, ``average``, ``min``, ``max``, ``count``) also populate
            cached ``total_value`` automatically for previewers and PDF exports.
        tbl_pars:
            Extra options passed to ``xlsxwriter.worksheet.add_table``.
        merge_format, dicformat, dicformat_header, col_formats, index_format:
            Cell-level ``xlsxwriter`` format dicts for title, data, headers, specific columns, and index.
        na_rep, inf_rep:
            Optional replacement strings for missing values and ``±inf``.
        merge_index:
            If ``True`` (default), vertically merge repeated outer labels in MultiIndex rows.
        auto_format:
            If ``True``, infer default ``num_format`` from column dtypes.
        formula_columns, url_columns:
            Column names containing live Excel formulas or clickable URLs.
        header_height, row_height:
            Header row height (``'auto'`` or points) and optional data row height in points.
        """
        self.table_name: str | None = table_name
        self.show_tablename: bool = bool(show_tablename)
        self.index: bool = bool(index)
        self.sheet: Sheet | None = sheet
        self.df: DataFrame = self._normalize_df(df)

        self.na_rep: str | None = na_rep
        self.inf_rep: str | None = inf_rep
        self.merge_index: bool = bool(merge_index)
        self.auto_format: bool = bool(auto_format)
        self._formula_columns: set[Any] = set(formula_columns) if formula_columns else set()
        self._url_columns: set[Any] = set(url_columns) if url_columns else set()
        self._header_height = header_height
        self._row_height = row_height

        theme = self.sheet.theme if self.sheet is not None else None
        self._tbl_style = (
            theme.tbl_style if (tbl_style is None and theme is not None) else tbl_style
        )
        self._total_func = deepcopy(dict(total_func)) if total_func is not None else None
        self._tbl_pars = deepcopy(dict(tbl_pars)) if tbl_pars is not None else None

        self._has_multiindex_rows: bool = isinstance(self.df.index, MultiIndex)
        self._has_multiindex_cols: bool = isinstance(self.df.columns, MultiIndex)
        self._has_total_row: bool = bool(
            self._total_func
            and not self._has_multiindex_rows
            and not self._has_multiindex_cols
            and self._tbl_style is not False
            and self._tbl_style != ""
            and len(self.df) > 0
        )

        # Build format dicts: defaults -> theme -> explicit user overrides
        self._cell_format_dict: dict[str, Any] = dict(_DEFAULT_CELL_FORMAT)
        if theme and theme.cell_format:
            self._cell_format_dict.update(theme.cell_format)
        if dicformat:
            self._cell_format_dict.update(dicformat)

        self._header_format_dict: dict[str, Any] = dict(_DEFAULT_HEADER_FORMAT)
        if theme and theme.header_format:
            self._header_format_dict.update(theme.header_format)
        if dicformat_header:
            self._header_format_dict.update(dicformat_header)

        self._index_format_dict: dict[str, Any] = dict(_DEFAULT_CELL_FORMAT)
        if theme and theme.index_format:
            self._index_format_dict.update(theme.index_format)
        if index_format:
            self._index_format_dict.update(index_format)

        self._col_formats: dict[Any, dict[str, Any]] = {}
        if col_formats:
            for col_key, fmt_dict in col_formats.items():
                self._col_formats[col_key] = dict(fmt_dict)

        self.charts: dict[str, Chart] = {}
        self.table: Any = None
        self.header_format: Any = None

        origin_row, origin_col = _normalize_start_loc(loc_table)
        self.startloc_tbl: tuple[int, None, int, None] = (origin_row, None, origin_col, None)

        if self.sheet is None:
            self.sheetname: str | None = None
            self.startloc_chart: Any = self.startloc_tbl
            self.workbook: Any = None
            self.worksheet: Any = None
        else:
            self.sheetname = self.sheet.sheetname
            self.startloc_chart = self.sheet.loc_chart_next
            self.workbook = self.sheet.workbook
            self.worksheet = self.sheet.worksheet

        self._compute_geometry(origin_row, origin_col)
        self._compute_headings()

        if self.sheet is not None:
            if self.show_tablename:
                self._insert_title(merge_format)
            self._write_table(**kwargs)

    def _normalize_df(self, df: DataFrame | Series) -> DataFrame:
        if isinstance(df, Series):
            return df.to_frame()
        if isinstance(df, DataFrame):
            return df.copy()
        raise TypeError(
            f"The argument 'df' must be a pandas DataFrame or Series, got {type(df).__name__}"
        )

    def _compute_geometry(self, origin_row: int, origin_col: int) -> None:
        self.title_row: int | None = origin_row if self.show_tablename else None
        header_row = origin_row + (1 if self.show_tablename else 0)
        self.n_header_rows: int = (
            self.df.columns.nlevels if self._has_multiindex_cols else 1
        )
        self.header_row: int = header_row
        self.header_row_end: int = header_row + self.n_header_rows - 1
        self.data_row_start: int = self.header_row_end + 1

        n_rows, n_cols = self.df.shape
        if self.index:
            n_index = self.df.index.nlevels if self._has_multiindex_rows else 1
        else:
            n_index = 0
        self.n_index_cols: int = n_index

        total_cols = n_index + n_cols
        if total_cols == 0:
            raise ValueError("Cannot write a DataFrame with 0 columns and index=False.")

        data_end_row = self.header_row_end + n_rows
        table_end_row = data_end_row + (1 if self._has_total_row else 0)
        end_col = origin_col + total_cols - 1

        self.table_range: CellRange = CellRange(header_row, table_end_row, origin_col, end_col)
        self.bounding_range: CellRange = CellRange(
            origin_row, table_end_row, origin_col, end_col
        )

        self.index_ranges: list[CellRange] = [
            CellRange(self.header_row_end, data_end_row, origin_col + i, origin_col + i)
            for i in range(n_index)
        ]

        val_col_base = origin_col + n_index
        self.value_ranges: list[CellRange] = [
            CellRange(self.header_row_end, data_end_row, val_col_base + i, val_col_base + i)
            for i in range(n_cols)
        ]

        # Backwards-compatible coordinate lists (never mutated by getters)
        self.loc_index: list[list[int]] = [list(r.as_tuple()) for r in self.index_ranges]
        self.loc_val: list[list[int]] = [list(r.as_tuple()) for r in self.value_ranges]
        idx_block = (
            [self.header_row_end, data_end_row, origin_col, origin_col + n_index - 1]
            if n_index > 0
            else [self.header_row_end, data_end_row, origin_col, origin_col - 1]
        )
        val_block = (
            [self.header_row_end, data_end_row, val_col_base, end_col]
            if n_cols > 0
            else [self.header_row_end, data_end_row, val_col_base, val_col_base - 1]
        )
        self.loc_tbl: list[list[int]] = [
            list(self.table_range.as_tuple()),
            idx_block,
            val_block,
        ]

    def _compute_headings(self) -> None:
        self.columns_df: list[Any] = list(self.df.columns)
        idx_headers: list[str] = []
        if self.n_index_cols == 1:
            name = self.df.index.name
            idx_headers = [" " if name is None or str(name) == "" else str(name)]
        elif self.n_index_cols > 1:
            for i, name in enumerate(self.df.index.names):
                if name is None or str(name) == "":
                    idx_headers.append(" " * (i + 1))
                else:
                    idx_headers.append(str(name))

        raw_headings = idx_headers + [_col_label_str(c) for c in self.columns_df]
        deduped: list[str] = []
        seen: set[str] = set()
        for h in raw_headings:
            candidate = h if h else " "
            while candidate in seen:
                candidate = f"{candidate} "
            seen.add(candidate)
            deduped.append(candidate)
        self.headings: list[str] = deduped
        self._index_headings: list[str] = deduped[: self.n_index_cols]
        self._column_headings: list[str] = deduped[self.n_index_cols :]

    def _insert_title(self, merge_format: Mapping[str, Any] | None = None) -> None:
        assert self.sheet is not None and self.title_row is not None
        fm_dict = dict(_DEFAULT_TITLE_FORMAT)
        if self.sheet.theme and self.sheet.theme.table_title_format:
            fm_dict.update(self.sheet.theme.table_title_format)
        if merge_format:
            fm_dict.update(merge_format)
        fmt = self.sheet.formats.get(fm_dict)
        title_range = CellRange(
            self.title_row,
            self.title_row,
            self.table_range.col_start,
            self.table_range.col_end,
        )
        title_text = "" if self.table_name is None else str(self.table_name)
        if title_range.is_single_cell:
            self.worksheet.write(self.title_row, title_range.col_start, title_text, fmt)
        else:
            self.worksheet.merge_range(
                self.title_row,
                title_range.col_start,
                self.title_row,
                title_range.col_end,
                title_text,
                fmt,
            )

    def _precompute_col_formats(
        self,
        base_dict: Mapping[str, Any],
        col_key: Any | None,
        series: Series | None = None,
    ) -> dict[str, Any]:
        """Pre-resolve Format objects once per column to avoid per-cell dict/hash overhead."""
        assert self.sheet is not None
        merged = dict(base_dict)
        if col_key is not None and col_key in self._col_formats:
            merged.update(self._col_formats[col_key])

        if self.auto_format and series is not None and "num_format" not in merged:
            inferred = infer_dtype_num_format(series)
            if inferred is not None:
                merged["num_format"] = inferred

        scalar_fmt = self.sheet.formats.get(merged)

        if "num_format" in merged:
            date_fmt = scalar_fmt
            datetime_fmt = scalar_fmt
        else:
            dt_dict = dict(merged)
            dt_dict["num_format"] = self.sheet.datetime_format or "yyyy-mm-dd hh:mm:ss"
            datetime_fmt = self.sheet.formats.get(dt_dict)

            d_dict = dict(merged)
            d_dict["num_format"] = self.sheet.date_format or "yyyy-mm-dd"
            date_fmt = self.sheet.formats.get(d_dict)

        url_dict = dict(_DEFAULT_URL_FORMAT)
        url_dict.update(merged)
        url_dict.setdefault("font_color", "#2563EB")
        url_dict.setdefault("underline", 1)
        url_fmt = self.sheet.formats.get(url_dict)

        return {
            "scalar": scalar_fmt,
            "blank": scalar_fmt,
            "date": date_fmt,
            "datetime": datetime_fmt,
            "time": scalar_fmt,
            "timedelta": scalar_fmt,
            "url": url_fmt,
        }

    def _apply_header_row_heights(self, texts_by_row: list[list[str]]) -> None:
        if self.sheet is None or self._header_height is None:
            return
        if isinstance(self._header_height, Number) and not isinstance(self._header_height, bool):
            h = float(self._header_height)
            for lvl in range(self.n_header_rows):
                self.worksheet.set_row(self.header_row + lvl, h)
        elif isinstance(self._header_height, str) and self._header_height.lower() == "auto":
            for lvl, texts in enumerate(texts_by_row):
                max_lines = max((len(str(t).splitlines()) or 1 for t in texts), default=1)
                if max_lines > 1:
                    self.worksheet.set_row(self.header_row + lvl, max(20.0, 16.0 * max_lines))

    def _write_headers(self) -> None:
        assert self.sheet is not None
        hdr_fmt = self.sheet.formats.get(self._header_format_dict)
        self.header_format = hdr_fmt
        origin_col = self.table_range.col_start

        if not self._has_multiindex_cols:
            for offset, text in enumerate(self.headings):
                self.worksheet.write(self.header_row, origin_col + offset, text, hdr_fmt)
            self._apply_header_row_heights([self.headings])
            return

        # MultiIndex columns: merge index header vertically across header levels
        for lvl_idx, idx_text in enumerate(self._index_headings):
            col_c = origin_col + lvl_idx
            if self.n_header_rows > 1:
                self.worksheet.merge_range(
                    self.header_row,
                    col_c,
                    self.header_row_end,
                    col_c,
                    idx_text,
                    hdr_fmt,
                )
            else:
                self.worksheet.write(self.header_row, col_c, idx_text, hdr_fmt)

        # Write grouped column levels (merging consecutive matching prefixes in outer levels)
        val_base_col = origin_col + self.n_index_cols
        col_tuples = list(self.df.columns)
        n_cols = len(col_tuples)
        texts_by_row: list[list[str]] = [[] for _ in range(self.n_header_rows)]

        for lvl in range(self.n_header_rows):
            row_idx = self.header_row + lvl
            is_outer = lvl < self.n_header_rows - 1
            c = 0
            while c < n_cols:
                prefix = col_tuples[c][: lvl + 1]
                label = "" if col_tuples[c][lvl] is None else str(col_tuples[c][lvl])
                texts_by_row[lvl].append(label)
                end_c = c
                if is_outer:
                    while end_c + 1 < n_cols and col_tuples[end_c + 1][: lvl + 1] == prefix:
                        end_c += 1
                if end_c > c:
                    self.worksheet.merge_range(
                        row_idx,
                        val_base_col + c,
                        row_idx,
                        val_base_col + end_c,
                        label,
                        hdr_fmt,
                    )
                else:
                    self.worksheet.write(row_idx, val_base_col + c, label, hdr_fmt)
                c = end_c + 1

        self._apply_header_row_heights(texts_by_row)

    def _write_single_cell(
        self,
        row: int,
        col: int,
        raw_val: Any,
        fmt_map: dict[str, Any],
        *,
        is_formula_col: bool = False,
        is_url_col: bool = False,
    ) -> None:
        if is_url_col and raw_val is not None:
            if isinstance(raw_val, tuple) and len(raw_val) == 2:
                url_str, label = str(raw_val[0]), str(raw_val[1])
                self.worksheet.write_url(row, col, url_str, fmt_map["url"], string=label)
                return
            if isinstance(raw_val, str) and raw_val.strip():
                self.worksheet.write_url(row, col, raw_val.strip(), fmt_map["url"])
                return

        if is_formula_col:
            if (
                isinstance(raw_val, tuple)
                and len(raw_val) == 2
                and isinstance(raw_val[0], str)
                and raw_val[0].startswith("=")
            ):
                self.worksheet.write_formula(row, col, raw_val[0], fmt_map["scalar"], raw_val[1])
                return
            if isinstance(raw_val, str) and raw_val.startswith("="):
                self.worksheet.write_formula(row, col, raw_val, fmt_map["scalar"])
                return

        val, kind = sanitize_cell_value(raw_val, na_rep=self.na_rep, inf_rep=self.inf_rep)
        fmt = fmt_map.get(kind or "scalar", fmt_map["scalar"])
        if kind == "blank":
            self.worksheet.write_blank(row, col, None, fmt)
        else:
            self.worksheet.write(row, col, val, fmt)

    def _write_index_columns(self) -> None:
        assert self.sheet is not None
        n_rows = len(self.df)
        if n_rows == 0 or self.n_index_cols == 0:
            return

        data_start_row = self.data_row_start
        origin_col = self.table_range.col_start

        if not self._has_multiindex_rows or not self.merge_index:
            for lvl in range(self.n_index_cols):
                idx_vals = self.df.index.get_level_values(lvl)
                col_idx = origin_col + lvl
                fmt_map = self._precompute_col_formats(self._index_format_dict, None)
                for r_off, raw_val in enumerate(idx_vals):
                    self._write_single_cell(data_start_row + r_off, col_idx, raw_val, fmt_map)
            return

        # MultiIndex row merging for outer levels (0 .. n_index_cols - 2)
        idx_tuples = list(self.df.index)
        for lvl in range(self.n_index_cols):
            col_idx = origin_col + lvl
            fmt_map = self._precompute_col_formats(self._index_format_dict, None)
            is_outer = lvl < self.n_index_cols - 1
            r = 0
            while r < n_rows:
                raw_val = idx_tuples[r][lvl]
                prefix = idx_tuples[r][: lvl + 1]
                end_r = r
                if is_outer:
                    while end_r + 1 < n_rows and idx_tuples[end_r + 1][: lvl + 1] == prefix:
                        end_r += 1
                if end_r > r:
                    val, kind = sanitize_cell_value(
                        raw_val, na_rep=self.na_rep, inf_rep=self.inf_rep
                    )
                    fmt = fmt_map.get(kind or "scalar", fmt_map["scalar"])
                    self.worksheet.merge_range(
                        data_start_row + r,
                        col_idx,
                        data_start_row + end_r,
                        col_idx,
                        "" if kind == "blank" else val,
                        fmt,
                    )
                else:
                    self._write_single_cell(data_start_row + r, col_idx, raw_val, fmt_map)
                r = end_r + 1

    def _write_data_cells(self, columns_subset: Sequence[Any] | None = None) -> None:
        assert self.sheet is not None
        n_rows = len(self.df)
        if n_rows == 0:
            return

        data_start_row = self.data_row_start
        origin_col = self.table_range.col_start

        if columns_subset is None:
            self._write_index_columns()
            col_indices = list(range(len(self.columns_df)))
        else:
            col_indices = []
            for c in columns_subset:
                col_indices.extend(self._find_column_positions(c))

        val_base_col = origin_col + self.n_index_cols
        for c_pos in col_indices:
            col_key = self.columns_df[c_pos]
            col_excel = val_base_col + c_pos
            series = self.df.iloc[:, c_pos]
            fmt_map = self._precompute_col_formats(self._cell_format_dict, col_key, series)
            is_formula = col_key in self._formula_columns
            is_url = col_key in self._url_columns

            for r_off, raw_val in enumerate(series):
                self._write_single_cell(
                    data_start_row + r_off,
                    col_excel,
                    raw_val,
                    fmt_map,
                    is_formula_col=is_formula,
                    is_url_col=is_url,
                )

        if columns_subset is None and self._row_height is not None:
            rh = float(self._row_height)
            for r_off in range(n_rows):
                self.worksheet.set_row(data_start_row + r_off, rh)

    def _apply_excel_table(self) -> None:
        assert self.sheet is not None
        if self._tbl_style is False or self._tbl_style == "":
            return
        if self._has_multiindex_rows or self._has_multiindex_cols:
            warn("MultiIndex is unsupported for Excel Table formatting; writing plain cells.")
            return
        if len(self.df) == 0:
            return

        style_name = "Table Style Medium 6" if self._tbl_style is None else str(self._tbl_style)
        pars: dict[str, Any] = deepcopy(self._tbl_pars) if self._tbl_pars is not None else {}
        pars.setdefault("autofilter", False)
        pars["style"] = style_name

        hdr_fmt = self.sheet.formats.get(self._header_format_dict)
        col_specs: list[dict[str, Any]] = []

        total_lookup: dict[Any, Mapping[str, Any]] = {}
        if self._total_func:
            for k, v in self._total_func.items():
                total_lookup[k] = v
                total_lookup[str(k)] = v

        orig_keys: list[Any] = list(self._index_headings) + list(self.columns_df)
        for col_idx_in_tbl, (heading, orig_key) in enumerate(zip(self.headings, orig_keys)):
            spec: dict[str, Any] = {"header": heading}
            if hdr_fmt is not None:
                spec["header_format"] = hdr_fmt
            if self._has_total_row:
                t_spec = total_lookup.get(orig_key) or total_lookup.get(heading)
                if t_spec:
                    spec.update(t_spec)
                    # Pre-populate cached total_value & column format for previewers / PDF exports
                    val_pos = col_idx_in_tbl - self.n_index_cols
                    if 0 <= val_pos < len(self.columns_df):
                        series = self.df.iloc[:, val_pos]
                        if "format" not in spec:
                            fmt_map = self._precompute_col_formats(
                                self._cell_format_dict, self.columns_df[val_pos], series
                            )
                            if fmt_map["scalar"] is not None:
                                spec["format"] = fmt_map["scalar"]
                        if "total_value" not in spec and "total_function" in spec:
                            computed = self._compute_total_value(series, str(spec["total_function"]))
                            if computed is not None:
                                spec["total_value"] = computed
            col_specs.append(spec)

        if self._has_total_row:
            pars["total_row"] = True
        pars["columns"] = col_specs

        tr = self.table_range
        self.tbl_pars = (tr.to_xl(), pars)
        self.table = self.worksheet.add_table(
            tr.row_start, tr.col_start, tr.row_end, tr.col_end, pars
        )

    def _write_table(self, **kwargs: Any) -> None:
        _ = kwargs
        self._write_headers()
        self._write_data_cells()
        self._apply_excel_table()

    # ------------------------------------------------------------------
    # Coordinate & range accessors (strictly pure / non-mutating)
    # ------------------------------------------------------------------
    def _find_column_positions(self, column_name: Any) -> list[int]:
        positions = [i for i, col in enumerate(self.columns_df) if col == column_name]
        if not positions:
            raise KeyError(
                f"Column {column_name!r} not found in table columns {self.columns_df!r}"
            )
        return positions

    def __getitem__(self, column_name: Any) -> CellRange:
        """Return the data :class:`CellRange` for *column_name* (e.g. ``table['Sales']``)."""
        return self.column_range(column_name, include_header=False)

    def get_columns(self, column_name: Any) -> list[int]:
        """Return 0-based positions of *column_name* within ``self.df.columns``."""
        return [i for i, col in enumerate(self.columns_df) if col == column_name]

    def index_range(
        self,
        level: int | None = None,
        *,
        include_header: bool = False,
    ) -> CellRange | None:
        """Return an immutable :class:`CellRange` for the table index (or ``None`` if ``index=False``).

        Parameters
        ----------
        level:
            0-based MultiIndex level, or ``None`` to span all index columns.
        include_header:
            If ``True``, start at the bottom header row; otherwise start at the first data row.

        Returns
        -------
        CellRange | None
        """
        if self.n_index_cols == 0 or len(self.df) == 0:
            return None
        row_start = self.header_row_end if include_header else self.data_row_start
        row_end = self.header_row_end + len(self.df)
        if level is None:
            return CellRange(
                row_start,
                row_end,
                self.index_ranges[0].col_start,
                self.index_ranges[-1].col_end,
            )
        rng = self.index_ranges[level]
        return rng.with_rows(row_start, row_end)

    def column_header_range(self, column_name: Any) -> CellRange:
        """Return the single-cell :class:`CellRange` for a column's leaf header."""
        pos = self._find_column_positions(column_name)[0]
        col = self.value_ranges[pos].col_start
        return CellRange(self.header_row_end, self.header_row_end, col, col)

    def column_range(
        self,
        column_name: Any,
        *,
        include_header: bool = False,
    ) -> CellRange:
        """Return the :class:`CellRange` for a single column's values (and optional header).

        Parameters
        ----------
        column_name:
            Column label in ``self.df.columns`` (including MultiIndex tuples).
        include_header:
            If ``True``, include the leaf header cell in the returned range.

        Returns
        -------
        CellRange
        """
        pos = self._find_column_positions(column_name)[0]
        return self.column_range_by_pos(pos, include_header=include_header)

    def column_range_by_pos(
        self,
        col_pos: int,
        *,
        include_header: bool = False,
    ) -> CellRange:
        """Return the :class:`CellRange` for a value column by its 0-based DataFrame position.

        Parameters
        ----------
        col_pos:
            0-based column index in ``self.df.columns``.
        include_header:
            If ``True``, include the leaf header cell in the returned range.

        Returns
        -------
        CellRange
        """
        if col_pos < 0 or col_pos >= len(self.value_ranges):
            raise IndexError(
                f"Column position {col_pos} out of range for {len(self.value_ranges)} columns."
            )
        base = self.value_ranges[col_pos]
        if include_header or len(self.df) == 0:
            return base
        return base.with_rows(self.data_row_start, self.header_row_end + len(self.df))

    def get_loc_table(self, if_sheetname: bool = False) -> str:
        """Return the Excel range string of the full table (header + data + optional total row)."""
        sheetname = self.sheetname if if_sheetname else None
        return self.table_range.to_xl(sheetname=sheetname)

    def get_loc_index(
        self,
        level: int | Sequence[int] | None = None,
        if_sheetname: bool = False,
        if_header: bool = True,
    ) -> str:
        """Return the Excel range string of the index column(s).

        Parameters
        ----------
        level:
            0-based MultiIndex level, sequence of levels, or ``None`` for all index columns.
        if_sheetname:
            If ``True``, prefix with the quoted worksheet name.
        if_header:
            For backwards compatibility, ``True`` skips the header row (returns data cells only),
            while ``False`` includes the header row.

        Returns
        -------
        str
            Excel A1 range reference (or ``''`` when ``index=False``).
        """
        if self.n_index_cols == 0:
            return ""
        sheetname = self.sheetname if if_sheetname else None
        include_header = not if_header

        if level is None:
            rng = self.index_range(level=None, include_header=include_header)
            return rng.to_xl(sheetname=sheetname) if rng is not None else ""
        if isinstance(level, int):
            rng = self.index_range(level=level, include_header=include_header)
            return rng.to_xl(sheetname=sheetname) if rng is not None else ""
        parts = []
        for lvl in level:
            rng = self.index_range(level=lvl, include_header=include_header)
            if rng is not None:
                parts.append(rng.to_xl(sheetname=sheetname))
        return ",".join(parts)

    def get_loc_value(
        self,
        column_name: Any = None,
        column_i: int | Sequence[int] | None = None,
        if_columnname: bool = True,
        if_value: bool = True,
        if_sheetname: bool = False,
    ) -> str:
        """Return Excel A1 range string(s) for selected value column(s).

        Parameters
        ----------
        column_name:
            Single column label or sequence of labels (raises ``KeyError`` if missing).
        column_i:
            0-based column position or sequence of positions (used when *column_name* is ``None``).
        if_columnname:
            Include the leaf header row in the returned reference.
        if_value:
            Include data rows in the returned reference.
        if_sheetname:
            If ``True``, prefix references with the quoted worksheet name.

        Returns
        -------
        str
            Comma-joined Excel A1 reference string.
        """
        if not if_columnname and not if_value:
            raise ValueError(
                "At least one of `if_columnname` or `if_value` must be True."
            )
        sheetname = self.sheetname if if_sheetname else None

        def _format_rng(rng: CellRange) -> str:
            if if_columnname and not if_value:
                return rng.with_rows(self.header_row_end, self.header_row_end).to_xl(
                    sheetname=sheetname
                )
            if not if_columnname and if_value:
                if len(self.df) == 0:
                    return rng.to_xl(sheetname=sheetname)
                return rng.with_rows(self.data_row_start, self.header_row_end + len(self.df)).to_xl(
                    sheetname=sheetname
                )
            return rng.to_xl(sheetname=sheetname)

        if column_name is None and column_i is None:
            if not self.value_ranges:
                return ""
            full_val = CellRange(
                self.header_row_end,
                self.header_row_end + len(self.df),
                self.value_ranges[0].col_start,
                self.value_ranges[-1].col_end,
            )
            return _format_rng(full_val)

        positions: list[int] = []
        if column_name is not None:
            if isinstance(column_name, (str, bytes)) or not isinstance(column_name, Sequence):
                positions = self._find_column_positions(column_name)
            elif isinstance(column_name, Hashable) and column_name in self.df.columns:
                positions = self._find_column_positions(column_name)
            else:
                for col in column_name:
                    positions.extend(self._find_column_positions(col))
        else:
            if isinstance(column_i, int):
                positions = [column_i]
            else:
                assert column_i is not None
                positions = list(column_i)

        return ",".join(_format_rng(self.value_ranges[pos]) for pos in positions)

    # ------------------------------------------------------------------
    # Formatting & conditional format shortcuts (cell-level, chainable)
    # ------------------------------------------------------------------
    def format_header(self, dicformat: Mapping[str, Any] | None = None) -> Table:
        """Update header cell formatting for this table (without affecting other tables on the row)."""
        if self.sheet is None:
            return self
        if dicformat is not None:
            self._header_format_dict = dict(dicformat)
        self._write_headers()
        return self

    def format_cells(
        self,
        dicformat: Mapping[str, Any] | None = None,
        columns: Any = None,
        **kwargs: Any,
    ) -> Table:
        """Apply cell formatting to this table's data cells (or specific columns).

        Parameters
        ----------
        dicformat:
            ``xlsxwriter`` format dictionary (e.g. ``{'num_format': '0.00%'}``).
        columns:
            Optional single column label or list of labels; applies to all value columns when ``None``.
        **kwargs:
            Additional format properties merged on top of *dicformat*.

        Returns
        -------
        Table
            ``self`` for method chaining.
        """
        if self.sheet is None:
            return self
        update_dict: dict[str, Any] = {}
        if dicformat:
            update_dict.update(dicformat)
        update_dict.update(kwargs)
        if not update_dict:
            return self

        if columns is None:
            self._cell_format_dict.update(update_dict)
            self._write_data_cells(columns_subset=self.columns_df)
        else:
            col_list = self._normalize_column_list(columns)
            for col in col_list:
                self._find_column_positions(col)
                existing = self._col_formats.get(col, {})
                existing.update(update_dict)
                self._col_formats[col] = existing
            self._write_data_cells(columns_subset=col_list)
        return self

    def set_col_format(self, col_formats: Mapping[Any, Mapping[str, Any]]) -> Table:
        """Set per-column formats (e.g. ``{'rate': {'num_format': '0.00%'}}``)."""
        if self.sheet is None:
            return self
        cols_updated: list[Any] = []
        for col, fmt_dict in col_formats.items():
            self._find_column_positions(col)
            existing = self._col_formats.get(col, {})
            existing.update(fmt_dict)
            self._col_formats[col] = existing
            cols_updated.append(col)
        if cols_updated:
            self._write_data_cells(columns_subset=cols_updated)
        return self

    def _normalize_column_list(self, columns: Any) -> list[Any]:
        if isinstance(columns, (str, bytes)) or not isinstance(columns, Sequence):
            return [columns]
        if isinstance(columns, Hashable) and columns in self.df.columns:
            return [columns]
        return list(columns)

    def add_conditional_format(
        self,
        columns: Any = None,
        **options: Any,
    ) -> Table:
        """Apply an ``xlsxwriter`` conditional format to data cells of selected or all value columns."""
        if self.sheet is None or len(self.df) == 0 or not self.value_ranges:
            return self
        opts = dict(options)
        if "format" in opts and isinstance(opts["format"], Mapping):
            opts["format"] = self.sheet.formats.get(opts["format"])

        if columns is None:
            r1 = self.data_row_start
            r2 = self.header_row_end + len(self.df)
            c1 = self.value_ranges[0].col_start
            c2 = self.value_ranges[-1].col_end
            self.worksheet.conditional_format(r1, c1, r2, c2, opts)
        else:
            for col in self._normalize_column_list(columns):
                rng = self.column_range(col, include_header=False)
                self.worksheet.conditional_format(
                    rng.row_start, rng.col_start, rng.row_end, rng.col_end, opts
                )
        return self

    def add_data_bar(
        self,
        columns: Any = None,
        *,
        color: str = "#4E79A7",
        **kwargs: Any,
    ) -> Table:
        """Add Excel data bars to selected or all value columns.

        Parameters
        ----------
        columns:
            Column label, list of labels, or ``None`` for all value columns.
        color:
            Bar hex fill color (default ``'#4E79A7'``).
        **kwargs:
            Extra ``xlsxwriter`` ``data_bar`` options (e.g. ``bar_solid=True``).

        Returns
        -------
        Table
            ``self`` for method chaining.
        """
        opts = {"type": "data_bar", "bar_color": color, **kwargs}
        return self.add_conditional_format(columns=columns, **opts)

    def add_color_scale(
        self,
        columns: Any = None,
        *,
        min_color: str = "#F8696B",
        mid_color: str = "#FFEB84",
        max_color: str = "#63BE7B",
        **kwargs: Any,
    ) -> Table:
        """Add a 3-color gradient scale to selected or all value columns.

        Parameters
        ----------
        columns:
            Column label, list of labels, or ``None`` for all value columns.
        min_color, mid_color, max_color:
            Hex colors for minimum, midpoint, and maximum values.

        Returns
        -------
        Table
            ``self`` for method chaining.
        """
        opts = {
            "type": "3_color_scale",
            "min_color": min_color,
            "mid_color": mid_color,
            "max_color": max_color,
            **kwargs,
        }
        return self.add_conditional_format(columns=columns, **opts)

    def highlight_max(
        self,
        columns: Any = None,
        *,
        format: Mapping[str, Any] | None = None,
    ) -> Table:
        """Highlight the maximum value (top 1) in each selected column.

        Parameters
        ----------
        columns:
            Column label, list of labels, or ``None`` for all value columns.
        format:
            Optional ``xlsxwriter`` format dict (defaults to green bold highlight).

        Returns
        -------
        Table
            ``self`` for method chaining.
        """
        fmt = dict(_HIGHLIGHT_MAX_FORMAT) if format is None else dict(format)
        target_cols = self.columns_df if columns is None else self._normalize_column_list(columns)
        for col in target_cols:
            self.add_conditional_format(columns=col, type="top", value=1, format=fmt)
        return self

    def highlight_min(
        self,
        columns: Any = None,
        *,
        format: Mapping[str, Any] | None = None,
    ) -> Table:
        """Highlight the minimum value (bottom 1) in each selected column.

        Parameters
        ----------
        columns:
            Column label, list of labels, or ``None`` for all value columns.
        format:
            Optional ``xlsxwriter`` format dict (defaults to red bold highlight).

        Returns
        -------
        Table
            ``self`` for method chaining.
        """
        fmt = dict(_HIGHLIGHT_MIN_FORMAT) if format is None else dict(format)
        target_cols = self.columns_df if columns is None else self._normalize_column_list(columns)
        for col in target_cols:
            self.add_conditional_format(columns=col, type="bottom", value=1, format=fmt)
        return self

    def highlight_cells(
        self,
        columns: Any = None,
        *,
        criteria: str = ">",
        value: Any = 0,
        format: Mapping[str, Any] | None = None,
        **kwargs: Any,
    ) -> Table:
        """Highlight cells satisfying a comparison rule (e.g. ``criteria='<', value=0``).

        Parameters
        ----------
        columns:
            Column label, list of labels, or ``None`` for all value columns.
        criteria:
            Comparison operator (``'>'``, ``'<'``, ``'>='``, ``'<='``, ``'=='``, ``'!='``, ``'between'``).
        value:
            Threshold value compared against cell contents.
        format:
            Optional ``xlsxwriter`` highlight format dict.

        Returns
        -------
        Table
            ``self`` for method chaining.
        """
        fmt = dict(_HIGHLIGHT_MAX_FORMAT) if format is None else dict(format)
        opts = {
            "type": "cell",
            "criteria": criteria,
            "value": value,
            "format": fmt,
            **kwargs,
        }
        return self.add_conditional_format(columns=columns, **opts)

    @staticmethod
    def _compute_total_value(series: Series, func_name: str) -> float | int | None:
        """Compute cached numeric result for standard Excel table total functions."""
        fn = func_name.lower()
        try:
            clean = series.dropna()
            if len(clean) == 0:
                return 0
            if fn == "sum":
                return float(clean.sum())
            if fn == "average":
                return float(clean.mean())
            if fn == "min":
                return float(clean.min())
            if fn == "max":
                return float(clean.max())
            if fn in ("count", "count_nums"):
                return int(len(clean))
        except (TypeError, ValueError):
            return None
        return None

    # ------------------------------------------------------------------
    # Column widths
    # ------------------------------------------------------------------
    def _compute_suggested_widths(
        self,
        maxwidth: float = 40.0,
        if_index: bool = True,
        if_value: bool = True,
    ) -> dict[int, float]:
        assert self.sheet is not None
        total_lookup: dict[Any, Mapping[str, Any]] = {}
        if self._total_func:
            for k, v in self._total_func.items():
                total_lookup[k] = v
                total_lookup[str(k)] = v

        widths: dict[int, float] = {}
        if if_index and self.n_index_cols > 0:
            for lvl, rng in enumerate(self.index_ranges):
                col_idx = rng.col_start
                vals: list[Any] = list(self.df.index.get_level_values(lvl)) + [
                    self._index_headings[lvl]
                ]
                t_spec = total_lookup.get(self._index_headings[lvl])
                if t_spec and "total_string" in t_spec:
                    vals.append(t_spec["total_string"])
                widths[col_idx] = suggest_column_width(
                    vals,
                    min_width=10.0,
                    max_width=maxwidth,
                    existing_width=self.sheet.width.get(col_idx),
                )
        if if_value and self.value_ranges:
            for pos, rng in enumerate(self.value_ranges):
                col_idx = rng.col_start
                col_key = self.columns_df[pos]
                header_parts = (
                    list(col_key)
                    if isinstance(col_key, tuple)
                    else [self._column_headings[pos]]
                )
                raw_col_vals = list(self.df.iloc[:, pos])
                if col_key in self._url_columns:
                    col_vals = [
                        v[1] if isinstance(v, tuple) and len(v) == 2 else v for v in raw_col_vals
                    ]
                else:
                    col_vals = raw_col_vals
                vals = col_vals + header_parts
                t_spec = total_lookup.get(col_key) or total_lookup.get(self._column_headings[pos])
                if t_spec and "total_string" in t_spec:
                    vals.append(t_spec["total_string"])
                widths[col_idx] = suggest_column_width(
                    vals,
                    min_width=8.0,
                    max_width=maxwidth,
                    existing_width=self.sheet.width.get(col_idx),
                )
        return widths

    def format_width(
        self,
        width: str | int | float | Mapping[Any, int | float] | None = None,
        maxwidth: float = 40.0,
    ) -> Table:
        """Set worksheet column widths for this table.

        Parameters
        ----------
        width:
            ``'auto'`` to compute Unicode-aware widths from headers and values, a numeric scalar
            for uniform data-column width, a ``{col_name: width}`` dict for per-column overrides,
            or ``None`` to leave widths unchanged.
        maxwidth:
            Upper bound (in Excel character units) when auto-fitting columns.

        Returns
        -------
        Table
            ``self`` for method chaining.
        """
        if width is None or self.sheet is None:
            return self

        new_widths: dict[int, float] = {}
        if isinstance(width, Number) and not isinstance(width, bool):
            fixed = float(width)
            for rng in self.value_ranges:
                col_idx = rng.col_start
                existing = self.sheet.width.get(col_idx, 0.0)
                new_widths[col_idx] = max(existing, fixed)
            new_widths.update(
                self._compute_suggested_widths(maxwidth=maxwidth, if_index=True, if_value=False)
            )
        elif isinstance(width, str) and width.lower() == "auto":
            new_widths = self._compute_suggested_widths(
                maxwidth=maxwidth, if_index=True, if_value=True
            )
        elif isinstance(width, Mapping):
            new_widths = self._compute_suggested_widths(
                maxwidth=maxwidth, if_index=True, if_value=True
            )
            for col_name, col_w in width.items():
                for pos in self._find_column_positions(col_name):
                    col_idx = self.value_ranges[pos].col_start
                    new_widths[col_idx] = float(col_w)
        else:
            raise ValueError(f"Unsupported width specification: {width!r}")

        for col_idx, col_w in new_widths.items():
            self.worksheet.set_column(col_idx, col_idx, col_w)
        self.sheet.width.update(new_widths)
        return self

    # ------------------------------------------------------------------
    # Charting
    # ------------------------------------------------------------------
    def add_chart(
        self,
        loc_chart: Sequence[int | None] | CellRange | None = None,
        chart_name: str | None = None,
        index_col: bool | str | int = True,
        chart_col: Any = None,
        chart_type: str | None = None,
        chart_style: int | None = None,
        y_axis_name: str | Mapping[str, Any] | None = None,
        legend_pars: Mapping[str, Any] | bool | None = None,
        series_pars: Mapping[str, Any] | None = None,
        colormap: str | Sequence[str] | None = None,
        row_space: int = 1,
        *,
        col_space: int = 1,
        placement: str = "right",
        data_labels: bool | Mapping[str, Any] | None = None,
        insert: bool = True,
        **kwargs: Any,
    ) -> Chart:
        """Create and attach a :class:`~pdexcel.chart.Chart` linked to this table.

        Parameters
        ----------
        loc_chart:
            Explicit anchor ``(row, col)``, ``(row, None, col, None)``, or :class:`CellRange`;
            auto-placed collision-free via :class:`LayoutManager` when ``None``.
        chart_name:
            Logical chart name (also used as chart title unless ``title`` is given in *kwargs*).
        index_col:
            Categories source: ``True`` (table index), ``False`` (none), column label, or column index.
        chart_col:
            Column label or list of labels to plot; ``None`` plots all data columns.
        chart_type:
            Excel chart type (default ``'line'``).
        chart_style:
            Optional Excel built-in chart style ID (1–48).
        y_axis_name:
            Y-axis title string or axis options dict.
        legend_pars:
            ``None`` (bottom), ``False`` (hidden), or dict of legend options.
        series_pars:
            Extra options merged into each ``add_series`` call.
        colormap:
            Built-in palette name, matplotlib colormap name, or custom hex color list.
        row_space, col_space:
            Blank rows/columns reserved around the placed chart.
        placement:
            ``'right'`` (default, to the right of tables) or ``'below'`` (under this table).
        data_labels:
            ``True`` for default data labels or an ``xlsxwriter`` data_labels dict.
        insert:
            Set ``False`` when creating a secondary chart to merge via :meth:`Chart.combine`.

        Returns
        -------
        Chart
            The created :class:`~pdexcel.chart.Chart` instance.
        """
        if self.sheet is None:
            raise RuntimeError("Cannot add a chart to a detached Table (sheet is None).")

        eff_colormap = colormap
        if eff_colormap is None and self.sheet.theme is not None:
            eff_colormap = self.sheet.theme.palette

        eff_x_scale = kwargs.get("x_scale")
        eff_y_scale = kwargs.get("y_scale")
        eff_width = kwargs.get("width")
        eff_height = kwargs.get("height")
        if eff_width is not None or eff_height is not None:
            xs = 1.0 if eff_x_scale is None else float(eff_x_scale)
            ys = 1.0 if eff_y_scale is None else float(eff_y_scale)
        else:
            xs = 1.5 if eff_x_scale is None else float(eff_x_scale)
            ys = 1.5 if eff_y_scale is None else float(eff_y_scale)

        est_rows, est_cols = estimate_chart_grid_size(
            x_scale=xs,
            y_scale=ys,
            x_offset=float(kwargs.get("x_offset") or 0),
            y_offset=float(kwargs.get("y_offset") or 0),
            width=eff_width,
            height=eff_height,
        )

        resolved_loc: Sequence[int | None] | CellRange | None = None
        if insert:
            if loc_chart is None:
                row, col = self.sheet.layout.next_chart_origin(
                    est_rows,
                    est_cols,
                    row_space=row_space,
                    col_space=col_space,
                    placement=placement,
                    table_range=self.bounding_range,
                )
                resolved_loc = (row, None, col, None)
            elif isinstance(loc_chart, CellRange):
                resolved_loc = loc_chart
            else:
                fallback = self.sheet.loc_chart_next
                if len(loc_chart) == 2:
                    resolved_loc = (
                        fallback[0] if loc_chart[0] is None else loc_chart[0],
                        None,
                        fallback[2] if loc_chart[1] is None else loc_chart[1],
                        None,
                    )
                else:
                    resolved_loc = fill_none(loc_chart, fallback)

        if chart_name and "title" not in kwargs:
            kwargs["title"] = chart_name

        allocated_name = unique_name(chart_name, prefix="chart", existing=self.charts)
        chart = Chart(
            self,
            chart_name=allocated_name,
            legend_pars=legend_pars,
            loc_chart=resolved_loc,
            index_col=index_col,
            chart_col=chart_col,
            chart_type=chart_type,
            chart_style=chart_style,
            y_axis_name=y_axis_name,
            series_pars=series_pars,
            colormap=eff_colormap,
            data_labels=data_labels,
            insert=insert,
            **kwargs,
        )
        self.charts[allocated_name] = chart
        self.sheet.charts[unique_name(allocated_name, "chart", self.sheet.charts)] = chart

        if insert and chart.range is not None:
            self.sheet.layout.register_chart(chart.range, row_space=row_space)

        return chart
