"""Excel chart wrapper with clean axis/grid state management, data labels, colormaps, and combo charts."""

from __future__ import annotations

from collections.abc import Hashable, Mapping, Sequence
from copy import deepcopy
from typing import TYPE_CHECKING, Any

from pdexcel.geometry import CellRange
from pdexcel.layout import estimate_chart_grid_size
from pdexcel.styles import ColorMap

if TYPE_CHECKING:
    from pdexcel.sheet import Sheet
    from pdexcel.table import Table

_LINE_LIKE_TYPES = frozenset({"line", "scatter", "radar", "stock"})
_PIE_LIKE_TYPES = frozenset({"pie", "doughnut"})


def _resolve_data_labels(
    data_labels: bool | Mapping[str, Any] | None,
    chart_type: str,
) -> dict[str, Any] | None:
    if data_labels is None or data_labels is False:
        return None
    if data_labels is True:
        if chart_type in _PIE_LIKE_TYPES:
            return {"percentage": True, "leader_lines": True}
        return {"value": True}
    if isinstance(data_labels, Mapping):
        return deepcopy(dict(data_labels))
    raise TypeError(
        f"data_labels must be None, bool, or a dict, got {type(data_labels).__name__}"
    )


class Chart:
    """Wrapper around an ``xlsxwriter`` chart bound to a :class:`~pdexcel.table.Table`."""

    def __init__(
        self,
        table: Table,
        chart_name: str | None = None,
        legend_pars: Mapping[str, Any] | bool | None = None,
        *args: Any,
        **kwargs: Any,
    ) -> None:
        """Create a chart bound to *table* and configure legend and major gridlines.

        Parameters
        ----------
        table:
            Source :class:`~pdexcel.table.Table` supplying cell references for series.
        chart_name:
            Logical identifier for the chart within the table/sheet registry.
        legend_pars:
            ``None`` (default bottom legend), ``False`` (hide legend), or a dict of options
            forwarded to :meth:`set_legend`.
        *args, **kwargs:
            Forwarded to :meth:`insert_chart`.
        """
        self.table: Table = table
        self.sheet: Sheet = table.sheet  # type: ignore[assignment]
        self.chart_name: str | None = chart_name

        self._x_axis: dict[str, Any] = {}
        self._y_axis: dict[str, Any] = {}
        self._y2_axis: dict[str, Any] = {}
        self._cm: ColorMap = ColorMap()
        self._set_all_colors: bool = False
        self._chart_type: str = "line"
        self._default_data_labels: dict[str, Any] | None = None

        self.range: CellRange | None = None
        self.loc: tuple[int, int, int, int] | None = None
        self.width: float = 0.0
        self.height: float = 0.0
        self.chart_info: dict[str, Any] = {}

        self.workchart: Any = self.insert_chart(*args, **kwargs)

        if legend_pars is False:
            self.set_legend(none=True)
        elif legend_pars is None:
            self.set_legend(position="bottom")
        elif isinstance(legend_pars, Mapping):
            self.set_legend(**legend_pars)
        else:
            raise TypeError(
                f"legend_pars must be None, False, or a dict, got {type(legend_pars).__name__}"
            )

        grid_color = (
            self.sheet.theme.gridline_color
            if (self.sheet is not None and self.sheet.theme is not None)
            else "#D9D9D9"
        )
        self.set_grid(color=grid_color)

    def set_colors(
        self,
        series_pars: dict[str, Any],
        cm: ColorMap | None = None,
        set_all: bool = False,
    ) -> dict[str, Any]:
        """Assign the next color from *cm* to ``fill`` and/or ``line`` entries in *series_pars*.

        Parameters
        ----------
        series_pars:
            Series options dictionary passed to ``xlsxwriter.chart.Chart.add_series``.
        cm:
            Color cycling iterator; defaults to the chart's internal :class:`ColorMap`.
        set_all:
            If ``True``, assign color even when neither ``fill`` nor ``line`` is present yet.

        Returns
        -------
        dict[str, Any]
            Updated *series_pars* dictionary.
        """
        palette = cm if cm is not None else self._cm
        fill_dict = series_pars.get("fill")
        line_dict = series_pars.get("line")

        need_fill = (
            isinstance(fill_dict, dict)
            and not fill_dict.get("none")
            and "color" not in fill_dict
        )
        need_line = (
            isinstance(line_dict, dict)
            and not line_dict.get("none")
            and "color" not in line_dict
        )
        need_all = set_all and "fill" not in series_pars and "line" not in series_pars

        if need_fill or need_line or need_all:
            color = next(palette)
            if need_fill:
                fill_dict["color"] = color
            if need_line:
                line_dict["color"] = color
            if need_all:
                if self._chart_type in _LINE_LIKE_TYPES:
                    series_pars["line"] = {"color": color}
                else:
                    series_pars["fill"] = {"color": color}
                    series_pars["line"] = {"color": color}
        return series_pars

    def _resolve_categories(self, table: Table, index_col: bool | str | int | tuple[Any, ...]) -> list[Any] | None:
        if index_col is False:
            return None
        if index_col is True:
            idx_range = table.index_range(include_header=False)
            return idx_range.to_chart_ref(table.sheetname) if idx_range is not None else None
        if isinstance(index_col, (str, tuple)):
            col_range = table.column_range(index_col, include_header=False)
            return col_range.to_chart_ref(table.sheetname)
        if isinstance(index_col, int) and not isinstance(index_col, bool):
            col_range = table.column_range_by_pos(index_col, include_header=False)
            return col_range.to_chart_ref(table.sheetname)
        raise TypeError(
            f"index_col must be bool, str, tuple, or int, got {type(index_col).__name__}"
        )

    def insert_chart(
        self,
        loc_chart: Sequence[int | None] | CellRange | None = None,
        index_col: bool | str | int | tuple[Any, ...] = True,
        chart_col: Any = None,
        chart_type: str | None = None,
        title: str | Mapping[str, Any] | None = None,
        chart_style: int | None = None,
        y_axis_name: str | Mapping[str, Any] | None = None,
        x_axis_name: str | Mapping[str, Any] | None = None,
        x_scale: float | None = None,
        y_scale: float | None = None,
        x_offset: int | None = None,
        y_offset: int | None = None,
        legend_pars: Mapping[str, Any] | bool | None = None,
        series_pars: Mapping[str, Any] | None = None,
        colormap: str | Sequence[str] | None = None,
        *,
        subtype: str | None = None,
        width: int | None = None,
        height: int | None = None,
        y2_axis: bool = False,
        data_labels: bool | Mapping[str, Any] | None = None,
        insert: bool = True,
        **kwargs: Any,
    ) -> Any:
        """Create and optionally insert an ``xlsxwriter`` chart into the worksheet.

        Parameters
        ----------
        loc_chart:
            Anchor cell as ``(row, col)``, ``(row, None, col, None)``, or :class:`CellRange`.
        index_col:
            ``True`` to use the table index as categories, ``False`` to omit categories,
            a column label (``str``/``tuple``), or a 0-based column position (``int``).
        chart_col:
            Column label or sequence of column labels to plot; ``None`` plots all data columns.
        chart_type:
            Excel chart type (``'line'``, ``'column'``, ``'bar'``, ``'area'``, ``'pie'``,
            ``'doughnut'``, ``'scatter'``, ``'stock'``, ``'radar'``).
        title:
            Chart title string or ``xlsxwriter`` title options dict.
        chart_style:
            Optional Excel built-in chart style ID (1–48).
        y_axis_name, x_axis_name:
            Axis title string or ``xlsxwriter`` axis options dict.
        x_scale, y_scale:
            Horizontal/vertical scale multipliers (default ``1.5`` when *width*/*height* are unset).
        x_offset, y_offset:
            Pixel offsets from the anchor cell.
        legend_pars:
            Retained for signature parity; legend is configured via :meth:`__init__` / :meth:`set_legend`.
        series_pars:
            Extra options merged into every ``add_series`` call (deep-copied per series).
        colormap:
            Built-in palette name, matplotlib colormap name, or custom hex color list.
        subtype:
            Optional chart subtype (e.g. ``'stacked'``, ``'percent_stacked'``).
        width, height:
            Explicit chart dimensions in pixels.
        y2_axis:
            If ``True``, bind all series to the secondary Y-axis (useful before :meth:`combine`).
        data_labels:
            ``True`` for sensible defaults (values, or percentages for pie/doughnut), or an
            ``xlsxwriter`` data labels dict.
        insert:
            If ``False``, build the chart object without inserting it onto the worksheet
            (intended for secondary charts passed to :meth:`combine`).

        Returns
        -------
        xlsxwriter.chart.Chart
            The underlying ``xlsxwriter`` chart object.
        """
        _ = legend_pars  # Handled in __init__; accepted here for backwards signature parity

        if colormap is None:
            self._cm = ColorMap()
            self._set_all_colors = False
        else:
            self._cm = ColorMap(colormap)
            self._set_all_colors = True

        base_series_pars = deepcopy(dict(series_pars)) if series_pars is not None else {}

        resolved_type = kwargs.pop("type", chart_type or "line")
        self._chart_type = str(resolved_type)
        chart_spec: dict[str, Any] = {"type": self._chart_type}
        if subtype is not None:
            chart_spec["subtype"] = subtype
        chart_spec.update(kwargs)

        chart_obj = self.table.workbook.add_chart(chart_spec)

        # Size handling: explicit pixel width/height or scale factors
        if width is not None or height is not None:
            size_opts: dict[str, Any] = {}
            if width is not None:
                size_opts["width"] = width
            if height is not None:
                size_opts["height"] = height
            chart_obj.set_size(size_opts)
            eff_x_scale = 1.0 if x_scale is None else float(x_scale)
            eff_y_scale = 1.0 if y_scale is None else float(y_scale)
        else:
            eff_x_scale = 1.5 if x_scale is None else float(x_scale)
            eff_y_scale = 1.5 if y_scale is None else float(y_scale)

        eff_x_offset = 0 if x_offset is None else int(x_offset)
        eff_y_offset = 0 if y_offset is None else int(y_offset)

        option_add: dict[str, Any] = {"x_scale": eff_x_scale, "y_scale": eff_y_scale}
        if x_offset is not None:
            option_add["x_offset"] = eff_x_offset
        if y_offset is not None:
            option_add["y_offset"] = eff_y_offset

        # Resolve data labels
        dl_opts = _resolve_data_labels(data_labels, self._chart_type)
        self._default_data_labels = dl_opts

        # Resolve categories
        categories_ref = self._resolve_categories(self.table, index_col)
        series_defaults: dict[str, Any] = {}
        if categories_ref is not None:
            series_defaults["categories"] = categories_ref
        if y2_axis:
            series_defaults["y2_axis"] = True
        if dl_opts is not None:
            series_defaults["data_labels"] = deepcopy(dl_opts)
        series_defaults.update(base_series_pars)

        # Resolve value columns to plot (supports MultiIndex tuple columns cleanly)
        if chart_col is None:
            cols_to_plot = list(self.table.df.columns)
            if isinstance(index_col, (str, tuple)) and index_col in cols_to_plot:
                cols_to_plot = [c for c in cols_to_plot if c != index_col]
        elif isinstance(chart_col, (str, bytes)) or not isinstance(chart_col, Sequence):
            cols_to_plot = [chart_col]
        elif isinstance(chart_col, Hashable) and chart_col in self.table.df.columns:
            cols_to_plot = [chart_col]
        else:
            cols_to_plot = list(chart_col)

        for colname in cols_to_plot:
            sp = deepcopy(series_defaults)
            name_ref = self.table.column_header_range(colname).to_chart_ref(self.table.sheetname)
            val_ref = self.table.column_range(colname, include_header=False).to_chart_ref(
                self.table.sheetname
            )
            sp["name"] = name_ref
            sp["values"] = val_ref
            sp = self.set_colors(sp, self._cm, self._set_all_colors)
            chart_obj.add_series(sp)

        # Title
        if title is not None:
            title_opts = {"name": title} if isinstance(title, str) else deepcopy(dict(title))
            title_opts.setdefault("name_font", {})
            title_opts["name_font"].setdefault("size", 14)
            chart_obj.set_title(title_opts)

        # Y axis
        self._y_axis = {}
        if y_axis_name is not None:
            y_opts = (
                {"name": y_axis_name}
                if isinstance(y_axis_name, str)
                else deepcopy(dict(y_axis_name))
            )
            y_opts.setdefault("name_font", {})
            y_opts["name_font"].setdefault("size", 14)
            self._y_axis.update(y_opts)
            chart_obj.set_y_axis(self._y_axis)

        # X axis (merged once so label_position and name never overwrite each other)
        self._x_axis = {"label_position": "low"}
        if x_axis_name is not None:
            x_opts = (
                {"name": x_axis_name}
                if isinstance(x_axis_name, str)
                else deepcopy(dict(x_axis_name))
            )
            self._x_axis.update(x_opts)
        elif isinstance(index_col, str):
            self._x_axis["name"] = index_col
        elif index_col is True and self.table.df.index.name is not None:
            idx_name = str(self.table.df.index.name).strip()
            if idx_name:
                self._x_axis["name"] = idx_name
        chart_obj.set_x_axis(self._x_axis)

        if chart_style is not None:
            chart_obj.set_style(chart_style)

        # Calculate grid footprint using public dimensions only
        grid_rows, grid_cols = estimate_chart_grid_size(
            x_scale=eff_x_scale,
            y_scale=eff_y_scale,
            x_offset=eff_x_offset,
            y_offset=eff_y_offset,
            width=width,
            height=height,
        )
        self.height = float(grid_rows)
        self.width = float(grid_cols)

        if insert:
            if loc_chart is None:
                row_start, col_start = 0, 0
            elif isinstance(loc_chart, CellRange):
                row_start, col_start = loc_chart.row_start, loc_chart.col_start
            elif len(loc_chart) == 2:
                row_start = 0 if loc_chart[0] is None else int(loc_chart[0])
                col_start = 0 if loc_chart[1] is None else int(loc_chart[1])
            elif len(loc_chart) >= 4:
                row_start = 0 if loc_chart[0] is None else int(loc_chart[0])
                col_start = 0 if loc_chart[2] is None else int(loc_chart[2])
            else:
                raise ValueError(f"Unsupported loc_chart format: {loc_chart!r}")

            self.sheet.worksheet.insert_chart(row_start, col_start, chart_obj, option_add)
            self.range = CellRange(
                row_start,
                row_start + grid_rows - 1,
                col_start,
                col_start + grid_cols - 1,
            )
            self.loc = self.range.as_tuple()
            self.chart_info = {
                "row": row_start,
                "col": col_start,
                "chart": chart_obj,
                "x_offset": eff_x_offset,
                "y_offset": eff_y_offset,
                "x_scale": eff_x_scale,
                "y_scale": eff_y_scale,
            }
        else:
            self.chart_info = {"chart": chart_obj}

        return chart_obj

    def add_series(
        self,
        table: Table,
        column: Any,
        *,
        index_col: bool | str | int | tuple[Any, ...] = True,
        y2_axis: bool = False,
        data_labels: bool | Mapping[str, Any] | None = None,
        trendline: str | Mapping[str, Any] | None = None,
        series_pars: Mapping[str, Any] | None = None,
    ) -> Chart:
        """Append an additional data series (from the same or another Table) to this chart.

        Parameters
        ----------
        table:
            Source :class:`~pdexcel.table.Table`.
        column:
            Column label in *table* providing the series values.
        index_col:
            Categories reference mode (``True``, ``False``, column name, or column index).
        y2_axis:
            If ``True``, plot this series on the secondary Y-axis.
        data_labels:
            Optional data label settings for this series.
        trendline:
            Trendline type string (e.g. ``'linear'``, ``'exponential'``) or options dict.
        series_pars:
            Additional ``xlsxwriter`` ``add_series`` options.

        Returns
        -------
        Chart
            ``self`` for method chaining.
        """
        sp: dict[str, Any] = deepcopy(dict(series_pars)) if series_pars is not None else {}
        categories_ref = self._resolve_categories(table, index_col)
        if categories_ref is not None and "categories" not in sp:
            sp["categories"] = categories_ref
        if y2_axis:
            sp["y2_axis"] = True

        dl = _resolve_data_labels(data_labels, self._chart_type)
        if dl is None and self._default_data_labels is not None:
            dl = deepcopy(self._default_data_labels)
        if dl is not None and "data_labels" not in sp:
            sp["data_labels"] = dl

        if trendline is not None and "trendline" not in sp:
            sp["trendline"] = (
                {"type": trendline} if isinstance(trendline, str) else deepcopy(dict(trendline))
            )

        sp["name"] = table.column_header_range(column).to_chart_ref(table.sheetname)
        sp["values"] = table.column_range(column, include_header=False).to_chart_ref(
            table.sheetname
        )
        sp = self.set_colors(sp, self._cm, self._set_all_colors)
        self.workchart.add_series(sp)
        return self

    def set_data_labels(
        self,
        options: bool | Mapping[str, Any] = True,
        **kwargs: Any,
    ) -> Chart:
        """Enable or customize data labels across all series on this chart."""
        if isinstance(options, Mapping):
            merged: dict[str, Any] = dict(options)
            merged.update(kwargs)
            dl_opts = _resolve_data_labels(merged, self._chart_type)
        elif kwargs:
            dl_opts = _resolve_data_labels(kwargs, self._chart_type)
        else:
            dl_opts = _resolve_data_labels(options, self._chart_type)

        self._default_data_labels = dl_opts
        series_list = getattr(self.workchart, "series", None)
        if isinstance(series_list, list):
            for s in series_list:
                if isinstance(s, dict):
                    if dl_opts is None:
                        s.pop("data_labels", None)
                    else:
                        s["data_labels"] = self.workchart._convert_data_labels(deepcopy(dl_opts)) if hasattr(self.workchart, "_convert_data_labels") else deepcopy(dl_opts)
        return self

    def combine(self, other: Chart) -> Chart:
        """Combine another Chart (typically created with ``insert=False``) into a combo chart."""
        self.workchart.combine(other.workchart)
        return self

    def set_title(self, title: str | Mapping[str, Any]) -> Chart:
        """Set or update the chart title."""
        opts = {"name": title} if isinstance(title, str) else deepcopy(dict(title))
        opts.setdefault("name_font", {})
        opts["name_font"].setdefault("size", 14)
        self.workchart.set_title(opts)
        return self

    def set_x_axis(self, **kwargs: Any) -> Chart:
        """Update X-axis options without discarding previously configured properties."""
        self._x_axis.update(kwargs)
        self.workchart.set_x_axis(deepcopy(self._x_axis))
        return self

    def set_y_axis(self, **kwargs: Any) -> Chart:
        """Update Y-axis options without discarding previously configured properties."""
        self._y_axis.update(kwargs)
        self.workchart.set_y_axis(deepcopy(self._y_axis))
        return self

    def set_y2_axis(self, **kwargs: Any) -> Chart:
        """Update secondary Y-axis options without discarding previously configured properties."""
        self._y2_axis.update(kwargs)
        self.workchart.set_y2_axis(deepcopy(self._y2_axis))
        return self

    def set_size(self, **kwargs: Any) -> Chart:
        """Set explicit chart dimensions (``width``, ``height``, ``x_scale``, ``y_scale``)."""
        self.workchart.set_size(kwargs)
        return self

    def set_table(self, drop_legend: bool = True, **kwargs: Any) -> Chart:
        """Enable a data table underneath the chart."""
        opts = dict(kwargs)
        opts.setdefault("show_keys", True)
        self.workchart.set_table(opts)
        if drop_legend:
            self.workchart.set_legend({"position": "none"})
        return self

    def set_legend(
        self,
        none: bool | None = None,
        position: str | None = "bottom",
        font: Mapping[str, Any] | None = None,
        delete_series: Sequence[int] | None = None,
        layout: Mapping[str, Any] | None = None,
        **kwargs: Any,
    ) -> Chart:
        """Set chart legend options.

        Parameters
        ----------
        none:
            Set ``True`` to hide the legend completely.
        position:
            Legend placement (``'bottom'``, ``'top'``, ``'left'``, ``'right'``,
            ``'overlay_left'``, ``'overlay_right'``, or ``'none'``).
        font:
            Font property dict (e.g. ``{'size': 10, 'bold': True}``).
        delete_series:
            0-based indices of series to omit from the legend.
        layout:
            Manual relative position dict ``{'x', 'y', 'width', 'height'}``.

        Returns
        -------
        Chart
            ``self`` for method chaining.
        """
        opts = dict(kwargs)
        if none is not None:
            opts["none"] = none
        if position is None:
            opts["position"] = "none"
        else:
            opts["position"] = position
        if font is not None:
            opts["font"] = dict(font)
        if delete_series is not None:
            opts["delete_series"] = list(delete_series)
        if layout is not None:
            opts["layout"] = dict(layout)
        self.workchart.set_legend(opts)
        return self

    def set_grid(
        self,
        visible: bool = True,
        color: str = "#D9D9D9",
        width: float | None = None,
        transparency: int | None = None,
        axis: str = "y",
        **kwargs: Any,
    ) -> Chart:
        """Set major gridlines for the specified axis while preserving axis labels/options.

        Parameters
        ----------
        visible:
            Show or hide major gridlines.
        color:
            Gridline hex color (default ``'#D9D9D9'``).
        width:
            Optional line width in points.
        transparency:
            Optional transparency percentage (1–100).
        axis:
            Target axis: ``'y'`` or ``'x'``.

        Returns
        -------
        Chart
            ``self`` for method chaining.
        """
        line_opts: dict[str, Any] = dict(kwargs)
        line_opts["color"] = color
        if width is not None:
            line_opts["width"] = width
        if transparency is not None:
            line_opts["transparency"] = transparency

        grid_opts = {"visible": visible, "line": line_opts}
        if axis == "y":
            return self.set_y_axis(major_gridlines=grid_opts)
        if axis == "x":
            return self.set_x_axis(major_gridlines=grid_opts)
        raise ValueError(f"Argument `axis` must be 'x' or 'y', got {axis!r}")
