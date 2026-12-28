"""2D collision-aware worksheet layout manager for tables, charts, report blocks, and images."""

from __future__ import annotations

from math import ceil

from pdexcel.geometry import CellRange

# Default xlsxwriter chart dimensions in pixels and standard Excel grid cell dimensions in pixels.
DEFAULT_CHART_WIDTH_PX = 480.0
DEFAULT_CHART_HEIGHT_PX = 288.0
DEFAULT_COL_WIDTH_PX = 64.0
DEFAULT_ROW_HEIGHT_PX = 20.0


def estimate_chart_grid_size(
    *,
    x_scale: float = 1.5,
    y_scale: float = 1.5,
    x_offset: float = 0.0,
    y_offset: float = 0.0,
    width: float | None = None,
    height: float | None = None,
) -> tuple[int, int]:
    """Estimate ``(rows, cols)`` occupied by a chart or image using only public dimensions.

    Parameters
    ----------
    x_scale, y_scale:
        Horizontal and vertical scale multipliers applied to the base pixel dimensions.
    x_offset, y_offset:
        Additional pixel offsets from the anchor cell.
    width, height:
        Explicit base pixel dimensions (defaults to 480×288 px when ``None``).

    Returns
    -------
    tuple[int, int]
        Estimated ``(row_count, col_count)`` footprint.
    """
    base_w = float(width) if width is not None else DEFAULT_CHART_WIDTH_PX
    base_h = float(height) if height is not None else DEFAULT_CHART_HEIGHT_PX
    pixel_w = base_w * float(x_scale) + float(x_offset)
    pixel_h = base_h * float(y_scale) + float(y_offset)
    rows = max(1, ceil(pixel_h / DEFAULT_ROW_HEIGHT_PX))
    cols = max(1, ceil(pixel_w / DEFAULT_COL_WIDTH_PX))
    return rows, cols


class LayoutManager:
    """Tracks occupied rectangles on a worksheet and computes collision-free origins."""

    def __init__(self, default_chart_col: int = 2) -> None:
        """Initialize an empty worksheet layout tracker.

        Parameters
        ----------
        default_chart_col:
            Default 0-indexed column where charts begin when no tables exist yet.
        """
        self.block_regions: list[CellRange] = []
        self.table_regions: list[CellRange] = []
        self.chart_regions: list[CellRange] = []
        self.image_regions: list[CellRange] = []
        self._default_chart_col = default_chart_col
        self._next_table_row = 0
        self._next_table_col = 0
        self._max_table_col = -1
        self._next_chart_row = 0
        self._next_chart_col = default_chart_col

    @property
    def occupied_regions(self) -> list[CellRange]:
        """All currently occupied bounding rectangles on the worksheet."""
        return [
            *self.block_regions,
            *self.table_regions,
            *self.chart_regions,
            *self.image_regions,
        ]

    @property
    def loc_table_next(self) -> list[int]:
        """Backwards-compatible next table cursor ``[row, 0, col, max_col]`` (fresh copy)."""
        return [self._next_table_row, 0, self._next_table_col, max(0, self._max_table_col)]

    @property
    def loc_chart_next(self) -> list[int]:
        """Backwards-compatible next chart cursor ``[row, 0, col, col]`` (fresh copy)."""
        return [self._next_chart_row, 0, self._next_chart_col, self._next_chart_col]

    def _has_collision(self, candidate: CellRange, regions: list[CellRange]) -> list[CellRange]:
        return [r for r in regions if candidate.intersects(r)]

    def next_block_origin(
        self,
        height: int,
        width: int,
        *,
        row_space: int = 1,
        avoid_overlap: bool = True,
    ) -> tuple[int, int]:
        """Compute ``(row, col)`` for a full-width report block (title, KPI row, note box).

        Parameters
        ----------
        height, width:
            Block dimensions in worksheet rows and columns.
        row_space:
            Blank rows to leave between colliding regions.
        avoid_overlap:
            If ``True``, shift downward until no existing region intersects the candidate block.

        Returns
        -------
        tuple[int, int]
            0-indexed ``(row, col)`` top-left anchor.
        """
        h = max(1, height)
        w = max(1, width)
        row = self._next_table_row
        col = 0
        if avoid_overlap:
            while True:
                cand = CellRange(row, row + h - 1, col, col + w - 1)
                hits = self._has_collision(cand, self.occupied_regions)
                if not hits:
                    break
                row = max(r.row_end for r in hits) + row_space + 1
        return row, col

    def next_table_origin(
        self,
        height: int,
        width: int,
        *,
        row_space: int = 1,
        col_space: int = 1,
        direction: str = "vertical",
        avoid_overlap: bool = True,
    ) -> tuple[int, int]:
        """Compute ``(row, col)`` for the next table.

        Parameters
        ----------
        height, width:
            Estimated table footprint in rows and columns.
        row_space, col_space:
            Blank rows/columns separating adjacent objects.
        direction:
            ``'vertical'`` (stack downward, default) or ``'horizontal'`` (place side-by-side).
        avoid_overlap:
            If ``True``, resolve collisions against existing tables, charts, blocks, and images.

        Returns
        -------
        tuple[int, int]
            0-indexed ``(row, col)`` top-left anchor.
        """
        h = max(1, height)
        w = max(1, width)

        if direction == "horizontal":
            row = (
                self._next_table_row
                if not self.table_regions
                else self.table_regions[-1].row_start
            )
            col = 0 if not self.table_regions else self.table_regions[-1].col_end + col_space + 1
            if avoid_overlap:
                while True:
                    cand = CellRange(row, row + h - 1, col, col + w - 1)
                    hits = self._has_collision(cand, self.occupied_regions)
                    if not hits:
                        break
                    col = max(r.col_end for r in hits) + col_space + 1
            return row, col

        if direction != "vertical":
            raise ValueError(f"direction must be 'vertical' or 'horizontal', got {direction!r}")

        row = self._next_table_row
        col = self._next_table_col
        if avoid_overlap:
            while True:
                cand = CellRange(row, row + h - 1, col, col + w - 1)
                hits = self._has_collision(cand, self.occupied_regions)
                if not hits:
                    break
                row = max(r.row_end for r in hits) + row_space + 1
        return row, col

    def next_chart_origin(
        self,
        rows: int,
        cols: int,
        *,
        row_space: int = 1,
        col_space: int = 1,
        placement: str = "right",
        table_range: CellRange | None = None,
        avoid_overlap: bool = True,
    ) -> tuple[int, int]:
        """Compute ``(row, col)`` for the next chart or floating image.

        Parameters
        ----------
        rows, cols:
            Estimated grid footprint in rows and columns.
        row_space, col_space:
            Blank rows/columns separating adjacent objects.
        placement:
            ``'right'`` / ``'auto'`` (to the right of tables) or ``'below'`` (under *table_range*).
        table_range:
            Reference table bounding box used when ``placement='below'``.
        avoid_overlap:
            If ``True``, shift downward until collision-free.

        Returns
        -------
        tuple[int, int]
            0-indexed ``(row, col)`` top-left anchor.
        """
        h = max(1, rows)
        w = max(1, cols)

        if placement == "below":
            if table_range is not None:
                row = table_range.row_end + row_space + 1
                col = table_range.col_start
            else:
                row = self._next_table_row
                col = 0
        elif placement in ("right", "auto"):
            row = self._next_chart_row
            if self._max_table_col >= 0:
                col = max(self._next_chart_col, self._max_table_col + col_space + 1)
            else:
                col = self._next_chart_col
        else:
            raise ValueError(f"placement must be 'right', 'below', or 'auto', got {placement!r}")

        if avoid_overlap:
            while True:
                cand = CellRange(row, row + h - 1, col, col + w - 1)
                hits = self._has_collision(cand, self.occupied_regions)
                if not hits:
                    break
                row = max(r.row_end for r in hits) + row_space + 1

        return row, col

    def register_block(
        self,
        region: CellRange,
        *,
        row_space: int = 1,
        advance_chart_row: bool = True,
    ) -> None:
        """Record a placed report block (title/KPI/note) and advance flow cursors below it.

        Parameters
        ----------
        region:
            Occupied :class:`CellRange` of the block.
        row_space:
            Blank rows reserved beneath the block.
        advance_chart_row:
            When ``True`` and no tables/charts exist yet, also align the chart start row below *region*.
        """
        self.block_regions.append(region)
        next_row = region.row_end + row_space + 1
        self._next_table_row = max(self._next_table_row, next_row)
        if advance_chart_row and not self.table_regions and not self.chart_regions:
            self._next_chart_row = max(self._next_chart_row, next_row)

    def register_table(
        self,
        region: CellRange,
        *,
        row_space: int = 1,
        col_space: int = 1,
    ) -> None:
        """Record a placed table rectangle and advance table/chart cursors.

        Parameters
        ----------
        region:
            Occupied :class:`CellRange` of the table.
        row_space, col_space:
            Blank rows/columns reserved below and to the right of the table.
        """
        self.table_regions.append(region)
        self._next_table_row = max(self._next_table_row, region.row_end + row_space + 1)
        self._max_table_col = max(self._max_table_col, region.col_end)
        self._next_chart_col = max(self._next_chart_col, self._max_table_col + col_space + 1)

    def register_chart(
        self,
        region: CellRange,
        *,
        row_space: int = 1,
    ) -> None:
        """Record a placed chart rectangle and advance the chart row cursor.

        Parameters
        ----------
        region:
            Occupied :class:`CellRange` of the chart.
        row_space:
            Blank rows reserved beneath the chart.
        """
        self.chart_regions.append(region)
        self._next_chart_row = max(self._next_chart_row, region.row_end + row_space + 1)

    def register_image(
        self,
        region: CellRange,
        *,
        row_space: int = 1,
        placement: str = "right",
    ) -> None:
        """Record a placed image rectangle and advance the matching cursor.

        Parameters
        ----------
        region:
            Occupied :class:`CellRange` of the image.
        row_space:
            Blank rows reserved beneath the image.
        placement:
            ``'below'`` advances the table cursor; ``'right'`` advances the chart cursor.
        """
        self.image_regions.append(region)
        if placement == "below":
            self._next_table_row = max(self._next_table_row, region.row_end + row_space + 1)
        else:
            self._next_chart_row = max(self._next_chart_row, region.row_end + row_space + 1)
