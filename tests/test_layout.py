"""Tests for 2D collision-aware LayoutManager."""

from __future__ import annotations

from pdexcel.geometry import CellRange
from pdexcel.layout import LayoutManager, estimate_chart_grid_size


def test_vertical_table_and_right_chart_layout() -> None:
    lm = LayoutManager()
    r, c = lm.next_table_origin(height=10, width=3)
    assert (r, c) == (0, 0)
    t1 = CellRange(0, 9, 0, 2)
    lm.register_table(t1, row_space=1, col_space=1)

    # Chart placed to the right of t1 (col 2 + 1 blank + 1 = col 4)
    cr, cc = lm.next_chart_origin(rows=22, cols=12, row_space=1, col_space=1)
    assert cr == 0
    assert cc == 4
    c1 = CellRange(cr, cr + 21, cc, cc + 11)
    lm.register_chart(c1, row_space=1)

    # A narrow table (width 3, cols 0..2) fits cleanly below t1 without overlapping c1 (col 4..15)
    r2, c2 = lm.next_table_origin(height=8, width=3, row_space=1)
    assert (r2, c2) == (11, 0)

    # A wide table (width 7, cols 0..6) WOULD overlap c1 at row 11, so it shifts below c1!
    r3, c3 = lm.next_table_origin(height=8, width=7, row_space=1)
    assert c3 == 0
    assert r3 > c1.row_end
    cand_wide = CellRange(r3, r3 + 7, c3, c3 + 6)
    assert not cand_wide.intersects(c1)
    assert not cand_wide.intersects(t1)


def test_horizontal_table_and_below_chart_layout() -> None:
    lm = LayoutManager()
    t1 = CellRange(0, 5, 0, 2)
    lm.register_table(t1, row_space=1, col_space=1)

    r2, c2 = lm.next_table_origin(height=5, width=3, direction="horizontal", col_space=1)
    assert (r2, c2) == (0, 4)

    cr, cc = lm.next_chart_origin(rows=15, cols=8, placement="below", table_range=t1)
    assert cr == 7
    assert cc == 0
    assert not CellRange(cr, cr + 14, cc, cc + 7).intersects(t1)


def test_estimate_chart_grid_size() -> None:
    rows, cols = estimate_chart_grid_size(x_scale=1.5, y_scale=1.5)
    assert rows == 22
    assert cols == 12

    rows_px, cols_px = estimate_chart_grid_size(x_scale=1.0, y_scale=1.0, width=640, height=400)
    assert rows_px == 20
    assert cols_px == 10
