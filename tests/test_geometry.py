"""Tests for pdexcel.geometry coordinate and range utilities."""

from __future__ import annotations

import pytest

from pdexcel.geometry import (
    CellRange,
    col_to_name,
    num2row,
    range_to_py,
    range_to_xl,
    unique_name,
)


def test_col_to_name_beyond_z() -> None:
    assert col_to_name(0) == "A"
    assert col_to_name(25) == "Z"
    assert col_to_name(26) == "AA"
    assert col_to_name(27) == "AB"
    assert col_to_name(51) == "AZ"
    assert col_to_name(52) == "BA"
    assert col_to_name(701) == "ZZ"
    assert col_to_name(702) == "AAA"
    # Backwards-compatible alias
    assert num2row(26) == "AA"

    with pytest.raises(ValueError):
        col_to_name(-1)
    with pytest.raises(ValueError):
        col_to_name(True)  # type: ignore[arg-type]


def test_cell_range_operations() -> None:
    r = CellRange(1, 5, 0, 26)
    assert r.height == 5
    assert r.width == 27
    assert not r.is_single_cell
    assert r.to_xl() == "A2:AA6"
    assert r.to_xl(absolute=True) == "$A$2:$AA$6"
    assert r.to_xl(sheetname="Sheet1") == "Sheet1!A2:AA6"
    assert r.to_xl(sheetname="Sales Q1") == "'Sales Q1'!A2:AA6"
    assert r.to_chart_ref("Sheet1") == ["Sheet1", 1, 0, 5, 26]

    single = CellRange(0, 0, 26, 26)
    assert single.is_single_cell
    assert single.to_xl(collapse_single=True) == "AA1"
    assert single.to_chart_ref("Sheet1") == ["Sheet1", 0, 26]

    shifted = r.shift(row_offset=2, col_offset=1)
    assert shifted == CellRange(3, 7, 1, 27)
    # Immutability
    with pytest.raises(AttributeError):
        r.row_start = 99  # type: ignore[misc]


def test_cell_range_intersects() -> None:
    a = CellRange(0, 5, 0, 3)
    b = CellRange(4, 10, 2, 6)
    c = CellRange(6, 10, 0, 3)
    d = CellRange(0, 5, 4, 8)
    assert a.intersects(b)
    assert b.intersects(a)
    assert not a.intersects(c)
    assert not a.intersects(d)


def test_range_to_xl_and_py() -> None:
    assert range_to_xl(0, 1, 26, 27) == "AA1:AB2"
    assert range_to_xl(0, None, 26, None) == "AA1"
    assert range_to_xl(0, 1, 0, 1, sheetname="My Sheet") == "'My Sheet'!A1:B2"
    with pytest.raises(ValueError):
        range_to_xl()

    assert range_to_py("AA2:B3") == [[1, 2, 26, 1]]
    assert range_to_py("'Sheet1'!A2:BA3,'Sheet2'!A:B") == [
        [1, 2, 0, 52],
        [None, None, 0, 1],
    ]
    assert range_to_py("'Sales, 2026'!$C$1:$AA$10") == [[0, 9, 2, 26]]
    assert range_to_py("2:5") == [[1, 4, None, None]]


def test_unique_name_no_shared_state() -> None:
    assert unique_name(None, "Sheet", {}) == "Sheet1"
    assert unique_name("Sheet", "Sheet", {"Sheet"}) == "Sheet1"
    assert unique_name("Sheet", "Sheet", {"Sheet", "Sheet1"}) == "Sheet2"
    # Repeated calls with default existing do not leak state
    assert unique_name("A", "item") == "A"
    assert unique_name("A", "item") == "A"
