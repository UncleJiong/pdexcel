"""Immutable Excel coordinate and range utilities."""

from __future__ import annotations

import re
from collections.abc import Collection
from dataclasses import dataclass
from typing import Any

import xlsxwriter.utility as xu

_CELL_PART_RE = re.compile(r"^(\$?)([A-Za-z]{0,3})(\$?)(\d*)$")


def col_to_name(col: int) -> str:
    """Convert a 0-indexed column number to an Excel column name (e.g. 0 -> 'A', 26 -> 'AA')."""
    if not isinstance(col, int) or isinstance(col, bool) or col < 0:
        raise ValueError(f"Column index must be a non-negative integer, got {col!r}")
    return xu.xl_col_to_name(col)


def num2row(rownum: int) -> str:
    """Backwards-compatible alias for :func:`col_to_name`."""
    return col_to_name(rownum)


def unique_name(
    name: str | None = None,
    prefix: str = "item",
    existing: Collection[str] | None = None,
) -> str:
    """Return *name* if unused in *existing*, otherwise append an incrementing numeric suffix.

    Parameters
    ----------
    name:
        Preferred name. When ``None`` or already present in *existing*, a numeric suffix is added.
    prefix:
        Base prefix used when *name* is ``None``.
    existing:
        Collection of already allocated names to avoid colliding with.

    Returns
    -------
    str
        A unique name not present in *existing*.
    """
    keys = existing if existing is not None else ()
    if name is not None:
        if name not in keys:
            return name
        base = name
    else:
        base = prefix
    for num in range(1, 10001):
        candidate = f"{base}{num}"
        if candidate not in keys:
            return candidate
    raise ValueError(f"Unable to allocate unique name with prefix {base!r}.")


def format_sheet_prefix(sheetname: str | None) -> str:
    """Return a properly quoted Excel sheet prefix such as ``'Sheet 1'!`` or ``''``."""
    if not sheetname:
        return ""
    quoted = xu.quote_sheetname(sheetname)
    # Keep single quotes around sheetname consistently when needed; xl_quote_sheetname
    # only adds quotes when spaces/special chars exist, while existing callers expect
    # valid Excel references (either Sheet1! or 'Sheet1'!).
    return f"{quoted}!"


@dataclass(frozen=True)
class CellRange:
    """Immutable 0-indexed inclusive rectangular cell range."""

    row_start: int
    row_end: int
    col_start: int
    col_end: int

    def __post_init__(self) -> None:
        if self.row_start < 0 or self.col_start < 0:
            raise ValueError(
                f"Start coordinates must be non-negative: {(self.row_start, self.col_start)}"
            )
        if self.row_end < self.row_start or self.col_end < self.col_start:
            raise ValueError(
                f"End coordinates must be >= start coordinates: "
                f"rows=({self.row_start}, {self.row_end}), cols=({self.col_start}, {self.col_end})"
            )

    @property
    def height(self) -> int:
        """Number of rows spanned by this range."""
        return self.row_end - self.row_start + 1

    @property
    def width(self) -> int:
        """Number of columns spanned by this range."""
        return self.col_end - self.col_start + 1

    @property
    def is_single_cell(self) -> bool:
        """Return True if this range covers exactly one cell."""
        return self.row_start == self.row_end and self.col_start == self.col_end

    def as_tuple(self) -> tuple[int, int, int, int]:
        """Return ``(row_start, row_end, col_start, col_end)``."""
        return (self.row_start, self.row_end, self.col_start, self.col_end)

    def shift(self, row_offset: int = 0, col_offset: int = 0) -> CellRange:
        """Return a new :class:`CellRange` shifted by *(row_offset, col_offset)*.

        Parameters
        ----------
        row_offset:
            Number of rows to shift (positive moves downward).
        col_offset:
            Number of columns to shift (positive moves right).

        Returns
        -------
        CellRange
        """
        return CellRange(
            self.row_start + row_offset,
            self.row_end + row_offset,
            self.col_start + col_offset,
            self.col_end + col_offset,
        )

    def with_rows(self, row_start: int, row_end: int) -> CellRange:
        """Return a new :class:`CellRange` with updated inclusive row bounds.

        Parameters
        ----------
        row_start, row_end:
            0-indexed inclusive start and end rows.

        Returns
        -------
        CellRange
        """
        return CellRange(row_start, row_end, self.col_start, self.col_end)

    def with_cols(self, col_start: int, col_end: int) -> CellRange:
        """Return a new :class:`CellRange` with updated inclusive column bounds.

        Parameters
        ----------
        col_start, col_end:
            0-indexed inclusive start and end columns.

        Returns
        -------
        CellRange
        """
        return CellRange(self.row_start, self.row_end, col_start, col_end)

    def intersects(self, other: CellRange) -> bool:
        """Return True if this range overlaps *other* in 2D grid space."""
        return not (
            self.row_end < other.row_start
            or other.row_end < self.row_start
            or self.col_end < other.col_start
            or other.col_end < self.col_start
        )

    def to_xl(
        self,
        sheetname: str | None = None,
        *,
        absolute: bool = False,
        collapse_single: bool = False,
    ) -> str:
        """Format this range as an Excel A1 reference string.

        Parameters
        ----------
        sheetname:
            Optional worksheet name to prepend (quoted automatically when needed).
        absolute:
            If ``True``, emit absolute references such as ``$A$1:$C$5``.
        collapse_single:
            If ``True`` and this range is a single cell, return ``A1`` instead of ``A1:A1``.

        Returns
        -------
        str
        """
        prefix = format_sheet_prefix(sheetname)
        if collapse_single and self.is_single_cell:
            cell = xu.xl_rowcol_to_cell(
                self.row_start,
                self.col_start,
                row_abs=absolute,
                col_abs=absolute,
            )
            return f"{prefix}{cell}"
        if absolute:
            ref = xu.xl_range_abs(self.row_start, self.col_start, self.row_end, self.col_end)
        else:
            ref = xu.xl_range(self.row_start, self.col_start, self.row_end, self.col_end)
        return f"{prefix}{ref}"

    def to_chart_ref(self, sheetname: str) -> list[Any]:
        """Return an xlsxwriter chart list reference ``[sheet, r1, c1, r2, c2]`` or ``[sheet, r, c]``."""
        if self.is_single_cell:
            return [sheetname, self.row_start, self.col_start]
        return [sheetname, self.row_start, self.col_start, self.row_end, self.col_end]


def range_to_xl(
    row_start: int | None = None,
    row_end: int | None = None,
    col_start: int | None = None,
    col_end: int | None = None,
    sheetname: str | None = None,
) -> str:
    """Convert 0-indexed row/col coordinates to an Excel A1 range string.

    Supports columns beyond Z (e.g., 26 -> ``AA``) and partial references.

    Parameters
    ----------
    row_start, row_end:
        0-indexed start/end row numbers, or ``None`` to omit.
    col_start, col_end:
        0-indexed start/end column numbers, or ``None`` to omit.
    sheetname:
        Optional worksheet name prefix.

    Returns
    -------
    str
        Excel A1 reference such as ``'Sheet1'!A1:AA10``.
    """
    r_start = "" if row_start is None else str(row_start + 1)
    r_end = "" if row_end is None else str(row_end + 1)
    c_start = "" if col_start is None else col_to_name(col_start)
    c_end = "" if col_end is None else col_to_name(col_end)

    prefix = format_sheet_prefix(sheetname)
    start = c_start + r_start
    end = c_end + r_end
    if not start and not end:
        raise ValueError("All coordinate arguments are None.")
    if start and end:
        return f"{prefix}{start}:{end}"
    if start:
        return f"{prefix}{start}"
    return f"{prefix}{end}"


def _split_range_list(range_str: str) -> list[str]:
    """Split comma-separated Excel ranges while ignoring commas inside single-quoted sheet names."""
    parts: list[str] = []
    current: list[str] = []
    in_quotes = False
    i = 0
    length = len(range_str)
    while i < length:
        ch = range_str[i]
        if ch == "'":
            current.append(ch)
            if in_quotes and i + 1 < length and range_str[i + 1] == "'":
                current.append("'")
                i += 2
                continue
            in_quotes = not in_quotes
        elif ch == "," and not in_quotes:
            parts.append("".join(current).strip())
            current = []
        else:
            current.append(ch)
        i += 1
    if current:
        parts.append("".join(current).strip())
    return parts


def range_to_py(range_str: str) -> list[list[int | None]]:
    """Convert Excel A1 range reference(s) to 0-indexed ``[row_start, row_end, col_start, col_end]`` lists."""
    locs: list[list[int | None]] = []
    for raw_rg in _split_range_list(range_str):
        if not raw_rg:
            continue
        rg = raw_rg[raw_rg.rfind("!") + 1 :] if "!" in raw_rg else raw_rg
        tokens = rg.split(":")
        if len(tokens) > 2:
            raise ValueError(f"Invalid Excel range: {raw_rg!r}")
        rg_py: list[int | None] = [None, None, None, None]
        for idx, token in enumerate(tokens):
            match = _CELL_PART_RE.match(token.strip())
            if not match or (not match.group(2) and not match.group(4)):
                raise ValueError(f"Invalid Excel cell reference: {token!r}")
            col_letters = match.group(2).upper()
            row_digits = match.group(4)
            if col_letters:
                if row_digits:
                    row_num, col_num = xu.xl_cell_to_rowcol(f"{col_letters}{row_digits}")
                    rg_py[idx] = row_num
                    rg_py[2 + idx] = col_num
                else:
                    _, col_num = xu.xl_cell_to_rowcol(f"{col_letters}1")
                    rg_py[2 + idx] = col_num
            else:
                rg_py[idx] = int(row_digits) - 1
        locs.append(rg_py)
    return locs


def fill_none(values: Collection[int | None], fallback: Collection[int | None]) -> list[int | None]:
    """Replace ``None`` elements in *values* with corresponding elements from *fallback*.

    Parameters
    ----------
    values:
        Primary sequence that may contain ``None`` placeholders.
    fallback:
        Fallback sequence supplying default values at matching positions.

    Returns
    -------
    list[int | None]
    """
    val_list = list(values)
    fb_list = list(fallback)
    return [fb_list[i] if val_list[i] is None else val_list[i] for i in range(len(val_list))]
