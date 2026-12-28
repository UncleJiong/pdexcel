"""Color palettes, workbook format caching, column width estimation, and cell value normalization."""

from __future__ import annotations

import datetime
import io
import math
import os
import struct
import unicodedata
from collections.abc import Iterable, Mapping, Sequence
from decimal import Decimal
from typing import Any

import numpy as np
import pandas as pd
from xlsxwriter.format import Format

BUILTIN_PALETTES: dict[str, tuple[str, ...]] = {
    "default": (
        "#4F81BD",
        "#C0504D",
        "#9BBB59",
        "#8064A2",
        "#4BACC6",
        "#F79646",
        "#2C4D75",
        "#772C2A",
        "#5F7530",
        "#4D3B62",
    ),
    "tableau": (
        "#4E79A7",
        "#F28E2B",
        "#E15759",
        "#76B7B2",
        "#59A14F",
        "#EDC948",
        "#B07AA1",
        "#FF9DA7",
        "#9C755F",
        "#BAB0AC",
    ),
    "okabe_ito": (
        "#E69F00",
        "#56B4E9",
        "#009E73",
        "#F0E442",
        "#0072B2",
        "#D55E00",
        "#CC79A7",
        "#000000",
    ),
    "pastel": (
        "#A1C9F4",
        "#FFB482",
        "#8DE5A1",
        "#FF9F9B",
        "#D0BBFF",
        "#DEBB9B",
        "#FAB0E4",
        "#CFCFCF",
        "#FFFEA3",
        "#B9F2F0",
    ),
    "vivid": (
        "#2563EB",
        "#DC2626",
        "#16A34A",
        "#D97706",
        "#9333EA",
        "#0891B2",
        "#EA580C",
        "#DB2777",
    ),
    "dark": (
        "#1B9E77",
        "#D95F02",
        "#7570B3",
        "#E7298A",
        "#66A61E",
        "#E6AB02",
        "#A6761D",
        "#666666",
    ),
}


def _rgb_tuple_to_hex(rgb: Sequence[float]) -> str:
    """Convert an RGB or RGBA tuple in ``[0, 1]`` to an Excel-compatible ``#RRGGBB`` hex string."""
    r, g, b = rgb[0], rgb[1], rgb[2]
    ri = max(0, min(255, int(round(float(r) * 255))))
    gi = max(0, min(255, int(round(float(g) * 255))))
    bi = max(0, min(255, int(round(float(b) * 255))))
    return f"#{ri:02X}{gi:02X}{bi:02X}"


def _load_matplotlib_palette(name: str, n_samples: int = 10) -> list[str]:
    """Lazily load a matplotlib colormap compatible with matplotlib <3.7 and >=3.7."""
    try:
        import matplotlib
    except ImportError as exc:
        raise ImportError(
            f"Colormap {name!r} is not a built-in palette and matplotlib is not installed. "
            f"Install it with `pip install pdexcel[matplotlib]` or use one of the built-in "
            f"palettes: {', '.join(sorted(BUILTIN_PALETTES))}."
        ) from exc

    cmap_obj: Any = None
    # matplotlib >= 3.7 exposes matplotlib.colormaps; older versions use matplotlib.cm.get_cmap
    colormaps_reg = getattr(matplotlib, "colormaps", None)
    if colormaps_reg is not None:
        try:
            cmap_obj = colormaps_reg[name]
        except KeyError as exc:
            raise ValueError(f"Unknown matplotlib colormap: {name!r}") from exc
    else:
        import matplotlib.cm as mpl_cm

        try:
            cmap_obj = mpl_cm.get_cmap(name)
        except ValueError as exc:
            raise ValueError(f"Unknown matplotlib colormap: {name!r}") from exc

    # ListedColormap with a small discrete palette vs continuous LinearSegmentedColormap
    discrete_colors = getattr(cmap_obj, "colors", None)
    if discrete_colors is not None and len(discrete_colors) <= 24:
        return [_rgb_tuple_to_hex(c) for c in discrete_colors]

    count = max(2, n_samples)
    return [_rgb_tuple_to_hex(cmap_obj(i / (count - 1))) for i in range(count)]


class ColorMap:
    """Cycling color provider supporting built-in palettes, hex lists, and optional matplotlib colormaps."""

    def __init__(self, cmap: str | Sequence[str] | None = None, n_samples: int = 10) -> None:
        """Initialize a cycling color sequence.

        Parameters
        ----------
        cmap:
            ``None`` for the default Office palette, a built-in palette name (e.g. ``'tableau'``),
            a matplotlib colormap name (e.g. ``'viridis'``, requires optional ``matplotlib``),
            or an explicit sequence of hex color strings.
        n_samples:
            Number of evenly spaced colors to sample when *cmap* is a continuous matplotlib colormap.
        """
        if cmap is None:
            self.colors: list[str] = list(BUILTIN_PALETTES["default"])
        elif isinstance(cmap, str):
            key = cmap.lower()
            if key in BUILTIN_PALETTES:
                self.colors = list(BUILTIN_PALETTES[key])
            else:
                self.colors = _load_matplotlib_palette(cmap, n_samples=n_samples)
        elif isinstance(cmap, Sequence):
            self.colors = [str(c) for c in cmap]
        else:
            raise TypeError(
                f"colormap must be None, a palette name (str), or a sequence of color strings, "
                f"got {type(cmap).__name__}"
            )

        if not self.colors:
            raise ValueError("ColorMap requires at least one color.")

        self.loc: int = 0
        self.nb_colors: int = len(self.colors)

    def reset(self) -> None:
        """Reset iteration cursor back to the first color."""
        self.loc = 0

    def __iter__(self) -> ColorMap:
        return self

    def __next__(self) -> str:
        color = self.colors[self.loc]
        self.loc = (self.loc + 1) % self.nb_colors
        return color


def _freeze_value(value: Any) -> Any:
    """Convert nested mappings/lists into hashable tuples for Format caching."""
    if isinstance(value, Mapping):
        return tuple(sorted((k, _freeze_value(v)) for k, v in value.items()))
    if isinstance(value, (list, tuple)):
        return tuple(_freeze_value(v) for v in value)
    if isinstance(value, set):
        return frozenset(_freeze_value(v) for v in value)
    return value


class FormatRegistry:
    """Per-workbook cache for :class:`xlsxwriter.format.Format` instances."""

    def __init__(self, workbook: Any) -> None:
        """Create a format cache bound to an ``xlsxwriter`` *workbook*."""
        self._workbook = workbook
        self._cache: dict[Any, Format] = {}

    def get(self, fmt: Mapping[str, Any] | Format | None) -> Format | None:
        """Return a cached Format for *fmt*, or None if *fmt* is None."""
        if fmt is None:
            return None
        if isinstance(fmt, Format):
            return fmt
        if not isinstance(fmt, Mapping):
            raise TypeError(f"Format must be a dict or xlsxwriter.format.Format, got {type(fmt).__name__}")
        key = _freeze_value(fmt)
        cached = self._cache.get(key)
        if cached is None:
            cached = self._workbook.add_format(dict(fmt))
            self._cache[key] = cached
        return cached

    def merge(self, *formats: Mapping[str, Any] | None) -> Format | None:
        """Merge multiple format dicts (later keys win) and return a cached Format."""
        merged: dict[str, Any] = {}
        for fmt in formats:
            if fmt:
                merged.update(fmt)
        if not merged:
            return None
        return self.get(merged)


def display_width(value: Any) -> int:
    """Estimate terminal/Excel character display width safely for all Unicode strings."""
    if value is None:
        return 0
    text = str(value)
    if not text:
        return 0
    max_line = 0
    for line in text.splitlines() or [text]:
        width = 0
        for ch in line:
            ea = unicodedata.east_asian_width(ch)
            width += 2 if ea in ("W", "F") else 1
        if width > max_line:
            max_line = width
    return max_line


def suggest_column_width(
    values: Iterable[Any],
    *,
    min_width: float = 8.0,
    max_width: float = 40.0,
    padding: float = 2.0,
    existing_width: float | None = None,
) -> float:
    """Calculate a safe suggested Excel column width from cell values.

    Parameters
    ----------
    values:
        Iterable of cell/header values in the column.
    min_width, max_width:
        Lower and upper bounds in Excel character units.
    padding:
        Extra character width added beyond the longest cell value.
    existing_width:
        Previously assigned column width on the worksheet; the result never shrinks below it.

    Returns
    -------
    float
        Suggested Excel column width.
    """
    max_len = 0
    for val in values:
        w = display_width(val)
        if w > max_len:
            max_len = w
    width = float(max_len) + padding
    width = max(min_width, min(width, max_width))
    if existing_width is not None:
        width = max(existing_width, width)
    return width


def sanitize_cell_value(
    value: Any,
    *,
    na_rep: str | None = None,
    inf_rep: str | None = None,
) -> tuple[Any, str | None]:
    """Normalize a pandas/numpy/Python scalar for direct ``xlsxwriter.worksheet.write``.

    Parameters
    ----------
    value:
        Raw scalar or object value extracted from a pandas ``DataFrame`` or ``Series``.
    na_rep:
        Optional string replacement for missing values (``None``, ``NaN``, ``pd.NA``, ``NaT``).
        When ``None``, missing values are returned as ``(None, "blank")``.
    inf_rep:
        Optional string replacement for positive/negative infinity (negative prefixes ``'-'``).

    Returns
    -------
    tuple[Any, str | None]
        ``(normalized_value, kind)`` where ``kind`` is one of
        ``"blank"``, ``"datetime"``, ``"date"``, ``"time"``, ``"timedelta"``, or ``"scalar"``.
    """
    if value is None:
        return (na_rep, "scalar") if na_rep is not None else (None, "blank")

    # Guard against container objects before calling pd.isna (which returns an array for sequences)
    if isinstance(value, (list, tuple, dict, set, np.ndarray)):
        return str(value), "scalar"

    # Handle pandas NA / NaN / NaT safely across pandas 1.5, 2.x, 3.x
    try:
        if pd.isna(value):
            return (na_rep, "scalar") if na_rep is not None else (None, "blank")
    except (TypeError, ValueError):
        pass

    # Booleans must be checked BEFORE numbers/int because bool subclasses int in Python
    if isinstance(value, (bool, np.bool_)):
        return bool(value), "scalar"

    if isinstance(value, (int, np.integer)):
        return int(value), "scalar"

    if isinstance(value, (float, np.floating)):
        fval = float(value)
        if math.isnan(fval):
            return (na_rep, "scalar") if na_rep is not None else (None, "blank")
        if math.isinf(fval):
            if inf_rep is not None:
                return (f"-{inf_rep}" if fval < 0 else inf_rep), "scalar"
            return (na_rep, "scalar") if na_rep is not None else (None, "blank")
        return fval, "scalar"

    if isinstance(value, Decimal):
        if value.is_nan():
            return (na_rep, "scalar") if na_rep is not None else (None, "blank")
        if value.is_infinite():
            if inf_rep is not None:
                return (f"-{inf_rep}" if value < 0 else inf_rep), "scalar"
            return (na_rep, "scalar") if na_rep is not None else (None, "blank")
        return float(value), "scalar"

    if isinstance(value, pd.Timestamp):
        dt = value.to_pydatetime()
        if dt.tzinfo is not None:
            dt = dt.replace(tzinfo=None)
        return dt, "datetime"

    if isinstance(value, datetime.datetime):
        if value.tzinfo is not None:
            value = value.replace(tzinfo=None)
        return value, "datetime"

    if isinstance(value, datetime.date):
        return value, "date"

    if isinstance(value, datetime.time):
        if value.tzinfo is not None:
            value = value.replace(tzinfo=None)
        return value, "time"

    if isinstance(value, pd.Timedelta):
        return value.to_pytimedelta(), "timedelta"

    if isinstance(value, datetime.timedelta):
        return value, "timedelta"

    if isinstance(value, pd.Period):
        return str(value), "scalar"

    if isinstance(value, str):
        return value, "scalar"

    return str(value), "scalar"


def infer_dtype_num_format(series: pd.Series) -> str | None:
    """Infer a sensible Excel ``num_format`` string from a pandas Series dtype."""
    dtype = series.dtype
    if pd.api.types.is_bool_dtype(dtype):
        return None
    if pd.api.types.is_integer_dtype(dtype):
        return "#,##0"
    if pd.api.types.is_float_dtype(dtype):
        return "#,##0.00"
    if pd.api.types.is_datetime64_any_dtype(dtype):
        return "yyyy-mm-dd hh:mm:ss"
    return None


def read_image_dimensions(
    source: str | os.PathLike[str] | io.BytesIO,
) -> tuple[int, int] | None:
    """Read ``(width_px, height_px)`` from PNG/JPEG/GIF headers using stdlib only."""
    data: bytes
    if isinstance(source, io.BytesIO):
        pos = source.tell()
        source.seek(0)
        data = source.read(65536)
        source.seek(pos)
    else:
        try:
            with open(source, "rb") as fh:
                data = fh.read(65536)
        except OSError:
            return None

    # PNG: 8-byte signature + IHDR chunk with width/height at bytes 16..24
    if len(data) >= 24 and data[:8] == b"\x89PNG\r\n\x1a\n":
        w, h = struct.unpack(">II", data[16:24])
        return int(w), int(h)

    # GIF: 6-byte header + little-endian width/height
    if len(data) >= 10 and data[:6] in (b"GIF87a", b"GIF89a"):
        w, h = struct.unpack("<HH", data[6:10])
        return int(w), int(h)

    # JPEG: scan SOF0..SOF3 markers
    if len(data) >= 4 and data[:2] == b"\xff\xd8":
        i = 2
        n = len(data)
        while i + 9 < n:
            if data[i] != 0xFF:
                break
            marker = data[i + 1]
            i += 2
            if marker in (0xD8, 0xD9, 0x01) or (0xD0 <= marker <= 0xD7):
                continue
            if i + 2 > n:
                break
            seg_len = struct.unpack(">H", data[i : i + 2])[0]
            if marker in (0xC0, 0xC1, 0xC2, 0xC3) and i + 7 <= n:
                h, w = struct.unpack(">HH", data[i + 3 : i + 7])
                return int(w), int(h)
            if seg_len < 2:
                break
            i += seg_len

    return None
