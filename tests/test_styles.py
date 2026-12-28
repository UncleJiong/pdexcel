"""Tests for pdexcel.styles palettes, FormatRegistry, widths, and cell normalization."""

from __future__ import annotations

import builtins
import datetime
import io
import re
from decimal import Decimal
from typing import Any

import numpy as np
import pandas as pd
import pytest

from pdexcel import BUILTIN_PALETTES, ColorMap, ExcelWriter
from pdexcel.styles import display_width, sanitize_cell_value, suggest_column_width

HEX6_RE = re.compile(r"^#[0-9A-Fa-f]{6}$")


def test_builtin_palettes_and_cycling() -> None:
    for name in BUILTIN_PALETTES:
        cm = ColorMap(name)
        first = next(cm)
        assert HEX6_RE.match(first)
        for _ in range(cm.nb_colors - 1):
            assert HEX6_RE.match(next(cm))
        # Wraps around to first color
        assert next(cm) == first
        cm.reset()
        assert next(cm) == first

    custom = ColorMap(["#112233", "#445566"])
    assert [next(custom) for _ in range(3)] == ["#112233", "#445566", "#112233"]

    with pytest.raises(ValueError):
        ColorMap([])
    with pytest.raises(TypeError):
        ColorMap(123)  # type: ignore[arg-type]


def test_colormap_without_matplotlib_raises_helpful_error(monkeypatch: pytest.MonkeyPatch) -> None:
    real_import = builtins.__import__

    def fake_import(name: str, *args: Any, **kwargs: Any) -> Any:
        if name == "matplotlib" or name.startswith("matplotlib."):
            raise ImportError("Simulated missing matplotlib")
        return real_import(name, *args, **kwargs)

    monkeypatch.setattr(builtins, "__import__", fake_import)

    # Built-in palettes still work cleanly with matplotlib absent
    cm = ColorMap("tableau")
    assert HEX6_RE.match(next(cm))

    with pytest.raises(ImportError, match="pdexcel\\[matplotlib\\]"):
        ColorMap("viridis")


def test_colormap_with_matplotlib_discrete_and_continuous() -> None:
    pytest.importorskip("matplotlib")

    # Discrete ListedColormap
    cm_disc = ColorMap("tab10")
    assert len(cm_disc.colors) == 10
    assert all(HEX6_RE.match(c) for c in cm_disc.colors)

    # Continuous LinearSegmentedColormap (used to crash on .colors in legacy code)
    cm_cont = ColorMap("viridis", n_samples=8)
    assert len(cm_cont.colors) == 8
    assert all(HEX6_RE.match(c) for c in cm_cont.colors)

    cm_cool = ColorMap("coolwarm", n_samples=6)
    assert len(cm_cool.colors) == 6
    assert all(HEX6_RE.match(c) for c in cm_cool.colors)

    with pytest.raises(ValueError, match="Unknown matplotlib colormap"):
        ColorMap("definitely_not_a_real_colormap_xyz")


def test_format_registry_deduplication() -> None:
    buf = io.BytesIO()
    with ExcelWriter(buf) as writer:
        f1 = writer.formats.get({"bold": True, "num_format": "0.00%"})
        f2 = writer.formats.get({"num_format": "0.00%", "bold": True})
        f3 = writer.formats.get({"bold": False, "num_format": "0.00%"})
        assert f1 is f2
        assert f1 is not f3
        assert writer.formats.get(f1) is f1
        assert writer.formats.get(None) is None


def test_unicode_display_width_and_suggestion() -> None:
    assert display_width("abc") == 3
    assert display_width("中文") == 4
    assert display_width("A中B") == 4
    assert display_width("line1\n更长的一行") == 10
    # Non-GBK characters (emoji, Euro, Greek) must not raise UnicodeEncodeError
    assert display_width("🚀 € Ω é") >= 6
    assert display_width(None) == 0

    # Empty iterable must not raise ValueError
    assert suggest_column_width([]) == 8.0
    assert suggest_column_width(["🚀测试数据"], max_width=20.0) <= 20.0
    assert suggest_column_width(["a"], existing_width=15.0) == 15.0


def test_sanitize_cell_value_all_pandas_dtypes() -> None:
    assert sanitize_cell_value(None) == (None, "blank")
    assert sanitize_cell_value(np.nan) == (None, "blank")
    assert sanitize_cell_value(pd.NA) == (None, "blank")
    assert sanitize_cell_value(pd.NaT) == (None, "blank")
    assert sanitize_cell_value(float("inf")) == (None, "blank")
    assert sanitize_cell_value(float("-inf")) == (None, "blank")

    assert sanitize_cell_value(np.bool_(True)) == (True, "scalar")
    assert type(sanitize_cell_value(np.bool_(True))[0]) is bool
    assert sanitize_cell_value(np.int64(42)) == (42, "scalar")
    assert type(sanitize_cell_value(np.int64(42))[0]) is int
    assert sanitize_cell_value(np.float64(3.14)) == (pytest.approx(3.14), "scalar")
    assert sanitize_cell_value(Decimal("12.50")) == (12.5, "scalar")
    assert sanitize_cell_value(Decimal("NaN")) == (None, "blank")

    # Timezone-aware timestamps must have tzinfo stripped for Excel
    ts_utc = pd.Timestamp("2026-05-01 12:30:00", tz="UTC")
    dt_val, kind = sanitize_cell_value(ts_utc)
    assert kind == "datetime"
    assert isinstance(dt_val, datetime.datetime)
    assert dt_val.tzinfo is None

    # Date, time, timedelta, period
    assert sanitize_cell_value(datetime.date(2026, 5, 1))[1] == "date"
    assert sanitize_cell_value(datetime.time(9, 30))[1] == "time"
    assert sanitize_cell_value(pd.Timedelta("2 days"))[1] == "timedelta"
    assert sanitize_cell_value(pd.Period("2026-Q1", freq="Q")) == ("2026Q1", "scalar")

    # Container objects must not fail inside pd.isna
    assert sanitize_cell_value([1, 2, 3]) == ("[1, 2, 3]", "scalar")
    assert sanitize_cell_value({"k": "v"}) == ("{'k': 'v'}", "scalar")
    assert sanitize_cell_value(np.array([1, 2]))[1] == "scalar"
