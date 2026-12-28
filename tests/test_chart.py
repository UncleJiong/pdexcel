"""End-to-end tests for Chart creation, axis preservation, colormaps, and combo charts."""

from __future__ import annotations

import io

import openpyxl
import pandas as pd
import pytest

from pdexcel import ExcelWriter


def _load_wb(buf: io.BytesIO) -> openpyxl.Workbook:
    buf.seek(0)
    return openpyxl.load_workbook(buf)


def _cat_formula(series: object) -> str | None:
    cat = getattr(series, "cat", None)
    if cat is None:
        return None
    if getattr(cat, "numRef", None) is not None:
        return cat.numRef.f
    if getattr(cat, "strRef", None) is not None:
        return cat.strRef.f
    return None


def _val_formula(series: object) -> str | None:
    val = getattr(series, "val", None)
    if val is None or getattr(val, "numRef", None) is None:
        return None
    return val.numRef.f


def test_multiple_charts_same_table_do_not_shift_categories() -> None:
    """Regression test: calling add_chart multiple times must never mutate table index range."""
    df = pd.DataFrame(
        {"A": [1, 2, 3, 4], "B": [5, 6, 7, 8], "C": [9, 10, 11, 12]},
        index=pd.Index(["r1", "r2", "r3", "r4"], name="Item"),
    )
    buf = io.BytesIO()
    with ExcelWriter(buf) as writer:
        sheet = writer.add_sheet("Charts")
        tbl = sheet.add_table(df)
        c1 = tbl.add_chart(chart_name="Chart 1", chart_type="line")
        c2 = tbl.add_chart(chart_name="Chart 2", chart_type="column", chart_col=["A", "C"])
        c3 = tbl.add_chart(chart_name="Chart 3", chart_type="bar", chart_col="B")
        # Charts must not overlap each other
        assert c1.range is not None and c2.range is not None and c3.range is not None
        assert not c1.range.intersects(c2.range)
        assert not c2.range.intersects(c3.range)

    wb = _load_wb(buf)
    ws = wb["Charts"]
    assert len(ws._charts) == 3

    for ch in ws._charts:
        for s in ch.series:
            assert _cat_formula(s) == "Charts!$A$2:$A$5"


def test_axis_names_preserved_with_gridlines_and_legend_false() -> None:
    """Regression test: y_axis_name must not crash, and x/y axis names survive set_grid()."""
    df = pd.DataFrame(
        {"Revenue": [100, 150, 200]},
        index=pd.Index(["Q1", "Q2", "Q3"], name="Quarter"),
    )
    buf = io.BytesIO()
    with ExcelWriter(buf) as writer:
        sheet = writer.add_sheet("Axes")
        tbl = sheet.add_table(df)
        tbl.add_chart(
            chart_name="Quarterly Revenue",
            y_axis_name="USD",
            legend_pars=False,
            colormap="tableau",
        )

    wb = _load_wb(buf)
    ws = wb["Axes"]
    ch = ws._charts[0]
    assert ch.legend is None
    assert ch.x_axis.title is not None
    assert ch.y_axis.title is not None
    assert ch.y_axis.majorGridlines is not None


def test_index_col_modes_and_series_selection() -> None:
    df = pd.DataFrame(
        {"Date": ["2026-01", "2026-02", "2026-03"], "Sales": [10, 20, 30], "Cost": [5, 12, 18]}
    )
    buf = io.BytesIO()
    with ExcelWriter(buf) as writer:
        sheet = writer.add_sheet("IndexModes")
        tbl = sheet.add_table(df, index=False)
        # When index_col='Date' and chart_col=None, 'Date' is used as X axis and excluded from Y
        tbl.add_chart(index_col="Date")
        # index_col=False omits categories
        tbl.add_chart(index_col=False, chart_col="Sales")
        # index_col=0 selects column by position
        tbl.add_chart(index_col=0, chart_col="Cost")

    wb = _load_wb(buf)
    ws = wb["IndexModes"]
    ch0, ch1, ch2 = ws._charts
    assert len(ch0.series) == 2
    assert _cat_formula(ch0.series[0]) == "IndexModes!$A$2:$A$4"
    assert _val_formula(ch0.series[0]) == "IndexModes!$B$2:$B$4"
    assert _val_formula(ch0.series[1]) == "IndexModes!$C$2:$C$4"

    assert len(ch1.series) == 1
    assert _cat_formula(ch1.series[0]) is None

    assert len(ch2.series) == 1
    assert _cat_formula(ch2.series[0]) == "IndexModes!$A$2:$A$4"


def test_combo_chart_and_cross_table_series() -> None:
    df1 = pd.DataFrame({"Rev": [100, 120, 160]}, index=["Q1", "Q2", "Q3"])
    df2 = pd.DataFrame({"Margin": [0.2, 0.25, 0.3]}, index=["Q1", "Q2", "Q3"])

    buf = io.BytesIO()
    with ExcelWriter(buf) as writer:
        sheet = writer.add_sheet("Combo")
        t1 = sheet.add_table(df1, table_name="RevTbl")
        t2 = sheet.add_table(df2, table_name="MarginTbl")

        bar = t1.add_chart(
            chart_name="Combo View",
            chart_type="column",
            width=600,
            height=360,
            placement="below",
            colormap="okabe_ito",
        )
        line = t2.add_chart(
            chart_type="line",
            y2_axis=True,
            insert=False,
            colormap=["#DC2626"],
        )
        bar.combine(line).set_y2_axis(name="Margin %")

        # Cross-table series on a second chart
        multi = t1.add_chart(chart_name="Cross Table", chart_type="line")
        multi.add_series(t2, "Margin")

    wb = _load_wb(buf)
    ws = wb["Combo"]
    # Only 2 charts inserted (line had insert=False and was combined into bar)
    assert len(ws._charts) == 2
    assert len(ws._charts[1].series) == 2


def test_chart_on_wide_table_beyond_column_z() -> None:
    cols = [f"C{i}" for i in range(30)]
    df = pd.DataFrame({c: [i + 1, i + 2, i + 3] for i, c in enumerate(cols)})

    buf = io.BytesIO()
    with ExcelWriter(buf) as writer:
        sheet = writer.add_sheet("WideChart")
        tbl = sheet.add_table(df)
        tbl.add_chart(chart_col=["C28", "C29"], chart_type="column")

    wb = _load_wb(buf)
    ws = wb["WideChart"]
    assert len(ws._charts) == 1
    assert _val_formula(ws._charts[0].series[0]) == "WideChart!$AD$2:$AD$4"
    assert _val_formula(ws._charts[0].series[1]) == "WideChart!$AE$2:$AE$4"


def test_chart_missing_column_raises_key_error() -> None:
    df = pd.DataFrame({"A": [1, 2], "B": [3, 4]})
    buf = io.BytesIO()
    with ExcelWriter(buf) as writer:
        sheet = writer.add_sheet("Err")
        tbl = sheet.add_table(df)
        with pytest.raises(KeyError):
            tbl.add_chart(chart_col="NONEXISTENT")
