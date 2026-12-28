"""End-to-end tests for Table and Sheet verified via openpyxl XML inspection."""

from __future__ import annotations

import datetime
import io
from pathlib import Path

import numpy as np
import openpyxl
import pandas as pd
import pytest

from pdexcel import ExcelWriter, Sheet


def _load_wb(buf: io.BytesIO) -> openpyxl.Workbook:
    buf.seek(0)
    return openpyxl.load_workbook(buf)


def test_wide_table_beyond_26_columns_and_auto_width() -> None:
    cols = [f"Col_{i:02d}" for i in range(32)]
    data = {c: [f"{c}_val_{r}" for r in range(4)] for c in cols}
    df = pd.DataFrame(data)

    buf = io.BytesIO()
    with ExcelWriter(buf) as writer:
        sheet = writer.add_sheet("Wide")
        tbl = sheet.add_table(df, table_name="WideTable", width="auto")
        assert tbl.get_loc_table() == "A2:AG6"
        assert tbl.get_loc_value("Col_31", if_columnname=False) == "AG3:AG6"

    wb = _load_wb(buf)
    ws = wb["Wide"]
    assert ws["A1"].value == "WideTable"
    assert "A1:AG1" in {str(r) for r in ws.merged_cells.ranges}
    assert ws["AG2"].value == "Col_31"
    assert ws["AG6"].value == "Col_31_val_3"

    # Auto-width must apply to data columns beyond index column (regression test for loc_tbl[1] bug)
    assert ws.column_dimensions["B"].width is not None
    assert ws.column_dimensions["B"].width >= 12
    assert ws.column_dimensions["AG"].width is not None
    assert ws.column_dimensions["AG"].width >= 12


def test_auto_width_without_index_and_unicode_emoji() -> None:
    df = pd.DataFrame(
        {
            "产品名称": ["超级旗舰版🚀", "标准版"],
            "价格€": [999.5, 199.0],
        }
    )
    buf = io.BytesIO()
    with ExcelWriter(buf) as writer:
        sheet = writer.add_sheet("Unicode")
        sheet.add_table(df, index=False, width="auto")

    wb = _load_wb(buf)
    ws = wb["Unicode"]
    assert ws["A1"].value == "产品名称"
    assert ws["A2"].value == "超级旗舰版🚀"
    assert ws.column_dimensions["A"].width >= 12
    assert ws.column_dimensions["B"].width >= 8


def test_cell_level_formats_no_cross_table_row_pollution() -> None:
    df1 = pd.DataFrame({"Rate": [0.1234, 0.5678]})
    df2 = pd.DataFrame({"Amount": [1000, 2500]})

    buf = io.BytesIO()
    with ExcelWriter(buf) as writer:
        sheet = writer.add_sheet("SideBySide")
        t1 = sheet.add_table(
            df1,
            col_formats={"Rate": {"num_format": "0.00%"}},
            direction="horizontal",
        )
        t2 = sheet.add_table(
            df2,
            col_formats={"Amount": {"num_format": "$#,##0"}},
            direction="horizontal",
        )
        # Verify both tables share the same rows without polluting each other
        assert t1.header_row == t2.header_row
        assert t1.bounding_range.col_end < t2.bounding_range.col_start

    wb = _load_wb(buf)
    ws = wb["SideBySide"]
    # Table 1 data cell (B2) has percentage format; Table 2 data cell (E2) has currency format
    assert ws.cell(row=2, column=2).number_format == "0.00%"
    assert ws.cell(row=2, column=5).number_format == "$#,##0"


def test_show_tablename_false_honored_and_single_col_title() -> None:
    df = pd.DataFrame({"OnlyCol": [1, 2, 3]})
    buf = io.BytesIO()
    with ExcelWriter(buf) as writer:
        s1 = writer.add_sheet("NoTitle")
        t1 = s1.add_table(df, table_name="HiddenName", show_tablename=False)
        assert t1.title_row is None
        assert t1.header_row == 0

        # Single-column table (index=False) with title must not crash merge_range
        s2 = writer.add_sheet("SingleColTitle")
        t2 = s2.add_table(df, table_name="SoloTitle", index=False, show_tablename=True)
        assert t2.title_row == 0
        assert t2.header_row == 1

    wb = _load_wb(buf)
    assert len(wb["NoTitle"].merged_cells.ranges) == 0
    assert wb["NoTitle"]["B1"].value == "OnlyCol"
    assert wb["SingleColTitle"]["A1"].value == "SoloTitle"
    assert wb["SingleColTitle"]["A2"].value == "OnlyCol"


def test_total_func_partial_columns_and_chart_excludes_total_row() -> None:
    df = pd.DataFrame(
        {"Sales": [100, 200, 300], "Margin": [0.1, 0.2, 0.3]},
        index=pd.Index(["Jan", "Feb", "Mar"], name="Month"),
    )
    buf = io.BytesIO()
    with ExcelWriter(buf) as writer:
        sheet = writer.add_sheet("Totals")
        tbl = sheet.add_table(
            df,
            total_func={
                "Month": {"total_string": "Total"},
                "Sales": {"total_function": "sum"},
            },
        )
        # Table range spans header (row 1) + 3 data rows (2..4) + total row (5)
        assert tbl.get_loc_table() == "A1:C5"
        # Value range for charts excludes total row (only rows 2..4)
        assert tbl.get_loc_value("Sales", if_columnname=False) == "B2:B4"
        assert tbl.get_loc_index() == "A2:A4"

    wb = _load_wb(buf)
    ws = wb["Totals"]
    excel_tables = list(ws.tables.values())
    assert len(excel_tables) == 1
    assert excel_tables[0].ref == "A1:C5"
    assert excel_tables[0].totalsRowCount == 1
    assert excel_tables[0].tableColumns[0].totalsRowLabel == "Total"
    assert excel_tables[0].tableColumns[1].totalsRowFunction == "sum"
    assert excel_tables[0].tableColumns[2].totalsRowFunction is None


def test_series_multiindex_empty_and_duplicate_columns() -> None:
    s = pd.Series([10, 20, 30], name="Score", index=["u1", "u2", "u3"])
    mi = pd.MultiIndex.from_tuples([("A", 1), ("A", 2), ("B", 1)], names=["Group", None])
    df_mi = pd.DataFrame({"Val": [1, 2, 3]}, index=mi)
    df_empty = pd.DataFrame({"X": pd.Series(dtype="float64"), "Y": pd.Series(dtype="str")})
    df_dup = pd.DataFrame([[1, 2], [3, 4]], columns=["Dup", "Dup"])

    buf = io.BytesIO()
    with ExcelWriter(buf) as writer:
        s_sheet = writer.add_sheet("SeriesSheet")
        t_s = s_sheet.add_table(s)
        assert t_s.get_loc_value("Score", if_columnname=False) == "B2:B4"

        mi_sheet = writer.add_sheet("MultiIdx")
        with pytest.warns(UserWarning, match="MultiIndex"):
            mi_sheet.add_table(df_mi)

        empty_sheet = writer.add_sheet("Empty")
        empty_sheet.add_table(df_empty)

        dup_sheet = writer.add_sheet("DupCols")
        dup_sheet.add_table(df_dup)

    wb = _load_wb(buf)
    assert wb["SeriesSheet"]["B1"].value == "Score"
    assert wb["SeriesSheet"]["B4"].value == 30
    assert wb["MultiIdx"]["A2"].value == "A"
    assert wb["Empty"]["B1"].value == "X"
    assert len(wb["DupCols"].tables) == 1


def test_diverse_modern_pandas_dtypes_roundtrip() -> None:
    df = pd.DataFrame(
        {
            "int_nullable": pd.array([1, pd.NA, 3], dtype="Int64"),
            "bool_nullable": pd.array([True, False, pd.NA], dtype="boolean"),
            "str_col": pd.Series(["alpha", None, "gamma"], dtype="string"),
            "cat_col": pd.Categorical(["low", "high", "low"]),
            "float_edge": [1.5, np.nan, float("inf")],
            "dt_naive": pd.to_datetime(["2026-01-01 10:00:00", pd.NaT, "2026-01-03 12:00:00"]),
            "dt_utc": pd.to_datetime(["2026-01-01", "2026-01-02", "2026-01-03"], utc=True),
            "date_only": [datetime.date(2026, 1, 1), datetime.date(2026, 1, 2), None],
            "td_col": pd.to_timedelta(["1 days", "2 hours", pd.NaT]),
            "obj_list": [[1, 2], {"a": 1}, "text"],
        }
    )

    buf = io.BytesIO()
    with ExcelWriter(buf, date_format="yyyy/mm/dd", datetime_format="yyyy-mm-dd hh:mm") as writer:
        sheet = writer.add_sheet("Dtypes")
        sheet.add_table(df)

    wb = _load_wb(buf)
    ws = wb["Dtypes"]
    assert ws["B2"].value == 1
    assert ws["B3"].value is None
    assert ws["C2"].value is True
    assert ws["D2"].value == "alpha"
    assert ws["E2"].value == "low"
    assert ws["F3"].value is None
    assert ws["F4"].value is None
    assert isinstance(ws["G2"].value, datetime.datetime)
    assert ws["G2"].number_format == "yyyy-mm-dd hh:mm"
    assert isinstance(ws["H2"].value, datetime.datetime)
    assert ws["I2"].number_format == "yyyy/mm/dd"
    assert ws["K2"].value == "[1, 2]"


def test_conditional_format_sheet_helpers_and_owned_sheet(tmp_path: Path) -> None:
    df = pd.DataFrame({"A": [10, 20, 30], "B": [0.2, 0.5, 0.9]})
    out_path = tmp_path / "sheet_owned.xlsx"

    with Sheet(out_path, sheetname="Report") as sheet:
        sheet.hide_gridlines().freeze_panes(1, 0).set_zoom(120)
        tbl = sheet.add_table(df, width={"A": 18, "B": 14})
        tbl.set_col_format({"B": {"num_format": "0.0%"}})
        tbl.add_conditional_format(columns="B", type="data_bar", bar_color="#4E79A7")
        sheet.format_cell(1, 1, 1, 1, {"bold": True, "num_format": "#,##0"})

    wb = openpyxl.load_workbook(out_path)
    ws = wb["Report"]
    assert ws.freeze_panes == "A2"
    assert ws.sheet_view.showGridLines is False
    assert ws.sheet_view.zoomScale == 120
    assert ws.column_dimensions["B"].width == pytest.approx(18, abs=1.0)
    assert ws.column_dimensions["C"].width == pytest.approx(14, abs=1.0)
    assert ws["C2"].number_format == "0.0%"
    assert ws["B2"].number_format == "#,##0"
    assert ws["B2"].font.bold is True
    assert len(ws.conditional_formatting) >= 1


def test_get_loc_value_strict_lookup_and_if_sheetname() -> None:
    df = pd.DataFrame({"A": [1, 2], "B": [3, 4]})
    buf = io.BytesIO()
    with ExcelWriter(buf) as writer:
        sheet = writer.add_sheet("Sales Q1")
        tbl = sheet.add_table(df)
        assert tbl.get_loc_value(if_sheetname=True) == "'Sales Q1'!B1:C3"
        assert tbl.get_loc_value(["A", "B"], if_columnname=False) == "B2:B3,C2:C3"
        # Missing multi-char column name MUST raise KeyError, not split into 'A' & 'B'
        with pytest.raises(KeyError):
            tbl.get_loc_value("AB")
