"""End-to-end tests for ExcelWriter, to_excel shortcut, and legacy pdexcel.core imports."""

from __future__ import annotations

import io
from pathlib import Path

import numpy as np
import openpyxl
import pandas as pd
import pytest

from pdexcel import ExcelWriter, to_excel
from pdexcel.core import (
    Chart as CoreChart,
    ColorMap as CoreColorMap,
    ExcelWriter as CoreExcelWriter,
    Sheet as CoreSheet,
    Table as CoreTable,
    num2row,
    range_to_py,
    range_to_xl,
    to_excel as core_to_excel,
)


def test_writer_lifecycle_save_deprecation_and_legacy_options(tmp_path: Path) -> None:
    out_file = tmp_path / "writer_test.xlsx"
    df = pd.DataFrame({"A": [1.0, np.nan, 3.0]})

    writer = ExcelWriter(out_file, options={"nan_inf_to_errors": True})
    s = writer.add_sheet("Data")
    s.add_table(df)
    assert writer.get_sheet("Data") is s

    with pytest.warns(DeprecationWarning, match="deprecated"):
        writer.save()
    # Second close must be idempotent
    writer.close()

    wb = openpyxl.load_workbook(out_file)
    assert wb.sheetnames == ["Data"]
    assert wb["Data"]["B2"].value == 1.0


def test_to_excel_dataframe_series_list_dict_and_non_mutation() -> None:
    dfa = pd.DataFrame(np.arange(12).reshape(3, 4), columns=list("ABCD"))
    dfb = pd.DataFrame(np.arange(6).reshape(3, 2), columns=list("AB"))
    ser = pd.Series([10, 20, 30], name="Metric")
    empty = pd.DataFrame(columns=["X", "Y"])

    kw_table = {"width": 12, "table_name": "CustomTbl"}
    kw_chart = {"chart_col": ["A", "C"]}
    kw_cell = {"num_format": "0.00%"}

    buf = io.BytesIO()
    with ExcelWriter(buf) as writer:
        s1 = to_excel(writer, dfa, kwargs_table=kw_table, kwargs_chart=kw_chart)
        s1 = to_excel(writer, dfb, sheet=s1, chart=False, kwargs_cell=kw_cell)
        s2 = to_excel(writer, [dfa, empty], sheet="ListSheet", chart_type="column")
        s3 = to_excel(writer, {"Table_A": dfa, "Series_B": ser}, sheet="DictSheet")

        assert len(s1.tables) == 2
        assert "CustomTbl" in s1.tables
        assert len(s2.tables) == 1  # empty table skipped by default
        assert len(s3.tables) == 2

        with pytest.raises(TypeError):
            to_excel(writer, "not_a_dataframe")  # type: ignore[arg-type]

    # Caller's keyword dicts were never mutated
    assert kw_table == {"width": 12, "table_name": "CustomTbl"}
    assert kw_chart == {"chart_col": ["A", "C"]}
    assert kw_cell == {"num_format": "0.00%"}

    buf.seek(0)
    wb = openpyxl.load_workbook(buf)
    assert wb.sheetnames == ["Sheet1", "ListSheet", "DictSheet"]
    assert len(wb["Sheet1"]._charts) == 1
    assert len(wb["DictSheet"]._charts) == 2


def test_readme_examples_run_end_to_end(tmp_path: Path) -> None:
    rng = np.random.default_rng(42)
    dfa = pd.DataFrame(rng.random((14, 4)), columns=list("ABCD"))
    dfb = pd.DataFrame(rng.random((10, 2)), columns=list("AB"))

    demo1 = tmp_path / "demo.xlsx"
    with ExcelWriter(demo1) as writer:
        sheet1 = to_excel(writer, dfa, kwargs_chart={"chart_col": ["A", "C"]})
        sheet1 = to_excel(
            writer, dfb, sheet1, chart=False, kwargs_cell={"num_format": "0.00%"}
        )
        sheet2 = to_excel(writer, dfa, chart_type="column")
        assert sheet1.sheetname == "Sheet1"
        assert sheet2.sheetname == "Sheet2"

    wb1 = openpyxl.load_workbook(demo1)
    assert wb1.sheetnames == ["Sheet1", "Sheet2"]
    assert len(wb1["Sheet1"]._charts) == 1
    assert len(wb1["Sheet2"]._charts) == 1

    demo2 = tmp_path / "demo2.xlsx"
    with ExcelWriter(demo2) as writer:
        sheet1 = writer.add_sheet(sheetname="Sheet1")
        table11 = sheet1.add_table(dfa, table_name="Table_1")
        table12 = sheet1.add_table(dfb, dicformat={"num_format": "0.00%"}, width=8)
        table11.add_chart()
        table12.add_chart(chart_name="Column Chart", chart_type="column")
        table12.add_chart(chart_col=["A"], y_scale=2)

        sheet2 = writer.add_sheet()
        table2 = sheet2.add_table(dfa, tbl_style="Table Style Light 11")
        table2.add_chart(chart_style=37)

    wb2 = openpyxl.load_workbook(demo2)
    assert wb2.sheetnames == ["Sheet1", "Sheet2"]
    assert len(wb2["Sheet1"]._charts) == 3
    assert len(wb2["Sheet2"]._charts) == 1


def test_legacy_core_reexports_work() -> None:
    assert CoreExcelWriter is ExcelWriter
    assert core_to_excel is to_excel
    assert num2row(26) == "AA"
    assert range_to_xl(0, 1, 26, 27) == "AA1:AB2"
    assert range_to_py("AA1:AB2") == [[0, 1, 26, 27]]
    assert CoreColorMap is not None
    assert CoreSheet is not None
    assert CoreTable is not None
    assert CoreChart is not None
