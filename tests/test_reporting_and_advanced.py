"""Tests for reporting blocks, themes, MultiIndex columns/rows, shortcuts, and delivery helpers."""

from __future__ import annotations

import io
import struct
import zlib
from pathlib import Path

import numpy as np
import openpyxl
import pandas as pd
import pytest

from pdexcel import BUILTIN_THEMES, CellRange, ExcelWriter, Theme, to_excel
from pdexcel.styles import read_image_dimensions


def _make_png_bytes(width: int = 160, height: int = 80) -> bytes:
    """Create a minimal valid RGBA PNG image using Python stdlib only (no Pillow required)."""

    def _chunk(tag: bytes, payload: bytes) -> bytes:
        crc = zlib.crc32(tag + payload) & 0xFFFFFFFF
        return struct.pack(">I", len(payload)) + tag + payload + struct.pack(">I", crc)

    ihdr = struct.pack(">IIBBBBB", width, height, 8, 2, 0, 0, 0)
    raw_rows = b"".join(b"\x00" + (b"\x4e\x79\xa7" * width) for _ in range(height))
    idat = zlib.compress(raw_rows)
    return (
        b"\x89PNG\r\n\x1a\n"
        + _chunk(b"IHDR", ihdr)
        + _chunk(b"IDAT", idat)
        + _chunk(b"IEND", b"")
    )


def _load_wb(buf: io.BytesIO) -> openpyxl.Workbook:
    buf.seek(0)
    return openpyxl.load_workbook(buf)


def test_full_themed_dashboard_blocks_and_zero_overlap(tmp_path: Path) -> None:
    png_bytes = _make_png_bytes(192, 100)
    png_bytes_2 = _make_png_bytes(128, 64)
    png_file = tmp_path / "logo.png"
    png_file.write_bytes(png_bytes_2)

    assert read_image_dimensions(png_file) == (128, 64)
    assert read_image_dimensions(io.BytesIO(png_bytes)) == (192, 100)

    df = pd.DataFrame(
        {"Revenue": [1000, 1500, 2100], "Profit": [220, 340, 510]},
        index=pd.Index(["Q1", "Q2", "Q3"], name="Quarter"),
    )

    buf = io.BytesIO()
    with ExcelWriter(buf, theme="modern_blue") as writer:
        sheet = writer.add_sheet("Dashboard")
        title_rng = sheet.add_title("Executive Summary", subtitle="Q1–Q3 FY2026")
        kpi_rng = sheet.add_kpi(
            [
                {"label": "Total Revenue", "value": 4600, "num_format": "$#,##0", "delta": "+18%"},
                ("Gross Margin", "23.2%", "-0.5%"),
                ("Active Regions", 12),
            ]
        )
        tbl = sheet.add_table(df, table_name="Quarterly P&L", auto_format=True)
        ch = tbl.add_chart(chart_name="P&L Trend", chart_type="column", data_labels=True)
        img_rng = sheet.add_image(io.BytesIO(png_bytes), placement="right", name="spark.png")
        img_file_rng = sheet.add_image(png_file, placement="below")
        note_rng = sheet.add_text("Note: All figures in USD thousands.\nSource: Finance ERP.")

        # Pythonic indexing across writer -> sheet -> table
        assert writer["Dashboard"] is sheet
        assert sheet["Quarterly P&L"] is tbl
        assert tbl["Revenue"] == tbl.column_range("Revenue", include_header=False)

        # Verify ZERO pairwise collisions among all placed regions!
        regions = [
            title_rng,
            kpi_rng,
            tbl.bounding_range,
            ch.range,
            img_rng,
            img_file_rng,
            note_rng,
        ]
        assert all(r is not None for r in regions)
        for i in range(len(regions)):
            for j in range(i + 1, len(regions)):
                assert not regions[i].intersects(regions[j]), (  # type: ignore[union-attr]
                    f"Overlap detected between region {i}={regions[i]} and {j}={regions[j]}"
                )

    import zipfile

    buf.seek(0)
    with zipfile.ZipFile(buf) as zf:
        media_files = [n for n in zf.namelist() if n.startswith("xl/media/")]
        drawing_xml = zf.read("xl/drawings/drawing1.xml").decode("utf-8")
    assert len(media_files) == 2
    assert drawing_xml.count("<xdr:pic>") == 2

    wb = _load_wb(buf)
    ws = wb["Dashboard"]
    assert ws.sheet_view.showGridLines is False
    assert ws["A1"].value == "Executive Summary"
    assert ws["A2"].value == "Q1–Q3 FY2026"
    assert ws["A4"].value == "Total Revenue"
    assert ws["A5"].value == 4600
    assert ws["A5"].number_format == "$#,##0"
    assert ws["A6"].value == "+18%"
    assert len(ws._charts) == 1


def test_all_builtin_themes_and_custom_theme() -> None:
    df = pd.DataFrame({"A": [1, 2], "B": [3.5, 4.5]})
    for name in BUILTIN_THEMES:
        buf = io.BytesIO()
        with ExcelWriter(buf, theme=name) as writer:
            s = writer.add_sheet("T")
            s.add_title(f"Theme {name}")
            s.add_table(df)
        wb = _load_wb(buf)
        assert wb["T"]["A1"].value == f"Theme {name}"

    custom = Theme(name="custom_minimal", font_name="Arial", hide_gridlines=False)
    buf = io.BytesIO()
    with ExcelWriter(buf, theme=custom) as writer:
        s = writer.add_sheet("Custom")
        s.add_table(df)
    wb = _load_wb(buf)
    assert wb["Custom"].sheet_view.showGridLines is not False

    with pytest.raises(ValueError, match="Unknown theme"):
        ExcelWriter(io.BytesIO(), theme="nonexistent_theme")


def test_multiindex_columns_and_merged_multiindex_rows() -> None:
    cols = pd.MultiIndex.from_tuples(
        [("2026", "Q1"), ("2026", "Q2"), ("2027", "Q1")],
        names=["Year", "Quarter"],
    )
    rows = pd.MultiIndex.from_tuples(
        [("North", "Online"), ("North", "Retail"), ("South", "Online")],
        names=["Region", "Channel"],
    )
    df = pd.DataFrame([[10, 20, 30], [15, 25, 35], [8, 12, 18]], index=rows, columns=cols)

    buf = io.BytesIO()
    with ExcelWriter(buf) as writer:
        s1 = writer.add_sheet("Merged")
        with pytest.warns(UserWarning, match="MultiIndex"):
            t1 = s1.add_table(df, merge_index=True)
        # Tuple column selection & charting on MultiIndex columns
        assert t1[("2026", "Q1")].to_xl() == "C3:C5"
        t1.add_chart(chart_col=("2026", "Q1"))
        t1.add_chart(chart_col=[("2026", "Q1"), ("2027", "Q1")], chart_type="column")

        s2 = writer.add_sheet("Unmerged")
        with pytest.warns(UserWarning, match="MultiIndex"):
            s2.add_table(df, merge_index=False)

    wb = _load_wb(buf)
    ws1 = wb["Merged"]
    merged_strs = {str(r) for r in ws1.merged_cells.ranges}
    # Index headers merged vertically across 2 header rows
    assert "A1:A2" in merged_strs
    assert "B1:B2" in merged_strs
    # Top column group '2026' merged horizontally across C1:D1
    assert "C1:D1" in merged_strs
    assert ws1["C1"].value == "2026"
    assert ws1["E1"].value == "2027"
    assert ws1["C2"].value == "Q1"
    assert ws1["D2"].value == "Q2"
    # Outer row index 'North' merged vertically across A3:A4
    assert "A3:A4" in merged_strs
    assert len(ws1._charts) == 2

    ws2 = wb["Unmerged"]
    merged_strs_2 = {str(r) for r in ws2.merged_cells.ranges}
    # Row index not merged when merge_index=False
    assert "A3:A4" not in merged_strs_2
    assert ws2["A3"].value == "North"
    assert ws2["A4"].value == "North"


def test_na_inf_rep_auto_format_formulas_urls_and_heights() -> None:
    df = pd.DataFrame(
        {
            "Count\n(Units)": [1000, 2000, 3000],
            "Ratio": [1.25, np.nan, float("inf")],
            "NegInf": [0.5, float("-inf"), 2.5],
            "Calc": ["=B2*C2", "=B3*2", "=B4*2"],
            "Website": [
                "https://example.com",
                ("https://pandas.pydata.org", "Pandas Docs"),
                None,
            ],
        }
    )

    buf = io.BytesIO()
    with ExcelWriter(buf) as writer:
        sheet = writer.add_sheet("Rich")
        tbl = sheet.add_table(
            df,
            na_rep="-",
            inf_rep="INF",
            auto_format=True,
            formula_columns=["Calc"],
            url_columns=["Website"],
            row_height=22,
        )
        tbl.add_data_bar(columns="Count\n(Units)")
        tbl.add_color_scale(columns="Ratio")
        tbl.highlight_max(columns="Count\n(Units)")
        tbl.highlight_min(columns="Count\n(Units)")
        tbl.highlight_cells(columns="Count\n(Units)", criteria=">", value=1500)

    wb = _load_wb(buf)
    ws = wb["Rich"]
    # Multiline header triggered auto header row height > 20
    assert ws.row_dimensions[1].height is not None and ws.row_dimensions[1].height >= 31
    assert ws.row_dimensions[2].height == pytest.approx(22.0, abs=0.75)

    # auto_format applied #,##0 to integer col and #,##0.00 to float col
    assert ws["B2"].number_format == "#,##0"
    assert ws["C2"].number_format == "#,##0.00"
    # na_rep and inf_rep applied
    assert ws["C3"].value == "-"
    assert ws["C4"].value == "INF"
    assert ws["D3"].value == "-INF"
    # Formula written as live formula
    assert ws["E2"].value == "=B2*C2"
    # Hyperlinks written cleanly
    assert ws["F2"].hyperlink is not None
    assert ws["F2"].hyperlink.target == "https://example.com"
    assert ws["F3"].value == "Pandas Docs"
    assert ws["F3"].hyperlink.target == "https://pandas.pydata.org"
    # All 5 conditional formatting rules registered (grouped or separate blocks across xlsxwriter versions)
    total_rules = sum(len(cf.rules) for cf in ws.conditional_formatting)
    assert total_rules == 5


def test_chart_data_labels_trendline_and_legacy_insert_chart_signature() -> None:
    df = pd.DataFrame({"Sales": [10, 25, 40, 55], "Cost": [8, 18, 28, 35]}, index=["Q1", "Q2", "Q3", "Q4"])
    buf = io.BytesIO()
    with ExcelWriter(buf) as writer:
        sheet = writer.add_sheet("ChartAdv")
        tbl = sheet.add_table(df)
        c1 = tbl.add_chart(chart_type="column", chart_col="Sales", data_labels=True)
        c1.add_series(tbl, "Cost", trendline="linear")

        c2 = tbl.add_chart(chart_type="pie", chart_col="Sales", data_labels=True)
        c3 = tbl.add_chart(chart_type="line", chart_col="Sales")
        c3.set_data_labels(value=True, num_format="0.0")
        # Direct insert_chart call with legacy legend_pars keyword must not fail
        c3.insert_chart(loc_chart=(50, None, 0, None), legend_pars={"position": "top"}, insert=False)

    wb = _load_wb(buf)
    ws = wb["ChartAdv"]
    assert len(ws._charts) == 3
    # Pie chart has percentage data labels enabled
    pie_dl = ws._charts[1].series[0].dLbls
    assert pie_dl is not None and pie_dl.showPercent is True
    # Column chart has value data labels and linear trendline on 2nd series
    assert ws._charts[0].series[0].dLbls.showVal is True
    assert ws._charts[0].series[1].trendline is not None


def test_sheet_delivery_page_setup_autofilter_hide_protect_and_a1_format() -> None:
    df = pd.DataFrame({"A": [1, 2, 3], "B": [4, 5, 6], "Secret": [7, 8, 9]})
    buf = io.BytesIO()
    with ExcelWriter(buf) as writer:
        sheet = writer.add_sheet("PrintReady")
        tbl = sheet.add_table(df)
        sheet.page_setup(
            landscape=True,
            paper_size=9,
            fit_to_width=1,
            fit_to_height=0,
            header="&CMonthly Report",
            footer="&RPage &P of &N",
            repeat_rows=0,
        )
        sheet.autofilter(tbl).hide_columns("D").protect("pw123")
        # A1 string and CellRange overloads on format_cell
        sheet.format_cell("B2:C2", {"bold": True, "num_format": "#,##0"})
        sheet.format_cell(CellRange(2, 2, 1, 1), {"italic": True})

    wb = _load_wb(buf)
    ws = wb["PrintReady"]
    assert ws.page_setup.orientation == "landscape"
    assert ws.sheet_properties.pageSetUpPr.fitToPage is True
    assert ws.page_setup.fitToHeight == 0
    assert ws.column_dimensions["D"].hidden is True
    assert ws.protection.sheet is True
    assert ws["B2"].font.bold is True
    assert ws["B2"].number_format == "#,##0"
    assert ws["B3"].font.italic is True


def test_to_excel_one_liner_and_multi_sheet(tmp_path: Path) -> None:
    df1 = pd.DataFrame({"Sales": [100, 200, 300]}, index=["Jan", "Feb", "Mar"])
    df2 = pd.DataFrame({"Cost": [60, 110, 170]}, index=["Jan", "Feb", "Mar"])

    # One-liner direct file path export
    out_file = tmp_path / "one_liner.xlsx"
    ret = to_excel(out_file, df1, theme="forest", chart_type="column")
    assert ret == out_file

    wb1 = openpyxl.load_workbook(out_file)
    assert wb1.sheetnames == ["Sheet1"]
    assert wb1["Sheet1"]["B2"].value == 100
    assert len(wb1["Sheet1"]._charts) == 1

    # One-liner BytesIO multi-sheet export
    buf = io.BytesIO()
    to_excel(
        buf,
        {"Sales": df1, "Costs": df2},
        multi_sheet=True,
        theme="slate",
        kwargs_chart={"data_labels": True},
    )
    wb2 = _load_wb(buf)
    assert wb2.sheetnames == ["Sales", "Costs"]
    assert len(wb2["Sales"]._charts) == 1
    assert len(wb2["Costs"]._charts) == 1

    with pytest.raises(TypeError, match="multi_sheet=True"):
        to_excel(io.BytesIO(), df1, multi_sheet=True)
