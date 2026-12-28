# pdexcel

The library makes it easy to export pandas `DataFrame` and `Series` objects as formatted Excel tables, charts, and multi-block executive reports with automatic collision-free layout.

方便、简洁地将 Pandas 的 `DataFrame` / `Series` 输出为带样式的 Excel 表格、图表及完整业务报表，支持自动防重叠排版、内置主题、标题/KPI/注释/图片块、多级表头、列级数字格式、条件格式与组合图。

## Installation 安装

```bash
pip install git+https://github.com/UncleJiong/pdexcel.git
```

如需使用 `matplotlib` 色板（可选依赖）：

```bash
pip install "pdexcel[matplotlib] @ git+https://github.com/UncleJiong/pdexcel.git"
```

## Examples 使用示例

### 1. 一行导出（`to_excel`）

```python
import pandas as pd
from pdexcel import to_excel

df_sales = pd.DataFrame({"Sales": [120, 150, 190]}, index=["Q1", "Q2", "Q3"])
df_cost = pd.DataFrame({"Cost": [80, 95, 110]}, index=["Q1", "Q2", "Q3"])

# 单表直接导出文件（自动关闭）
to_excel("sales.xlsx", df_sales, chart_type="column", theme="modern_blue")

# 多 Sheet 一步导出
to_excel(
    "report.xlsx",
    {"Sales": df_sales, "Cost": df_cost},
    multi_sheet=True,
    theme="slate",
    kwargs_chart={"data_labels": True},
)
```

### 2. 面向对象 API（多表、多图、组合图）

```python
import numpy as np
import pandas as pd
from pdexcel import ExcelWriter

dfa = pd.DataFrame(np.random.rand(14, 2), columns=list("AB"))
dfb = pd.DataFrame(np.random.rand(10, 4), columns=list("ABCD"))

with ExcelWriter("demo2.xlsx") as writer:
    sheet1 = writer.add_sheet(sheetname="Sheet1")
    table11 = sheet1.add_table(dfa, table_name="Table_1")
    table12 = sheet1.add_table(dfb, dicformat={"num_format": "0.00%"}, width=8)
    table11.add_chart()
    table12.add_chart(chart_name="Column Chart", chart_type="column", data_labels=True)
    table12.add_chart(chart_col=["A", "C"], y_scale=2)

    sheet2 = writer.add_sheet()
    table2 = sheet2.add_table(dfa, tbl_style="Table Style Light 11")
    table2.add_chart(chart_style=37)
```

### 3. 完整报表（主题、标题、KPI 卡片、条件格式、组合图、打印交付）

```python
import io
import pandas as pd
from pdexcel import ExcelWriter

df = pd.DataFrame(
    {
        "Revenue": [12000, 15400, 18900, 22100],
        "Margin": [0.18, 0.21, 0.24, 0.27],
    },
    index=pd.Index(["Q1", "Q2", "Q3", "Q4"], name="Quarter"),
)

buf = io.BytesIO()
with ExcelWriter(buf, theme="modern_blue") as writer:
    sheet = writer.add_sheet("Report").page_setup(landscape=True, fit_to_width=1)
    sheet.add_title("FY2026 Financial Dashboard", subtitle="Generated automatically by pdexcel")
    sheet.add_kpi(
        [
            {"label": "Total Revenue", "value": 68400, "num_format": "$#,##0", "delta": "+18.4%"},
            {"label": "Avg Margin", "value": 0.225, "num_format": "0.0%", "delta": "+2.1%"},
        ]
    )

    tbl = (
        sheet.add_table(
            df,
            table_name="Quarterly Summary",
            col_formats={
                "Revenue": {"num_format": "$#,##0"},
                "Margin": {"num_format": "0.0%"},
            },
            total_func={
                "Quarter": {"total_string": "Total"},
                "Revenue": {"total_function": "sum"},
                "Margin": {"total_function": "average"},
            },
        )
        .add_data_bar(columns="Margin")
        .highlight_max(columns="Revenue")
    )

    bar = tbl.add_chart(
        chart_name="Revenue & Margin",
        chart_col="Revenue",
        chart_type="column",
        y_axis_name="Revenue ($)",
        data_labels=True,
    )
    line = tbl.add_chart(
        chart_col="Margin",
        chart_type="line",
        y2_axis=True,
        insert=False,
        colormap=["#E15759"],
    )
    bar.combine(line).set_y2_axis(name="Margin (%)")
    sheet.add_text("Notes: Revenue reported in USD; Margin represents operating margin.")
```

## Compatibility 依赖兼容性

- **Python**: 3.9+（已在 3.9 / 3.10 / 3.12 实测）
- **pandas**: 1.5.x / 2.x / 3.x
- **xlsxwriter**: 3.0.x / 3.1.x / 3.2.x / 3.3.x+
- **matplotlib**: 可选依赖（未安装时完全可用；安装后兼容 3.6–3.11+）
