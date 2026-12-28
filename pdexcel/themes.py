"""Built-in visual themes for consistent workbook styling."""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import Any


@dataclass(frozen=True)
class Theme:
    """Cohesive visual theme applied across titles, KPIs, tables, and charts."""

    name: str
    font_name: str = "Calibri"
    font_size: int = 11
    palette: str = "default"
    tbl_style: str = "Table Style Medium 6"
    gridline_color: str = "#D9D9D9"
    hide_gridlines: bool = False
    title_format: dict[str, Any] = field(default_factory=dict)
    subtitle_format: dict[str, Any] = field(default_factory=dict)
    text_format: dict[str, Any] = field(default_factory=dict)
    header_format: dict[str, Any] = field(default_factory=dict)
    cell_format: dict[str, Any] = field(default_factory=dict)
    index_format: dict[str, Any] = field(default_factory=dict)
    table_title_format: dict[str, Any] = field(default_factory=dict)
    kpi_label_format: dict[str, Any] = field(default_factory=dict)
    kpi_value_format: dict[str, Any] = field(default_factory=dict)
    kpi_delta_pos_format: dict[str, Any] = field(default_factory=dict)
    kpi_delta_neg_format: dict[str, Any] = field(default_factory=dict)


def _make_theme(
    *,
    name: str,
    primary: str,
    accent_bg: str,
    border_color: str,
    palette: str,
    tbl_style: str,
    font_name: str = "Calibri",
    hide_gridlines: bool = True,
) -> Theme:
    return Theme(
        name=name,
        font_name=font_name,
        font_size=11,
        palette=palette,
        tbl_style=tbl_style,
        gridline_color="#E5E7EB",
        hide_gridlines=hide_gridlines,
        title_format={
            "font_name": font_name,
            "font_size": 16,
            "bold": True,
            "font_color": "#FFFFFF",
            "bg_color": primary,
            "align": "left",
            "valign": "vcenter",
            "indent": 1,
        },
        subtitle_format={
            "font_name": font_name,
            "font_size": 10,
            "italic": True,
            "font_color": "#4B5563",
            "bg_color": accent_bg,
            "align": "left",
            "valign": "vcenter",
            "indent": 1,
        },
        text_format={
            "font_name": font_name,
            "font_size": 10,
            "font_color": "#374151",
            "bg_color": accent_bg,
            "border": 1,
            "border_color": border_color,
            "align": "left",
            "valign": "top",
            "text_wrap": True,
        },
        header_format={
            "font_name": font_name,
            "font_size": 11,
            "bold": True,
            "font_color": "#FFFFFF",
            "bg_color": primary,
            "align": "center",
            "valign": "vcenter",
            "text_wrap": True,
        },
        cell_format={
            "font_name": font_name,
            "font_size": 10,
            "valign": "vcenter",
        },
        index_format={
            "font_name": font_name,
            "font_size": 10,
            "bold": True,
            "valign": "vcenter",
        },
        table_title_format={
            "font_name": font_name,
            "font_size": 12,
            "bold": True,
            "font_color": primary,
            "bg_color": accent_bg,
            "align": "center",
            "valign": "vcenter",
            "bottom": 2,
            "bottom_color": primary,
        },
        kpi_label_format={
            "font_name": font_name,
            "font_size": 9,
            "bold": True,
            "font_color": "#6B7280",
            "bg_color": accent_bg,
            "align": "center",
            "valign": "vcenter",
            "top": 2,
            "top_color": primary,
            "left": 1,
            "right": 1,
            "left_color": border_color,
            "right_color": border_color,
        },
        kpi_value_format={
            "font_name": font_name,
            "font_size": 16,
            "bold": True,
            "font_color": "#111827",
            "bg_color": "#FFFFFF",
            "align": "center",
            "valign": "vcenter",
            "left": 1,
            "right": 1,
            "bottom": 1,
            "left_color": border_color,
            "right_color": border_color,
            "bottom_color": border_color,
        },
        kpi_delta_pos_format={
            "font_name": font_name,
            "font_size": 9,
            "bold": True,
            "font_color": "#047857",
            "bg_color": "#ECFDF5",
            "align": "center",
            "valign": "vcenter",
            "left": 1,
            "right": 1,
            "bottom": 1,
            "left_color": border_color,
            "right_color": border_color,
            "bottom_color": border_color,
        },
        kpi_delta_neg_format={
            "font_name": font_name,
            "font_size": 9,
            "bold": True,
            "font_color": "#B91C1C",
            "bg_color": "#FEF2F2",
            "align": "center",
            "valign": "vcenter",
            "left": 1,
            "right": 1,
            "bottom": 1,
            "left_color": border_color,
            "right_color": border_color,
            "bottom_color": border_color,
        },
    )


BUILTIN_THEMES: dict[str, Theme] = {
    "modern_blue": _make_theme(
        name="modern_blue",
        primary="#1E40AF",
        accent_bg="#EFF6FF",
        border_color="#BFDBFE",
        palette="tableau",
        tbl_style="Table Style Medium 2",
    ),
    "slate": _make_theme(
        name="slate",
        primary="#334155",
        accent_bg="#F8FAFC",
        border_color="#CBD5E1",
        palette="okabe_ito",
        tbl_style="Table Style Medium 1",
    ),
    "forest": _make_theme(
        name="forest",
        primary="#166534",
        accent_bg="#F0FDF4",
        border_color="#BBF7D0",
        palette="dark",
        tbl_style="Table Style Medium 7",
    ),
    "warm": _make_theme(
        name="warm",
        primary="#9A3412",
        accent_bg="#FFF7ED",
        border_color="#FED7AA",
        palette="vivid",
        tbl_style="Table Style Medium 3",
    ),
}


def resolve_theme(theme: str | Theme | None) -> Theme | None:
    """Resolve a theme name or :class:`Theme` instance (``None`` disables theming)."""
    if theme is None:
        return None
    if isinstance(theme, Theme):
        return theme
    if isinstance(theme, str):
        key = theme.lower()
        if key in BUILTIN_THEMES:
            return BUILTIN_THEMES[key]
        raise ValueError(
            f"Unknown theme {theme!r}. Available built-in themes: "
            f"{', '.join(sorted(BUILTIN_THEMES))}."
        )
    raise TypeError(f"theme must be None, a theme name (str), or Theme, got {type(theme).__name__}")
