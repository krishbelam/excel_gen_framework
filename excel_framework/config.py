from dataclasses import dataclass, field
from enum import Enum
from typing import Any, Optional


class HorizontalAlignment(str, Enum):
    LEFT = "left"
    CENTER = "center"
    RIGHT = "right"


class VerticalAlignment(str, Enum):
    TOP = "top"
    CENTER = "center"
    BOTTOM = "bottom"


@dataclass
class HeaderStyle:
    background_color: str = "2F8C91"
    font_color: str = "FFFFFF"
    font_name: str = "Calibri"
    font_size: int = 11
    bold: bool = True
    horizontal_alignment: str = HorizontalAlignment.CENTER.value
    vertical_alignment: str = VerticalAlignment.CENTER.value
    wrap_text: bool = True


@dataclass
class CellStyle:
    font_name: str = "Calibri"
    font_size: int = 11
    font_color: str = "000000"
    horizontal_alignment: str = HorizontalAlignment.LEFT.value
    vertical_alignment: str = VerticalAlignment.CENTER.value
    wrap_text: bool = False
    background_color: Optional[str] = None


@dataclass
class ColumnConfig:
    header: str
    key: str
    width: Optional[int] = None
    min_width: int = 10
    max_width: int = 50
    alignment: str = HorizontalAlignment.LEFT.value
    vertical_alignment: str = VerticalAlignment.CENTER.value
    number_format: Optional[str] = None
    wrap_text: bool = False
    hidden: bool = False


@dataclass
class ConditionalRule:
    column: str
    operator: str
    value: Any
    fill_color: str = "FFC7CE"
    font_color: str = "9C0006"


@dataclass
class SheetConfig:
    name: str
    columns: list[ColumnConfig] = field(default_factory=list)
    freeze_panes: Optional[str] = "A2"
    auto_filter: bool = True
    auto_width: bool = True
    show_gridlines: bool = True
    header_style: HeaderStyle = field(default_factory=HeaderStyle)
    default_cell_style: CellStyle = field(default_factory=CellStyle)
    conditional_rules: list[ConditionalRule] = field(default_factory=list)
    tab_color: Optional[str] = None
    zoom_scale: Optional[int] = None
    print_title_rows: Optional[str] = None
    landscape: bool = False
    fit_to_width: bool = True


@dataclass
class ReportConfig:
    title: str
    sheets: list[SheetConfig]
    creator: Optional[str] = None
    description: Optional[str] = None
