# Excel Report Framework

Reusable Excel report-generation framework built with Python and openpyxl.

## Features

- Multiple worksheets
- Configurable headers
- Header background/font styling
- Horizontal and vertical alignment
- Auto filters
- Freeze panes
- Auto column width
- Fixed column width
- Hidden columns
- Number/date/percentage formatting
- Conditional formatting
- Excel Tables with filters and row stripes
- Gridline control
- Print orientation
- Fit-to-page
- Repeating print header rows
- Sheet zoom
- Workbook metadata
- Enum-based alignment configuration

## Install

```bash
pip install -r requirements.txt
```

## Run example

```bash
python example.py
```

This creates:

```text
discovery_report.xlsx
```

## Basic usage

```python
from excel_framework import (
    ExcelReport,
    ReportConfig,
    SheetConfig,
    ColumnConfig,
)

config = ReportConfig(
    title="My Report",
    sheets=[
        SheetConfig(
            name="Assets",
            columns=[
                ColumnConfig(
                    header="Name",
                    key="name",
                    width=30,
                    alignment="left",
                ),
                ColumnConfig(
                    header="Status",
                    key="status",
                    alignment="center",
                ),
            ],
        )
    ],
)

data = {
    "Assets": [
        {"name": "server-01", "status": "COMPLETED"},
        {"name": "server-02", "status": "FAILED"},
    ]
}

workbook = ExcelReport(config).generate(data)
workbook.save("report.xlsx")
```

## Architecture

```text
Application
    |
    v
ExcelReport
    |
    +-- ExcelSheet
    |     +-- HeaderRenderer
    |     +-- DataRenderer
    |     +-- ConditionalFormattingRenderer
    |
    +-- Configuration
    |     +-- ReportConfig
    |     +-- SheetConfig
    |     +-- ColumnConfig
    |     +-- StyleConfig
    |
    +-- Utilities
          +-- Width calculation
          +-- Print configuration
```

The application layer should deal with report configuration and data. openpyxl-specific implementation remains inside the framework.
