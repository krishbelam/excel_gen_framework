from datetime import datetime

from openpyxl import load_workbook

from excel_framework import ExcelReport, ReportConfig, SheetConfig, ColumnConfig


def test_report_generation(tmp_path):
    config = ReportConfig(
        title="Test Report",
        sheets=[
            SheetConfig(
                name="Assets",
                columns=[
                    ColumnConfig(header="Name", key="name"),
                    ColumnConfig(header="Status", key="status"),
                ],
            )
        ],
    )

    data = {
        "Assets": [
            {"name": "server-01", "status": "COMPLETED"},
        ]
    }

    path = tmp_path / "test.xlsx"
    ExcelReport(config).generate(data).save(path)

    wb = load_workbook(path)
    ws = wb["Assets"]

    assert ws["A1"].value == "Name"
    assert ws["B1"].value == "Status"
    assert ws["A2"].value == "server-01"
    assert ws.freeze_panes == "A2"
    assert ws.auto_filter.ref == "A1:B2"
    assert len(ws.tables) == 1
import pathlib
report_generation(pathlib.Path(__file__).parent.resolve())