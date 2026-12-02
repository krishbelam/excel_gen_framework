from datetime import datetime
from openpyxl import Workbook


class ExcelReport:
    def __init__(self, config):
        self.config = config

    def generate(self, data):
        workbook = Workbook()

        # Remove the default sheet.
        default_sheet = workbook.active
        workbook.remove(default_sheet)

        for sheet_config in self.config.sheets:
            from .sheet import ExcelSheet

            rows = data.get(sheet_config.name, [])
            ExcelSheet(workbook, sheet_config).render(rows)

        self._set_metadata(workbook)
        return workbook

    def _set_metadata(self, workbook):
        workbook.properties.title = self.config.title
        workbook.properties.creator = self.config.creator or "Excel Framework"
        workbook.properties.description = (
            self.config.description
            or f"Generated on {datetime.now().isoformat(timespec='seconds')}"
        )
