from openpyxl.worksheet.table import Table, TableStyleInfo

from .renderers import (
    ConditionalFormattingRenderer,
    DataRenderer,
    HeaderRenderer,
)
from .utils import apply_column_widths, configure_printing


class ExcelSheet:
    def __init__(self, workbook, config):
        self.config = config
        self.ws = workbook.create_sheet(config.name)

    def render(self, rows):
        columns = self.config.columns

        HeaderRenderer().render(
            self.ws,
            columns,
            self.config.header_style,
        )

        DataRenderer().render(
            self.ws,
            rows,
            columns,
            self.config.default_cell_style,
        )

        last_row = len(rows) + 1
        last_col = len(columns)

        if self.config.auto_filter and last_col:
            self.ws.auto_filter.ref = (
                f"A1:{self.ws.cell(row=1, column=last_col).column_letter}{last_row}"
            )

        ConditionalFormattingRenderer().render(
            self.ws,
            self.config.conditional_rules,
            columns,
            last_row,
        )

        if self.config.auto_width:
            apply_column_widths(self.ws, columns)

        configure_printing(self.ws, self.config)

        if self.config.tab_color:
            self.ws.sheet_properties.tabColor = self.config.tab_color

        self._add_table(last_row, last_col)

    def _add_table(self, last_row, last_col):
        if last_row < 2 or last_col == 0:
            return

        ref = f"A1:{self.ws.cell(row=last_row, column=last_col).coordinate}"
        table_name = "Table_" + "".join(
            c if c.isalnum() else "_" for c in self.config.name
        )

        table = Table(displayName=table_name[:255], ref=ref)
        style = TableStyleInfo(
            name="TableStyleMedium2",
            showFirstColumn=False,
            showLastColumn=False,
            showRowStripes=True,
            showColumnStripes=False,
        )
        table.tableStyleInfo = style
        self.ws.add_table(table)
