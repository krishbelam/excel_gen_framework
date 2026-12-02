from openpyxl.utils import get_column_letter


def calculate_column_width(ws, column_index, min_width=10, max_width=50):
    letter = get_column_letter(column_index)
    max_length = 0

    for cell in ws[letter]:
        if cell.value is not None:
            max_length = max(max_length, len(str(cell.value)))

    return min(max(max_length + 2, min_width), max_width)


def apply_column_widths(ws, columns):
    for index, column in enumerate(columns, 1):
        if column.width is not None:
            ws.column_dimensions[get_column_letter(index)].width = column.width
        else:
            width = calculate_column_width(
                ws,
                index,
                column.min_width,
                column.max_width,
            )
            ws.column_dimensions[get_column_letter(index)].width = width

        ws.column_dimensions[get_column_letter(index)].hidden = column.hidden


def configure_printing(ws, config):
    ws.sheet_view.showGridLines = config.show_gridlines

    if config.zoom_scale:
        ws.sheet_view.zoomScale = config.zoom_scale

    if config.freeze_panes:
        ws.freeze_panes = config.freeze_panes

    if config.landscape:
        ws.page_setup.orientation = "landscape"
    else:
        ws.page_setup.orientation = "portrait"

    if config.fit_to_width:
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True

    if config.print_title_rows:
        ws.print_title_rows = config.print_title_rows
