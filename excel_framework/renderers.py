from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side


class HeaderRenderer:
    def render(self, ws, columns, style):
        thin = Side(style="thin", color="D9E1E8")
        border = Border(bottom=thin)

        for col_idx, column in enumerate(columns, 1):
            cell = ws.cell(row=1, column=col_idx, value=column.header)
            cell.font = Font(
                name=style.font_name,
                size=style.font_size,
                bold=style.bold,
                color=style.font_color,
            )
            cell.fill = PatternFill("solid", fgColor=style.background_color)
            cell.alignment = Alignment(
                horizontal=style.horizontal_alignment,
                vertical=style.vertical_alignment,
                wrap_text=style.wrap_text,
            )
            cell.border = border


class DataRenderer:
    def render(self, ws, rows, columns, default_style):
        for row_idx, row_data in enumerate(rows, 2):
            for col_idx, column in enumerate(columns, 1):
                value = row_data.get(column.key) if hasattr(row_data, "get") else None
                cell = ws.cell(row=row_idx, column=col_idx, value=value)

                cell.font = Font(
                    name=default_style.font_name,
                    size=default_style.font_size,
                    color=default_style.font_color,
                )

                fill_color = default_style.background_color
                if fill_color:
                    cell.fill = PatternFill("solid", fgColor=fill_color)

                cell.alignment = Alignment(
                    horizontal=column.alignment,
                    vertical=column.vertical_alignment,
                    wrap_text=column.wrap_text or default_style.wrap_text,
                )

                if column.number_format:
                    cell.number_format = column.number_format


class ConditionalFormattingRenderer:
    def render(self, ws, rules, columns, last_row):
        if last_row < 2:
            return

        column_map = {column.key: idx for idx, column in enumerate(columns, 1)}

        for rule in rules:
            col_idx = column_map.get(rule.column)
            if not col_idx:
                continue

            letter = ws.cell(row=1, column=col_idx).column_letter
            cell_range = f"{letter}2:{letter}{last_row}"

            fill = PatternFill("solid", fgColor=rule.fill_color)
            font = Font(color=rule.font_color)

            operator_map = {
                "equal": "equal",
                "notEqual": "notEqual",
                "lessThan": "lessThan",
                "lessThanOrEqual": "lessThanOrEqual",
                "greaterThan": "greaterThan",
                "greaterThanOrEqual": "greaterThanOrEqual",
            }

            operator = operator_map.get(rule.operator)
            if operator:
                ws.conditional_formatting.add(
                    cell_range,
                    CellIsRule(
                        operator=operator,
                        formula=[str(rule.value)],
                        fill=fill,
                        font=font,
                    ),
                )
            elif rule.operator == "contains":
                formula = f'ISNUMBER(SEARCH("{rule.value}",{letter}2))'
                ws.conditional_formatting.add(
                    cell_range,
                    FormulaRule(formula=[formula], fill=fill, font=font),
                )
