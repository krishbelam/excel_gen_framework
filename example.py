from datetime import datetime

from excel_framework import (
    ColumnConfig,
    ConditionalRule,
    ExcelReport,
    HorizontalAlignment,
    ReportConfig,
    SheetConfig,
)

LEFT = HorizontalAlignment.LEFT.value
CENTER = HorizontalAlignment.CENTER.value
RIGHT = HorizontalAlignment.RIGHT.value

customers_sheet = SheetConfig(
    name="Customers",
    columns=[
        ColumnConfig(header="Customer ID", key="customer_id", alignment=CENTER),
        ColumnConfig(header="Name", key="name", width=28, alignment=LEFT),
        ColumnConfig(header="Email", key="email", width=32, alignment=LEFT),
        ColumnConfig(header="Country", key="country", alignment=CENTER),
        ColumnConfig(
            header="Joined On",
            key="joined_on",
            alignment=CENTER,
            number_format="yyyy-mm-dd",
        ),
    ],
    tab_color="2F8C91",
)

orders_sheet = SheetConfig(
    name="Orders",
    columns=[
        ColumnConfig(header="Order ID", key="order_id", alignment=CENTER),
        ColumnConfig(header="Customer ID", key="customer_id", alignment=CENTER),
        ColumnConfig(header="Status", key="status", width=15, alignment=CENTER),
        ColumnConfig(
            header="Total",
            key="total",
            alignment=RIGHT,
            number_format="#,##0.00",
        ),
        ColumnConfig(
            header="Discount",
            key="discount",
            alignment=RIGHT,
            number_format="0.0%",
        ),
        ColumnConfig(
            header="Ordered On",
            key="ordered_on",
            alignment=CENTER,
            number_format="yyyy-mm-dd hh:mm",
        ),
    ],
    landscape=True,
    show_gridlines=False,
    zoom_scale=90,
    print_title_rows="1:1",
    conditional_rules=[
        # ConditionalRule.column expects the data key, not the header.
        ConditionalRule(column="total", operator="greaterThan", value=1000),
        ConditionalRule(
            column="status",
            operator="contains",
            value="CANCELLED",
            fill_color="FFEB9C",
            font_color="9C5700",
        ),
    ],
)

payments_sheet = SheetConfig(
    name="Payments",
    columns=[
        ColumnConfig(header="Payment ID", key="payment_id", alignment=CENTER),
        ColumnConfig(header="Order ID", key="order_id", alignment=CENTER),
        ColumnConfig(header="Method", key="method", width=18, alignment=CENTER),
        ColumnConfig(header="Status", key="status", width=15, alignment=CENTER),
        ColumnConfig(
            header="Amount",
            key="amount",
            alignment=RIGHT,
            number_format="#,##0.00",
        ),
        ColumnConfig(
            header="Paid On",
            key="paid_on",
            alignment=CENTER,
            number_format="yyyy-mm-dd hh:mm",
        ),
    ],
    landscape=True,
    show_gridlines=False,
    print_title_rows="1:1",
    conditional_rules=[
        ConditionalRule(column="status", operator="contains", value="FAILED"),
    ],
)

config = ReportConfig(
    title="Sales Report",
    creator="Excel Framework Example",
    description="Sample customers, orders and payments report",
    sheets=[customers_sheet, orders_sheet, payments_sheet],
)

data = {
    "Customers": [
        {
            "customer_id": "C-1001",
            "name": "Asha Verma",
            "email": "asha.verma@example.com",
            "country": "IN",
            "joined_on": datetime(2025, 3, 14),
        },
        {
            "customer_id": "C-1002",
            "name": "Liam Carter",
            "email": "liam.carter@example.com",
            "country": "US",
            "joined_on": datetime(2025, 7, 2),
        },
        {
            "customer_id": "C-1003",
            "name": "Mei Tanaka",
            "email": "mei.tanaka@example.com",
            "country": "JP",
            "joined_on": datetime(2026, 1, 20),
        },
    ],
    "Orders": [
        {
            "order_id": "ORD-5001",
            "customer_id": "C-1001",
            "status": "DELIVERED",
            "total": 1249.50,
            "discount": 0.10,
            "ordered_on": datetime(2026, 8, 30, 10, 15),
        },
        {
            "order_id": "ORD-5002",
            "customer_id": "C-1002",
            "status": "SHIPPED",
            "total": 89.99,
            "discount": 0.0,
            "ordered_on": datetime(2026, 9, 5, 14, 40),
        },
        {
            "order_id": "ORD-5003",
            "customer_id": "C-1003",
            "status": "CANCELLED",
            "total": 310.00,
            "discount": 0.05,
            "ordered_on": datetime(2026, 9, 7, 9, 5),
        },
    ],
    "Payments": [
        {
            "payment_id": "PAY-9001",
            "order_id": "ORD-5001",
            "method": "Credit Card",
            "status": "SUCCESS",
            "amount": 1124.55,
            "paid_on": datetime(2026, 8, 30, 10, 17),
        },
        {
            "payment_id": "PAY-9002",
            "order_id": "ORD-5002",
            "method": "UPI",
            "status": "FAILED",
            "amount": 89.99,
            "paid_on": datetime(2026, 9, 5, 14, 42),
        },
        {
            "payment_id": "PAY-9003",
            "order_id": "ORD-5002",
            "method": "Credit Card",
            "status": "SUCCESS",
            "amount": 89.99,
            "paid_on": datetime(2026, 9, 5, 14, 45),
        },
    ],
}

report = ExcelReport(config)
workbook = report.generate(data)
workbook.save("sales_report.xlsx")

print("Generated: sales_report.xlsx")