"""Generate realistic sample Excel files used as fixtures for the parser.

Run:  python generate_samples.py
Produces 01_inventory.xlsx, 02_sales.xlsx, 03_messy_realworld.xlsx
next to this script.
"""
from datetime import date
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation


def sample1(path: Path) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Suppliers"
    ws.append(["supplier_id", "supplier_name", "country", "contact_email"])
    ws.append([1, "Acme Industrial", "USA", "sales@acme.example"])
    ws.append([2, "Nordwind Traders", "Germany", "hello@nordwind.example"])
    ws.append([3, "Pacific Parts", "Japan", "orders@pacific.example"])
    ws.append([4, "Sahara Supplies", "Morocco", "hi@sahara.example"])

    ws2 = wb.create_sheet("Products")
    ws2.append(["product_id", "product_name", "category", "supplier_id",
                "unit_price", "quantity_in_stock", "reorder_level",
                "stock_value", "stock_status", "is_active"])
    rows = [
        (101, "Wireless Mouse", "Electronics", 1, 24.99, 140, 20, True),
        (102, "Desk Lamp", "Office", 2, 39.50, 12, 15, True),
        (103, "Cordless Drill", "Tools", 1, 89.00, 45, 10, True),
        (104, "Standing Desk", "Furniture", 3, 349.00, 6, 5, True),
        (105, "USB-C Hub", "Electronics", 4, 49.99, 0, 25, False),
        (106, "Notebook A5", "Office", 2, 6.25, 500, 100, True),
    ]
    for r in rows:
        ws2.append(list(r[:7]) + [None, None, r[7]])
    for row in range(2, 8):
        ws2.cell(row=row, column=8, value=f"=E{row}*F{row}")
        ws2.cell(row=row, column=9, value=f'=IF(F{row}<=G{row},"Low Stock","OK")')

    # Named range + dropdown validation for category
    cats = wb.create_sheet("Lists")
    cats["A1"] = "Electronics"
    cats["A2"] = "Office"
    cats["A3"] = "Tools"
    cats["A4"] = "Furniture"
    wb.defined_names["Categories"] = DefinedName(
        name="Categories", attr_text="Lists!$A$1:$A$4")
    dv = DataValidation(type="list", formula1="Categories", allow_blank=True)
    dv.prompt = "Pick a category"
    ws2.add_data_validation(dv)
    dv.add("C2:C200")

    chart = BarChart()
    chart.title = "Stock by product"
    data = Reference(ws2, min_col=6, min_row=1, max_row=7)
    chart.add_data(data, titles_from_data=True)
    ws2.add_chart(chart, "A10")
    wb.save(path)


def sample2(path: Path) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Customers"
    ws.append(["customer_id", "customer_name", "city", "customer_type", "email"])
    ws.append(["C001", "Contoso Retail", "Austin", "VIP", "buy@contoso.example"])
    ws.append(["C002", "Fabrikam Labs", "Seattle", "Customer", "hi@fabrikam.example"])
    ws.append(["C003", "Northwind Health", "Chicago", "Customer", "ops@northwind.example"])
    ws.append(["C004", "Wingtip Toys", "Denver", "Prospect", "sales@wingtip.example"])
    dv = DataValidation(type="list", formula1='"Prospect,Customer,VIP"', allow_blank=True)
    ws.add_data_validation(dv)
    dv.add("D2:D200")

    ws2 = wb.create_sheet("Orders")
    ws2.append(["order_id", "order_date", "customer_id", "product_name",
                "quantity", "unit_price", "customer_name", "line_total",
                "tax", "grand_total", "status"])
    orders = [
        ("O1001", date(2026, 1, 5), "C001", "Wireless Mouse", 10, 24.99, "Paid"),
        ("O1002", date(2026, 1, 18), "C002", "Standing Desk", 2, 349.00, "Shipped"),
        ("O1003", date(2026, 2, 2), "C001", "USB-C Hub", 25, 49.99, "Paid"),
        ("O1004", date(2026, 2, 11), "C003", "Desk Lamp", 8, 39.50, "Pending"),
        ("O1005", date(2026, 3, 3), "C004", "Cordless Drill", 4, 89.00, "Paid"),
    ]
    for r in orders:
        ws2.append(list(r[:6]) + [None, None, None, None, r[6]])
    for row in range(2, 7):
        ws2.cell(row=row, column=7,
                 value=f"=VLOOKUP(C{row},Customers!$A:$B,2,FALSE)")
        ws2.cell(row=row, column=8, value=f"=E{row}*F{row}")
        ws2.cell(row=row, column=9, value=f"=ROUND(H{row}*0.1,2)")
        ws2.cell(row=row, column=10, value=f"=H{row}+I{row}")
    dv2 = DataValidation(type="list", formula1='"Pending,Paid,Shipped,Cancelled"')
    ws2.add_data_validation(dv2)
    dv2.add("K2:K200")
    # Totals row (parser should exclude it from data)
    ws2.append(["TOTAL", None, None, None, None, None, None, "=SUM(H2:H6)", "=SUM(I2:I6)", "=SUM(J2:J6)", None])

    # PivotCache-style summary sheet
    ws3 = wb.create_sheet("SummaryByCity")
    ws3.append(["city", "orders", "revenue"])
    ws3.append(["Austin", 2, 1649.65])
    ws3.append(["Seattle", 1, 767.80])
    ws3.append(["Chicago", 1, 347.60])
    ws3.append(["Denver", 1, 390.40])
    wb.save(path)


def sample3(path: Path) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Employees"
    ws.merge_cells("A1:G1")
    ws["A1"] = "ACME Corp — Employee Register 2026"
    ws["A2"] = "Confidential — generated 2026-12-01"
    ws.append([])  # row 3 blank-ish separator? keep header at row 4
    # Row 4 headers (with a duplicate and a blank header on purpose)
    ws.append(["Emp ID", "Full Name", "Department", "Department",
               "Salary", "Join Date", "Active"])
    ws.append(["E01", "Ada Lim", "Engineering", "Engineering", "145000", "2023-03-15", True])
    ws.append(["E02", "Bruno Reis", "Sales", "Sales", 92000, "2022-07-01", True])
    ws.append([None, None, None, None, None, None, None])  # blank row in data
    ws.append(["E03", "Chen Wei", "Engineering", "Engineering", 138500, "2024-01-15", True])
    ws.append(["E04", "Dana Ortiz", "HR", "HR", 81000, "2021-11-30", False])
    ws.append(["E05", "Eli Novak", "Sales", "Sales", 88000, "2025-05-20", True])
    # totals row
    ws.append(["", "TOTAL", None, None, "=SUM(E5:E10)", None, None])

    ws2 = wb.create_sheet("Projects")
    ws2.append(["project_id", "project_name", "lead_emp_id", "budget", "status"])
    ws2.append(["P1", "Website Redesign", "E01", 45000, "Active"])
    ws2.append(["P2", "ERP Migration", "E03", 180000, "Planning"])
    ws2.append(["P3", "Q1 Marketing", "E02", 12000, "Done"])
    dv = DataValidation(type="list", formula1='"Planning,Active,Done,On Hold"')
    ws2.add_data_validation(dv)
    dv.add("E2:E100")
    wb.save(path)


if __name__ == "__main__":
    out = Path(__file__).parent
    sample1(out / "01_inventory.xlsx")
    sample2(out / "02_sales.xlsx")
    sample3(out / "03_messy_realworld.xlsx")
    print("Wrote:", [p.name for p in sorted(out.glob("*.xlsx"))])
