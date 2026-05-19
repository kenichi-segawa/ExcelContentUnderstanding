"""
Generate sample Excel files (small, medium, large) for testing
Azure AI Content Understanding table extraction.
"""

import random
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ── Shared helpers ──────────────────────────────────────────────────────────

HEADER_FILL  = PatternFill("solid", fgColor="4472C4")
ALT_FILL     = PatternFill("solid", fgColor="D9E1F2")
HEADER_FONT  = Font(bold=True, color="FFFFFF")
BORDER_SIDE  = Side(style="thin")
THIN_BORDER  = Border(left=BORDER_SIDE, right=BORDER_SIDE,
                       top=BORDER_SIDE,  bottom=BORDER_SIDE)

DEPARTMENTS = ["Engineering", "Sales", "Marketing", "Finance", "HR", "Operations"]
STATUSES    = ["Active", "Pending", "Closed", "On Hold"]
REGIONS     = ["North", "South", "East", "West", "Central"]
PRODUCTS    = ["Widget A", "Widget B", "Gadget X", "Gadget Y", "Component Z"]


def style_header_row(ws, row, num_cols):
    for col in range(1, num_cols + 1):
        cell = ws.cell(row=row, column=col)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = THIN_BORDER


def style_data_rows(ws, start_row, end_row, num_cols):
    for r in range(start_row, end_row + 1):
        fill = ALT_FILL if r % 2 == 0 else PatternFill()
        for c in range(1, num_cols + 1):
            cell = ws.cell(row=r, column=c)
            cell.fill = fill
            cell.border = THIN_BORDER
            cell.alignment = Alignment(vertical="center")


def auto_width(ws):
    for col in ws.columns:
        max_len = max((len(str(c.value or "")) for c in col), default=10)
        ws.column_dimensions[get_column_letter(col[0].column)].width = min(max_len + 4, 40)


# ── SMALL sample ────────────────────────────────────────────────────────────
#  1 sheet · 1 simple table · 10 data rows · 5 columns

def create_small(path="sample_small.xlsx"):
    wb = Workbook()
    ws = wb.active
    ws.title = "Employee List"

    headers = ["Employee ID", "Full Name", "Department", "Salary (USD)", "Status"]
    for c, h in enumerate(headers, 1):
        ws.cell(row=1, column=c, value=h)
    style_header_row(ws, 1, len(headers))

    for i in range(1, 11):
        ws.append([
            f"EMP-{1000 + i}",
            f"Employee {i}",
            random.choice(DEPARTMENTS),
            random.randint(45_000, 120_000),
            random.choice(["Active", "Inactive"]),
        ])

    style_data_rows(ws, 2, 11, len(headers))
    auto_width(ws)
    ws.freeze_panes = "A2"

    wb.save(path)
    print(f"[✓] Created {path}  (1 sheet, 1 table, 10 rows)")


# ── MEDIUM sample ───────────────────────────────────────────────────────────
#  3 sheets · multiple tables per sheet · ~80 data rows total · merged cells

def _write_table(ws, start_row, title, headers, rows, sheet_title_row=True):
    """Write a titled, styled table block starting at start_row."""
    r = start_row

    if sheet_title_row:
        ws.cell(row=r, column=1, value=title).font = Font(bold=True, size=12)
        r += 1

    for c, h in enumerate(headers, 1):
        ws.cell(row=r, column=c, value=h)
    style_header_row(ws, r, len(headers))
    header_row = r
    r += 1

    for row_data in rows:
        for c, val in enumerate(row_data, 1):
            ws.cell(row=r, column=c, value=val)
        r += 1

    style_data_rows(ws, header_row + 1, r - 1, len(headers))
    return r + 1  # blank separator row


def create_medium(path="sample_medium.xlsx"):
    wb = Workbook()
    wb.remove(wb.active)

    # Sheet 1 – Sales Summary (two tables)
    ws1 = wb.create_sheet("Sales Summary")
    rows_q1 = [
        (f"Q1-{i:03d}", random.choice(PRODUCTS),
         random.choice(REGIONS), random.randint(1, 50),
         round(random.uniform(100, 5000), 2))
        for i in range(1, 26)
    ]
    next_r = _write_table(ws1, 1, "Q1 Sales Data",
                          ["Order ID", "Product", "Region", "Units", "Revenue ($)"],
                          rows_q1)
    rows_q2 = [
        (f"Q2-{i:03d}", random.choice(PRODUCTS),
         random.choice(REGIONS), random.randint(1, 50),
         round(random.uniform(100, 5000), 2))
        for i in range(1, 26)
    ]
    _write_table(ws1, next_r, "Q2 Sales Data",
                 ["Order ID", "Product", "Region", "Units", "Revenue ($)"],
                 rows_q2)
    auto_width(ws1)

    # Sheet 2 – HR Data (one table with merged header group)
    ws2 = wb.create_sheet("HR Data")
    ws2.cell(row=1, column=1, value="Employee Master Data").font = Font(bold=True, size=14)
    ws2.merge_cells("A1:G1")
    ws2["A1"].alignment = Alignment(horizontal="center")

    hr_headers = ["EMP ID", "Name", "Dept", "Manager", "Hire Date", "Salary", "Grade"]
    for c, h in enumerate(hr_headers, 1):
        ws2.cell(row=2, column=c, value=h)
    style_header_row(ws2, 2, len(hr_headers))

    import datetime
    base_date = datetime.date(2015, 1, 1)
    for i in range(1, 31):
        hire = base_date + datetime.timedelta(days=random.randint(0, 3000))
        ws2.append([
            f"EMP-{2000 + i}", f"Person {i}",
            random.choice(DEPARTMENTS), f"Manager {random.randint(1, 5)}",
            hire.strftime("%Y-%m-%d"),
            random.randint(50_000, 150_000),
            random.choice(["L1", "L2", "L3", "L4", "L5"]),
        ])
    style_data_rows(ws2, 3, 32, len(hr_headers))
    auto_width(ws2)
    ws2.freeze_panes = "A3"

    # Sheet 3 – Project Tracker (nested/grouped look)
    ws3 = wb.create_sheet("Project Tracker")
    proj_headers = ["Project ID", "Name", "Owner", "Status",
                    "Start Date", "End Date", "Budget ($)", "Spent ($)"]
    projects = [
        (f"PRJ-{i:03d}", f"Project {i}",
         f"Owner {random.randint(1, 8)}",
         random.choice(STATUSES),
         "2024-01-15", "2024-12-31",
         random.randint(50_000, 500_000),
         random.randint(10_000, 450_000))
        for i in range(1, 11)
    ]
    _write_table(ws3, 1, "Active Projects", proj_headers, projects)
    auto_width(ws3)

    wb.save(path)
    print(f"[✓] Created {path}  (3 sheets, multiple tables, ~80 rows)")


# ── LARGE sample ────────────────────────────────────────────────────────────
#  5 sheets · complex tables · formulas · merged cells · ~1 000 data rows

def create_large(path="sample_large.xlsx"):
    import datetime
    wb = Workbook()
    wb.remove(wb.active)

    # ── Sheet 1: Transactions (500 rows, 8 cols) ──
    ws1 = wb.create_sheet("Transactions")
    t_headers = ["Txn ID", "Date", "Customer ID", "Product",
                 "Region", "Units", "Unit Price ($)", "Total ($)"]
    for c, h in enumerate(t_headers, 1):
        ws1.cell(row=1, column=c, value=h)
    style_header_row(ws1, 1, len(t_headers))

    base = datetime.date(2023, 1, 1)
    for i in range(1, 501):
        units = random.randint(1, 100)
        price = round(random.uniform(10, 500), 2)
        date_val = (base + datetime.timedelta(days=random.randint(0, 364))).strftime("%Y-%m-%d")
        ws1.append([
            f"TXN-{i:05d}", date_val, f"CUST-{random.randint(1, 200):04d}",
            random.choice(PRODUCTS), random.choice(REGIONS),
            units, price, round(units * price, 2),
        ])
    style_data_rows(ws1, 2, 501, len(t_headers))
    auto_width(ws1)
    ws1.freeze_panes = "A2"

    # ── Sheet 2: Inventory (200 rows) ──
    ws2 = wb.create_sheet("Inventory")
    inv_headers = ["SKU", "Product Name", "Category", "Warehouse",
                   "Qty On Hand", "Reorder Point", "Unit Cost ($)", "Total Value ($)"]
    for c, h in enumerate(inv_headers, 1):
        ws2.cell(row=1, column=c, value=h)
    style_header_row(ws2, 1, len(inv_headers))

    categories = ["Electronics", "Hardware", "Software", "Accessories", "Consumables"]
    warehouses  = ["WH-North", "WH-South", "WH-East", "WH-West"]
    for i in range(1, 201):
        qty  = random.randint(0, 1000)
        cost = round(random.uniform(5, 250), 2)
        ws2.append([
            f"SKU-{i:04d}", f"Product {i}",
            random.choice(categories), random.choice(warehouses),
            qty, random.randint(10, 100),
            cost, round(qty * cost, 2),
        ])
    style_data_rows(ws2, 2, 201, len(inv_headers))
    auto_width(ws2)
    ws2.freeze_panes = "A2"

    # ── Sheet 3: KPI Dashboard (summary table + formula cells) ──
    ws3 = wb.create_sheet("KPI Dashboard")
    ws3.cell(row=1, column=1, value="KPI Dashboard – FY 2023").font = Font(bold=True, size=16)
    ws3.merge_cells("A1:F1")
    ws3["A1"].alignment = Alignment(horizontal="center")

    kpi_headers = ["KPI", "Q1", "Q2", "Q3", "Q4", "FY Total"]
    for c, h in enumerate(kpi_headers, 1):
        ws3.cell(row=3, column=c, value=h)
    style_header_row(ws3, 3, len(kpi_headers))

    kpis = ["Revenue ($K)", "Gross Profit ($K)", "Units Sold",
            "New Customers", "Churn Rate (%)", "NPS Score"]
    for row_i, kpi in enumerate(kpis, 4):
        ws3.cell(row=row_i, column=1, value=kpi)
        q_vals = [round(random.uniform(100, 5000), 1) for _ in range(4)]
        for col_i, val in enumerate(q_vals, 2):
            ws3.cell(row=row_i, column=col_i, value=val)
        # FY Total formula
        b_col = get_column_letter(2)
        e_col = get_column_letter(5)
        ws3.cell(row=row_i, column=6,
                 value=f"=SUM({b_col}{row_i}:{e_col}{row_i})")
    style_data_rows(ws3, 4, 3 + len(kpis), len(kpi_headers))
    auto_width(ws3)

    # ── Sheet 4: Multi-level Header (region → product matrix) ──
    ws4 = wb.create_sheet("Sales Matrix")
    ws4.cell(row=1, column=1, value="Regional Sales Matrix – Products vs Regions")
    ws4.cell(row=1, column=1).font = Font(bold=True, size=13)
    ws4.merge_cells(f"A1:{get_column_letter(1 + len(REGIONS))}1")

    ws4.cell(row=2, column=1, value="Product \\ Region")
    ws4.cell(row=2, column=1).font = Font(bold=True)
    for c, region in enumerate(REGIONS, 2):
        ws4.cell(row=2, column=c, value=region).font = Font(bold=True)
    style_header_row(ws4, 2, 1 + len(REGIONS))

    for r, product in enumerate(PRODUCTS, 3):
        ws4.cell(row=r, column=1, value=product)
        for c in range(2, 2 + len(REGIONS)):
            ws4.cell(row=r, column=c, value=random.randint(1_000, 100_000))
    style_data_rows(ws4, 3, 2 + len(PRODUCTS), 1 + len(REGIONS))
    auto_width(ws4)

    # ── Sheet 5: Employee Detail (200 rows, extra columns) ──
    ws5 = wb.create_sheet("Employee Detail")
    emp_headers = ["EMP ID", "First Name", "Last Name", "Dept", "Title",
                   "Manager", "Location", "Hire Date", "Salary ($)",
                   "Bonus ($)", "Total Comp ($)", "Performance"]
    for c, h in enumerate(emp_headers, 1):
        ws5.cell(row=1, column=c, value=h)
    style_header_row(ws5, 1, len(emp_headers))

    titles = ["Analyst", "Senior Analyst", "Manager", "Director", "VP", "Intern"]
    locations = ["New York", "Seattle", "Austin", "Chicago", "Remote"]
    perf = ["Exceeds", "Meets", "Below", "Outstanding"]
    emp_base = datetime.date(2010, 1, 1)
    for i in range(1, 201):
        salary = random.randint(40_000, 200_000)
        bonus  = round(salary * random.uniform(0, 0.25), 2)
        hire   = (emp_base + datetime.timedelta(days=random.randint(0, 4000))).strftime("%Y-%m-%d")
        ws5.append([
            f"EMP-{3000 + i}", f"First{i}", f"Last{i}",
            random.choice(DEPARTMENTS), random.choice(titles),
            f"MGR-{random.randint(1, 20):03d}", random.choice(locations),
            hire, salary, bonus, round(salary + bonus, 2),
            random.choice(perf),
        ])
    style_data_rows(ws5, 2, 201, len(emp_headers))
    auto_width(ws5)
    ws5.freeze_panes = "A2"

    wb.save(path)
    print(f"[✓] Created {path}  (5 sheets, complex tables, ~1100 rows, formulas)")


# ── Entry point ─────────────────────────────────────────────────────────────

if __name__ == "__main__":
    create_small("sample_small.xlsx")
    create_medium("sample_medium.xlsx")
    create_large("sample_large.xlsx")
    print("\nAll sample files generated successfully.")
