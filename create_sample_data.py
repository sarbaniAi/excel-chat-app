"""Generate sample Excel file with multiple tabs, each containing multiple table regions."""
import openpyxl
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.utils import get_column_letter
import random
from datetime import datetime, timedelta

wb = openpyxl.Workbook()

# Styling
header_font = Font(bold=True, color="FFFFFF", size=11)
header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
thin_border = Border(
    left=Side(style="thin"), right=Side(style="thin"),
    top=Side(style="thin"), bottom=Side(style="thin"),
)


def write_table(ws, start_row, headers, data, table_title=None):
    """Write a titled table region to a worksheet."""
    row = start_row
    if table_title:
        ws.cell(row=row, column=1, value=table_title).font = Font(bold=True, size=13)
        row += 1

    for col_idx, h in enumerate(headers, 1):
        cell = ws.cell(row=row, column=col_idx, value=h)
        cell.font = header_font
        cell.fill = header_fill
        cell.border = thin_border
        cell.alignment = Alignment(horizontal="center")
    row += 1

    for record in data:
        for col_idx, val in enumerate(record, 1):
            cell = ws.cell(row=row, column=col_idx, value=val)
            cell.border = thin_border
        row += 1

    # Auto-width columns
    for col_idx in range(1, len(headers) + 1):
        max_len = max(len(str(ws.cell(r, col_idx).value or "")) for r in range(start_row, row))
        ws.column_dimensions[get_column_letter(col_idx)].width = min(max_len + 4, 30)

    return row  # next available row


# ── Sheet 1: Sales ──────────────────────────────────────────────────
ws1 = wb.active
ws1.title = "Sales"

# Table 1: Monthly Revenue
months = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
regions = ["North", "South", "East", "West"]
revenue_data = []
for m in months:
    revenue_data.append([m] + [round(random.uniform(50000, 200000), 2) for _ in regions])
next_row = write_table(ws1, 1, ["Month"] + regions, revenue_data, "Monthly Revenue by Region")

# 2 blank rows gap
next_row += 2

# Table 2: Top Products
products = [
    ["Widget Pro", "Electronics", 12450, 89.99, 4.5],
    ["DataSync Hub", "Software", 8320, 249.00, 4.7],
    ["CloudBox Mini", "Hardware", 15600, 149.50, 4.2],
    ["SmartSensor X", "IoT", 6780, 199.00, 4.8],
    ["PowerGrid Lite", "Energy", 3200, 399.00, 4.1],
    ["NetFlow Agent", "Software", 9100, 179.00, 4.6],
    ["EcoTrack Band", "Wearables", 21000, 59.99, 4.3],
    ["SecureVault", "Security", 5400, 299.00, 4.9],
]
next_row = write_table(ws1, next_row, ["Product", "Category", "Units Sold", "Price ($)", "Rating"], products, "Top Products")

next_row += 2

# Table 3: Sales Rep Performance
reps = [
    ["Alice Chen", "North", 45, 1250000, 92],
    ["Bob Patel", "South", 38, 980000, 87],
    ["Carol Davis", "East", 52, 1480000, 95],
    ["David Kim", "West", 41, 1120000, 89],
    ["Eva Singh", "North", 36, 870000, 84],
    ["Frank Wu", "South", 48, 1350000, 91],
]
write_table(ws1, next_row, ["Rep Name", "Region", "Deals Closed", "Revenue ($)", "Score"], reps, "Sales Rep Performance")

# ── Sheet 2: HR ─────────────────────────────────────────────────────
ws2 = wb.create_sheet("HR")

departments = ["Engineering", "Sales", "Marketing", "Finance", "Operations", "Support"]
# Table 1: Headcount
headcount = [
    [d, random.randint(20, 120), random.randint(5, 30), round(random.uniform(3, 12), 1)]
    for d in departments
]
next_row = write_table(ws2, 1, ["Department", "Headcount", "Open Positions", "Avg Tenure (yrs)"], headcount, "Department Headcount")
next_row += 2

# Table 2: Recent Hires
names = ["Priya Sharma", "James O'Brien", "Mei Lin", "Carlos Rodriguez", "Aisha Khan",
         "Tom Fischer", "Yuki Tanaka", "Sarah Johnson", "Raj Mehta", "Anna Petrov"]
base_date = datetime(2026, 1, 1)
hires = []
for n in names:
    dept = random.choice(departments)
    salary = round(random.uniform(60000, 150000), 0)
    start = base_date + timedelta(days=random.randint(0, 120))
    hires.append([n, dept, salary, start.strftime("%Y-%m-%d"), random.choice(["Full-time", "Contract"])])
next_row = write_table(ws2, next_row, ["Name", "Department", "Salary ($)", "Start Date", "Type"], hires, "Recent Hires (2026)")
next_row += 2

# Table 3: Training Budget
training = [
    [d, round(random.uniform(10000, 80000), 2), round(random.uniform(5000, 60000), 2)]
    for d in departments
]
for t in training:
    t.append(round(t[2] / t[1] * 100, 1))  # utilization %
write_table(ws2, next_row, ["Department", "Budget ($)", "Spent ($)", "Utilization (%)"], training, "Training Budget")

# ── Sheet 3: Inventory ──────────────────────────────────────────────
ws3 = wb.create_sheet("Inventory")

# Table 1: Warehouse Stock
warehouses = ["WH-North", "WH-South", "WH-East", "WH-West", "WH-Central"]
items = ["Widget Pro", "DataSync Hub", "CloudBox Mini", "SmartSensor X", "PowerGrid Lite"]
stock_data = []
for item in items:
    stock_data.append([item] + [random.randint(50, 2000) for _ in warehouses])
next_row = write_table(ws3, 1, ["Product"] + warehouses, stock_data, "Warehouse Stock Levels")
next_row += 2

# Table 2: Reorder Alerts
alerts = [
    ["SmartSensor X", "WH-South", 52, 100, "Critical"],
    ["PowerGrid Lite", "WH-East", 68, 75, "Warning"],
    ["Widget Pro", "WH-Central", 120, 150, "Warning"],
    ["CloudBox Mini", "WH-North", 45, 200, "Critical"],
    ["NetFlow Agent", "WH-West", 30, 50, "Critical"],
]
next_row = write_table(ws3, next_row, ["Product", "Warehouse", "Current Stock", "Reorder Level", "Status"], alerts, "Reorder Alerts")
next_row += 2

# Table 3: Shipment Log
shipments = []
for i in range(12):
    ship_date = base_date + timedelta(days=random.randint(0, 120))
    shipments.append([
        f"SHP-{1000+i}",
        random.choice(items),
        random.choice(warehouses),
        random.randint(50, 500),
        ship_date.strftime("%Y-%m-%d"),
        random.choice(["Delivered", "In Transit", "Pending"]),
    ])
write_table(ws3, next_row, ["Shipment ID", "Product", "Destination", "Quantity", "Date", "Status"], shipments, "Shipment Log")

# ── Sheet 4: Finance ────────────────────────────────────────────────
ws4 = wb.create_sheet("Finance")

# Table 1: P&L Summary
pl_items = [
    ["Revenue", 4500000, 4200000, 3800000, 3500000],
    ["COGS", -1800000, -1700000, -1550000, -1400000],
    ["Gross Profit", 2700000, 2500000, 2250000, 2100000],
    ["Operating Expenses", -1200000, -1150000, -1100000, -1050000],
    ["EBITDA", 1500000, 1350000, 1150000, 1050000],
    ["Depreciation", -200000, -195000, -190000, -185000],
    ["Net Income", 1300000, 1155000, 960000, 865000],
]
next_row = write_table(ws4, 1, ["Line Item", "Q1 2026", "Q4 2025", "Q3 2025", "Q2 2025"], pl_items, "Profit & Loss Summary")
next_row += 2

# Table 2: Expense Breakdown
expenses = [
    ["Salaries & Benefits", 650000, 620000, 600000, 580000],
    ["Cloud Infrastructure", 180000, 170000, 160000, 150000],
    ["Marketing", 120000, 130000, 110000, 100000],
    ["Travel & Events", 85000, 78000, 72000, 65000],
    ["Software Licenses", 95000, 88000, 85000, 82000],
    ["Office & Facilities", 70000, 64000, 73000, 73000],
]
next_row = write_table(ws4, next_row, ["Expense Category", "Q1 2026", "Q4 2025", "Q3 2025", "Q2 2025"], expenses, "Expense Breakdown")
next_row += 2

# Table 3: Cash Flow
cashflow = [
    ["Opening Balance", 3200000, 2850000, 2500000, 2200000],
    ["Cash from Operations", 1400000, 1250000, 1100000, 950000],
    ["Capital Expenditure", -350000, -300000, -280000, -250000],
    ["Financing Activities", -100000, -100000, -100000, -100000],
    ["Closing Balance", 4150000, 3700000, 3220000, 2800000],
]
write_table(ws4, next_row, ["Item", "Q1 2026", "Q4 2025", "Q3 2025", "Q2 2025"], cashflow, "Cash Flow Statement")

# Save
output_path = "/Users/sarbani.maiti/excel-chat-app/sample_data.xlsx"
wb.save(output_path)
print(f"Sample data saved to {output_path}")
print(f"Sheets: {wb.sheetnames}")
for ws in wb.worksheets:
    print(f"  {ws.title}: {ws.max_row} rows x {ws.max_column} cols")
