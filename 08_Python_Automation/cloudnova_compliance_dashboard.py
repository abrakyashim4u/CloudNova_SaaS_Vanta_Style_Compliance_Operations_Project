import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.utils.dataframe import dataframe_to_rows


dashboard_data = [
    ["Total SOC 2 Controls", 20, 20, "100%", "Ready"],
    ["Automated Controls", 12, 20, "60%", "In Progress"],
    ["Manual Controls", 8, 20, "40%", "Monitoring Required"],
    ["Evidence Items Collected", 15, 15, "100%", "Ready"],
    ["Employee Access Reviews", 15, 15, "100%", "Ready"],
    ["Policy Acknowledgments", 15, 15, "100%", "Ready"],
    ["Compliant Devices", 15, 15, "100%", "Ready"],
    ["Overall Audit Readiness", 92, 100, "92%", "Ready With Monitoring"]
]

columns = [
    "Metric",
    "Current Count",
    "Target Count",
    "Readiness Percentage",
    "Status"
]

df = pd.DataFrame(dashboard_data, columns=columns)


# Create workbook
wb = Workbook()
ws = wb.active

# Rename worksheet
ws.title = "Audit Dashboard"


# Dashboard title
ws.merge_cells("A1:E1")
ws["A1"] = "CloudNova SaaS - Audit Readiness Dashboard"

ws["A1"].font = Font(
    bold=True,
    size=16,
    color="FFFFFF"
)

ws["A1"].fill = PatternFill(
    start_color="1F4E78",
    end_color="1F4E78",
    fill_type="solid"
)


# Add column headers
headers = [
    "Metric",
    "Current Count",
    "Target Count",
    "Readiness Percentage",
    "Status"
]

ws.append(headers)


# Style header row
header_fill = PatternFill(
    start_color="0B3C5D",
    end_color="0B3C5D",
    fill_type="solid"
)

header_font = Font(
    bold=True,
    color="FFFFFF"
)

for cell in ws[2]:
    cell.fill = header_fill
    cell.font = header_font


 # Add dashboard rows
for row in dashboard_data:
    ws.append(row)


# Status colors
green_fill = PatternFill(
    start_color="00FF00",
    end_color="00FF00",
    fill_type="solid"
)

yellow_fill = PatternFill(
    start_color="FFFF00",
    end_color="FFFF00",
    fill_type="solid"
)

orange_fill = PatternFill(
    start_color="FFA500",
    end_color="FFA500",
    fill_type="solid"
)

light_green_fill = PatternFill(
    start_color="90EE90",
    end_color="90EE90",
    fill_type="solid"
)


# Apply status formatting
for row in ws.iter_rows(min_row=3, max_row=10, min_col=5, max_col=5):

    for cell in row:

        if cell.value == "Ready":
            cell.fill = green_fill

        elif cell.value == "In Progress":
            cell.fill = yellow_fill

        elif cell.value == "Monitoring Required":
            cell.fill = orange_fill

        elif cell.value == "Ready With Monitoring":
            cell.fill = light_green_fill


         # Set column widths
ws.column_dimensions["A"].width = 35
ws.column_dimensions["B"].width = 18
ws.column_dimensions["C"].width = 18
ws.column_dimensions["D"].width = 25
ws.column_dimensions["E"].width = 28


# Freeze top rows
ws.freeze_panes = "A3"


# Save workbook
output_file = "cloudnova_audit_readiness_dashboard.xlsx"

wb.save(output_file)

# Create border style
thin_border = Border(
    left=Side(style='thin'),
    right=Side(style='thin'),
    top=Side(style='thin'),
    bottom=Side(style='thin')
)

# Apply borders and alignment
for row in ws.iter_rows(min_row=1, max_row=10, min_col=1, max_col=5):

    for cell in row:

        cell.border = thin_border

        cell.alignment = Alignment(
            horizontal="center",
            vertical="center",
            wrap_text=True
        )

# Bold metric names
for row in ws.iter_rows(min_row=3, max_row=10, min_col=1, max_col=1):

    for cell in row:
        cell.font = Font(bold=True)

# Increase row heights
for row_num in range(1, 11):
    ws.row_dimensions[row_num].height = 28

print("CloudNova compliance dashboard created successfully.")
print(f"Output file created: {output_file}")