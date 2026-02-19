import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "DOS GRADOS - Weekly Tracker"

# Colors
DARK_BLUE = "1F3864"
MED_BLUE = "2E75B6"
LIGHT_BLUE = "D6E4F0"
WHITE = "FFFFFF"
GREEN = "92D050"
YELLOW = "FFC000"
RED = "FF4B4B"
LIGHT_GRAY = "F2F2F2"
BORDER_COLOR = "B4C6E7"

thin_border = Border(
    left=Side(style="thin", color=BORDER_COLOR),
    right=Side(style="thin", color=BORDER_COLOR),
    top=Side(style="thin", color=BORDER_COLOR),
    bottom=Side(style="thin", color=BORDER_COLOR),
)

# ── Title Section ──
ws.merge_cells("A1:I1")
title_cell = ws["A1"]
title_cell.value = "DOS GRADOS PROJECT — Weekly Check-In Agenda"
title_cell.font = Font(name="Calibri", size=16, bold=True, color=WHITE)
title_cell.fill = PatternFill(start_color=DARK_BLUE, end_color=DARK_BLUE, fill_type="solid")
title_cell.alignment = Alignment(horizontal="left", vertical="center")
ws.row_dimensions[1].height = 40

# ── Info Row ──
ws.merge_cells("A2:I2")
info_cell = ws["A2"]
info_cell.value = "Client: Huawei  |  Meeting Date: ___/___/______  |  Attendees: ___________________________"
info_cell.font = Font(name="Calibri", size=10, color="444444")
info_cell.fill = PatternFill(start_color=LIGHT_BLUE, end_color=LIGHT_BLUE, fill_type="solid")
info_cell.alignment = Alignment(horizontal="left", vertical="center")
ws.row_dimensions[2].height = 28

# ── Blank spacer ──
ws.row_dimensions[3].height = 8

# ── Column Headers ──
headers = ["#", "Task / Item", "Owner", "Status", "Due Date", "Priority", "Action / Next Step", "Notes", "% Complete"]
col_widths = [5, 38, 16, 12, 14, 12, 34, 24, 12]

for col_idx, (header, width) in enumerate(zip(headers, col_widths), 1):
    cell = ws.cell(row=4, column=col_idx, value=header)
    cell.font = Font(name="Calibri", size=10, bold=True, color=WHITE)
    cell.fill = PatternFill(start_color=MED_BLUE, end_color=MED_BLUE, fill_type="solid")
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell.border = thin_border
    ws.column_dimensions[get_column_letter(col_idx)].width = width

ws.row_dimensions[4].height = 30

# ── Pre-filled rows (sample tasks) ──
tasks = [
    [1, "Qualification process completion", "", "In Progress", "", "High", "", "", ""],
    [2, "Customs documentation & clearance", "Rita Abreu", "Not Started", "", "High", "", "", ""],
    [3, "Kick-off meeting with Huawei", "", "Not Started", "", "High", "Confirm attendees & time", "", ""],
    [4, "Project timeline & milestones", "", "Not Started", "", "Medium", "", "", ""],
    [5, "Resource allocation", "Alexandra", "Not Started", "", "Medium", "", "", ""],
    [6, "Risk assessment & mitigation plan", "", "Not Started", "", "Medium", "", "", ""],
    [7, "Supplier coordination", "", "Not Started", "", "Medium", "", "", ""],
    [8, "Logistics & shipping plan", "", "Not Started", "", "Medium", "", "", ""],
    [9, "Quality control checkpoints", "", "Not Started", "", "Low", "", "", ""],
    [10, "Client reporting cadence", "", "Not Started", "", "Low", "", "", ""],
]

# Add 10 more blank rows for filling in
for i in range(11, 21):
    tasks.append([i, "", "", "", "", "", "", "", ""])

status_colors = {
    "Completed": GREEN,
    "In Progress": YELLOW,
    "Not Started": LIGHT_GRAY,
    "Blocked": RED,
}

for row_offset, task in enumerate(tasks):
    row = 5 + row_offset
    ws.row_dimensions[row].height = 26
    for col_idx, value in enumerate(task, 1):
        cell = ws.cell(row=row, column=col_idx, value=value)
        cell.font = Font(name="Calibri", size=10)
        cell.alignment = Alignment(horizontal="center" if col_idx in (1, 4, 5, 6, 9) else "left", vertical="center", wrap_text=True)
        cell.border = thin_border

        # Alternate row shading
        if row_offset % 2 == 1:
            cell.fill = PatternFill(start_color=LIGHT_GRAY, end_color=LIGHT_GRAY, fill_type="solid")

        # Color the status cell
        if col_idx == 4 and value in status_colors:
            cell.fill = PatternFill(start_color=status_colors[value], end_color=status_colors[value], fill_type="solid")
            if value == "Blocked":
                cell.font = Font(name="Calibri", size=10, bold=True, color=WHITE)

# ── Dropdown validations ──
status_val = DataValidation(type="list", formula1='"Not Started,In Progress,Completed,Blocked"', allow_blank=True)
status_val.error = "Pick a valid status"
status_val.errorTitle = "Invalid Status"
ws.add_data_validation(status_val)
status_val.add(f"D5:D24")

priority_val = DataValidation(type="list", formula1='"High,Medium,Low"', allow_blank=True)
priority_val.error = "Pick a valid priority"
priority_val.errorTitle = "Invalid Priority"
ws.add_data_validation(priority_val)
priority_val.add(f"F5:F24")

# ── Legend at bottom ──
legend_row = 26
ws.merge_cells(f"A{legend_row}:B{legend_row}")
ws["A" + str(legend_row)].value = "Status Legend:"
ws["A" + str(legend_row)].font = Font(name="Calibri", size=9, bold=True)

legend_items = [
    ("C", "Not Started", LIGHT_GRAY, "000000"),
    ("D", "In Progress", YELLOW, "000000"),
    ("E", "Completed", GREEN, "000000"),
    ("F", "Blocked", RED, WHITE),
]
for col_letter, label, color, font_color in legend_items:
    cell = ws[f"{col_letter}{legend_row}"]
    cell.value = label
    cell.fill = PatternFill(start_color=color, end_color=color, fill_type="solid")
    cell.font = Font(name="Calibri", size=9, bold=True, color=font_color)
    cell.alignment = Alignment(horizontal="center")
    cell.border = thin_border

# ── Freeze panes for scrolling ──
ws.freeze_panes = "A5"

# ── Print setup ──
ws.sheet_properties.pageSetUpPr = openpyxl.worksheet.properties.PageSetupProperties(fitToPage=True)
ws.page_setup.orientation = "landscape"

wb.save("/home/user/clauderandomtests/DOS_GRADOS_Weekly_Tracker.xlsx")
print("Workbook created.")
