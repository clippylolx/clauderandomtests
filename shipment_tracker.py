"""
Shipment Tracking Workbook Generator
=====================================
Generates an Excel workbook for CS teams to track shipments end-to-end
without relying on pinging ops/agents for status updates.

Sheets:
  1. Shipment Tracker  — main data entry & tracking sheet
  2. Dashboard          — live summary metrics (COUNTIFS-based)
  3. Instructions       — how-to guide for the team
"""

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, numbers
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.chart import PieChart, BarChart, Reference
from datetime import datetime, timedelta
import random

# ═══════════════════════════════════════════════════════════════
# CONFIGURATION
# ═══════════════════════════════════════════════════════════════

OUTPUT_FILE = "/home/user/clauderandomtests/Shipment_Tracking_System.xlsx"
DATA_ROWS = 200       # rows available for data entry (row 5 to 204)
SAMPLE_ROWS = 12      # pre-filled example shipments

# ── Colors ──
NAVY        = "1B2A4A"
DARK_BLUE   = "1F3864"
MED_BLUE    = "2E75B6"
LIGHT_BLUE  = "D6E4F0"
STEEL_BLUE  = "4472C4"
WHITE       = "FFFFFF"
BLACK       = "000000"
LIGHT_GRAY  = "F2F2F2"
MED_GRAY    = "D9D9D9"
DARK_GRAY   = "595959"

# Status colors
GREEN       = "27AE60"
LIGHT_GREEN = "C6EFCE"
YELLOW      = "F39C12"
LIGHT_YELLOW= "FFF2CC"
ORANGE      = "E67E22"
LIGHT_ORANGE= "FCE4D6"
RED         = "E74C3C"
LIGHT_RED   = "FFC7CE"
TEAL        = "17A2B8"
LIGHT_TEAL  = "D1ECF1"
PURPLE      = "8E44AD"
LIGHT_PURPLE= "E8DAEF"

# Border
BORDER_COLOR = "B4C6E7"
thin_border = Border(
    left=Side(style="thin", color=BORDER_COLOR),
    right=Side(style="thin", color=BORDER_COLOR),
    top=Side(style="thin", color=BORDER_COLOR),
    bottom=Side(style="thin", color=BORDER_COLOR),
)
thick_bottom = Border(
    left=Side(style="thin", color=BORDER_COLOR),
    right=Side(style="thin", color=BORDER_COLOR),
    top=Side(style="thin", color=BORDER_COLOR),
    bottom=Side(style="medium", color=DARK_BLUE),
)

# ── Status definitions ──
STATUSES = [
    "Booked",
    "Docs Pending",
    "Picked Up",
    "In Transit",
    "At Customs",
    "Customs Cleared",
    "Out for Delivery",
    "Delivered",
    "On Hold",
    "Cancelled",
]

STATUS_COLORS = {
    "Booked":          (STEEL_BLUE, LIGHT_BLUE),
    "Docs Pending":    (ORANGE,     LIGHT_ORANGE),
    "Picked Up":       (TEAL,       LIGHT_TEAL),
    "In Transit":      (MED_BLUE,   LIGHT_BLUE),
    "At Customs":      (YELLOW,     LIGHT_YELLOW),
    "Customs Cleared": (GREEN,      LIGHT_GREEN),
    "Out for Delivery":(PURPLE,     LIGHT_PURPLE),
    "Delivered":       (GREEN,      LIGHT_GREEN),
    "On Hold":         (RED,        LIGHT_RED),
    "Cancelled":       (DARK_GRAY,  MED_GRAY),
}

PRIORITIES = ["Urgent", "High", "Normal", "Low"]
MODES      = ["Road", "Sea", "Air", "Rail", "Multimodal"]
DIRECTIONS = ["Import", "Export", "Cross-Trade"]

# ═══════════════════════════════════════════════════════════════
# HELPERS
# ═══════════════════════════════════════════════════════════════

def style_header_cell(cell, font_size=10):
    cell.font = Font(name="Calibri", size=font_size, bold=True, color=WHITE)
    cell.fill = PatternFill(start_color=NAVY, end_color=NAVY, fill_type="solid")
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell.border = thick_bottom


def style_data_cell(cell, row_idx, center=False):
    cell.font = Font(name="Calibri", size=10)
    cell.alignment = Alignment(
        horizontal="center" if center else "left",
        vertical="center",
        wrap_text=True,
    )
    cell.border = thin_border
    if row_idx % 2 == 0:
        cell.fill = PatternFill(start_color=LIGHT_GRAY, end_color=LIGHT_GRAY, fill_type="solid")


def add_dropdown(ws, cell_range, options_str, title="Input", error_msg="Please select from the list"):
    dv = DataValidation(type="list", formula1=options_str, allow_blank=True)
    dv.errorTitle = title
    dv.error = error_msg
    dv.showErrorMessage = True
    ws.add_data_validation(dv)
    dv.add(cell_range)
    return dv


# ═══════════════════════════════════════════════════════════════
# SHEET 1: SHIPMENT TRACKER
# ═══════════════════════════════════════════════════════════════

def build_tracker_sheet(wb):
    ws = wb.active
    ws.title = "Shipment Tracker"
    ws.sheet_properties.tabColor = NAVY

    # ── Title bar ──
    ws.merge_cells("A1:X1")
    title = ws["A1"]
    title.value = "SHIPMENT TRACKING SYSTEM"
    title.font = Font(name="Calibri", size=18, bold=True, color=WHITE)
    title.fill = PatternFill(start_color=NAVY, end_color=NAVY, fill_type="solid")
    title.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 45

    # ── Subtitle / info row ──
    ws.merge_cells("A2:X2")
    info = ws["A2"]
    info.value = (
        "CS Team Shipment Tracker  |  "
        "Instructions: see 'Instructions' tab  |  "
        "Dashboard: see 'Dashboard' tab  |  "
        f"Last template update: {datetime.now().strftime('%d-%b-%Y')}"
    )
    info.font = Font(name="Calibri", size=9, italic=True, color=DARK_GRAY)
    info.fill = PatternFill(start_color=LIGHT_BLUE, end_color=LIGHT_BLUE, fill_type="solid")
    info.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 25

    # ── Spacer ──
    ws.row_dimensions[3].height = 6

    # ── Column definitions ──
    # (header, width, center_align)
    columns = [
        ("#",               4,   True),    # A
        ("Shipment ID",     15,  True),    # B
        ("Booking Date",    13,  True),    # C
        ("Customer",        22,  False),   # D
        ("Customer Ref",    14,  False),   # E
        ("Origin",          18,  False),   # F
        ("Destination",     18,  False),   # G
        ("Direction",       11,  True),    # H
        ("Mode",            11,  True),    # I
        ("Status",          16,  True),    # J  ← key column
        ("Priority",        10,  True),    # K
        ("CS Rep",          14,  False),   # L
        ("Ops Agent",       14,  False),   # M
        ("Carrier/Partner", 16,  False),   # N
        ("ETD",             12,  True),    # O
        ("ATD",             12,  True),    # P
        ("ETA",             12,  True),    # Q
        ("ATA",             12,  True),    # R
        ("Last Update",     12,  True),    # S
        ("Updated By",      13,  False),   # T
        ("Notes / Actions", 35,  False),   # U
        ("Days in Transit", 13,  True),    # V  ← formula
        ("Days Since Update",15, True),    # W  ← formula
        ("Alert",           18,  True),    # X  ← formula
    ]

    HEADER_ROW = 4
    FIRST_DATA = 5
    LAST_DATA = FIRST_DATA + DATA_ROWS - 1

    # Write headers
    for col_idx, (header, width, _) in enumerate(columns, 1):
        cell = ws.cell(row=HEADER_ROW, column=col_idx, value=header)
        style_header_cell(cell)
        ws.column_dimensions[get_column_letter(col_idx)].width = width

    ws.row_dimensions[HEADER_ROW].height = 32

    # ── Data rows: formatting + formulas ──
    for row in range(FIRST_DATA, LAST_DATA + 1):
        ws.row_dimensions[row].height = 24
        row_idx = row - FIRST_DATA  # for alternating colors

        for col_idx, (_, _, center) in enumerate(columns, 1):
            cell = ws.cell(row=row, column=col_idx)
            style_data_cell(cell, row_idx, center)

        # Col A: Row number formula
        ws.cell(row=row, column=1).value = row - FIRST_DATA + 1

        # Col C (Booking Date), O-R (ETD/ATD/ETA/ATA), S (Last Update): date format
        for date_col in [3, 15, 16, 17, 18, 19]:
            ws.cell(row=row, column=date_col).number_format = "DD-MMM-YYYY"

        # Col V: Days in Transit = IF(ATD, (IF(ATA, ATA, TODAY()) - ATD), "")
        # ATD=P, ATA=R
        ws.cell(row=row, column=22).value = (
            f'=IF(P{row}="","",IF(R{row}<>"",R{row}-P{row},TODAY()-P{row}))'
        )
        ws.cell(row=row, column=22).number_format = "0"

        # Col W: Days Since Last Update = IF(S not empty, TODAY()-S, "")
        ws.cell(row=row, column=23).value = (
            f'=IF(S{row}="","",TODAY()-S{row})'
        )
        ws.cell(row=row, column=23).number_format = "0"

        # Col X: Alert formula — flags issues
        ws.cell(row=row, column=24).value = (
            f'=IF(J{row}="","",IF(J{row}="Delivered","",IF(J{row}="Cancelled","",IF(AND(Q{row}<>"",Q{row}<TODAY(),J{row}<>"Delivered"),'
            f'"OVERDUE",IF(AND(Q{row}<>"",Q{row}<=TODAY()+2,J{row}<>"Delivered"),'
            f'"ETA APPROACHING",IF(AND(W{row}<>"",W{row}>=3),'
            f'"NO UPDATE 3+ DAYS",""))))))'
        )

    # ── Dropdowns ──
    status_str = '"' + ",".join(STATUSES) + '"'
    add_dropdown(ws, f"J{FIRST_DATA}:J{LAST_DATA}", status_str, "Status", "Please pick a valid status")

    priority_str = '"' + ",".join(PRIORITIES) + '"'
    add_dropdown(ws, f"K{FIRST_DATA}:K{LAST_DATA}", priority_str, "Priority", "Please pick a valid priority")

    mode_str = '"' + ",".join(MODES) + '"'
    add_dropdown(ws, f"I{FIRST_DATA}:I{LAST_DATA}", mode_str, "Mode", "Please pick a valid transport mode")

    direction_str = '"' + ",".join(DIRECTIONS) + '"'
    add_dropdown(ws, f"H{FIRST_DATA}:H{LAST_DATA}", direction_str, "Direction", "Please pick Import, Export, or Cross-Trade")

    # ── Conditional formatting for STATUS column (J) ──
    status_range = f"J{FIRST_DATA}:J{LAST_DATA}"
    for status, (fg_color, bg_color) in STATUS_COLORS.items():
        ws.conditional_formatting.add(
            status_range,
            CellIsRule(
                operator="equal",
                formula=[f'"{status}"'],
                font=Font(bold=True, color=fg_color, size=10),
                fill=PatternFill(start_color=bg_color, end_color=bg_color, fill_type="solid"),
            ),
        )

    # ── Conditional formatting for PRIORITY column (K) ──
    priority_range = f"K{FIRST_DATA}:K{LAST_DATA}"
    priority_styles = {
        "Urgent": (WHITE, RED),
        "High":   (RED,   LIGHT_RED),
        "Normal": (BLACK, WHITE),
        "Low":    (DARK_GRAY, LIGHT_GRAY),
    }
    for prio, (font_c, fill_c) in priority_styles.items():
        ws.conditional_formatting.add(
            priority_range,
            CellIsRule(
                operator="equal",
                formula=[f'"{prio}"'],
                font=Font(bold=True, color=font_c, size=10),
                fill=PatternFill(start_color=fill_c, end_color=fill_c, fill_type="solid"),
            ),
        )

    # ── Conditional formatting for ALERT column (X) ──
    alert_range = f"X{FIRST_DATA}:X{LAST_DATA}"
    ws.conditional_formatting.add(
        alert_range,
        CellIsRule(
            operator="equal",
            formula=['"OVERDUE"'],
            font=Font(bold=True, color=WHITE, size=10),
            fill=PatternFill(start_color=RED, end_color=RED, fill_type="solid"),
        ),
    )
    ws.conditional_formatting.add(
        alert_range,
        CellIsRule(
            operator="equal",
            formula=['"ETA APPROACHING"'],
            font=Font(bold=True, color=ORANGE, size=10),
            fill=PatternFill(start_color=LIGHT_YELLOW, end_color=LIGHT_YELLOW, fill_type="solid"),
        ),
    )
    ws.conditional_formatting.add(
        alert_range,
        CellIsRule(
            operator="equal",
            formula=['"NO UPDATE 3+ DAYS"'],
            font=Font(bold=True, color=PURPLE, size=10),
            fill=PatternFill(start_color=LIGHT_PURPLE, end_color=LIGHT_PURPLE, fill_type="solid"),
        ),
    )

    # ── Conditional formatting: highlight entire row if OVERDUE ──
    full_row_range = f"A{FIRST_DATA}:X{LAST_DATA}"
    ws.conditional_formatting.add(
        full_row_range,
        FormulaRule(
            formula=[f'$X{FIRST_DATA}="OVERDUE"'],
            font=Font(color=RED),
            border=Border(
                left=Side(style="thin", color=RED),
                right=Side(style="thin", color=RED),
                top=Side(style="thin", color=RED),
                bottom=Side(style="thin", color=RED),
            ),
        ),
    )

    # ── Days Since Update: red if >= 3 ──
    days_update_range = f"W{FIRST_DATA}:W{LAST_DATA}"
    ws.conditional_formatting.add(
        days_update_range,
        FormulaRule(
            formula=[f'W{FIRST_DATA}>=3'],
            font=Font(bold=True, color=RED, size=10),
            fill=PatternFill(start_color=LIGHT_RED, end_color=LIGHT_RED, fill_type="solid"),
        ),
    )
    ws.conditional_formatting.add(
        days_update_range,
        FormulaRule(
            formula=[f'AND(W{FIRST_DATA}>=1,W{FIRST_DATA}<3)'],
            font=Font(bold=True, color=ORANGE, size=10),
            fill=PatternFill(start_color=LIGHT_YELLOW, end_color=LIGHT_YELLOW, fill_type="solid"),
        ),
    )

    # ── Freeze panes ──
    ws.freeze_panes = "C5"  # freeze row number + shipment ID + headers

    # ── AutoFilter ──
    ws.auto_filter.ref = f"A{HEADER_ROW}:X{LAST_DATA}"

    # ── Print setup ──
    ws.sheet_properties.pageSetUpPr = openpyxl.worksheet.properties.PageSetupProperties(fitToPage=True)
    ws.page_setup.orientation = "landscape"

    return ws, FIRST_DATA, LAST_DATA, HEADER_ROW


# ═══════════════════════════════════════════════════════════════
# SAMPLE DATA
# ═══════════════════════════════════════════════════════════════

def insert_sample_data(ws, first_data):
    customers = [
        "Schneider Electric", "Bosch GmbH", "Siemens AG",
        "Renault Group", "IKEA Supply", "Zara Logistics",
        "BMW AG", "Nestlé SA", "Unilever NV",
        "Philips NV", "SAP SE", "L'Oréal SA",
    ]
    origins = [
        "Rotterdam, NL", "Hamburg, DE", "Barcelona, ES",
        "Marseille, FR", "Milan, IT", "Antwerp, BE",
        "Lisbon, PT", "Gdansk, PL", "Piraeus, GR",
        "Vienna, AT", "Prague, CZ", "Gothenburg, SE",
    ]
    destinations = [
        "Lisbon, PT", "Porto, PT", "Madrid, ES",
        "Paris, FR", "London, UK", "Dublin, IE",
        "Warsaw, PL", "Budapest, HU", "Bucharest, RO",
        "Zurich, CH", "Oslo, NO", "Helsinki, FI",
    ]
    cs_reps = ["Ana Silva", "Rita Abreu", "Miguel Costa", "Sofia Lopes"]
    ops_agents = ["Carlos Mendes", "Joana Ferreira", "Pedro Santos"]
    carriers = [
        "DHL Freight", "DB Schenker", "Kuehne+Nagel",
        "DSV Panalpina", "GEFCO", "XPO Logistics",
    ]
    statuses_sample = [
        "Booked", "Docs Pending", "Picked Up", "In Transit",
        "At Customs", "Customs Cleared", "Out for Delivery",
        "Delivered", "In Transit", "On Hold", "In Transit", "Booked",
    ]
    priorities_sample = [
        "Urgent", "High", "Normal", "Normal",
        "High", "Normal", "Low", "Normal",
        "Normal", "High", "Urgent", "Normal",
    ]
    modes_sample = [
        "Road", "Sea", "Road", "Road", "Sea", "Air",
        "Road", "Multimodal", "Road", "Road", "Rail", "Road",
    ]
    directions_sample = [
        "Import", "Export", "Import", "Export", "Import", "Import",
        "Export", "Import", "Cross-Trade", "Import", "Export", "Import",
    ]

    today = datetime.now()

    for i in range(SAMPLE_ROWS):
        row = first_data + i

        booking_date = today - timedelta(days=random.randint(3, 30))
        etd = booking_date + timedelta(days=random.randint(1, 5))
        eta = etd + timedelta(days=random.randint(2, 10))

        status = statuses_sample[i]

        # Set ATD/ATA based on status
        atd = None
        ata = None
        if status in ["Picked Up", "In Transit", "At Customs", "Customs Cleared",
                       "Out for Delivery", "Delivered", "On Hold"]:
            atd = etd + timedelta(days=random.randint(0, 1))
        if status == "Delivered":
            ata = eta + timedelta(days=random.randint(-1, 2))

        # Last update
        if status == "Delivered":
            last_update = ata
        elif status == "On Hold":
            last_update = today - timedelta(days=random.randint(3, 6))
        else:
            last_update = today - timedelta(days=random.randint(0, 4))

        notes_map = {
            "Booked": "Awaiting docs from customer",
            "Docs Pending": "Missing commercial invoice - follow up",
            "Picked Up": "Collected from warehouse",
            "In Transit": "",
            "At Customs": "Customs inspection requested",
            "Customs Cleared": "Released, awaiting final mile pickup",
            "Out for Delivery": "Driver confirmed delivery window",
            "Delivered": "POD received",
            "On Hold": "Customer requested hold - awaiting instructions",
            "Cancelled": "Customer cancelled booking",
        }

        ws.cell(row=row, column=2).value = f"SHP-{2025001 + i}"     # Shipment ID
        ws.cell(row=row, column=3).value = booking_date              # Booking Date
        ws.cell(row=row, column=4).value = customers[i]              # Customer
        ws.cell(row=row, column=5).value = f"PO-{random.randint(10000,99999)}"  # Customer Ref
        ws.cell(row=row, column=6).value = origins[i]                # Origin
        ws.cell(row=row, column=7).value = destinations[i]           # Destination
        ws.cell(row=row, column=8).value = directions_sample[i]      # Direction
        ws.cell(row=row, column=9).value = modes_sample[i]           # Mode
        ws.cell(row=row, column=10).value = status                   # Status
        ws.cell(row=row, column=11).value = priorities_sample[i]     # Priority
        ws.cell(row=row, column=12).value = random.choice(cs_reps)   # CS Rep
        ws.cell(row=row, column=13).value = random.choice(ops_agents) # Ops Agent
        ws.cell(row=row, column=14).value = random.choice(carriers)  # Carrier
        ws.cell(row=row, column=15).value = etd                      # ETD
        if atd:
            ws.cell(row=row, column=16).value = atd                  # ATD
        ws.cell(row=row, column=17).value = eta                      # ETA
        if ata:
            ws.cell(row=row, column=18).value = ata                  # ATA
        ws.cell(row=row, column=19).value = last_update              # Last Update
        ws.cell(row=row, column=20).value = random.choice(cs_reps)   # Updated By
        ws.cell(row=row, column=21).value = notes_map.get(status, "")  # Notes


# ═══════════════════════════════════════════════════════════════
# SHEET 2: DASHBOARD
# ═══════════════════════════════════════════════════════════════

def build_dashboard(wb, first_data, last_data):
    ws = wb.create_sheet("Dashboard")
    ws.sheet_properties.tabColor = GREEN

    tracker_sheet = "'Shipment Tracker'"
    sr = first_data   # start row of data
    er = last_data     # end row of data

    # ── Title ──
    ws.merge_cells("A1:L1")
    t = ws["A1"]
    t.value = "SHIPMENT TRACKING DASHBOARD"
    t.font = Font(name="Calibri", size=18, bold=True, color=WHITE)
    t.fill = PatternFill(start_color=NAVY, end_color=NAVY, fill_type="solid")
    t.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 45

    ws.merge_cells("A2:L2")
    sub = ws["A2"]
    sub.value = "Live metrics — all data pulls from the Shipment Tracker sheet automatically"
    sub.font = Font(name="Calibri", size=9, italic=True, color=DARK_GRAY)
    sub.fill = PatternFill(start_color=LIGHT_BLUE, end_color=LIGHT_BLUE, fill_type="solid")
    sub.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 22

    ws.row_dimensions[3].height = 10

    # ── SECTION 1: Key Metrics (row 4-6) ──
    metrics_headers = [
        "Total Active", "Booked", "Docs Pending", "In Transit",
        "At Customs", "Delivered", "On Hold", "Overdue", "No Update 3+ Days",
    ]
    # Formulas for each metric
    metrics_formulas = [
        # Total Active: count non-blank statuses minus Delivered & Cancelled
        f'=COUNTA({tracker_sheet}!J{sr}:J{er})-COUNTIF({tracker_sheet}!J{sr}:J{er},"Delivered")-COUNTIF({tracker_sheet}!J{sr}:J{er},"Cancelled")',
        f'=COUNTIF({tracker_sheet}!J{sr}:J{er},"Booked")',
        f'=COUNTIF({tracker_sheet}!J{sr}:J{er},"Docs Pending")',
        f'=COUNTIF({tracker_sheet}!J{sr}:J{er},"In Transit")',
        f'=COUNTIF({tracker_sheet}!J{sr}:J{er},"At Customs")',
        f'=COUNTIF({tracker_sheet}!J{sr}:J{er},"Delivered")',
        f'=COUNTIF({tracker_sheet}!J{sr}:J{er},"On Hold")',
        f'=COUNTIF({tracker_sheet}!X{sr}:X{er},"OVERDUE")',
        f'=COUNTIF({tracker_sheet}!X{sr}:X{er},"NO UPDATE 3+ DAYS")',
    ]
    metric_colors = [
        NAVY, STEEL_BLUE, ORANGE, MED_BLUE,
        YELLOW, GREEN, RED, RED, PURPLE,
    ]

    ws.row_dimensions[4].height = 18
    ws.row_dimensions[5].height = 45
    ws.row_dimensions[6].height = 8

    for i, (header, formula, color) in enumerate(zip(metrics_headers, metrics_formulas, metric_colors)):
        col = i + 1
        ws.column_dimensions[get_column_letter(col)].width = 16

        # Header
        h_cell = ws.cell(row=4, column=col, value=header)
        h_cell.font = Font(name="Calibri", size=9, bold=True, color=WHITE)
        h_cell.fill = PatternFill(start_color=color, end_color=color, fill_type="solid")
        h_cell.alignment = Alignment(horizontal="center", vertical="center")
        h_cell.border = thin_border

        # Value
        v_cell = ws.cell(row=5, column=col, value=formula)
        v_cell.font = Font(name="Calibri", size=22, bold=True, color=color)
        v_cell.alignment = Alignment(horizontal="center", vertical="center")
        v_cell.border = thin_border

    # ── SECTION 2: Status Breakdown (row 8+) ──
    row_start = 8
    ws.merge_cells(f"A{row_start}:C{row_start}")
    sec2_title = ws[f"A{row_start}"]
    sec2_title.value = "STATUS BREAKDOWN"
    sec2_title.font = Font(name="Calibri", size=12, bold=True, color=WHITE)
    sec2_title.fill = PatternFill(start_color=DARK_BLUE, end_color=DARK_BLUE, fill_type="solid")
    sec2_title.alignment = Alignment(horizontal="center", vertical="center")
    ws[f"B{row_start}"].fill = PatternFill(start_color=DARK_BLUE, end_color=DARK_BLUE, fill_type="solid")
    ws[f"C{row_start}"].fill = PatternFill(start_color=DARK_BLUE, end_color=DARK_BLUE, fill_type="solid")
    ws.row_dimensions[row_start].height = 28

    # Status | Count | % columns
    for col_idx, (hdr, w) in enumerate([("Status", 18), ("Count", 10), ("% of Total", 12)], 1):
        c = ws.cell(row=row_start + 1, column=col_idx, value=hdr)
        c.font = Font(name="Calibri", size=10, bold=True, color=WHITE)
        c.fill = PatternFill(start_color=MED_BLUE, end_color=MED_BLUE, fill_type="solid")
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = thin_border

    for i, status in enumerate(STATUSES):
        r = row_start + 2 + i
        fg, bg = STATUS_COLORS[status]

        name_cell = ws.cell(row=r, column=1, value=status)
        name_cell.font = Font(name="Calibri", size=10, bold=True, color=fg)
        name_cell.fill = PatternFill(start_color=bg, end_color=bg, fill_type="solid")
        name_cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        name_cell.border = thin_border

        count_cell = ws.cell(row=r, column=2)
        count_cell.value = f'=COUNTIF({tracker_sheet}!J{sr}:J{er},A{r})'
        count_cell.font = Font(name="Calibri", size=11, bold=True)
        count_cell.alignment = Alignment(horizontal="center", vertical="center")
        count_cell.border = thin_border

        pct_cell = ws.cell(row=r, column=3)
        total_formula = f'COUNTA({tracker_sheet}!J{sr}:J{er})'
        pct_cell.value = f'=IF({total_formula}=0,"",B{r}/{total_formula})'
        pct_cell.number_format = "0.0%"
        pct_cell.font = Font(name="Calibri", size=10)
        pct_cell.alignment = Alignment(horizontal="center", vertical="center")
        pct_cell.border = thin_border

    # ── SECTION 3: By Mode (row 8, column E-G) ──
    ws.merge_cells(f"E{row_start}:G{row_start}")
    sec3_title = ws[f"E{row_start}"]
    sec3_title.value = "BY TRANSPORT MODE"
    sec3_title.font = Font(name="Calibri", size=12, bold=True, color=WHITE)
    sec3_title.fill = PatternFill(start_color=DARK_BLUE, end_color=DARK_BLUE, fill_type="solid")
    sec3_title.alignment = Alignment(horizontal="center", vertical="center")
    ws[f"F{row_start}"].fill = PatternFill(start_color=DARK_BLUE, end_color=DARK_BLUE, fill_type="solid")
    ws[f"G{row_start}"].fill = PatternFill(start_color=DARK_BLUE, end_color=DARK_BLUE, fill_type="solid")

    for col_idx, (hdr, w) in enumerate([("Mode", 14), ("Count", 10), ("% of Total", 12)], 5):
        c = ws.cell(row=row_start + 1, column=col_idx, value=hdr)
        c.font = Font(name="Calibri", size=10, bold=True, color=WHITE)
        c.fill = PatternFill(start_color=MED_BLUE, end_color=MED_BLUE, fill_type="solid")
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = thin_border
        ws.column_dimensions[get_column_letter(col_idx)].width = w

    mode_colors = {
        "Road":       TEAL,
        "Sea":        MED_BLUE,
        "Air":        PURPLE,
        "Rail":       ORANGE,
        "Multimodal": DARK_GRAY,
    }
    for i, mode in enumerate(MODES):
        r = row_start + 2 + i
        mc = ws.cell(row=r, column=5, value=mode)
        mc.font = Font(name="Calibri", size=10, bold=True, color=mode_colors[mode])
        mc.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        mc.border = thin_border

        cnt = ws.cell(row=r, column=6)
        cnt.value = f'=COUNTIF({tracker_sheet}!I{sr}:I{er},E{r})'
        cnt.font = Font(name="Calibri", size=11, bold=True)
        cnt.alignment = Alignment(horizontal="center", vertical="center")
        cnt.border = thin_border

        pct = ws.cell(row=r, column=7)
        total_formula = f'COUNTA({tracker_sheet}!I{sr}:I{er})'
        pct.value = f'=IF({total_formula}=0,"",F{r}/{total_formula})'
        pct.number_format = "0.0%"
        pct.font = Font(name="Calibri", size=10)
        pct.alignment = Alignment(horizontal="center", vertical="center")
        pct.border = thin_border

    # ── SECTION 4: By Direction (row 8, column I-K) ──
    ws.merge_cells(f"I{row_start}:K{row_start}")
    sec4_title = ws[f"I{row_start}"]
    sec4_title.value = "BY DIRECTION"
    sec4_title.font = Font(name="Calibri", size=12, bold=True, color=WHITE)
    sec4_title.fill = PatternFill(start_color=DARK_BLUE, end_color=DARK_BLUE, fill_type="solid")
    sec4_title.alignment = Alignment(horizontal="center", vertical="center")
    ws[f"J{row_start}"].fill = PatternFill(start_color=DARK_BLUE, end_color=DARK_BLUE, fill_type="solid")
    ws[f"K{row_start}"].fill = PatternFill(start_color=DARK_BLUE, end_color=DARK_BLUE, fill_type="solid")

    for col_idx, (hdr, w) in enumerate([("Direction", 14), ("Count", 10), ("% of Total", 12)], 9):
        c = ws.cell(row=row_start + 1, column=col_idx, value=hdr)
        c.font = Font(name="Calibri", size=10, bold=True, color=WHITE)
        c.fill = PatternFill(start_color=MED_BLUE, end_color=MED_BLUE, fill_type="solid")
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = thin_border
        ws.column_dimensions[get_column_letter(col_idx)].width = w

    for i, direction in enumerate(DIRECTIONS):
        r = row_start + 2 + i
        dc = ws.cell(row=r, column=9, value=direction)
        dc.font = Font(name="Calibri", size=10, bold=True)
        dc.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        dc.border = thin_border

        cnt = ws.cell(row=r, column=10)
        cnt.value = f'=COUNTIF({tracker_sheet}!H{sr}:H{er},I{r})'
        cnt.font = Font(name="Calibri", size=11, bold=True)
        cnt.alignment = Alignment(horizontal="center", vertical="center")
        cnt.border = thin_border

        pct = ws.cell(row=r, column=11)
        total_formula = f'COUNTA({tracker_sheet}!H{sr}:H{er})'
        pct.value = f'=IF({total_formula}=0,"",J{r}/{total_formula})'
        pct.number_format = "0.0%"
        pct.font = Font(name="Calibri", size=10)
        pct.alignment = Alignment(horizontal="center", vertical="center")
        pct.border = thin_border

    # ── SECTION 5: By CS Rep (row 21+) ──
    rep_start = row_start + 2 + len(STATUSES) + 2
    ws.merge_cells(f"A{rep_start}:C{rep_start}")
    sec5_title = ws[f"A{rep_start}"]
    sec5_title.value = "BY CS REPRESENTATIVE"
    sec5_title.font = Font(name="Calibri", size=12, bold=True, color=WHITE)
    sec5_title.fill = PatternFill(start_color=DARK_BLUE, end_color=DARK_BLUE, fill_type="solid")
    sec5_title.alignment = Alignment(horizontal="center", vertical="center")
    ws[f"B{rep_start}"].fill = PatternFill(start_color=DARK_BLUE, end_color=DARK_BLUE, fill_type="solid")
    ws[f"C{rep_start}"].fill = PatternFill(start_color=DARK_BLUE, end_color=DARK_BLUE, fill_type="solid")

    for col_idx, hdr in enumerate(["CS Rep", "Active Shipments", "Delivered"], 1):
        c = ws.cell(row=rep_start + 1, column=col_idx, value=hdr)
        c.font = Font(name="Calibri", size=10, bold=True, color=WHITE)
        c.fill = PatternFill(start_color=MED_BLUE, end_color=MED_BLUE, fill_type="solid")
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = thin_border

    cs_reps = ["Ana Silva", "Rita Abreu", "Miguel Costa", "Sofia Lopes"]
    for i, rep in enumerate(cs_reps):
        r = rep_start + 2 + i
        rc = ws.cell(row=r, column=1, value=rep)
        rc.font = Font(name="Calibri", size=10)
        rc.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        rc.border = thin_border

        active = ws.cell(row=r, column=2)
        active.value = (
            f'=COUNTIFS({tracker_sheet}!L{sr}:L{er},A{r},{tracker_sheet}!J{sr}:J{er},"<>Delivered",'
            f'{tracker_sheet}!J{sr}:J{er},"<>Cancelled",{tracker_sheet}!J{sr}:J{er},"<>")'
        )
        active.font = Font(name="Calibri", size=11, bold=True)
        active.alignment = Alignment(horizontal="center", vertical="center")
        active.border = thin_border

        delivered = ws.cell(row=r, column=3)
        delivered.value = f'=COUNTIFS({tracker_sheet}!L{sr}:L{er},A{r},{tracker_sheet}!J{sr}:J{er},"Delivered")'
        delivered.font = Font(name="Calibri", size=11, bold=True, color=GREEN)
        delivered.alignment = Alignment(horizontal="center", vertical="center")
        delivered.border = thin_border

    # ── SECTION 6: Priority breakdown (next to CS rep) ──
    ws.merge_cells(f"E{rep_start}:G{rep_start}")
    sec6_title = ws[f"E{rep_start}"]
    sec6_title.value = "BY PRIORITY (ACTIVE ONLY)"
    sec6_title.font = Font(name="Calibri", size=12, bold=True, color=WHITE)
    sec6_title.fill = PatternFill(start_color=DARK_BLUE, end_color=DARK_BLUE, fill_type="solid")
    sec6_title.alignment = Alignment(horizontal="center", vertical="center")
    ws[f"F{rep_start}"].fill = PatternFill(start_color=DARK_BLUE, end_color=DARK_BLUE, fill_type="solid")
    ws[f"G{rep_start}"].fill = PatternFill(start_color=DARK_BLUE, end_color=DARK_BLUE, fill_type="solid")

    for col_idx, hdr in enumerate(["Priority", "Count", "% of Active"], 5):
        c = ws.cell(row=rep_start + 1, column=col_idx, value=hdr)
        c.font = Font(name="Calibri", size=10, bold=True, color=WHITE)
        c.fill = PatternFill(start_color=MED_BLUE, end_color=MED_BLUE, fill_type="solid")
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = thin_border

    prio_fmt_colors = {"Urgent": RED, "High": ORANGE, "Normal": MED_BLUE, "Low": DARK_GRAY}
    for i, prio in enumerate(PRIORITIES):
        r = rep_start + 2 + i
        pc = ws.cell(row=r, column=5, value=prio)
        pc.font = Font(name="Calibri", size=10, bold=True, color=prio_fmt_colors[prio])
        pc.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        pc.border = thin_border

        cnt = ws.cell(row=r, column=6)
        cnt.value = (
            f'=COUNTIFS({tracker_sheet}!K{sr}:K{er},E{r},'
            f'{tracker_sheet}!J{sr}:J{er},"<>Delivered",'
            f'{tracker_sheet}!J{sr}:J{er},"<>Cancelled",'
            f'{tracker_sheet}!J{sr}:J{er},"<>")'
        )
        cnt.font = Font(name="Calibri", size=11, bold=True)
        cnt.alignment = Alignment(horizontal="center", vertical="center")
        cnt.border = thin_border

        pct = ws.cell(row=r, column=7)
        # active total is in dashboard cell A5
        pct.value = f'=IF($A$5=0,"",F{r}/$A$5)'
        pct.number_format = "0.0%"
        pct.font = Font(name="Calibri", size=10)
        pct.alignment = Alignment(horizontal="center", vertical="center")
        pct.border = thin_border

    ws.freeze_panes = "A3"
    return ws


# ═══════════════════════════════════════════════════════════════
# SHEET 3: INSTRUCTIONS
# ═══════════════════════════════════════════════════════════════

def build_instructions(wb):
    ws = wb.create_sheet("Instructions")
    ws.sheet_properties.tabColor = TEAL

    ws.column_dimensions["A"].width = 3
    ws.column_dimensions["B"].width = 85

    # Title
    ws.merge_cells("A1:B1")
    t = ws["A1"]
    t.value = "HOW TO USE THE SHIPMENT TRACKER"
    t.font = Font(name="Calibri", size=16, bold=True, color=WHITE)
    t.fill = PatternFill(start_color=NAVY, end_color=NAVY, fill_type="solid")
    t.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 40

    instructions = [
        ("GETTING STARTED", [
            'Go to the "Shipment Tracker" tab to enter and track shipments.',
            'Each row = one shipment. Fill in columns B through U.',
            'Columns V, W, and X are automatic formulas — do NOT edit them.',
            'The Dashboard tab updates automatically as you enter data.',
        ]),
        ("CREATING A NEW SHIPMENT", [
            'Find the next empty row in the Shipment Tracker.',
            'Enter a Shipment ID (e.g., SHP-2025013). Keep the format consistent.',
            'Fill in Booking Date, Customer, Origin, Destination.',
            'Use the dropdown in column H to select Import/Export/Cross-Trade.',
            'Use the dropdown in column I to select transport mode (Road, Sea, Air, etc.).',
            'Set Status to "Booked" and Priority to the appropriate level.',
            'Add your name as CS Rep (column L) and assign an Ops Agent (column M).',
            'Enter ETD and ETA when known.',
        ]),
        ("UPDATING A SHIPMENT", [
            'Change the Status dropdown as the shipment progresses.',
            'Status flow: Booked > Docs Pending > Picked Up > In Transit > At Customs > Customs Cleared > Out for Delivery > Delivered.',
            'Fill in ATD (Actual Time of Departure) once the cargo actually departs.',
            'Fill in ATA (Actual Time of Arrival) once delivered.',
            'ALWAYS update column S (Last Update) and T (Updated By) when making changes!',
            'Add any relevant notes in column U — this is your communication log.',
        ]),
        ("UNDERSTANDING THE ALERTS (Column X)", [
            '"OVERDUE" (red) — ETA has passed and shipment is not marked Delivered.',
            '"ETA APPROACHING" (orange) — ETA is within the next 2 days.',
            '"NO UPDATE 3+ DAYS" (purple) — No one has updated this shipment in 3+ days.',
            'Check your alerts daily! Filter column X to see all flagged shipments.',
        ]),
        ("UNDERSTANDING THE COLORS", [
            'Status column changes color automatically based on the selected status.',
            'Priority: Urgent = red background, High = light red, Normal = white, Low = gray.',
            'Days Since Update: 1-2 days = orange, 3+ days = red.',
            'Overdue shipments get a red border on the entire row.',
        ]),
        ("USING FILTERS", [
            'The header row has AutoFilter enabled — click the dropdown arrows.',
            'Filter by Status to see only "In Transit" shipments, for example.',
            'Filter by CS Rep to see only your shipments.',
            'Filter by Priority to focus on Urgent/High items first.',
            'Filter by Alert to see all shipments needing attention.',
        ]),
        ("TIPS FOR YOUR DAILY WORKFLOW", [
            'Start your day by filtering the Alert column for any flagged shipments.',
            'Update the Last Update date every time you touch a shipment.',
            'Use the Dashboard tab in team meetings for a quick overview.',
            'Keep Notes/Actions updated so anyone on the team can pick up where you left off.',
            'When a shipment is Delivered, fill in the ATA and add "POD received" in notes.',
        ]),
    ]

    current_row = 3
    for section_title, items in instructions:
        ws.merge_cells(f"A{current_row}:B{current_row}")
        sc = ws[f"A{current_row}"]
        sc.value = section_title
        sc.font = Font(name="Calibri", size=12, bold=True, color=WHITE)
        sc.fill = PatternFill(start_color=MED_BLUE, end_color=MED_BLUE, fill_type="solid")
        sc.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[current_row].height = 28
        current_row += 1

        for item in items:
            ws.cell(row=current_row, column=1).value = ""
            c = ws.cell(row=current_row, column=2, value=item)
            c.font = Font(name="Calibri", size=10)
            c.alignment = Alignment(vertical="center", wrap_text=True)
            ws.row_dimensions[current_row].height = 22
            current_row += 1

        current_row += 1  # blank row between sections

    # ── Status Legend ──
    ws.merge_cells(f"A{current_row}:B{current_row}")
    lg = ws[f"A{current_row}"]
    lg.value = "STATUS LEGEND"
    lg.font = Font(name="Calibri", size=12, bold=True, color=WHITE)
    lg.fill = PatternFill(start_color=MED_BLUE, end_color=MED_BLUE, fill_type="solid")
    lg.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[current_row].height = 28
    current_row += 1

    for status in STATUSES:
        fg, bg = STATUS_COLORS[status]
        c = ws.cell(row=current_row, column=2, value=status)
        c.font = Font(name="Calibri", size=10, bold=True, color=fg)
        c.fill = PatternFill(start_color=bg, end_color=bg, fill_type="solid")
        c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        c.border = thin_border
        ws.row_dimensions[current_row].height = 22
        current_row += 1

    ws.freeze_panes = "A2"
    return ws


# ═══════════════════════════════════════════════════════════════
# MAIN
# ═══════════════════════════════════════════════════════════════

def main():
    wb = openpyxl.Workbook()

    print("Building Shipment Tracker sheet...")
    ws, first_data, last_data, header_row = build_tracker_sheet(wb)

    print("Inserting sample data...")
    insert_sample_data(ws, first_data)

    print("Building Dashboard...")
    build_dashboard(wb, first_data, last_data)

    print("Building Instructions sheet...")
    build_instructions(wb)

    print(f"Saving to {OUTPUT_FILE}...")
    wb.save(OUTPUT_FILE)
    print(f"Done! Workbook saved: {OUTPUT_FILE}")
    print(f"  - {DATA_ROWS} data rows available")
    print(f"  - {SAMPLE_ROWS} sample shipments pre-filled")
    print(f"  - 3 sheets: Shipment Tracker | Dashboard | Instructions")


if __name__ == "__main__":
    main()
