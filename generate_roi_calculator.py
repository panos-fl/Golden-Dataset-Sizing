#!/usr/bin/env python3
"""
Verizon Billing Operations AI Agent — ROI Calculator
Generates a McKinsey-styled Excel workbook with the same structure as the HTML calculator.

Sheets:
  1. Call Types & Inputs    – All call type data + editable assumptions
  2. Containment Model      – 3-path financial model per call type
  3. Resolution Credits     – Credit/resolution savings for eligible types
  4. Impact Summary         – Aggregate results, charts, sensitivity
  5. Realization Schedule   – Quarterly ramp and cumulative value
"""

import openpyxl
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side, numbers
)
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, Reference, LineChart
from openpyxl.chart.series import DataPoint
from openpyxl.chart.label import DataLabelList
from copy import copy

# ═══════════════════════════════════════════════════════════════════════════
# COLOR PALETTE — McKinsey aesthetic: white, navy, blue accents
# ═══════════════════════════════════════════════════════════════════════════
class C:
    WHITE = "FFFFFF"
    NAVY = "003366"
    DARK_BLUE = "0D2240"
    MCKINSEY_BLUE = "0051A5"
    LIGHT_BLUE = "4A90D9"
    PALE_BLUE = "D6E4F0"
    ICE_BLUE = "EBF1F8"
    TEAL = "2E8B8B"
    GREEN = "1A7A3A"
    AMBER = "D4850A"
    RED = "C0392B"
    LIGHT_GRAY = "F5F6F8"
    MID_GRAY = "E0E3E8"
    TEXT = "1A1A2E"
    SUBTEXT = "5A6678"
    MUTED = "8899AA"

# ═══════════════════════════════════════════════════════════════════════════
# REUSABLE STYLES
# ═══════════════════════════════════════════════════════════════════════════
FONT_TITLE = Font(name="Calibri", size=18, bold=True, color=C.DARK_BLUE)
FONT_SECTION = Font(name="Calibri", size=13, bold=True, color=C.MCKINSEY_BLUE)
FONT_SUBSECTION = Font(name="Calibri", size=11, bold=True, color=C.DARK_BLUE)
FONT_HEADER = Font(name="Calibri", size=10, bold=True, color=C.WHITE)
FONT_HEADER_DARK = Font(name="Calibri", size=10, bold=True, color=C.DARK_BLUE)
FONT_BODY = Font(name="Calibri", size=10, color=C.TEXT)
FONT_BODY_BOLD = Font(name="Calibri", size=10, bold=True, color=C.TEXT)
FONT_SMALL = Font(name="Calibri", size=9, color=C.SUBTEXT)
FONT_METRIC_LG = Font(name="Calibri", size=22, bold=True, color=C.MCKINSEY_BLUE)
FONT_METRIC_SM = Font(name="Calibri", size=14, bold=True, color=C.MCKINSEY_BLUE)
FONT_METRIC_TEAL = Font(name="Calibri", size=14, bold=True, color=C.TEAL)
FONT_METRIC_GREEN = Font(name="Calibri", size=14, bold=True, color=C.GREEN)
FONT_METRIC_AMBER = Font(name="Calibri", size=14, bold=True, color=C.AMBER)
FONT_METRIC_RED = Font(name="Calibri", size=14, bold=True, color=C.RED)
FONT_INPUT = Font(name="Calibri", size=10, color=C.MCKINSEY_BLUE, bold=True)
FONT_NOTE = Font(name="Calibri", size=9, italic=True, color=C.MUTED)

FILL_NAVY = PatternFill(start_color=C.NAVY, end_color=C.NAVY, fill_type="solid")
FILL_DARK_BLUE = PatternFill(start_color=C.DARK_BLUE, end_color=C.DARK_BLUE, fill_type="solid")
FILL_MCKINSEY = PatternFill(start_color=C.MCKINSEY_BLUE, end_color=C.MCKINSEY_BLUE, fill_type="solid")
FILL_PALE_BLUE = PatternFill(start_color=C.PALE_BLUE, end_color=C.PALE_BLUE, fill_type="solid")
FILL_ICE = PatternFill(start_color=C.ICE_BLUE, end_color=C.ICE_BLUE, fill_type="solid")
FILL_WHITE = PatternFill(start_color=C.WHITE, end_color=C.WHITE, fill_type="solid")
FILL_LIGHT_GRAY = PatternFill(start_color=C.LIGHT_GRAY, end_color=C.LIGHT_GRAY, fill_type="solid")
FILL_INPUT = PatternFill(start_color="FFF9E6", end_color="FFF9E6", fill_type="solid")

THIN_BORDER = Border(
    left=Side(style="thin", color=C.MID_GRAY),
    right=Side(style="thin", color=C.MID_GRAY),
    top=Side(style="thin", color=C.MID_GRAY),
    bottom=Side(style="thin", color=C.MID_GRAY),
)
BOTTOM_BORDER = Border(bottom=Side(style="thin", color=C.MID_GRAY))
THICK_BOTTOM = Border(bottom=Side(style="medium", color=C.MCKINSEY_BLUE))

ALIGN_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
ALIGN_LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)
ALIGN_RIGHT = Alignment(horizontal="right", vertical="center")

NUM_COMMA = '#,##0'
NUM_DOLLAR = '$#,##0'
NUM_DOLLAR_M = '$#,##0.0,,"M"'
NUM_PCT = '0%'
NUM_PCT1 = '0.0%'
NUM_DECIMAL = '#,##0.0'

# ═══════════════════════════════════════════════════════════════════════════
# CALL TYPE RAW DATA
# ═══════════════════════════════════════════════════════════════════════════
CALL_TYPE_RAW_DATA = [
    ("Billing", "Bill Explanation", 4514301, 1528),
    ("Billing", "Bill Dispute", 1658521, 2004),
    ("Billing", "High Bill", 855072, 1657),
    ("Billing", "Balance Enquiry", 551133, 865),
    ("Billing", "Waive Charges", 303877, 1217),
    ("Billing", "Bill Error/Issues", 233943, 1523),
    ("Billing", "Credit Adjustment Status", 152236, 1286),
    ("Billing", "Specific Charge Inquiry", 147598, 1222),
    ("Billing", "Dispute Charges", 134101, 1514),
    ("Billing", "Reduce Bill", 125593, 1506),
    ("Billing", "Bill Not Received", 4148, 1057),
    ("Billing", "Bill to Account Option", 3225, 994),
    ("Troubleshooting", "Call Trouble", 536455, 1238),
    ("Troubleshooting", "Apps/Features Trouble", 474879, 1575),
    ("Troubleshooting", "Data/Internet Connectivity", 453621, 1399),
    ("Troubleshooting", "Troubleshoot - General", 442580, 1390),
    ("Troubleshooting", "Network Signal Problem", 268248, 1565),
    ("Troubleshooting", "Service Issues", 236534, 1543),
    ("Troubleshooting", "Device Issues", 187505, 1464),
    ("Troubleshooting", "Trouble Messaging", 162096, 1303),
    ("Troubleshooting", "Network Outage", 146503, 1076),
    ("Troubleshooting", "Voice Mail Issue", 146167, 1163),
    ("Troubleshooting", "Network Extender", 135706, 1532),
    ("Troubleshooting", "General Troubleshoot Inquiry", 122164, 1203),
    ("Troubleshooting", "Wifi Trouble", 120360, 1451),
    ("Troubleshooting", "Sim Card Trouble", 88497, 1800),
    ("Troubleshooting", "Hotspot Issues", 81480, 1241),
    ("Troubleshooting", "Voice Issues", 65706, 680),
    ("Troubleshooting", "Accessories Trouble", 55153, 1602),
    ("Troubleshooting", "Device Screen Trouble", 54824, 1388),
    ("Troubleshooting", "Email Trouble", 45670, 1609),
    ("Troubleshooting", "Vz App Issue", 35801, 1717),
    ("Troubleshooting", "Battery Issues", 19255, 1447),
    ("Troubleshooting", "Call Forwarding Issues", 17879, 1100),
    ("Troubleshooting", "Create SDR Ticket", 16983, 1880),
    ("Troubleshooting", "Device Sound Issues", 15682, 1086),
    ("Troubleshooting", "Cloud Issue", 10077, 1760),
    ("Troubleshooting", "Bluetooth Trouble", 9603, 1277),
    ("Troubleshooting", "Slow Speed Issues", 8965, 1421),
    ("Troubleshooting", "Wifi Calling Issues", 7023, 1388),
    ("Troubleshooting", "Screen Trouble", 6479, 1207),
    ("Troubleshooting", "Slow Speed", 6407, 1562),
    ("Troubleshooting", "Trouble Ticket Status", 4917, 1267),
]

DEFAULT_ASSUMPTIONS = {
    "Bill Explanation": (70, 78, 35, 12, 5, 2, 70),
    "Bill Dispute": (35, 48, 30, 8, 30, 18, 35),
    "High Bill": (55, 62, 30, 10, 25, 15, 35),
    "Balance Enquiry": (80, 92, 40, 10, None, None, None),
    "Waive Charges": (45, 55, 30, 10, 25, 14, 45),
    "Bill Error/Issues": (50, 58, 30, 10, 20, 10, 55),
    "Credit Adjustment Status": (70, 88, 35, 10, None, None, None),
    "Specific Charge Inquiry": (65, 72, 35, 12, 8, 4, 65),
    "Dispute Charges": (40, 52, 30, 8, 28, 16, 40),
    "Reduce Bill": (35, 45, 25, 8, 22, 14, 25),
    "Bill Not Received": (75, 88, 35, 10, None, None, None),
    "Bill to Account Option": (60, 78, 30, 10, None, None, None),
    "Call Trouble": (40, 50, 30, 10, None, None, None),
    "Apps/Features Trouble": (45, 55, 35, 10, None, None, None),
    "Data/Internet Connectivity": (40, 50, 30, 10, None, None, None),
    "Troubleshoot - General": (45, 55, 35, 10, None, None, None),
    "Network Signal Problem": (35, 42, 25, 8, None, None, None),
    "Service Issues": (35, 45, 30, 8, None, None, None),
    "Device Issues": (35, 45, 30, 8, None, None, None),
    "Trouble Messaging": (50, 60, 35, 10, None, None, None),
    "Network Outage": (65, 90, 40, 12, None, None, None),
    "Voice Mail Issue": (60, 82, 35, 10, None, None, None),
    "Network Extender": (40, 50, 30, 10, None, None, None),
    "General Troubleshoot Inquiry": (50, 58, 35, 10, None, None, None),
    "Wifi Trouble": (50, 58, 35, 10, None, None, None),
    "Sim Card Trouble": (40, 48, 30, 10, None, None, None),
    "Hotspot Issues": (50, 58, 35, 10, None, None, None),
    "Voice Issues": (40, 50, 30, 10, None, None, None),
    "Accessories Trouble": (45, 55, 30, 10, None, None, None),
    "Device Screen Trouble": (35, 42, 25, 8, None, None, None),
    "Email Trouble": (55, 62, 35, 10, None, None, None),
    "Vz App Issue": (55, 62, 35, 10, None, None, None),
    "Battery Issues": (40, 48, 30, 10, None, None, None),
    "Call Forwarding Issues": (55, 65, 35, 10, None, None, None),
    "Create SDR Ticket": (30, 40, 25, 8, None, None, None),
    "Device Sound Issues": (40, 48, 30, 10, None, None, None),
    "Cloud Issue": (45, 52, 30, 10, None, None, None),
    "Bluetooth Trouble": (50, 58, 35, 10, None, None, None),
    "Slow Speed Issues": (40, 48, 30, 10, None, None, None),
    "Wifi Calling Issues": (45, 52, 30, 10, None, None, None),
    "Screen Trouble": (35, 42, 25, 8, None, None, None),
    "Slow Speed": (40, 48, 30, 10, None, None, None),
    "Trouble Ticket Status": (65, 82, 40, 10, None, None, None),
}

FALLBACK = (40, 50, 30, 10, None, None, None)

FTE_HOURS_PER_YEAR = 1800
DEFAULT_CSR_RATE = 45
DEFAULT_QUARTERS_TO_SS = 6


# ═══════════════════════════════════════════════════════════════════════════
# HELPER FUNCTIONS
# ═══════════════════════════════════════════════════════════════════════════
def style_range(ws, row, col_start, col_end, font=None, fill=None, alignment=None,
                border=None, number_format=None):
    """Apply styling to a range of cells in a single row."""
    for c in range(col_start, col_end + 1):
        cell = ws.cell(row=row, column=c)
        if font:
            cell.font = font
        if fill:
            cell.fill = fill
        if alignment:
            cell.alignment = alignment
        if border:
            cell.border = border
        if number_format:
            cell.number_format = number_format


def write_header_row(ws, row, headers, col_start=1, widths=None):
    """Write a styled header row."""
    for i, h in enumerate(headers):
        col = col_start + i
        cell = ws.cell(row=row, column=col, value=h)
        cell.font = FONT_HEADER
        cell.fill = FILL_DARK_BLUE
        cell.alignment = ALIGN_CENTER
        cell.border = THIN_BORDER
        if widths and i < len(widths):
            ws.column_dimensions[get_column_letter(col)].width = widths[i]


def write_section_title(ws, row, col, title, merge_end=None):
    """Write a section title with optional merge."""
    cell = ws.cell(row=row, column=col, value=title)
    cell.font = FONT_SECTION
    cell.alignment = ALIGN_LEFT
    if merge_end:
        ws.merge_cells(start_row=row, start_column=col,
                       end_row=row, end_column=merge_end)


def write_metric_box(ws, row, col, label, value, fmt=NUM_DOLLAR,
                     font=FONT_METRIC_SM, width=2):
    """Write a label + big metric value in a box."""
    # Label
    cell_l = ws.cell(row=row, column=col, value=label)
    cell_l.font = FONT_SMALL
    cell_l.alignment = ALIGN_CENTER
    cell_l.fill = FILL_ICE
    cell_l.border = THIN_BORDER
    if width > 1:
        ws.merge_cells(start_row=row, start_column=col,
                       end_row=row, end_column=col + width - 1)
    # Value
    cell_v = ws.cell(row=row + 1, column=col, value=value)
    cell_v.font = font
    cell_v.alignment = ALIGN_CENTER
    cell_v.fill = FILL_ICE
    cell_v.border = THIN_BORDER
    if isinstance(fmt, str):
        cell_v.number_format = fmt
    if width > 1:
        ws.merge_cells(start_row=row + 1, start_column=col,
                       end_row=row + 1, end_column=col + width - 1)


def set_sheet_white(ws, max_col=20, max_row=100):
    """Set background white for entire visible area."""
    ws.sheet_properties.tabColor = C.MCKINSEY_BLUE
    for r in range(1, max_row + 1):
        for c_idx in range(1, max_col + 1):
            ws.cell(row=r, column=c_idx).fill = FILL_WHITE


def col_letter(n):
    return get_column_letter(n)


# ═══════════════════════════════════════════════════════════════════════════
# SHEET 1: CALL TYPES & INPUTS
# ═══════════════════════════════════════════════════════════════════════════
def build_sheet_inputs(wb):
    ws = wb.active
    ws.title = "Call Types & Inputs"
    set_sheet_white(ws, max_col=16, max_row=60)

    # Title
    ws.merge_cells("B2:K2")
    cell = ws.cell(row=2, column=2, value="Verizon Billing Operations AI Agent — ROI Calculator")
    cell.font = FONT_TITLE
    cell.alignment = ALIGN_LEFT

    ws.merge_cells("B3:K3")
    cell = ws.cell(row=3, column=2, value="Call Type Data & Editable Assumptions")
    cell.font = Font(name="Calibri", size=11, color=C.SUBTEXT)

    # Global inputs
    r = 5
    ws.cell(row=r, column=2, value="Global Inputs").font = FONT_SECTION

    r = 6
    ws.cell(row=r, column=2, value="CSR Fully-Loaded Rate ($/hr)").font = FONT_BODY
    cell = ws.cell(row=r, column=4, value=DEFAULT_CSR_RATE)
    cell.font = FONT_INPUT
    cell.fill = FILL_INPUT
    cell.border = THIN_BORDER
    cell.number_format = NUM_DOLLAR

    r = 7
    ws.cell(row=r, column=2, value="Quarters to Steady State").font = FONT_BODY
    cell = ws.cell(row=r, column=4, value=DEFAULT_QUARTERS_TO_SS)
    cell.font = FONT_INPUT
    cell.fill = FILL_INPUT
    cell.border = THIN_BORDER

    r = 8
    ws.cell(row=r, column=2, value="FTE Hours / Year").font = FONT_BODY
    cell = ws.cell(row=r, column=4, value=FTE_HOURS_PER_YEAR)
    cell.font = FONT_BODY
    cell.number_format = NUM_COMMA

    # Named references for global inputs
    csr_rate_ref = f"'Call Types & Inputs'!$D$6"
    quarters_ref = f"'Call Types & Inputs'!$D$7"
    fte_hrs_ref = f"'Call Types & Inputs'!$D$8"

    # Call type table
    r = 10
    ws.cell(row=r, column=2, value="Call Type Data & Assumptions").font = FONT_SECTION
    ws.cell(row=r + 1, column=2,
            value="Yellow cells are editable inputs. Adjust to model different scenarios.").font = FONT_NOTE

    r = 12
    headers = [
        "Category", "Call Type", "Annual Calls", "AHT (sec)", "AHT (min)",
        "Route-to-AI %", "Containment %", "Escalation AHT Red %", "Copilot AHT Red %",
        "Curr Avg Credit ($)", "AI Avg Credit ($)", "Discretionary %"
    ]
    widths = [14, 28, 14, 12, 10, 14, 14, 18, 16, 16, 16, 14]
    write_header_row(ws, r, headers, col_start=2, widths=widths)

    data_start_row = r + 1
    for i, (cat, name, calls, aht_s) in enumerate(CALL_TYPE_RAW_DATA):
        row = data_start_row + i
        assumptions = DEFAULT_ASSUMPTIONS.get(name, FALLBACK)
        route, contain, esc_red, cop_red, curr_cr, ai_cr, disc = assumptions

        is_billing = cat == "Billing"
        row_fill = FILL_WHITE if i % 2 == 0 else FILL_LIGHT_GRAY

        vals = [
            cat, name, calls, aht_s, round(aht_s / 60, 1),
            route / 100, contain / 100, esc_red / 100, cop_red / 100,
            curr_cr if curr_cr is not None else "",
            ai_cr if ai_cr is not None else "",
            disc / 100 if disc is not None else "",
        ]
        fmts = [
            None, None, NUM_COMMA, NUM_COMMA, NUM_DECIMAL,
            NUM_PCT, NUM_PCT, NUM_PCT, NUM_PCT,
            NUM_DOLLAR, NUM_DOLLAR, NUM_PCT,
        ]

        for j, (val, fmt) in enumerate(zip(vals, fmts)):
            col = 2 + j
            cell = ws.cell(row=row, column=col, value=val)
            cell.font = FONT_BODY
            cell.fill = row_fill
            cell.border = THIN_BORDER
            cell.alignment = ALIGN_CENTER if j >= 2 else ALIGN_LEFT
            if fmt:
                cell.number_format = fmt
            # Mark editable cells (columns F through M -> indices 5-11)
            if j >= 5:
                cell.fill = FILL_INPUT
                cell.font = FONT_INPUT

    data_end_row = data_start_row + len(CALL_TYPE_RAW_DATA) - 1

    # Summary row
    sr = data_end_row + 1
    ws.cell(row=sr, column=2, value="TOTAL").font = FONT_BODY_BOLD
    ws.cell(row=sr, column=2).fill = FILL_PALE_BLUE
    ws.cell(row=sr, column=2).border = THIN_BORDER
    for col_idx in range(3, 14):
        ws.cell(row=sr, column=col_idx).fill = FILL_PALE_BLUE
        ws.cell(row=sr, column=col_idx).border = THIN_BORDER
    # Sum annual calls
    cell = ws.cell(row=sr, column=4,
                   value=f"=SUM(D{data_start_row}:D{data_end_row})")
    cell.font = FONT_BODY_BOLD
    cell.number_format = NUM_COMMA
    cell.fill = FILL_PALE_BLUE
    cell.alignment = ALIGN_CENTER

    return data_start_row, data_end_row, csr_rate_ref, quarters_ref, fte_hrs_ref


# ═══════════════════════════════════════════════════════════════════════════
# SHEET 2: CONTAINMENT MODEL (3-path calculation)
# ═══════════════════════════════════════════════════════════════════════════
def build_sheet_containment(wb, data_start, data_end, csr_ref):
    ws = wb.create_sheet("Containment Model")
    set_sheet_white(ws, max_col=22, max_row=60)

    ws.merge_cells("B2:P2")
    ws.cell(row=2, column=2, value="Three-Path Containment Model").font = FONT_TITLE

    ws.merge_cells("B3:P3")
    ws.cell(row=3, column=2,
            value="Each call follows one of three paths: Contained (fully resolved by AI), "
                  "Escalated (AI pre-processes, hands to human), or Copilot (human handles, AI assists)."
            ).font = FONT_NOTE

    r = 5
    headers = [
        "Category", "Call Type", "Annual Calls", "AHT (hrs)",
        "Route-to-AI %", "Containment %", "Esc AHT Red %", "Copilot AHT Red %",
        "Contained Calls", "Escalated Calls", "Copilot Calls",
        "Current Cost ($)", "Future Cost ($)", "Handling Savings ($)",
        "Effective Containment", "FTEs Freed"
    ]
    widths = [14, 28, 14, 10, 13, 13, 13, 14, 14, 14, 14, 16, 16, 16, 16, 12]
    write_header_row(ws, r, headers, col_start=2, widths=widths)

    inp = "'Call Types & Inputs'"
    for i in range(len(CALL_TYPE_RAW_DATA)):
        row = r + 1 + i
        src = data_start + i  # row in input sheet
        row_fill = FILL_WHITE if i % 2 == 0 else FILL_LIGHT_GRAY

        # A: Category (col B=2)
        ws.cell(row=row, column=2,
                value=f"={inp}!B{src}").font = FONT_BODY
        # B: Call Type (col C=3)
        ws.cell(row=row, column=3,
                value=f"={inp}!C{src}").font = FONT_BODY
        # C: Annual Calls (col D=4)
        ws.cell(row=row, column=4,
                value=f"={inp}!D{src}").number_format = NUM_COMMA
        # D: AHT hours (col E=5) = AHT_sec / 3600
        ws.cell(row=row, column=5,
                value=f"={inp}!E{src}/3600").number_format = "0.000"
        # E: Route-to-AI % (col F=6)
        ws.cell(row=row, column=6,
                value=f"={inp}!G{src}").number_format = NUM_PCT
        # F: Containment % (col G=7)
        ws.cell(row=row, column=7,
                value=f"={inp}!H{src}").number_format = NUM_PCT
        # G: Esc AHT Red % (col H=8)
        ws.cell(row=row, column=8,
                value=f"={inp}!I{src}").number_format = NUM_PCT
        # H: Copilot AHT Red % (col I=9)
        ws.cell(row=row, column=9,
                value=f"={inp}!J{src}").number_format = NUM_PCT

        # I: Contained Calls = Annual * Route% * Containment%
        ws.cell(row=row, column=10,
                value=f"=D{row}*F{row}*G{row}").number_format = NUM_COMMA
        # J: Escalated Calls = Annual * Route% * (1-Containment%)
        ws.cell(row=row, column=11,
                value=f"=D{row}*F{row}*(1-G{row})").number_format = NUM_COMMA
        # K: Copilot Calls = Annual - Routed
        ws.cell(row=row, column=12,
                value=f"=D{row}-D{row}*F{row}").number_format = NUM_COMMA

        # L: Current Cost = Annual * AHT_hrs * CSR_rate
        ws.cell(row=row, column=13,
                value=f"=D{row}*E{row}*{csr_ref}").number_format = NUM_DOLLAR
        # M: Future Cost = Escalated*AHT*(1-EscRed)*Rate + Copilot*AHT*(1-CopRed)*Rate
        ws.cell(row=row, column=14,
                value=f"=K{row}*E{row}*(1-H{row})*{csr_ref}+L{row}*E{row}*(1-I{row})*{csr_ref}"
                ).number_format = NUM_DOLLAR
        # N: Handling Savings = Current - Future
        ws.cell(row=row, column=15,
                value=f"=M{row}-N{row}").number_format = NUM_DOLLAR
        # O: Effective Containment = Contained / Annual
        ws.cell(row=row, column=16,
                value=f"=IF(D{row}>0,J{row}/D{row},0)").number_format = NUM_PCT1
        # P: FTEs Freed = (CurrentCost/Rate - FutureCost/Rate) / FTE_hours
        ws.cell(row=row, column=17,
                value=f"=(M{row}/{csr_ref}-N{row}/{csr_ref})/{FTE_HOURS_PER_YEAR}"
                ).number_format = NUM_DECIMAL

        # Apply row styling
        for c in range(2, 18):
            cell = ws.cell(row=row, column=c)
            if not cell.font or cell.font == Font():
                cell.font = FONT_BODY
            cell.fill = row_fill
            cell.border = THIN_BORDER
            cell.alignment = ALIGN_CENTER if c >= 4 else ALIGN_LEFT

    # Total row
    end = r + len(CALL_TYPE_RAW_DATA)
    start = r + 1
    tr = end + 1
    ws.cell(row=tr, column=2, value="TOTAL").font = FONT_BODY_BOLD
    for c in range(2, 18):
        ws.cell(row=tr, column=c).fill = FILL_PALE_BLUE
        ws.cell(row=tr, column=c).border = THIN_BORDER
    for c in [4, 10, 11, 12, 13, 14, 15, 17]:  # summable columns
        col_l = col_letter(c)
        ws.cell(row=tr, column=c,
                value=f"=SUM({col_l}{start}:{col_l}{end})").font = FONT_BODY_BOLD
        ws.cell(row=tr, column=c).number_format = NUM_DOLLAR if c >= 13 else NUM_COMMA
        if c == 17:
            ws.cell(row=tr, column=c).number_format = NUM_DECIMAL
    # Effective containment total
    ws.cell(row=tr, column=16,
            value=f"=IF(D{tr}>0,J{tr}/D{tr},0)").number_format = NUM_PCT1

    return start, end


# ═══════════════════════════════════════════════════════════════════════════
# SHEET 3: RESOLUTION CREDITS
# ═══════════════════════════════════════════════════════════════════════════
def build_sheet_resolution(wb, data_start, data_end):
    ws = wb.create_sheet("Resolution Credits")
    set_sheet_white(ws, max_col=16, max_row=30)

    ws.merge_cells("B2:L2")
    ws.cell(row=2, column=2,
            value="Resolution Credit Savings").font = FONT_TITLE
    ws.merge_cells("B3:L3")
    ws.cell(row=3, column=2,
            value="Only the discretionary portion of credits can be reduced by AI. "
                  "Policy-required credits remain unchanged."
            ).font = FONT_NOTE

    r = 5
    headers = [
        "Call Type", "Annual Calls", "Contained Calls",
        "Curr Avg Credit ($)", "AI Avg Credit ($)", "Discretionary %",
        "Current Total Credits ($)", "Future Total Credits ($)",
        "Resolution Savings ($)"
    ]
    widths = [28, 14, 14, 16, 16, 14, 20, 20, 20]
    write_header_row(ws, r, headers, col_start=2, widths=widths)

    # Filter for resolution-eligible types
    eligible = [(i, cat, name, calls, aht_s, DEFAULT_ASSUMPTIONS.get(name, FALLBACK))
                for i, (cat, name, calls, aht_s) in enumerate(CALL_TYPE_RAW_DATA)
                if DEFAULT_ASSUMPTIONS.get(name, FALLBACK)[4] is not None]

    inp = "'Call Types & Inputs'"
    cont_sheet = "'Containment Model'"

    for idx, (i, cat, name, calls, aht_s, assump) in enumerate(eligible):
        row = r + 1 + idx
        src = data_start + i
        cont_row = 6 + i  # row in containment sheet (header at 5, data starts 6)
        row_fill = FILL_WHITE if idx % 2 == 0 else FILL_LIGHT_GRAY

        route, contain, esc_red, cop_red, curr_cr, ai_cr, disc = assump

        # A: Call Type
        ws.cell(row=row, column=2, value=name).font = FONT_BODY
        # B: Annual Calls
        ws.cell(row=row, column=3,
                value=f"={inp}!D{src}").number_format = NUM_COMMA
        # C: Contained Calls
        ws.cell(row=row, column=4,
                value=f"={cont_sheet}!J{cont_row}").number_format = NUM_COMMA
        # D: Curr Avg Credit
        ws.cell(row=row, column=5,
                value=f"={inp}!K{src}").number_format = NUM_DOLLAR
        # E: AI Avg Credit
        ws.cell(row=row, column=6,
                value=f"={inp}!L{src}").number_format = NUM_DOLLAR
        # F: Discretionary %
        ws.cell(row=row, column=7,
                value=f"={inp}!M{src}").number_format = NUM_PCT

        # G: Current Total Credits = Annual * CurrAvgCredit
        ws.cell(row=row, column=8,
                value=f"=C{row}*E{row}").number_format = NUM_DOLLAR
        # H: Future Total Credits (complex formula)
        # = Annual*CurrCredit*(1-Disc%) + Contained*AICredit*Disc%
        #   + (Escalated+Copilot)*(CurrCredit*0.6+AICredit*0.4)*Disc%
        escalated_plus_copilot = f"(C{row}-D{row})"
        ws.cell(row=row, column=9,
                value=f"=C{row}*E{row}*(1-G{row})"
                      f"+D{row}*F{row}*G{row}"
                      f"+{escalated_plus_copilot}*(E{row}*0.6+F{row}*0.4)*G{row}"
                ).number_format = NUM_DOLLAR
        # I: Resolution Savings = Current - Future
        ws.cell(row=row, column=10,
                value=f"=H{row}-I{row}").number_format = NUM_DOLLAR

        for c in range(2, 11):
            cell = ws.cell(row=row, column=c)
            if not cell.font or cell.font == Font():
                cell.font = FONT_BODY
            cell.fill = row_fill
            cell.border = THIN_BORDER
            cell.alignment = ALIGN_CENTER if c >= 3 else ALIGN_LEFT

    # Total row
    end_row = r + len(eligible)
    start_row = r + 1
    tr = end_row + 1
    ws.cell(row=tr, column=2, value="TOTAL").font = FONT_BODY_BOLD
    for c in range(2, 11):
        ws.cell(row=tr, column=c).fill = FILL_PALE_BLUE
        ws.cell(row=tr, column=c).border = THIN_BORDER
    for c in [3, 4, 8, 9, 10]:
        col_l = col_letter(c)
        ws.cell(row=tr, column=c,
                value=f"=SUM({col_l}{start_row}:{col_l}{end_row})").font = FONT_BODY_BOLD
        ws.cell(row=tr, column=c).number_format = NUM_DOLLAR if c >= 8 else NUM_COMMA

    return start_row, end_row


# ═══════════════════════════════════════════════════════════════════════════
# SHEET 4: IMPACT SUMMARY
# ═══════════════════════════════════════════════════════════════════════════
def build_sheet_impact(wb, cont_start, cont_end, res_start, res_end):
    ws = wb.create_sheet("Impact Summary")
    set_sheet_white(ws, max_col=16, max_row=80)

    ws.merge_cells("B2:L2")
    ws.cell(row=2, column=2,
            value="Impact Summary").font = FONT_TITLE

    cont = "'Containment Model'"
    res = "'Resolution Credits'"
    cont_total_row = cont_end + 1
    res_total_row = res_end + 1

    # ── Hero metrics ──
    r = 4
    write_section_title(ws, r, 2, "Aggregate Impact", merge_end=9)

    r = 5
    # Total Cost-to-Serve Reduction (Handling + Resolution)
    write_metric_box(ws, r, 2, "TOTAL COST-TO-SERVE REDUCTION",
                     f"={cont}!O{cont_total_row}+{res}!J{res_total_row}",
                     font=FONT_METRIC_LG, width=3)
    write_metric_box(ws, r, 6, "HANDLING SAVINGS",
                     f"={cont}!O{cont_total_row}",
                     font=FONT_METRIC_TEAL, width=2)
    write_metric_box(ws, r, 9, "RESOLUTION SAVINGS",
                     f"={res}!J{res_total_row}",
                     font=FONT_METRIC_AMBER, width=2)

    r = 8
    write_metric_box(ws, r, 2, "FTEs FREED",
                     f"={cont}!Q{cont_total_row}",
                     fmt=NUM_DECIMAL,
                     font=Font(name="Calibri", size=14, bold=True, color=C.TEAL),
                     width=2)
    write_metric_box(ws, r, 5, "TOTAL CALLS",
                     f"={cont}!D{cont_total_row}",
                     fmt=NUM_COMMA,
                     font=FONT_METRIC_SM, width=2)
    write_metric_box(ws, r, 8, "EFFECTIVE CONTAINMENT",
                     f"={cont}!P{cont_total_row}",
                     fmt=NUM_PCT1,
                     font=FONT_METRIC_GREEN, width=2)

    # ── Call volume by path ──
    r = 11
    write_section_title(ws, r, 2, "Call Volume by Path", merge_end=9)
    r = 12
    headers_path = ["Path", "Volume", "% of Total", "Description"]
    widths_path = [16, 16, 12, 36]
    write_header_row(ws, r, headers_path, col_start=2, widths=widths_path)

    paths = [
        ("Contained", f"={cont}!J{cont_total_row}",
         f"=C{r+1}/{cont}!D{cont_total_row}",
         "100% cost eliminated — fully resolved by AI"),
        ("Escalated", f"={cont}!K{cont_total_row}",
         f"=C{r+2}/{cont}!D{cont_total_row}",
         "Warm handoff — reduced AHT from AI pre-processing"),
        ("Copilot", f"={cont}!L{cont_total_row}",
         f"=C{r+3}/{cont}!D{cont_total_row}",
         "AI-assisted agent — modest AHT reduction"),
    ]
    colors = [C.GREEN, C.AMBER, C.LIGHT_BLUE]
    for idx, (name, vol, pct, desc) in enumerate(paths):
        row = r + 1 + idx
        ws.cell(row=row, column=2, value=name).font = Font(
            name="Calibri", size=10, bold=True, color=colors[idx])
        ws.cell(row=row, column=3, value=vol).number_format = NUM_COMMA
        ws.cell(row=row, column=4, value=pct).number_format = NUM_PCT1
        ws.cell(row=row, column=5, value=desc).font = FONT_SMALL
        for c in range(2, 6):
            ws.cell(row=row, column=c).border = THIN_BORDER
            ws.cell(row=row, column=c).fill = FILL_WHITE
            if not ws.cell(row=row, column=c).font.bold:
                ws.cell(row=row, column=c).font = FONT_BODY
            ws.cell(row=row, column=c).alignment = ALIGN_CENTER if c in (3, 4) else ALIGN_LEFT

    # ── Impact by call type (hardcoded values for chart-friendliness) ──
    r = 17
    write_section_title(ws, r, 2, "Impact by Call Type", merge_end=9)
    r = 18
    headers_ct = ["Category", "Call Type", "Handling Savings ($)", "Resolution Savings ($)",
                  "Total Savings ($)", "Eff. Containment"]
    widths_ct = [14, 28, 18, 18, 18, 14]
    write_header_row(ws, r, headers_ct, col_start=2, widths=widths_ct)

    for i in range(len(CALL_TYPE_RAW_DATA)):
        row = r + 1 + i
        ctr = cont_start + i  # row in containment model
        row_fill = FILL_WHITE if i % 2 == 0 else FILL_LIGHT_GRAY

        ws.cell(row=row, column=2,
                value=f"={cont}!B{ctr}").font = FONT_BODY
        ws.cell(row=row, column=3,
                value=f"={cont}!C{ctr}").font = FONT_BODY
        ws.cell(row=row, column=4,
                value=f"={cont}!O{ctr}").number_format = NUM_DOLLAR
        # Resolution savings — only if eligible; lookup or 0
        ws.cell(row=row, column=5, value=0).number_format = NUM_DOLLAR  # placeholder
        ws.cell(row=row, column=6,
                value=f"=D{row}+E{row}").number_format = NUM_DOLLAR
        ws.cell(row=row, column=7,
                value=f"={cont}!P{ctr}").number_format = NUM_PCT1

        for c in range(2, 8):
            ws.cell(row=row, column=c).fill = row_fill
            ws.cell(row=row, column=c).border = THIN_BORDER
            ws.cell(row=row, column=c).alignment = ALIGN_CENTER if c >= 4 else ALIGN_LEFT
            if not ws.cell(row=row, column=c).font or ws.cell(row=row, column=c).font == Font():
                ws.cell(row=row, column=c).font = FONT_BODY

    # Total row for impact by call type
    ct_end = r + len(CALL_TYPE_RAW_DATA)
    ct_start = r + 1
    tr = ct_end + 1
    ws.cell(row=tr, column=2, value="TOTAL").font = FONT_BODY_BOLD
    for c in range(2, 8):
        ws.cell(row=tr, column=c).fill = FILL_PALE_BLUE
        ws.cell(row=tr, column=c).border = THIN_BORDER
    for c in [4, 5, 6]:
        col_l = col_letter(c)
        ws.cell(row=tr, column=c,
                value=f"=SUM({col_l}{ct_start}:{col_l}{ct_end})").font = FONT_BODY_BOLD
        ws.cell(row=tr, column=c).number_format = NUM_DOLLAR

    # ── Sensitivity note ──
    note_r = tr + 2
    ws.merge_cells(start_row=note_r, start_column=2, end_row=note_r, end_column=7)
    ws.cell(row=note_r, column=2,
            value="Methodology: 3-path model. Contained = 100% eliminated. "
                  "Escalated = warm handoff with reduced AHT. Copilot = AI-assisted agent. "
                  "Resolution: only discretionary portion reducible. "
                  f"FTEs @ {FTE_HOURS_PER_YEAR:,} hrs/yr."
            ).font = FONT_NOTE

    # ── Bar chart: Top 10 call types by savings ──
    try:
        chart = BarChart()
        chart.type = "col"
        chart.title = "Top Call Types by Total Savings"
        chart.style = 2
        chart.y_axis.title = "Savings ($)"
        chart.x_axis.title = None
        chart.width = 28
        chart.height = 14

        data_ref = Reference(ws, min_col=6, min_row=r, max_row=min(r + 12, ct_end))
        cats_ref = Reference(ws, min_col=3, min_row=r + 1, max_row=min(r + 12, ct_end))
        chart.add_data(data_ref, titles_from_data=True)
        chart.set_categories(cats_ref)
        chart.shape = 4

        s = chart.series[0]
        s.graphicalProperties.solidFill = C.MCKINSEY_BLUE

        ws.add_chart(chart, f"I{r}")
    except Exception:
        pass  # Charts may not render in all environments

    return ct_start, ct_end


# ═══════════════════════════════════════════════════════════════════════════
# SHEET 5: REALIZATION SCHEDULE
# ═══════════════════════════════════════════════════════════════════════════
def build_sheet_realization(wb, cont_end, res_end):
    ws = wb.create_sheet("Realization Schedule")
    set_sheet_white(ws, max_col=14, max_row=30)

    ws.merge_cells("B2:I2")
    ws.cell(row=2, column=2,
            value="Realization Schedule").font = FONT_TITLE
    ws.merge_cells("B3:I3")
    ws.cell(row=3, column=2,
            value="S-curve ramp to steady state. Adjust 'Quarters to Steady State' on the Inputs sheet."
            ).font = FONT_NOTE

    cont = "'Containment Model'"
    res = "'Resolution Credits'"
    cont_total = cont_end + 1
    res_total = res_end + 1
    inp = "'Call Types & Inputs'"

    # Reference to total steady-state savings
    ss_savings = f"({cont}!O{cont_total}+{res}!J{res_total})"
    quarters_ref = f"{inp}!$D$7"

    # ── Hero metrics ──
    r = 5
    write_section_title(ws, r, 2, "Key Metrics", merge_end=8)

    r = 6
    write_metric_box(ws, r, 2, "STEADY STATE (ANNUAL)",
                     f"={ss_savings}",
                     font=FONT_METRIC_LG, width=3)

    # ── Quarterly table ──
    r = 9
    headers = ["Quarter", "Year", "Ramp %", "Quarterly Savings ($)",
               "Cumulative Savings ($)"]
    widths = [10, 8, 10, 20, 20]
    write_header_row(ws, r, headers, col_start=2, widths=widths)

    num_quarters = 10
    for q in range(1, num_quarters + 1):
        row = r + q
        row_fill = FILL_WHITE if q % 2 == 1 else FILL_LIGHT_GRAY

        # Quarter
        ws.cell(row=row, column=2, value=q).font = FONT_BODY
        # Year
        ws.cell(row=row, column=3,
                value=f"=CEILING(B{row}/4,1)").font = FONT_BODY
        # Ramp % = MIN(1, Q/QSS * (0.5 + 0.5 * Q/QSS))  if Q < QSS else 1
        ws.cell(row=row, column=4,
                value=f"=IF(B{row}>={quarters_ref},1,"
                      f"B{row}/{quarters_ref}*(0.5+0.5*B{row}/{quarters_ref}))"
                ).number_format = NUM_PCT1
        # Quarterly Savings = SS * ramp% / 4
        ws.cell(row=row, column=5,
                value=f"={ss_savings}*D{row}/4").number_format = NUM_DOLLAR
        # Cumulative
        if q == 1:
            ws.cell(row=row, column=6,
                    value=f"=E{row}").number_format = NUM_DOLLAR
        else:
            ws.cell(row=row, column=6,
                    value=f"=F{row-1}+E{row}").number_format = NUM_DOLLAR

        for c in range(2, 7):
            ws.cell(row=row, column=c).fill = row_fill
            ws.cell(row=row, column=c).border = THIN_BORDER
            ws.cell(row=row, column=c).alignment = ALIGN_CENTER
            if not ws.cell(row=row, column=c).font or ws.cell(row=row, column=c).font == Font():
                ws.cell(row=row, column=c).font = FONT_BODY

    # Summary boxes below
    table_end = r + num_quarters
    sr = table_end + 2

    write_metric_box(ws, sr, 2, "YEAR 1 REALIZED",
                     f"=SUM(E{r+1}:E{r+4})",
                     font=Font(name="Calibri", size=14, bold=True, color="6B3FA0"),
                     width=2)
    write_metric_box(ws, sr, 5, "24-MONTH TOTAL",
                     f"=SUM(E{r+1}:E{r+8})",
                     font=FONT_METRIC_SM, width=2)

    # ── Bar chart ──
    try:
        chart = BarChart()
        chart.type = "col"
        chart.title = "Quarterly Savings Realization"
        chart.style = 2
        chart.y_axis.title = "Savings ($)"
        chart.width = 24
        chart.height = 13

        data_ref = Reference(ws, min_col=5, min_row=r, max_row=table_end)
        cats_ref = Reference(ws, min_col=2, min_row=r + 1, max_row=table_end)
        chart.add_data(data_ref, titles_from_data=True)
        chart.set_categories(cats_ref)

        s = chart.series[0]
        s.graphicalProperties.solidFill = C.MCKINSEY_BLUE

        ws.add_chart(chart, f"H{r}")
    except Exception:
        pass

    # ── Cumulative line chart ──
    try:
        line = LineChart()
        line.title = "Cumulative Value Over Time"
        line.style = 2
        line.y_axis.title = "Cumulative ($)"
        line.width = 24
        line.height = 13

        data_ref = Reference(ws, min_col=6, min_row=r, max_row=table_end)
        cats_ref = Reference(ws, min_col=2, min_row=r + 1, max_row=table_end)
        line.add_data(data_ref, titles_from_data=True)
        line.set_categories(cats_ref)

        s = line.series[0]
        s.graphicalProperties.line.solidFill = C.MCKINSEY_BLUE
        s.graphicalProperties.line.width = 28000  # EMUs

        ws.add_chart(line, f"H{r + 16}")
    except Exception:
        pass


# ═══════════════════════════════════════════════════════════════════════════
# MAIN: Build the workbook
# ═══════════════════════════════════════════════════════════════════════════
def main():
    wb = openpyxl.Workbook()

    # Sheet 1: Inputs
    data_start, data_end, csr_ref, quarters_ref, fte_ref = build_sheet_inputs(wb)

    # Sheet 2: Containment Model
    cont_start, cont_end = build_sheet_containment(wb, data_start, data_end, csr_ref)

    # Sheet 3: Resolution Credits
    res_start, res_end = build_sheet_resolution(wb, data_start, data_end)

    # Sheet 4: Impact Summary
    ct_start, ct_end = build_sheet_impact(wb, cont_start, cont_end, res_start, res_end)

    # Sheet 5: Realization
    build_sheet_realization(wb, cont_end, res_end)

    # Print settings
    for ws in wb.worksheets:
        ws.sheet_properties.pageSetUpPr = openpyxl.worksheet.properties.PageSetupProperties(
            fitToPage=True
        )
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.page_setup.orientation = "landscape"

    output = "Verizon_Billing_AI_ROI_Calculator.xlsx"
    wb.save(output)
    print(f"✓ Saved: {output}")
    print(f"  Sheets: {[ws.title for ws in wb.worksheets]}")
    print(f"  Call types: {len(CALL_TYPE_RAW_DATA)}")
    print(f"  Resolution-eligible: {sum(1 for _, n, _, _ in CALL_TYPE_RAW_DATA if DEFAULT_ASSUMPTIONS.get(n, FALLBACK)[4] is not None)}")


if __name__ == "__main__":
    main()
