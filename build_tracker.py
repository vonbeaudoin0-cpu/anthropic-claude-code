"""
build_tracker.py
Generates DEEO_CDBG_Billing_Tracker.xlsx — a professional Excel workbook for
Harris County DEEO CDBG-MIT/DR reimbursement billing tracking.

Run:  python build_tracker.py
Requires:  pip install openpyxl
"""

from openpyxl import Workbook
from openpyxl.styles import (
    PatternFill, Font, Alignment, Border, Side, GradientFill
)
from openpyxl.utils import get_column_letter, quote_sheetname
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import (
    ColorScaleRule, CellIsRule, FormulaRule, Rule
)
from openpyxl.styles.differential import DifferentialStyle
import openpyxl.utils.cell as cu

OUTPUT_FILE = "DEEO_CDBG_Billing_Tracker.xlsx"

# ─── Colour Palette ────────────────────────────────────────────────────────────
C_NAVY      = "1B3A6B"   # header background
C_LIGHT_BLU = "D6E4F0"   # alternate row / sub-header
C_WHITE     = "FFFFFF"
C_GOLD      = "C9A84C"   # accent
C_GREY_LT   = "F5F5F5"   # light band
C_RED       = "FF4136"
C_GREEN     = "2ECC71"
C_YELLOW    = "FFC300"
C_ORANGE    = "FF851B"

# ─── Shared Style Helpers ──────────────────────────────────────────────────────

def hdr_font(bold=True, color=C_WHITE, size=11):
    return Font(name="Calibri", bold=bold, color=color, size=size)

def body_font(bold=False, color="000000", size=10):
    return Font(name="Calibri", bold=bold, color=color, size=size)

def fill(hex_color):
    return PatternFill("solid", fgColor=hex_color)

def thin_border():
    s = Side(style="thin", color="CCCCCC")
    return Border(left=s, right=s, top=s, bottom=s)

def center():
    return Alignment(horizontal="center", vertical="center", wrap_text=True)

def left():
    return Alignment(horizontal="left", vertical="center", wrap_text=True)

def style_header_row(ws, row, col_start, col_end, bg=C_NAVY, fg=C_WHITE):
    for col in range(col_start, col_end + 1):
        cell = ws.cell(row=row, column=col)
        cell.font = hdr_font(color=fg)
        cell.fill = fill(bg)
        cell.alignment = center()
        cell.border = thin_border()

def style_instruction_row(ws, row, col_start, col_end, text):
    ws.row_dimensions[row].height = 40
    cell = ws.cell(row=row, column=col_start)
    cell.value = text
    cell.font = Font(name="Calibri", italic=True, size=9, color="555555")
    cell.fill = fill(C_LIGHT_BLU)
    cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    ws.merge_cells(
        start_row=row, start_column=col_start,
        end_row=row, end_column=col_end
    )

def add_table(ws, ref, name, style="TableStyleMedium2"):
    tbl = Table(displayName=name, ref=ref)
    tbl.tableStyleInfo = TableStyleInfo(
        name=style, showFirstColumn=False,
        showLastColumn=False, showRowStripes=True, showColumnStripes=False
    )
    ws.add_table(tbl)

def col_letter(n):
    return get_column_letter(n)

def dv_list(ws, formula1, sqref):
    dv = DataValidation(type="list", formula1=formula1, allow_blank=True, showErrorMessage=False)
    dv.sqref = sqref
    ws.add_data_validation(dv)
    return dv

def cf_red_fill():
    return DifferentialStyle(fill=PatternFill(bgColor=C_RED))

def cf_green_fill():
    return DifferentialStyle(fill=PatternFill(bgColor=C_GREEN))

def cf_yellow_fill():
    return DifferentialStyle(fill=PatternFill(bgColor=C_YELLOW))

def cf_orange_fill():
    return DifferentialStyle(fill=PatternFill(bgColor=C_ORANGE))


# ─── Lookups Tab ───────────────────────────────────────────────────────────────

LOOKUPS = {
    "Agency":             ["FCD", "HCD"],
    "FundingType":        ["DR", "MIT", "N/A"],
    "Department":         ["Vendor Diversity", "WCP"],
    "LaborType":          ["County Employee", "A1 Temp", "Mixed"],
    "InvoiceStatus":      ["Draft", "Submitted", "Correction Requested", "Paid", "Archived"],
    "YesNoNA":            ["Yes", "No", "N/A"],
    "PayPeriodStatus":    ["Not Started", "In Progress", "Submitted", "Paid", "Archived"],
    "ExceptionType":      [
        "Missing Timesheet", "Wrong Employee Name", "Historical Edit",
        "Missing Project Code", "Missing Funding Type", "Invoice Revision",
        "Documentation Issue", "Admin Time Issue", "Duplicate Entry", "Other"
    ],
    "ExceptionStatus":    ["Open", "Under Review", "Resolved", "Closed"],
    "AdminActivityCat":   [
        "Grant Administration", "Compliance Coordination", "Reimbursement Support",
        "Reporting Support", "Project Coordination", "Audit Support", "Other"
    ],
    "AllocationMethod":   [
        "Direct Labor Percentage", "Project Spend Percentage",
        "Manual Approved Allocation", "Other"
    ],
    "YesNo":              ["Yes", "No"],
    "SubmittedYesNo":     ["Yes", "No"],
    "ArchivedYesNo":      ["Yes", "No"],
}

def build_lookups(wb):
    ws = wb.create_sheet("Lookups")
    ws.sheet_state = "hidden"

    col = 1
    lookup_ranges = {}
    for list_name, values in LOOKUPS.items():
        ws.cell(row=1, column=col).value = list_name
        ws.cell(row=1, column=col).font = hdr_font(color="000000")
        ws.cell(row=1, column=col).fill = fill(C_LIGHT_BLU)
        for r, v in enumerate(values, start=2):
            ws.cell(row=r, column=col).value = v
        end_row = 1 + len(values)
        lookup_ranges[list_name] = (
            f"Lookups!${col_letter(col)}$2:${col_letter(col)}${end_row}"
        )
        ws.column_dimensions[col_letter(col)].width = 28
        col += 1

    return lookup_ranges


# ─── TAB 1: Dashboard ──────────────────────────────────────────────────────────

KPI_DEFS = [
    ("Total Billed",                "=IFERROR(SUM(tblInvoices[Invoice Amount]),0)"),
    ("Total Reimbursed",            "=IFERROR(SUM(tblInvoices[Reimbursement Received]),0)"),
    ("Outstanding Reimbursement",   "=IFERROR(SUM(tblInvoices[Invoice Amount])-SUM(tblInvoices[Reimbursement Received]),0)"),
    ("Open Invoices",               '=IFERROR(COUNTIF(tblInvoices[Invoice Status],"Submitted")+COUNTIF(tblInvoices[Invoice Status],"Draft"),0)'),
    ("Correction Requests",         '=IFERROR(COUNTIF(tblInvoices[Invoice Status],"Correction Requested"),0)'),
    ("Missing Documentation",       '=IFERROR(COUNTIF(tblDocuments[Complete],"Missing"),0)'),
    ("Total HCD Admin Allocated",   "=IFERROR(SUM(tblAdminAllocation[Allocated Cost]),0)"),
    ("Avg Days Outstanding",        "=IFERROR(AVERAGEIF(tblInvoices[Invoice Status],\"<>Paid\",tblInvoices[Days Outstanding]),0)"),
]

CHART_AREAS = [
    "Billing by Agency",
    "Billing by Funding Type",
    "Invoice Status Breakdown",
    "Monthly Billing Trend",
    "Exception Type Breakdown",
]

def build_dashboard(wb):
    ws = wb.create_sheet("Dashboard")
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 2

    # Title banner
    ws.row_dimensions[1].height = 8
    ws.row_dimensions[2].height = 50
    ws.row_dimensions[3].height = 10

    for c in range(1, 14):
        ws.cell(row=2, column=c).fill = fill(C_NAVY)

    title = ws.cell(row=2, column=2)
    title.value = "DEEO  CDBG Billing Tracker — Dashboard"
    title.font = Font(name="Calibri", bold=True, size=18, color=C_WHITE)
    title.alignment = Alignment(horizontal="left", vertical="center")
    ws.merge_cells("B2:M2")

    sub = ws.cell(row=3, column=2)
    sub.value = "Harris County Department of Economic Equity and Opportunity  |  FCD & HCD  |  MIT & DR"
    sub.font = Font(name="Calibri", italic=True, size=9, color="555555")
    ws.merge_cells("B3:M3")

    # ── KPI Cards (2 rows × 4 cols)
    kpi_start_row = 5
    card_width = 3
    card_height = 4
    card_cols = [2, 5, 8, 11]   # B, E, H, K

    ws.row_dimensions[4].height = 8

    for idx, (label, formula) in enumerate(KPI_DEFS):
        row_band = idx // 4
        col_pos  = card_cols[idx % 4]
        base_row = kpi_start_row + row_band * (card_height + 1)

        for r in range(base_row, base_row + card_height):
            ws.row_dimensions[r].height = 18

        # Card background
        for r in range(base_row, base_row + card_height):
            for c in range(col_pos, col_pos + card_width):
                cell = ws.cell(row=r, column=c)
                cell.fill = fill(C_LIGHT_BLU)
                cell.border = Border(
                    left=Side(style="medium", color=C_NAVY),
                    right=Side(style="medium", color=C_NAVY),
                    top=Side(style="medium", color=C_NAVY),
                    bottom=Side(style="medium", color=C_NAVY),
                )

        # Label
        lbl_cell = ws.cell(row=base_row, column=col_pos)
        lbl_cell.value = label.upper()
        lbl_cell.font = Font(name="Calibri", bold=True, size=8, color=C_NAVY)
        lbl_cell.alignment = Alignment(horizontal="left", vertical="center")
        ws.merge_cells(
            start_row=base_row, start_column=col_pos,
            end_row=base_row, end_column=col_pos + card_width - 1
        )

        # Value
        val_cell = ws.cell(row=base_row + 1, column=col_pos)
        val_cell.value = formula
        if idx < 3 or idx == 6:
            val_cell.number_format = '"$"#,##0.00'
            val_cell.font = Font(name="Calibri", bold=True, size=20, color=C_NAVY)
        elif idx == 7:
            val_cell.number_format = "0.0"
            val_cell.font = Font(name="Calibri", bold=True, size=20, color=C_NAVY)
        else:
            val_cell.number_format = "#,##0"
            val_cell.font = Font(name="Calibri", bold=True, size=20, color=C_NAVY)
        val_cell.alignment = Alignment(horizontal="left", vertical="center")
        ws.merge_cells(
            start_row=base_row + 1, start_column=col_pos,
            end_row=base_row + 2, end_column=col_pos + card_width - 1
        )

    # ── Chart Placeholder Areas
    chart_start_row = kpi_start_row + 2 * (card_height + 1) + 2
    ws.row_dimensions[chart_start_row - 1].height = 12
    chart_label = ws.cell(row=chart_start_row - 1, column=2)
    chart_label.value = "CHARTS  (Insert → Chart, then move to these placeholder areas)"
    chart_label.font = Font(name="Calibri", bold=True, size=10, color=C_GOLD)

    chart_cols = [2, 6, 10]
    chart_row2 = chart_start_row + 10

    for i, name in enumerate(CHART_AREAS):
        if i < 3:
            c_col = chart_cols[i]
            c_row = chart_start_row
            c_end_col = c_col + 3
            c_end_row = chart_start_row + 9
        else:
            c_col = chart_cols[i - 3]
            c_row = chart_row2 + 1
            c_end_col = c_col + 3
            c_end_row = c_row + 9

        for r in range(c_row, c_end_row + 1):
            ws.row_dimensions[r].height = 18
            for c in range(c_col, c_end_col + 1):
                cell = ws.cell(row=r, column=c)
                cell.fill = fill(C_GREY_LT)
                cell.border = Border(
                    left=Side(style="dashed", color="AAAAAA"),
                    right=Side(style="dashed", color="AAAAAA"),
                    top=Side(style="dashed", color="AAAAAA"),
                    bottom=Side(style="dashed", color="AAAAAA"),
                )

        ph = ws.cell(row=c_row + 4, column=c_col)
        ph.value = f"[ {name} ]"
        ph.font = Font(name="Calibri", italic=True, size=11, color="AAAAAA", bold=True)
        ph.alignment = Alignment(horizontal="center", vertical="center")
        ws.merge_cells(
            start_row=c_row + 4, start_column=c_col,
            end_row=c_row + 4, end_column=c_end_col
        )

    # Freeze nothing on dashboard (it's a display tab)
    ws.freeze_panes = None


# ─── TAB 2: Invoice Master Log ─────────────────────────────────────────────────

INV_COLS = [
    ("Invoice Number",          14),
    ("Version",                  8),
    ("Agency",                  10),
    ("Funding Type",            12),
    ("Department",              18),
    ("Project Name",            24),
    ("Project ID",              14),
    ("Labor Type",              16),
    ("Billing Period Start",    18),
    ("Billing Period End",      18),
    ("Submission Date",         16),
    ("Invoice Status",          18),
    ("PO Number",               14),
    ("Prior Balance",           16),
    ("Current Charges",         16),
    ("Invoice Amount",          16),
    ("Remaining Balance",       18),
    ("County Labor Amount",     18),
    ("A1 Labor Amount",         16),
    ("HCD Admin Allocation",    18),
    ("Reimbursement Received",  20),
    ("Reimbursement Date",      18),
    ("Difference",              14),
    ("Days Outstanding",        16),
    ("Timesheets Attached",     18),
    ("Auditor Cert Attached",   18),
    ("Raw Export Attached",     18),
    ("Invoice PDF Attached",    18),
    ("Net Summary Attached",    18),
    ("Archived",                10),
    ("Notes",                   30),
]

# map column header → 1-based index
def col_idx(headers, name):
    for i, (h, _) in enumerate(headers, start=1):
        if h == name:
            return i
    raise KeyError(name)

def build_invoices(wb, lkp):
    ws = wb.create_sheet("Invoice Master Log")

    instr = (
        "HOW TO USE: Each row = one invoice version. "
        "Select values from dropdowns. Formulas in shaded columns are auto-calculated — do not overwrite. "
        "Add new rows inside the table (Tab from last cell or right-click → Insert Row). "
        "Invoice Number must be unique. Attach all required documents and mark Yes/No/N/A in documentation columns."
    )
    style_instruction_row(ws, 1, 1, len(INV_COLS), instr)

    # Header row 2
    for i, (name, width) in enumerate(INV_COLS, start=1):
        cell = ws.cell(row=2, column=i)
        cell.value = name
        cell.font = hdr_font()
        cell.fill = fill(C_NAVY)
        cell.alignment = center()
        cell.border = thin_border()
        ws.column_dimensions[col_letter(i)].width = width

    ws.row_dimensions[2].height = 30
    ws.freeze_panes = "A3"

    # Sample seed rows (3 empty data rows so table reference works)
    DATA_START = 3
    DATA_END   = 5
    for r in range(DATA_START, DATA_END + 1):
        # Difference = Invoice Amount - Reimbursement Received
        inv_col   = col_idx(INV_COLS, "Invoice Amount")
        reimb_col = col_idx(INV_COLS, "Reimbursement Received")
        reimb_dt_col = col_idx(INV_COLS, "Reimbursement Date")
        sub_dt_col   = col_idx(INV_COLS, "Submission Date")
        diff_col     = col_idx(INV_COLS, "Difference")
        days_col     = col_idx(INV_COLS, "Days Outstanding")
        rem_col      = col_idx(INV_COLS, "Remaining Balance")
        prior_col    = col_idx(INV_COLS, "Prior Balance")
        curr_col     = col_idx(INV_COLS, "Current Charges")

        # Difference
        ws.cell(row=r, column=diff_col).value = (
            f"=IF(OR({col_letter(inv_col)}{r}=\"\",{col_letter(reimb_col)}{r}=\"\"),\"\","
            f"{col_letter(inv_col)}{r}-{col_letter(reimb_col)}{r})"
        )
        # Days Outstanding
        ws.cell(row=r, column=days_col).value = (
            f'=IF({col_letter(sub_dt_col)}{r}="","",IF({col_letter(reimb_dt_col)}{r}="",'
            f'TODAY()-{col_letter(sub_dt_col)}{r},{col_letter(reimb_dt_col)}{r}-{col_letter(sub_dt_col)}{r}))'
        )
        # Remaining Balance (Prior Balance - Current Charges; note: positive = funds remaining)
        ws.cell(row=r, column=rem_col).value = (
            f"=IF(AND({col_letter(prior_col)}{r}=\"\",{col_letter(curr_col)}{r}=\"\"),\"\","
            f"{col_letter(prior_col)}{r}-{col_letter(curr_col)}{r})"
        )

        # Number formats
        for money_col_name in [
            "Prior Balance", "Current Charges", "Invoice Amount", "Remaining Balance",
            "County Labor Amount", "A1 Labor Amount", "HCD Admin Allocation",
            "Reimbursement Received", "Difference"
        ]:
            mc = col_idx(INV_COLS, money_col_name)
            ws.cell(row=r, column=mc).number_format = '"$"#,##0.00'

        for date_col_name in ["Billing Period Start", "Billing Period End", "Submission Date", "Reimbursement Date"]:
            dc = col_idx(INV_COLS, date_col_name)
            ws.cell(row=r, column=dc).number_format = "MM/DD/YYYY"

        ws.cell(row=r, column=days_col).number_format = "0"

    # ── Table
    tbl_ref = f"A2:{col_letter(len(INV_COLS))}{DATA_END}"
    add_table(ws, tbl_ref, "tblInvoices")

    # ── Data Validations
    DV_ROWS = f"3:1048576"
    status_col = col_letter(col_idx(INV_COLS, "Invoice Status"))
    agency_col = col_letter(col_idx(INV_COLS, "Agency"))
    funding_col = col_letter(col_idx(INV_COLS, "Funding Type"))
    dept_col    = col_letter(col_idx(INV_COLS, "Department"))
    labor_col   = col_letter(col_idx(INV_COLS, "Labor Type"))
    arch_col    = col_letter(col_idx(INV_COLS, "Archived"))

    dv_list(ws, lkp["InvoiceStatus"], f"{status_col}3:{status_col}1048576")
    dv_list(ws, lkp["Agency"],        f"{agency_col}3:{agency_col}1048576")
    dv_list(ws, lkp["FundingType"],   f"{funding_col}3:{funding_col}1048576")
    dv_list(ws, lkp["Department"],    f"{dept_col}3:{dept_col}1048576")
    dv_list(ws, lkp["LaborType"],     f"{labor_col}3:{labor_col}1048576")
    dv_list(ws, lkp["ArchivedYesNo"],  f"{arch_col}3:{arch_col}1048576")

    for doc_col_name in ["Timesheets Attached", "Auditor Cert Attached",
                          "Raw Export Attached", "Invoice PDF Attached", "Net Summary Attached"]:
        dc = col_letter(col_idx(INV_COLS, doc_col_name))
        dv_list(ws, lkp["YesNoNA"], f"{dc}3:{dc}1048576")

    # ── Conditional Formatting
    status_cl = col_letter(col_idx(INV_COLS, "Invoice Status"))
    days_cl   = col_letter(col_idx(INV_COLS, "Days Outstanding"))
    status_range = f"{status_cl}3:{status_cl}1048576"
    row_range    = f"A3:{col_letter(len(INV_COLS))}1048576"
    days_range   = f"{days_cl}3:{days_cl}1048576"

    # Status colours (whole row highlight via formula)
    s_col_num = col_idx(INV_COLS, "Invoice Status")
    ws.conditional_formatting.add(
        row_range,
        FormulaRule(
            formula=[f'${status_cl}3="Correction Requested"'],
            fill=PatternFill(bgColor="FFB3B3"), font=Font(color="8B0000")
        )
    )
    ws.conditional_formatting.add(
        row_range,
        FormulaRule(
            formula=[f'${status_cl}3="Paid"'],
            fill=PatternFill(bgColor="B3FFD1"), font=Font(color="145A32")
        )
    )
    ws.conditional_formatting.add(
        row_range,
        FormulaRule(
            formula=[f'${status_cl}3="Submitted"'],
            fill=PatternFill(bgColor="FFF3B3"), font=Font(color="7D6608")
        )
    )

    # Red if Days Outstanding > 30 and not Paid
    ws.conditional_formatting.add(
        days_range,
        FormulaRule(
            formula=[f'AND({days_cl}3>30,{status_cl}3<>"Paid")'],
            fill=PatternFill(bgColor=C_RED), font=Font(bold=True, color=C_WHITE)
        )
    )

    # Red if any doc field = "No"
    for doc_col_name in ["Timesheets Attached", "Auditor Cert Attached",
                          "Raw Export Attached", "Invoice PDF Attached", "Net Summary Attached"]:
        dc = col_letter(col_idx(INV_COLS, doc_col_name))
        ws.conditional_formatting.add(
            f"{dc}3:{dc}1048576",
            FormulaRule(
                formula=[f'{dc}3="No"'],
                fill=PatternFill(bgColor="FFB3B3"), font=Font(color="8B0000", bold=True)
            )
        )


# ─── TAB 3: Funding Balance Tracker ───────────────────────────────────────────

FUND_COLS = [
    ("Funding Source",       20),
    ("Agency",               12),
    ("Funding Type",         14),
    ("Original Allocation",  20),
    ("Advance Received",     18),
    ("Total Billed",         16),
    ("Total Reimbursed",     18),
    ("Remaining Balance",    18),
    ("Percent Utilized",     16),
    ("Notes",                30),
]

FUND_SEED = [
    ("FCD - DR",   "FCD", "DR",  0, 0),
    ("FCD - MIT",  "FCD", "MIT", 0, 0),
    ("HCD - DR",   "HCD", "DR",  0, 0),
    ("HCD - MIT",  "HCD", "MIT", 0, 0),
]

def build_funding(wb, lkp):
    ws = wb.create_sheet("Funding Balance Tracker")

    instr = (
        "HOW TO USE: Enter Original Allocation and Advance Received for each funding source. "
        "Total Billed and Total Reimbursed auto-calculate from the Invoice Master Log. "
        "Percent Utilized highlights green (<80%), yellow (80-90%), or red (>90%). "
        "Add rows for additional funding sources as needed."
    )
    style_instruction_row(ws, 1, 1, len(FUND_COLS), instr)

    for i, (name, width) in enumerate(FUND_COLS, start=1):
        cell = ws.cell(row=2, column=i)
        cell.value = name
        cell.font = hdr_font()
        cell.fill = fill(C_NAVY)
        cell.alignment = center()
        cell.border = thin_border()
        ws.column_dimensions[col_letter(i)].width = width

    ws.row_dimensions[2].height = 30
    ws.freeze_panes = "A3"

    for row_num, (src, agency, ftype, orig, adv) in enumerate(FUND_SEED, start=3):
        ws.cell(row=row_num, column=1).value = src
        ws.cell(row=row_num, column=2).value = agency
        ws.cell(row=row_num, column=3).value = ftype
        ws.cell(row=row_num, column=4).value = orig
        ws.cell(row=row_num, column=5).value = adv

        b_col = col_letter(col_idx(FUND_COLS, "Agency"))
        f_col = col_letter(col_idx(FUND_COLS, "Funding Type"))
        o_col = col_letter(col_idx(FUND_COLS, "Original Allocation"))
        a_col = col_letter(col_idx(FUND_COLS, "Advance Received"))
        tb_col = col_idx(FUND_COLS, "Total Billed")
        tr_col = col_idx(FUND_COLS, "Total Reimbursed")
        rb_col = col_idx(FUND_COLS, "Remaining Balance")
        pu_col = col_idx(FUND_COLS, "Percent Utilized")

        # SUMIFS from tblInvoices
        ws.cell(row=row_num, column=tb_col).value = (
            f'=IFERROR(SUMIFS(tblInvoices[Invoice Amount],'
            f'tblInvoices[Agency],{b_col}{row_num},'
            f'tblInvoices[Funding Type],{f_col}{row_num}),0)'
        )
        ws.cell(row=row_num, column=tr_col).value = (
            f'=IFERROR(SUMIFS(tblInvoices[Reimbursement Received],'
            f'tblInvoices[Agency],{b_col}{row_num},'
            f'tblInvoices[Funding Type],{f_col}{row_num}),0)'
        )
        ws.cell(row=row_num, column=rb_col).value = (
            f"={o_col}{row_num}+{a_col}{row_num}-{col_letter(tb_col)}{row_num}"
        )
        ws.cell(row=row_num, column=pu_col).value = (
            f"=IFERROR({col_letter(tb_col)}{row_num}/({o_col}{row_num}+{a_col}{row_num}),0)"
        )

        # Formats
        for mc in [4, 5, tb_col, tr_col, rb_col]:
            ws.cell(row=row_num, column=mc).number_format = '"$"#,##0.00'
        ws.cell(row=row_num, column=pu_col).number_format = "0.00%"

    tbl_ref = f"A2:{col_letter(len(FUND_COLS))}6"
    add_table(ws, tbl_ref, "tblFunding")

    dv_list(ws, lkp["Agency"],      "B3:B1048576")
    dv_list(ws, lkp["FundingType"], "C3:C1048576")

    # Conditional formatting on Percent Utilized
    pu_letter = col_letter(col_idx(FUND_COLS, "Percent Utilized"))
    pu_range = f"{pu_letter}3:{pu_letter}1048576"
    ws.conditional_formatting.add(pu_range, FormulaRule(
        formula=[f"{pu_letter}3>0.9"],
        fill=PatternFill(bgColor="FFB3B3"), font=Font(color="8B0000", bold=True)
    ))
    ws.conditional_formatting.add(pu_range, FormulaRule(
        formula=[f"AND({pu_letter}3>=0.8,{pu_letter}3<=0.9)"],
        fill=PatternFill(bgColor="FFF3B3"), font=Font(color="7D6608")
    ))
    ws.conditional_formatting.add(pu_range, FormulaRule(
        formula=[f"AND({pu_letter}3>0,{pu_letter}3<0.8)"],
        fill=PatternFill(bgColor="B3FFD1"), font=Font(color="145A32")
    ))


# ─── TAB 4: Pay Period Tracker ─────────────────────────────────────────────────

PP_COLS = [
    ("Pay Period ID",    16),
    ("Start Date",       14),
    ("End Date",         14),
    ("Agency",           12),
    ("Funding Type",     14),
    ("Department",       18),
    ("Invoice Number",   16),
    ("Status",           16),
    ("Submitted",        12),
    ("Archived",         12),
    ("Notes",            30),
]

def build_pay_periods(wb, lkp):
    ws = wb.create_sheet("Pay Period Tracker")

    instr = (
        "HOW TO USE: One row per pay period per invoice. "
        "Pay Period ID is a unique identifier (e.g., PP-2024-01-FCD-DR). "
        "Link to Invoice Number in Invoice Master Log. "
        "Update Status as the pay period moves through the billing cycle."
    )
    style_instruction_row(ws, 1, 1, len(PP_COLS), instr)

    for i, (name, width) in enumerate(PP_COLS, start=1):
        cell = ws.cell(row=2, column=i)
        cell.value = name
        cell.font = hdr_font()
        cell.fill = fill(C_NAVY)
        cell.alignment = center()
        cell.border = thin_border()
        ws.column_dimensions[col_letter(i)].width = width

    ws.row_dimensions[2].height = 30
    ws.freeze_panes = "A3"

    # Seed one empty row
    for r in [3, 4, 5]:
        for c in range(1, len(PP_COLS) + 1):
            ws.cell(row=r, column=c).border = thin_border()

    tbl_ref = f"A2:{col_letter(len(PP_COLS))}5"
    add_table(ws, tbl_ref, "tblPayPeriods")

    dv_list(ws, lkp["Agency"],          "D3:D1048576")
    dv_list(ws, lkp["FundingType"],     "E3:E1048576")
    dv_list(ws, lkp["Department"],      "F3:F1048576")
    dv_list(ws, lkp["PayPeriodStatus"], "H3:H1048576")
    dv_list(ws, lkp["SubmittedYesNo"],  "I3:I1048576")
    dv_list(ws, lkp["ArchivedYesNo"],   "J3:J1048576")

    for date_col in [2, 3]:
        for r in range(3, 1000):
            ws.cell(row=r, column=date_col).number_format = "MM/DD/YYYY"


# ─── TAB 5: Exception Log ──────────────────────────────────────────────────────

EXC_COLS = [
    ("Exception ID",    14),
    ("Date Identified", 16),
    ("Invoice Number",  16),
    ("Employee Name",   20),
    ("Agency",          12),
    ("Funding Type",    14),
    ("Exception Type",  22),
    ("Description",     35),
    ("Assigned To",     18),
    ("Resolution",      30),
    ("Date Resolved",   16),
    ("Status",          16),
    ("Days Open",       12),
    ("Notes",           30),
]

def build_exceptions(wb, lkp):
    ws = wb.create_sheet("Exception Log")

    instr = (
        "HOW TO USE: Log every billing discrepancy, correction request, or documentation issue here. "
        "Assign to a team member and update Status as work progresses. "
        "Days Open auto-calculates. Resolve within 14 days to avoid red flags. "
        "Exception ID format suggestion: EXC-YYYY-###."
    )
    style_instruction_row(ws, 1, 1, len(EXC_COLS), instr)

    for i, (name, width) in enumerate(EXC_COLS, start=1):
        cell = ws.cell(row=2, column=i)
        cell.value = name
        cell.font = hdr_font()
        cell.fill = fill(C_NAVY)
        cell.alignment = center()
        cell.border = thin_border()
        ws.column_dimensions[col_letter(i)].width = width

    ws.row_dimensions[2].height = 30
    ws.freeze_panes = "A3"

    days_col      = col_idx(EXC_COLS, "Days Open")
    date_id_col   = col_letter(col_idx(EXC_COLS, "Date Identified"))
    date_res_col  = col_letter(col_idx(EXC_COLS, "Date Resolved"))
    days_cl       = col_letter(days_col)
    status_cl     = col_letter(col_idx(EXC_COLS, "Status"))

    for r in range(3, 6):
        ws.cell(row=r, column=days_col).value = (
            f'=IF({date_id_col}{r}="","",IF({date_res_col}{r}="",'
            f'TODAY()-{date_id_col}{r},{date_res_col}{r}-{date_id_col}{r}))'
        )
        ws.cell(row=r, column=days_col).number_format = "0"
        ws.cell(row=r, column=col_idx(EXC_COLS, "Date Identified")).number_format = "MM/DD/YYYY"
        ws.cell(row=r, column=col_idx(EXC_COLS, "Date Resolved")).number_format   = "MM/DD/YYYY"

    tbl_ref = f"A2:{col_letter(len(EXC_COLS))}5"
    add_table(ws, tbl_ref, "tblExceptions")

    dv_list(ws, lkp["Agency"],          "E3:E1048576")
    dv_list(ws, lkp["FundingType"],     "F3:F1048576")
    dv_list(ws, lkp["ExceptionType"],   "G3:G1048576")
    dv_list(ws, lkp["ExceptionStatus"], "L3:L1048576")

    # Conditional formatting
    row_range = f"A3:{col_letter(len(EXC_COLS))}1048576"
    ws.conditional_formatting.add(row_range, FormulaRule(
        formula=[f'AND(${status_cl}3="Open",${days_cl}3>14)'],
        fill=PatternFill(bgColor="FFB3B3"), font=Font(color="8B0000", bold=True)
    ))
    ws.conditional_formatting.add(row_range, FormulaRule(
        formula=[f'${status_cl}3="Under Review"'],
        fill=PatternFill(bgColor="FFF3B3"), font=Font(color="7D6608")
    ))
    ws.conditional_formatting.add(row_range, FormulaRule(
        formula=[f'${status_cl}3="Closed"'],
        fill=PatternFill(bgColor="B3FFD1"), font=Font(color="145A32")
    ))


# ─── TAB 6: Documentation Checklist ───────────────────────────────────────────

DOC_COLS = [
    ("Invoice Number",       16),
    ("Agency",               12),
    ("Funding Type",         14),
    ("Invoice PDF",          14),
    ("Timesheets",           14),
    ("Auditor Certificate",  18),
    ("Raw Data Export",      16),
    ("Payroll Backup",       14),
    ("Net Summary",          14),
    ("PO Number Included",   16),
    ("Complete",             12),
    ("Missing Items",        40),
    ("Notes",                30),
]

# Required doc columns (must be Yes or N/A to be Complete)
REQ_DOC_COLS = [
    "Invoice PDF", "Timesheets", "Auditor Certificate",
    "Raw Data Export", "Payroll Backup", "Net Summary", "PO Number Included"
]

def build_documents(wb, lkp):
    ws = wb.create_sheet("Documentation Checklist")

    instr = (
        "HOW TO USE: One row per invoice. Enter Yes / No / N/A for each document type. "
        "'Complete' auto-calculates — all required fields must be Yes or N/A. "
        "'Missing Items' lists any fields marked No. "
        "Red = missing required document. Green = fully complete."
    )
    style_instruction_row(ws, 1, 1, len(DOC_COLS), instr)

    for i, (name, width) in enumerate(DOC_COLS, start=1):
        cell = ws.cell(row=2, column=i)
        cell.value = name
        cell.font = hdr_font()
        cell.fill = fill(C_NAVY)
        cell.alignment = center()
        cell.border = thin_border()
        ws.column_dimensions[col_letter(i)].width = width

    ws.row_dimensions[2].height = 30
    ws.freeze_panes = "A3"

    complete_col = col_idx(DOC_COLS, "Complete")
    missing_col  = col_idx(DOC_COLS, "Missing Items")
    complete_cl  = col_letter(complete_col)

    doc_col_letters = {name: col_letter(col_idx(DOC_COLS, name)) for name in REQ_DOC_COLS}

    for r in range(3, 6):
        # Complete formula: all required fields are Yes or N/A
        conditions = [
            f'OR({doc_col_letters[n]}{r}="Yes",{doc_col_letters[n]}{r}="N/A")'
            for n in REQ_DOC_COLS
        ]
        complete_formula = 'IF(AND(' + ','.join(conditions) + '),"Complete","Missing")'
        ws.cell(row=r, column=complete_col).value = f"={complete_formula}"

        # Missing Items: concatenate names of fields marked No
        missing_parts = [
            f'IF({doc_col_letters[n]}{r}="No","{n}, ","")'
            for n in REQ_DOC_COLS
        ]
        missing_formula = "=TRIM(" + "&".join(missing_parts) + ")"
        # Trim trailing comma
        missing_formula = (
            '=TRIM(IF({0}{r}="No","Invoice PDF, ","")&'
            'IF({1}{r}="No","Timesheets, ","")&'
            'IF({2}{r}="No","Auditor Certificate, ","")&'
            'IF({3}{r}="No","Raw Data Export, ","")&'
            'IF({4}{r}="No","Payroll Backup, ","")&'
            'IF({5}{r}="No","Net Summary, ","")&'
            'IF({6}{r}="No","PO Number Included",""))'
        ).format(
            doc_col_letters["Invoice PDF"],
            doc_col_letters["Timesheets"],
            doc_col_letters["Auditor Certificate"],
            doc_col_letters["Raw Data Export"],
            doc_col_letters["Payroll Backup"],
            doc_col_letters["Net Summary"],
            doc_col_letters["PO Number Included"],
            r=r
        )
        ws.cell(row=r, column=missing_col).value = missing_formula

    tbl_ref = f"A2:{col_letter(len(DOC_COLS))}5"
    add_table(ws, tbl_ref, "tblDocuments")

    dv_list(ws, lkp["Agency"],      "B3:B1048576")
    dv_list(ws, lkp["FundingType"], "C3:C1048576")
    for col_name in REQ_DOC_COLS:
        cl = col_letter(col_idx(DOC_COLS, col_name))
        dv_list(ws, lkp["YesNoNA"], f"{cl}3:{cl}1048576")

    # Conditional formatting
    ws.conditional_formatting.add(f"{complete_cl}3:{complete_cl}1048576",
        FormulaRule(formula=[f'{complete_cl}3="Missing"'],
            fill=PatternFill(bgColor="FFB3B3"), font=Font(color="8B0000", bold=True)))
    ws.conditional_formatting.add(f"{complete_cl}3:{complete_cl}1048576",
        FormulaRule(formula=[f'{complete_cl}3="Complete"'],
            fill=PatternFill(bgColor="B3FFD1"), font=Font(color="145A32", bold=True)))


# ─── TAB 7: HCD Admin Allocation ──────────────────────────────────────────────

ADMIN_COLS = [
    ("Allocation ID",               16),
    ("Employee Name",               20),
    ("Pay Period",                  14),
    ("Admin Activity Category",     24),
    ("Admin Hours",                 14),
    ("Project Name",                22),
    ("Project ID",                  14),
    ("Direct Project Hours",        20),
    ("Total Direct Hours for Pay Period", 26),
    ("Allocation %",                14),
    ("Allocated Hours",             16),
    ("Hourly Rate",                 14),
    ("Allocated Cost",              16),
    ("Allocation Method",           22),
    ("Approved By",                 16),
    ("Approval Date",               14),
    ("Notes",                       30),
]

def build_admin(wb, lkp):
    ws = wb.create_sheet("HCD Admin Allocation")

    instr = (
        "HOW TO USE: Enter one row per employee per project per pay period. "
        "Admin Hours = total admin/overhead hours for the pay period. "
        "Direct Project Hours = hours worked on this specific project. "
        "Total Direct Hours = all direct project hours for the employee that pay period. "
        "Allocation %, Allocated Hours, and Allocated Cost are auto-calculated. "
        "All entries require an Approved By name and Approval Date."
    )
    style_instruction_row(ws, 1, 1, len(ADMIN_COLS), instr)

    for i, (name, width) in enumerate(ADMIN_COLS, start=1):
        cell = ws.cell(row=2, column=i)
        cell.value = name
        cell.font = hdr_font()
        cell.fill = fill(C_NAVY)
        cell.alignment = center()
        cell.border = thin_border()
        ws.column_dimensions[col_letter(i)].width = width

    ws.row_dimensions[2].height = 36
    ws.freeze_panes = "A3"

    alloc_pct_col  = col_idx(ADMIN_COLS, "Allocation %")
    alloc_hrs_col  = col_idx(ADMIN_COLS, "Allocated Hours")
    alloc_cost_col = col_idx(ADMIN_COLS, "Allocated Cost")
    dph_col        = col_letter(col_idx(ADMIN_COLS, "Direct Project Hours"))
    tdh_col        = col_letter(col_idx(ADMIN_COLS, "Total Direct Hours for Pay Period"))
    adm_hrs_col    = col_letter(col_idx(ADMIN_COLS, "Admin Hours"))
    rate_col       = col_letter(col_idx(ADMIN_COLS, "Hourly Rate"))

    for r in range(3, 6):
        ap_cl = col_letter(alloc_pct_col)
        ah_cl = col_letter(alloc_hrs_col)

        ws.cell(row=r, column=alloc_pct_col).value  = f"=IFERROR({dph_col}{r}/{tdh_col}{r},0)"
        ws.cell(row=r, column=alloc_hrs_col).value  = f"={adm_hrs_col}{r}*{ap_cl}{r}"
        ws.cell(row=r, column=alloc_cost_col).value = f"={ah_cl}{r}*{rate_col}{r}"

        ws.cell(row=r, column=alloc_pct_col).number_format  = "0.00%"
        ws.cell(row=r, column=alloc_hrs_col).number_format  = "0.00"
        ws.cell(row=r, column=alloc_cost_col).number_format = '"$"#,##0.00'
        ws.cell(row=r, column=col_idx(ADMIN_COLS, "Hourly Rate")).number_format = '"$"#,##0.00'
        ws.cell(row=r, column=col_idx(ADMIN_COLS, "Approval Date")).number_format = "MM/DD/YYYY"

    tbl_ref = f"A2:{col_letter(len(ADMIN_COLS))}5"
    add_table(ws, tbl_ref, "tblAdminAllocation")

    act_col = col_letter(col_idx(ADMIN_COLS, "Admin Activity Category"))
    mth_col = col_letter(col_idx(ADMIN_COLS, "Allocation Method"))
    dv_list(ws, lkp["AdminActivityCat"],  f"{act_col}3:{act_col}1048576")
    dv_list(ws, lkp["AllocationMethod"], f"{mth_col}3:{mth_col}1048576")


# ─── TAB 8: KPI Data Dictionary ───────────────────────────────────────────────

KPI_DICT_COLS = [
    ("KPI Name",             22),
    ("Category",             18),
    ("Description",          45),
    ("Formula",              40),
    ("Source Tab",           20),
    ("Source System",        18),
    ("Owner",                16),
    ("Reporting Frequency",  20),
    ("Purpose",              40),
]

KPI_ROWS = [
    (
        "Total Billed",
        "Billing",
        "Sum of all Invoice Amounts across all invoices",
        "SUM(tblInvoices[Invoice Amount])",
        "Invoice Master Log",
        "Excel / Power BI",
        "Billing Analyst",
        "Monthly",
        "Tracks cumulative billing activity against available funding allocations"
    ),
    (
        "Total Reimbursed",
        "Billing",
        "Sum of all reimbursements received to date",
        "SUM(tblInvoices[Reimbursement Received])",
        "Invoice Master Log",
        "Excel / Power BI",
        "Billing Analyst",
        "Monthly",
        "Measures cash recovered from HUD/GLO relative to what was billed"
    ),
    (
        "Outstanding Reimbursement",
        "Billing",
        "Total Billed minus Total Reimbursed — amount owed back to the County",
        "SUM([Invoice Amount]) - SUM([Reimbursement Received])",
        "Invoice Master Log",
        "Excel / Power BI",
        "Billing Manager",
        "Weekly",
        "Cash flow indicator; flags pending reimbursement exposure"
    ),
    (
        "Days Outstanding",
        "Timeliness",
        "Average days from Submission Date to Reimbursement Date for unpaid invoices",
        "AVERAGEIF([Invoice Status],\"<>Paid\",[Days Outstanding])",
        "Invoice Master Log",
        "Excel / Power BI",
        "Billing Manager",
        "Weekly",
        "Monitors reimbursement cycle time and flags aging invoices"
    ),
    (
        "Correction Rate",
        "Quality",
        "Percentage of invoices that received a Correction Request status",
        "COUNTIF([Invoice Status],\"Correction Requested\") / COUNTA([Invoice Number])",
        "Invoice Master Log",
        "Excel / Power BI",
        "QA Lead",
        "Monthly",
        "Measures billing accuracy; high rate indicates process or data quality issues"
    ),
    (
        "Missing Documentation Rate",
        "Compliance",
        "Percentage of invoice checklists marked as Missing",
        "COUNTIF(tblDocuments[Complete],\"Missing\") / COUNTA(tblDocuments[Invoice Number])",
        "Documentation Checklist",
        "Excel / Power BI",
        "Compliance Officer",
        "Weekly",
        "Ensures documentation completeness before submission to funder"
    ),
    (
        "HCD Admin Allocated Cost",
        "Admin",
        "Total allocated cost of HCD admin staff time charged to CDBG projects",
        "SUM(tblAdminAllocation[Allocated Cost])",
        "HCD Admin Allocation",
        "Excel / Power BI",
        "HCD Admin Lead",
        "Monthly",
        "Tracks allowable admin cost allocation for grant compliance"
    ),
    (
        "Invoice Cycle Time",
        "Timeliness",
        "Average days from Billing Period End to Submission Date",
        "AVERAGE([Submission Date] - [Billing Period End])",
        "Invoice Master Log",
        "Excel / Power BI",
        "Billing Manager",
        "Monthly",
        "Measures internal billing preparation efficiency"
    ),
    (
        "Open Exceptions",
        "Quality",
        "Count of exceptions with Status = Open or Under Review",
        "COUNTIF(tblExceptions[Status],\"Open\") + COUNTIF([Status],\"Under Review\")",
        "Exception Log",
        "Excel / Power BI",
        "QA Lead",
        "Weekly",
        "Flags unresolved billing issues that may delay reimbursement"
    ),
    (
        "Funding Utilization %",
        "Financial",
        "Total Billed as a percentage of total available funding (Allocation + Advance)",
        "SUM([Total Billed]) / SUM([Original Allocation] + [Advance Received])",
        "Funding Balance Tracker",
        "Excel / Power BI",
        "Finance Lead",
        "Monthly",
        "Monitors spend rate against available grant funds; triggers alerts at 80% and 90%"
    ),
    (
        "Reimbursement Turnaround Time",
        "Timeliness",
        "Average days from Submission Date to Reimbursement Date for Paid invoices",
        "AVERAGEIF([Invoice Status],\"Paid\",[Days Outstanding])",
        "Invoice Master Log",
        "Excel / Power BI",
        "Billing Manager",
        "Monthly",
        "Benchmarks funder processing time; supports cash flow planning"
    ),
    (
        "Historical Edit Count",
        "Quality",
        "Count of exceptions with Exception Type = Historical Edit",
        "COUNTIF(tblExceptions[Exception Type],\"Historical Edit\")",
        "Exception Log",
        "Excel / Power BI",
        "QA Lead",
        "Monthly",
        "Tracks retroactive payroll corrections that require re-billing"
    ),
]

def build_kpi_dict(wb):
    ws = wb.create_sheet("KPI Data Dictionary")

    instr = (
        "HOW TO USE: Reference document — do not delete or modify rows without team approval. "
        "Each KPI listed here corresponds to a metric on the Dashboard tab. "
        "Formula column shows the Excel/DAX logic. "
        "Add new KPIs as reporting requirements evolve."
    )
    style_instruction_row(ws, 1, 1, len(KPI_DICT_COLS), instr)

    for i, (name, width) in enumerate(KPI_DICT_COLS, start=1):
        cell = ws.cell(row=2, column=i)
        cell.value = name
        cell.font = hdr_font()
        cell.fill = fill(C_NAVY)
        cell.alignment = center()
        cell.border = thin_border()
        ws.column_dimensions[col_letter(i)].width = width

    ws.row_dimensions[2].height = 30
    ws.freeze_panes = "A3"

    for row_num, kpi_row in enumerate(KPI_ROWS, start=3):
        for col_num, val in enumerate(kpi_row, start=1):
            cell = ws.cell(row=row_num, column=col_num)
            cell.value = val
            cell.font = body_font()
            cell.alignment = left()
            cell.border = thin_border()
            if row_num % 2 == 0:
                cell.fill = fill(C_GREY_LT)
        ws.row_dimensions[row_num].height = 30

    tbl_ref = f"A2:{col_letter(len(KPI_DICT_COLS))}{2 + len(KPI_ROWS)}"
    add_table(ws, tbl_ref, "tblKPI")


# ─── Main ──────────────────────────────────────────────────────────────────────

def main():
    wb = Workbook()
    # Remove default sheet
    default = wb.active
    wb.remove(default)

    # Build Lookups first (other tabs need the range addresses)
    lkp = build_lookups(wb)

    # Build all tabs in order
    build_dashboard(wb)
    build_invoices(wb, lkp)
    build_funding(wb, lkp)
    build_pay_periods(wb, lkp)
    build_exceptions(wb, lkp)
    build_documents(wb, lkp)
    build_admin(wb, lkp)
    build_kpi_dict(wb)

    # Reorder sheets: Dashboard first, Lookups last
    sheet_order = [
        "Dashboard",
        "Invoice Master Log",
        "Funding Balance Tracker",
        "Pay Period Tracker",
        "Exception Log",
        "Documentation Checklist",
        "HCD Admin Allocation",
        "KPI Data Dictionary",
        "Lookups",
    ]
    for idx, name in enumerate(sheet_order):
        wb.move_sheet(name, offset=wb.index(wb[name]) * -1 + idx)

    # Tab colours
    tab_colours = {
        "Dashboard":               C_NAVY,
        "Invoice Master Log":      "1B6B3A",
        "Funding Balance Tracker": "6B3A1B",
        "Pay Period Tracker":      "3A1B6B",
        "Exception Log":           "8B0000",
        "Documentation Checklist": "1B5E8B",
        "HCD Admin Allocation":    "5E8B1B",
        "KPI Data Dictionary":     "6B6B1B",
        "Lookups":                 "888888",
    }
    for name, colour in tab_colours.items():
        if name in wb.sheetnames:
            wb[name].sheet_properties.tabColor = colour

    wb.save(OUTPUT_FILE)
    print(f"[OK] Saved: {OUTPUT_FILE}")


if __name__ == "__main__":
    main()
