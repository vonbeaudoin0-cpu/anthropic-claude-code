"""
build_sop.py
Generates DEEO_CDBG_Billing_Tracker_SOP.docx
Run: python build_sop.py
Requires: pip install python-docx
"""

from docx import Document
from docx.shared import Pt, RGBColor, Inches, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import copy

OUTPUT_FILE = "DEEO_CDBG_Billing_Tracker_SOP.docx"

# ── Colours ────────────────────────────────────────────────────────────────────
NAVY   = RGBColor(0x1B, 0x3A, 0x6B)
GOLD   = RGBColor(0xC9, 0xA8, 0x4C)
WHITE  = RGBColor(0xFF, 0xFF, 0xFF)
GREY   = RGBColor(0xF5, 0xF5, 0xF5)
LGREY  = RGBColor(0xE8, 0xEE, 0xF5)
BLACK  = RGBColor(0x00, 0x00, 0x00)
RED    = RGBColor(0xC0, 0x39, 0x2B)
GREEN  = RGBColor(0x1A, 0x7A, 0x45)

# ── Helpers ────────────────────────────────────────────────────────────────────

def set_cell_bg(cell, hex_str):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_str)
    tcPr.append(shd)

def set_cell_borders(cell, color="CCCCCC"):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcBorders = OxmlElement("w:tcBorders")
    for side in ["top", "left", "bottom", "right"]:
        border = OxmlElement(f"w:{side}")
        border.set(qn("w:val"), "single")
        border.set(qn("w:sz"), "4")
        border.set(qn("w:space"), "0")
        border.set(qn("w:color"), color)
        tcBorders.append(border)
    tcPr.append(tcBorders)

def remove_table_borders(table):
    tbl = table._tbl
    tblPr = tbl.find(qn("w:tblPr"))
    if tblPr is None:
        tblPr = OxmlElement("w:tblPr")
        tbl.insert(0, tblPr)
    tblBorders = OxmlElement("w:tblBorders")
    for side in ["top", "left", "bottom", "right", "insideH", "insideV"]:
        b = OxmlElement(f"w:{side}")
        b.set(qn("w:val"), "none")
        tblBorders.append(b)
    tblPr.append(tblBorders)

def para_space(doc, before=0, after=60):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(before)
    p.paragraph_format.space_after  = Pt(after)
    return p

def add_heading(doc, text, level=1):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(14 if level == 1 else 8)
    p.paragraph_format.space_after  = Pt(4)
    run = p.add_run(text)
    run.bold = True
    if level == 1:
        run.font.size = Pt(14)
        run.font.color.rgb = WHITE
        # Navy background bar via shading the paragraph
        pPr = p._p.get_or_add_pPr()
        shd = OxmlElement("w:shd")
        shd.set(qn("w:val"), "clear")
        shd.set(qn("w:color"), "auto")
        shd.set(qn("w:fill"), "1B3A6B")
        pPr.append(shd)
        p.paragraph_format.left_indent  = Inches(0.1)
        p.paragraph_format.right_indent = Inches(0.1)
        # Top/bottom space
        p.paragraph_format.space_before = Pt(16)
        p.paragraph_format.space_after  = Pt(6)
    elif level == 2:
        run.font.size = Pt(11)
        run.font.color.rgb = NAVY
        # Gold bottom border
        pPr = p._p.get_or_add_pPr()
        pBdr = OxmlElement("w:pBdr")
        bottom = OxmlElement("w:bottom")
        bottom.set(qn("w:val"), "single")
        bottom.set(qn("w:sz"), "6")
        bottom.set(qn("w:space"), "1")
        bottom.set(qn("w:color"), "C9A84C")
        pBdr.append(bottom)
        pPr.append(pBdr)
    elif level == 3:
        run.font.size = Pt(10)
        run.font.color.rgb = NAVY

def add_body(doc, text, indent=False):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after  = Pt(3)
    if indent:
        p.paragraph_format.left_indent = Inches(0.25)
    run = p.add_run(text)
    run.font.size = Pt(10)
    run.font.color.rgb = BLACK
    return p

def add_bullet(doc, text, bold_prefix=None, indent_level=0):
    p = doc.add_paragraph(style="List Bullet")
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after  = Pt(2)
    p.paragraph_format.left_indent  = Inches(0.25 + indent_level * 0.2)
    if bold_prefix:
        r1 = p.add_run(bold_prefix)
        r1.bold = True
        r1.font.size = Pt(10)
        r2 = p.add_run(text)
        r2.font.size = Pt(10)
    else:
        r = p.add_run(text)
        r.font.size = Pt(10)

def add_note_box(doc, text, bg="E8EEF5", border_color="1B3A6B"):
    table = doc.add_table(rows=1, cols=1)
    table.alignment = WD_TABLE_ALIGNMENT.LEFT
    remove_table_borders(table)
    cell = table.cell(0, 0)
    set_cell_bg(cell, bg)
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcBorders = OxmlElement("w:tcBorders")
    for side in ["top", "left", "bottom", "right"]:
        b = OxmlElement(f"w:{side}")
        b.set(qn("w:val"), "single")
        b.set(qn("w:sz"), "12" if side == "left" else "4")
        b.set(qn("w:space"), "0")
        b.set(qn("w:color"), border_color)
        tcBorders.append(b)
    tcPr.append(tcBorders)
    cell.paragraphs[0].clear()
    p = cell.paragraphs[0]
    p.paragraph_format.left_indent  = Inches(0.1)
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after  = Pt(4)
    r = p.add_run(text)
    r.font.size  = Pt(9)
    r.font.italic = True
    r.font.color.rgb = NAVY
    doc.add_paragraph()  # spacer

def add_two_col_table(doc, headers, rows, col_widths=None, header_bg="1B3A6B"):
    n_cols = len(headers)
    table = doc.add_table(rows=1 + len(rows), cols=n_cols)
    table.alignment = WD_TABLE_ALIGNMENT.LEFT
    remove_table_borders(table)

    if col_widths:
        for i, w in enumerate(col_widths):
            for row in table.rows:
                row.cells[i].width = Inches(w)

    # Header row
    hrow = table.rows[0]
    for i, h in enumerate(headers):
        cell = hrow.cells[i]
        set_cell_bg(cell, header_bg)
        set_cell_borders(cell, "FFFFFF")
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(3)
        p.paragraph_format.space_after  = Pt(3)
        p.paragraph_format.left_indent  = Inches(0.05)
        run = p.add_run(h)
        run.bold = True
        run.font.size = Pt(9)
        run.font.color.rgb = WHITE

    # Data rows
    for r_idx, row_data in enumerate(rows):
        row = table.rows[r_idx + 1]
        bg = "F5F5F5" if r_idx % 2 == 0 else "FFFFFF"
        for c_idx, val in enumerate(row_data):
            cell = row.cells[c_idx]
            set_cell_bg(cell, bg)
            set_cell_borders(cell, "DDDDDD")
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after  = Pt(2)
            p.paragraph_format.left_indent  = Inches(0.05)
            if isinstance(val, tuple):  # (bold_part, rest)
                r1 = p.add_run(val[0])
                r1.bold = True
                r1.font.size = Pt(9)
                r2 = p.add_run(val[1])
                r2.font.size = Pt(9)
            else:
                run = p.add_run(str(val))
                run.font.size = Pt(9)

    doc.add_paragraph().paragraph_format.space_after = Pt(6)


def add_checklist(doc, items):
    for item in items:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent  = Inches(0.25)
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after  = Pt(2)
        r = p.add_run(f"☐  {item}")
        r.font.size = Pt(10)
        r.font.name = "Calibri"


# ── Document Build ──────────────────────────────────────────────────────────────

def build_sop():
    doc = Document()

    # Page margins
    for section in doc.sections:
        section.top_margin    = Inches(1)
        section.bottom_margin = Inches(1)
        section.left_margin   = Inches(1)
        section.right_margin  = Inches(1)

    # Default font
    doc.styles["Normal"].font.name = "Calibri"
    doc.styles["Normal"].font.size = Pt(10)

    # ── Cover / Title ──────────────────────────────────────────────────────────
    # Navy banner
    title_table = doc.add_table(rows=1, cols=1)
    remove_table_borders(title_table)
    tc = title_table.cell(0, 0)
    set_cell_bg(tc, "1B3A6B")
    p = tc.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(16)
    p.paragraph_format.space_after  = Pt(4)
    r = p.add_run("DEEO CDBG Billing Tracker")
    r.font.name  = "Calibri"
    r.font.size  = Pt(22)
    r.bold       = True
    r.font.color.rgb = WHITE

    tc2 = tc  # reuse same cell, add second para
    p2 = tc.add_paragraph()
    p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p2.paragraph_format.space_before = Pt(0)
    p2.paragraph_format.space_after  = Pt(16)
    r2 = p2.add_run("Standard Operating Procedure")
    r2.font.name  = "Calibri"
    r2.font.size  = Pt(14)
    r2.font.color.rgb = GOLD

    doc.add_paragraph()

    # Sub-header block
    meta_table = doc.add_table(rows=1, cols=2)
    remove_table_borders(meta_table)
    meta_table.cell(0, 0).width = Inches(3.5)
    meta_table.cell(0, 1).width = Inches(3.5)

    left_items = [
        ("Agency:", "Harris County DEEO"),
        ("Programs:", "FCD and HCD"),
        ("Funding:", "CDBG-MIT / CDBG-DR"),
    ]
    right_items = [
        ("Effective Date:", "June 2, 2026"),
        ("Document Version:", "1.0"),
        ("Maintained By:", "DEEO Billing Team"),
    ]
    for cell_idx, items in enumerate([left_items, right_items]):
        cell = meta_table.cell(0, cell_idx)
        cell.paragraphs[0].clear()
        for label, val in items:
            p = cell.add_paragraph() if cell_idx == 0 and label != left_items[0][0] else cell.paragraphs[-1]
            if label == left_items[0][0] and cell_idx == 0:
                p = cell.paragraphs[0]
            else:
                p = cell.add_paragraph()
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after  = Pt(1)
            r1 = p.add_run(label + " ")
            r1.bold = True
            r1.font.size = Pt(9)
            r1.font.color.rgb = NAVY
            r2 = p.add_run(val)
            r2.font.size = Pt(9)

    doc.add_paragraph()

    # ── Purpose ───────────────────────────────────────────────────────────────
    add_heading(doc, "Purpose", level=1)
    add_body(doc,
        "This SOP governs the use of the DEEO CDBG Billing Tracker Excel workbook for "
        "tracking, submitting, and reconciling CDBG-MIT and CDBG-DR reimbursement billing "
        "for the Flood Control District (FCD) and Harris County Housing & Community "
        "Development (HCD). Following this procedure ensures accurate billing, complete "
        "documentation, and audit-ready records."
    )

    # ── Before You Begin ──────────────────────────────────────────────────────
    add_heading(doc, "Before You Begin — Critical Rules", level=1)
    add_note_box(doc,
        "Failure to follow these rules may result in rejected invoices, audit findings, "
        "or delayed reimbursements.",
        bg="FFF3CD", border_color="C9A84C"
    )
    for item in [
        ("Never free-type in a dropdown cell. ", "Always use the arrow to select the approved value."),
        ("Never overwrite a formula cell. ", "Shaded columns (Difference, Days Outstanding, Remaining Balance, Allocation %) are auto-calculated."),
        ("One row = one invoice version. ", "If an invoice is corrected and resubmitted, add a new row with the same Invoice Number and increment Version."),
        ("Do not submit until Documentation Checklist = Complete. ", "Missing documentation is the leading cause of reimbursement rejection."),
        ("All HCD Admin Allocation entries require supervisor approval. ", "Approved By and Approval Date are mandatory before submission."),
        ("Unhide the Lookups tab only to add new dropdown values. ", "Re-hide it immediately after editing."),
    ]:
        add_bullet(doc, item[1], bold_prefix=item[0])

    # ── Invoice Lifecycle ─────────────────────────────────────────────────────
    add_heading(doc, "Invoice Lifecycle", level=1)
    add_body(doc, "Every invoice follows this progression. Update Invoice Status at each milestone.")

    add_two_col_table(doc,
        ["Status", "When to Set It", "Tab to Update"],
        [
            ("Draft",               "Invoice is being prepared internally",         "Invoice Master Log"),
            ("Submitted",           "Invoice sent to funder (GLO/HUD)",             "Invoice Master Log, Pay Period Tracker"),
            ("Correction Requested","Funder returned for changes (row turns red)",  "Invoice Master Log, Exception Log"),
            ("Paid",                "Reimbursement received — enter amount & date", "Invoice Master Log"),
            ("Archived",            "Record closed and filed per retention policy", "Invoice Master Log, Pay Period Tracker"),
        ],
        col_widths=[1.5, 2.8, 2.1],
    )

    # ── Step 1 ────────────────────────────────────────────────────────────────
    add_heading(doc, "Step 1 — Set Up a New Funding Source", level=1)
    add_body(doc, "Tab: Funding Balance Tracker  |  Table: tblFunding", indent=False)
    add_note_box(doc, "Complete this step before creating any invoices against a new grant or allocation year.")

    add_body(doc, "When a new grant award or amended allocation is received:")
    for item in [
        "Add a row to tblFunding.",
        "Enter Funding Source (e.g., FCD - MIT 2025), Agency, and Funding Type.",
        "Enter Original Allocation — the total grant amount awarded.",
        "Enter Advance Received if a cash advance has been issued; otherwise enter 0.",
        "Do not enter Total Billed, Total Reimbursed, Remaining Balance, or Percent Utilized — these calculate automatically from Invoice Master Log.",
    ]:
        add_bullet(doc, item)

    add_two_col_table(doc,
        ["Color Code", "Meaning", "Action Required"],
        [
            ("Green",  "Utilization < 80%",  "No action — on track"),
            ("Yellow", "Utilization 80–90%", "Notify Finance Lead — monitor closely"),
            ("Red",    "Utilization > 90%",  "Escalate to Finance Lead immediately"),
        ],
        col_widths=[1.3, 2.0, 3.1],
    )

    # ── Step 2 ────────────────────────────────────────────────────────────────
    add_heading(doc, "Step 2 — Create a New Invoice Record", level=1)
    add_body(doc, "Tab: Invoice Master Log  |  Table: tblInvoices")
    add_note_box(doc, "Press Tab from the last cell of the table to auto-extend it with a new row.")

    add_body(doc, "Enter the following fields. Do not skip mandatory fields marked with an asterisk (*).")

    add_two_col_table(doc,
        ["Field", "Instructions"],
        [
            ("Invoice Number *",       "Unique ID — recommended format: FCD-DR-2025-001"),
            ("Version *",              "Start at 1; increment each time the invoice is corrected and resubmitted"),
            ("Agency *",               "Select FCD or HCD from dropdown"),
            ("Funding Type *",         "Select DR, MIT, or N/A from dropdown"),
            ("Department *",           "Select Vendor Diversity or WCP"),
            ("Project Name *",         "Full project name as listed in the grant agreement"),
            ("Project ID *",           "GLO or HUD project code"),
            ("Labor Type *",           "County Employee, A1 Temp, or Mixed"),
            ("Billing Period Start *", "First date of the pay period covered"),
            ("Billing Period End *",   "Last date of the pay period covered"),
            ("Submission Date *",      "Date the invoice was submitted to the funder"),
            ("Invoice Status *",       "Set to Draft when creating; update as status changes"),
            ("PO Number",              "Purchase order number if applicable"),
            ("Prior Balance",          "Carry-forward balance from the prior invoice, if any"),
            ("Current Charges *",      "Total charges on this invoice submission"),
            ("Invoice Amount *",       "Total dollar amount of the invoice"),
            ("County Labor Amount",    "Portion of invoice attributable to County employees"),
            ("A1 Labor Amount",        "Portion of invoice attributable to A1 Temp staff"),
            ("HCD Admin Allocation",   "Copy total Allocated Cost from HCD Admin Allocation tab"),
            ("Remaining Balance",      "AUTO-CALCULATED — do not enter"),
            ("Difference",             "AUTO-CALCULATED — do not enter"),
            ("Days Outstanding",       "AUTO-CALCULATED — do not enter"),
        ],
        col_widths=[2.2, 4.2],
    )

    add_body(doc, "When reimbursement is received:")
    for item in [
        "Enter Reimbursement Received (dollar amount).",
        "Enter Reimbursement Date.",
        "Update Invoice Status to Paid.",
        "Difference and Days Outstanding will update automatically.",
    ]:
        add_bullet(doc, item)

    # ── Step 3 ────────────────────────────────────────────────────────────────
    add_heading(doc, "Step 3 — Complete the Documentation Checklist", level=1)
    add_body(doc, "Tab: Documentation Checklist  |  Table: tblDocuments")
    add_note_box(doc,
        "Do NOT submit an invoice until the Complete column shows 'Complete'. "
        "Missing documentation is the primary cause of reimbursement rejection.",
        bg="FFE5E5", border_color="C0392B"
    )

    add_body(doc, "For each invoice, add one row and enter Yes / No / N/A for each document:")
    add_two_col_table(doc,
        ["Document Field", "What It Covers"],
        [
            ("Invoice PDF",          "Signed invoice PDF on agency letterhead"),
            ("Timesheets",           "Certified timesheets for all billed employees"),
            ("Auditor Certificate",  "Required CDBG auditor certification"),
            ("Raw Data Export",      "Payroll system export for the billing period"),
            ("Payroll Backup",       "Payroll register or system backup"),
            ("Net Summary",          "Net pay summary report"),
            ("PO Number Included",   "Purchase order number visible on the invoice face"),
        ],
        col_widths=[2.0, 4.4],
    )

    add_body(doc, "Complete and Missing Items fill in automatically. The Complete column turns green when all fields are Yes or N/A, and red if any field is No.")

    # ── Step 4 ────────────────────────────────────────────────────────────────
    add_heading(doc, "Step 4 — Log HCD Admin Time (HCD Only)", level=1)
    add_body(doc, "Tab: HCD Admin Allocation  |  Table: tblAdminAllocation")
    add_note_box(doc, "HCD staff only. FCD billing does not use this tab.")

    add_body(doc, "Add one row per employee per project per pay period:")
    add_two_col_table(doc,
        ["Field", "Instructions"],
        [
            ("Employee Name",                    "Full name as it appears in payroll system"),
            ("Pay Period",                       "Pay period end date or identifier"),
            ("Admin Activity Category",          "Select from dropdown (e.g., Grant Administration)"),
            ("Admin Hours",                      "Total admin/overhead hours for this pay period"),
            ("Project Name / Project ID",        "The specific CDBG project being charged"),
            ("Direct Project Hours",             "Hours this employee worked on this specific project"),
            ("Total Direct Hours for Pay Period","All direct project hours for this employee across ALL projects this period"),
            ("Hourly Rate",                      "Employee's blended or direct hourly rate"),
            ("Allocation Method",                "Select the approved method from dropdown"),
            ("Approved By *",                    "Name of approving supervisor — MANDATORY"),
            ("Approval Date *",                  "Date of documented supervisor approval — MANDATORY"),
            ("Allocation %, Allocated Hours, Allocated Cost", "AUTO-CALCULATED — do not enter"),
        ],
        col_widths=[2.4, 4.0],
    )

    add_body(doc, "After completing the allocation entries for an invoice period, copy the total Allocated Cost and enter it in the HCD Admin Allocation column on Invoice Master Log.")

    # ── Step 5 ────────────────────────────────────────────────────────────────
    add_heading(doc, "Step 5 — Track the Pay Period", level=1)
    add_body(doc, "Tab: Pay Period Tracker  |  Table: tblPayPeriods")
    add_body(doc, "Add one row for each pay period tied to an invoice. Recommended ID format: PP-YYYY-##-FCD-DR (example: PP-2025-01-FCD-DR).")
    add_body(doc, "Update the Status field as work progresses:")
    for step in [
        "Not Started — pay period identified, billing not yet begun",
        "In Progress — timesheet collection and invoice preparation underway",
        "Submitted — invoice sent to funder",
        "Paid — reimbursement received",
        "Archived — record closed",
    ]:
        add_bullet(doc, step)

    # ── Step 6 ────────────────────────────────────────────────────────────────
    add_heading(doc, "Step 6 — Log and Resolve Exceptions", level=1)
    add_body(doc, "Tab: Exception Log  |  Table: tblExceptions")
    add_note_box(doc,
        "Open an exception record within 2 business days of identifying any billing discrepancy, "
        "documentation issue, or correction request. Exceptions open longer than 14 days turn red.",
        bg="FFE5E5", border_color="C0392B"
    )

    add_body(doc, "To open an exception:")
    for item in [
        "Add a row. Assign Exception ID in format EXC-YYYY-001.",
        "Enter Date Identified, Invoice Number, and Employee Name (if applicable).",
        "Select Exception Type from dropdown.",
        "Enter a clear Description of the issue.",
        "Assign to a team member in Assigned To.",
        "Set Status to Open.",
    ]:
        add_bullet(doc, item)

    add_body(doc, "To resolve an exception:")
    for item in [
        "Update Status to Under Review when investigation begins.",
        "Enter the Resolution narrative when the issue is corrected.",
        "Enter Date Resolved.",
        "Update Status to Resolved.",
        "After supervisor confirmation, update Status to Closed.",
    ]:
        add_bullet(doc, item)

    add_two_col_table(doc,
        ["Exception Type", "Common Cause"],
        [
            ("Missing Timesheet",    "Employee timesheet not submitted before invoice deadline"),
            ("Wrong Employee Name",  "Name mismatch between payroll system and invoice"),
            ("Historical Edit",      "Retroactive payroll correction requiring re-billing"),
            ("Missing Project Code", "Project ID not entered in payroll system"),
            ("Missing Funding Type", "DR/MIT designation missing from payroll coding"),
            ("Invoice Revision",     "Funder-requested correction to a submitted invoice"),
            ("Documentation Issue",  "Required attachment missing or rejected by funder"),
            ("Admin Time Issue",     "HCD admin allocation calculation error or missing approval"),
            ("Duplicate Entry",      "Invoice row entered more than once"),
        ],
        col_widths=[2.0, 4.4],
    )

    # ── Step 7 ────────────────────────────────────────────────────────────────
    add_heading(doc, "Step 7 — Monitor the Dashboard", level=1)
    add_body(doc, "Tab: Dashboard")
    add_body(doc, "Review the Dashboard at the start of each week. All KPI values pull live from the data tabs — no manual entry required.")

    add_two_col_table(doc,
        ["KPI Card", "Action Trigger"],
        [
            ("Outstanding Reimbursement",   "High balance → follow up with funder on aging invoices"),
            ("Correction Requests",         "Any value > 0 → review Exception Log and resolve immediately"),
            ("Missing Documentation",       "Any value > 0 → open Documentation Checklist and complete"),
            ("Avg Days Outstanding",        "> 30 days → escalate to Billing Manager"),
            ("Open Exceptions",             "> 0 → confirm all are assigned and under active review"),
            ("Total HCD Admin Allocated",   "Compare to budget cap; flag if approaching limit"),
        ],
        col_widths=[2.4, 4.0],
    )

    # ── Monthly Close Checklist ───────────────────────────────────────────────
    add_heading(doc, "Monthly Close Checklist", level=1)
    add_body(doc, "Complete before the end of each billing month. Sign and retain with billing records.")

    add_checklist(doc, [
        "All invoices for the period have a row in Invoice Master Log",
        "All Documentation Checklists = 'Complete' before submission",
        "All HCD Admin Allocation entries have Approved By + Approval Date",
        "Funding Balance Tracker — Remaining Balance is positive for all sources",
        "Exception Log — no Open items older than 14 days",
        "Invoice Status updated to Paid for all reimbursements received this month",
        "Pay Period Tracker rows updated to Submitted or Paid",
        "Dashboard reviewed and screenshot distributed to manager",
        "Workbook saved and backed up to SharePoint/network drive",
    ])

    # ── Colour Reference ─────────────────────────────────────────────────────
    add_heading(doc, "Quick Reference — Color Codes", level=1)
    add_two_col_table(doc,
        ["Color", "Tab", "Meaning"],
        [
            ("Red row",          "Invoice Master Log",      "Invoice Status = Correction Requested"),
            ("Yellow row",       "Invoice Master Log",      "Invoice Status = Submitted — awaiting payment"),
            ("Green row",        "Invoice Master Log",      "Invoice Status = Paid"),
            ("Red cell",         "Invoice Master Log",      "Days Outstanding > 30 and invoice not yet Paid"),
            ("Red cell",         "Invoice Master Log",      "Required documentation field marked No"),
            ("Red cell",         "Funding Balance Tracker", "Funding utilization > 90%"),
            ("Yellow cell",      "Funding Balance Tracker", "Funding utilization 80–90%"),
            ("Green cell",       "Funding Balance Tracker", "Funding utilization < 80%"),
            ("Red row",          "Exception Log",           "Exception is Open and older than 14 days"),
            ("Yellow row",       "Exception Log",           "Exception Status = Under Review"),
            ("Green row",        "Exception Log",           "Exception Status = Closed"),
            ("Red cell",         "Documentation Checklist", "Complete column = Missing"),
            ("Green cell",       "Documentation Checklist", "Complete column = Complete"),
        ],
        col_widths=[1.4, 2.2, 2.8],
    )

    # ── Dropdown Reference ────────────────────────────────────────────────────
    add_heading(doc, "Dropdown Value Reference", level=1)
    add_body(doc, "All dropdown values are maintained in the hidden Lookups tab. Do not free-type in these fields.")

    add_two_col_table(doc,
        ["Field", "Allowed Values"],
        [
            ("Agency",                  "FCD, HCD"),
            ("Funding Type",            "DR, MIT, N/A"),
            ("Department",              "Vendor Diversity, WCP"),
            ("Labor Type",              "County Employee, A1 Temp, Mixed"),
            ("Invoice Status",          "Draft, Submitted, Correction Requested, Paid, Archived"),
            ("Documentation Fields",    "Yes, No, N/A"),
            ("Pay Period Status",        "Not Started, In Progress, Submitted, Paid, Archived"),
            ("Exception Type",          "Missing Timesheet, Wrong Employee Name, Historical Edit, Missing Project Code, Missing Funding Type, Invoice Revision, Documentation Issue, Admin Time Issue, Duplicate Entry, Other"),
            ("Exception Status",        "Open, Under Review, Resolved, Closed"),
            ("Admin Activity Category", "Grant Administration, Compliance Coordination, Reimbursement Support, Reporting Support, Project Coordination, Audit Support, Other"),
            ("Allocation Method",       "Direct Labor Percentage, Project Spend Percentage, Manual Approved Allocation, Other"),
        ],
        col_widths=[2.0, 4.4],
    )

    # ── Regenerating the Workbook ─────────────────────────────────────────────
    add_heading(doc, "Regenerating the Workbook Template", level=1)
    add_note_box(doc,
        "Regenerating the workbook creates a fresh template. All data entered in the current "
        "workbook will be lost unless saved separately. Only regenerate when creating a new "
        "tracking period or after template updates are approved."
    )
    add_body(doc, "Requirements: Python 3.8 or later, openpyxl library.")

    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.25)
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after  = Pt(4)
    run = p.add_run("pip install openpyxl\npython build_tracker.py")
    run.font.name = "Courier New"
    run.font.size = Pt(9)
    run.font.color.rgb = RGBColor(0x1B, 0x3A, 0x6B)

    add_body(doc, "Output: DEEO_CDBG_Billing_Tracker.xlsx in the project folder.")

    # ── Footer note ───────────────────────────────────────────────────────────
    doc.add_paragraph()
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(
        "Harris County Department of Economic Equity and Opportunity  •  "
        "CDBG-MIT / CDBG-DR Billing Operations  •  Version 1.0  •  June 2026"
    )
    r.font.size = Pt(8)
    r.font.italic = True
    r.font.color.rgb = RGBColor(0x88, 0x88, 0x88)

    doc.save(OUTPUT_FILE)
    print(f"[OK] Saved: {OUTPUT_FILE}")


if __name__ == "__main__":
    build_sop()
