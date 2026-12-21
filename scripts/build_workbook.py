"""
Generates Allo_Innoware_Recurring_Task_System.xlsx — a polished, Google Sheets-ready
workbook matching apps-script/Config.gs 1-for-1.

Also bundles apps-script/*.gs into apps-script/ALL_IN_ONE_Code.gs for optional
single-file copy-paste into Google Apps Script editor.
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule

ROOT = Path(__file__).resolve().parent.parent
OUT_XLSX = ROOT / "Allo_Innoware_Recurring_Task_System.xlsx"
APPS_SCRIPT_DIR = ROOT / "apps-script"

# ---- Design Tokens ----
NAVY = "1B365D"
NAVY_MID = "2B5B84"
SLATE_DARK = "0F172A"
SLATE_TEXT = "334155"
SLATE_MUTED = "64748B"
BORDER_COLOR = "CBD5E1"
BG_LIGHT = "F8FAFC"
BG_STRIPE = "F1F5F9"
EDIT_YELLOW = "FEF9C3"
EDIT_YELLOW_BORDER = "EAB308"

GREEN_BG = "DCFCE7"
GREEN_FG = "166534"
AMBER_BG = "FEF3C7"
AMBER_FG = "92400E"
RED_BG = "FEE2E2"
RED_FG = "991B1B"
BLUE_BG = "DBEAFE"
BLUE_FG = "1E40AF"
GREEN_TAB = "1E6B52"
AMBER_TAB = "B45309"

FONT_FAMILY = "Calibri"

THIN_SIDE = Side(style="thin", color=BORDER_COLOR)
MED_NAVY = Side(style="medium", color=NAVY)
YELLOW_SIDE = Side(style="thin", color=EDIT_YELLOW_BORDER)
CELL_BORDER = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
INPUT_BORDER = Border(left=YELLOW_SIDE, right=YELLOW_SIDE, top=YELLOW_SIDE, bottom=YELLOW_SIDE)

FILL_NAVY = PatternFill("solid", fgColor=NAVY)
FILL_NAVY_MID = PatternFill("solid", fgColor=NAVY_MID)
FILL_LIGHT = PatternFill("solid", fgColor=BG_LIGHT)
FILL_STRIPE = PatternFill("solid", fgColor=BG_STRIPE)
FILL_EDIT = PatternFill("solid", fgColor=EDIT_YELLOW)
FILL_GREEN = PatternFill("solid", fgColor=GREEN_BG)
FILL_AMBER = PatternFill("solid", fgColor=AMBER_BG)
FILL_RED = PatternFill("solid", fgColor=RED_BG)
FILL_BLUE = PatternFill("solid", fgColor=BLUE_BG)
FILL_WHITE = PatternFill("solid", fgColor="FFFFFF")


def fnt(size=10, bold=False, color=SLATE_TEXT, italic=False):
    return Font(name=FONT_FAMILY, size=size, bold=bold, color=color, italic=italic)


def aln(h="left", v="center", wrap=True):
    return Alignment(horizontal=h, vertical=v, wrap_text=wrap)


def style_banner(ws, max_col, title, subtitle, height_title=30, height_sub=20):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    c1 = ws.cell(row=1, column=1, value=title)
    c1.font = fnt(14, bold=True, color="FFFFFF")
    c1.fill = FILL_NAVY
    c1.alignment = aln("left", "center", wrap=False)
    ws.row_dimensions[1].height = height_title

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c2 = ws.cell(row=2, column=1, value=subtitle)
    c2.font = fnt(9.5, italic=True, color="E2E8F0")
    c2.fill = FILL_NAVY_MID
    c2.alignment = aln("left", "center", wrap=True)
    ws.row_dimensions[2].height = height_sub

    for col in range(1, max_col + 1):
        ws.cell(row=1, column=col).fill = FILL_NAVY
        ws.cell(row=2, column=col).fill = FILL_NAVY_MID


def style_header_row(ws, row_idx, headers, fill=FILL_NAVY, height=26):
    for i, h in enumerate(headers, start=1):
        c = ws.cell(row=row_idx, column=i, value=h)
        c.font = fnt(9.5, bold=True, color="FFFFFF")
        c.fill = fill
        c.alignment = aln("center", "center", wrap=True)
        c.border = CELL_BORDER
    ws.row_dimensions[row_idx].height = height


def set_widths(ws, widths):
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w


def add_status_cf(ws, cell_range):
    rules = [
        ("COMPLETED", FILL_GREEN, GREEN_FG),
        ("PASS", FILL_GREEN, GREEN_FG),
        ("ACKNOWLEDGED", FILL_GREEN, GREEN_FG),
        ("YES", FILL_GREEN, GREEN_FG),
        ("HEALTHY", FILL_GREEN, GREEN_FG),
        ("DUE_TODAY", FILL_AMBER, AMBER_FG),
        ("PENDING_ACK", FILL_AMBER, AMBER_FG),
        ("WATCH", FILL_AMBER, AMBER_FG),
        ("READY", FILL_AMBER, AMBER_FG),
        ("LATE", FILL_AMBER, AMBER_FG),
        ("OVERDUE", FILL_RED, RED_FG),
        ("ESCALATED", FILL_RED, RED_FG),
        ("FAIL", FILL_RED, RED_FG),
        ("AT RISK", FILL_RED, RED_FG),
        ("PENDING", FILL_BLUE, BLUE_FG),
    ]
    for label, fill, fg in rules:
        ws.conditional_formatting.add(
            cell_range,
            CellIsRule(operator="equal", formula=[f'"{label}"'], fill=fill, font=Font(name=FONT_FAMILY, size=9.5, bold=True, color=fg)),
        )


def build_start_here(wb):
    ws = wb.active
    ws.title = "Start_Here"
    ws.sheet_properties.tabColor = NAVY
    ws.views.sheetView[0].showGridLines = False
    set_widths(ws, [22, 34, 34, 24, 22])

    style_banner(
        ws, 5,
        "ALLO INNOWARE — Recurring Task Tracking, Pending Reports & Escalation System",
        "AI Operations / Founder's Office Assignment Prototype  |  Primary Interface: Google Sheets + Google Apps Script  |  Timezone: IST (Asia/Kolkata)",
        height_title=34, height_sub=22,
    )

    ws.row_dimensions[3].height = 10

    # Workflow Ribbon
    ws.merge_cells("A4:E4")
    sec = ws.cell(row=4, column=1, value="END-TO-END AUTOMATED FLOW")
    sec.font = fnt(10, bold=True, color=NAVY)
    sec.fill = FILL_STRIPE
    sec.alignment = aln("left", "center")
    ws.row_dimensions[4].height = 22

    steps = [
        ("1. Task Master", "Define recurring cadence\n(Daily / 7d / 15d / 30d)\n& SLA timings once."),
        ("2. Active Queue", "Employee sees ONLY their\nopen tasks in one tab:\nMy_Pending_Tasks."),
        ("3. 1-Time Update", "Enter Ticket ID or check\nDaily Done ONCE.\nZero duplicate entry."),
        ("4. Auto Next Cycle", "Current cycle closes;\nCompletion_Log written;\nnext cycle auto-queued."),
        ("5. Alert & Escalate", "Same-day L1 Mgr Alert\n-> Ack SLA -> L2 Leader\nEscalation (deduped)."),
    ]
    ws.row_dimensions[5].height = 54
    for i, (t, desc) in enumerate(steps, start=1):
        c = ws.cell(row=5, column=i, value=f"{t}\n{desc}")
        c.font = fnt(9, bold=False, color=SLATE_DARK)
        c.fill = PatternFill("solid", fgColor="E0ECFF" if i in (1, 2, 3) else ("FEF3C7" if i == 4 else "FEE2E2"))
        c.alignment = aln("center", "center", wrap=True)
        c.border = Border(left=MED_NAVY, right=MED_NAVY, top=MED_NAVY, bottom=MED_NAVY)

    ws.row_dimensions[6].height = 12

    # Role Guide Table
    ws.merge_cells("A7:E7")
    r_hdr = ws.cell(row=7, column=1, value="WHO USES WHAT — SHEET GUIDE")
    r_hdr.font = fnt(10, bold=True, color=NAVY)
    r_hdr.fill = FILL_STRIPE
    r_hdr.alignment = aln("left", "center")
    ws.row_dimensions[7].height = 22

    style_header_row(ws, 8, ["Role / Persona", "Primary Sheet(s)", "What They Do", "Manual Effort", "Automation Built In"], fill=FILL_NAVY_MID, height=24)
    role_rows = [
        ("Employees (A–D)", "My_Pending_Tasks", "Filter by name (or Filter View), enter Ticket ID (Col J) or check Mark Done (Col K) for Daily WhatsApp task.", "1 edit per task cycle", "Validates Ticket ID, stamps user+time, closes cycle, appends Completion_Log, spawns next cycle."),
        ("Daily Ops (Employee A)", "My_Pending_Tasks\n(+ Optional Google Form)", "Post daily ops update in WhatsApp group -> click Mark Done checkbox (or 2-tap Form pinned in WA).", "1 click / 2 taps", "Auto-generates Proof ID (DLY-YYYYMMDD-...), skips Sundays/holidays, rolls to next working day."),
        ("Operations Manager", "Manager_Dashboard\n& Manager_Review", "Monitor team KPIs, overdue & escalated tasks. Acknowledge L1 alerts via 1-click Gmail link OR checkbox.", "1 click to acknowledge", "Formula scorecards + L1 digest email + Ack_By/Ack_At audit + suppresses MANAGER_NO_ACK escalation."),
        ("Leadership", "Email Escalation (L2)\n& Manager_Dashboard", "Receives automated L2 escalation ONLY when unresolved past SLA or manager fails to acknowledge.", "Zero daily checking", "Strict Alert_Log deduplication prevents repeat spam; logs exact Escalation_Reason."),
        ("Hiring Evaluator", "Test_Cases + Config\n+ Menu: Allo Task Ops", "Run 'All 8 Verification Tests' from custom menu. Use Config.SIMULATION_NOW to fast-forward clock.", "1 menu click", "Tests 1–8 execute deterministically with Dry-Run Email mode and write PASS/FAIL evidence."),
    ]
    for idx, rr in enumerate(role_rows, start=9):
        bg = FILL_WHITE if idx % 2 == 1 else FILL_LIGHT
        for col, val in enumerate(rr, start=1):
            c = ws.cell(row=idx, column=col, value=val)
            c.font = fnt(9.2, bold=(col == 1), color=SLATE_DARK if col == 1 else SLATE_TEXT)
            c.fill = bg
            c.border = CELL_BORDER
            c.alignment = aln("left", "center", wrap=True)
        ws.row_dimensions[idx].height = 42

    ws.row_dimensions[14].height = 12

    # Proposed Daily Method & SLA Summary
    ws.merge_cells("A15:E15")
    d_hdr = ws.cell(row=15, column=1, value="KEY DESIGN DECISIONS (DAILY COMPLETION METHOD & SLA ESCALATION TIMING)")
    d_hdr.font = fnt(10, bold=True, color=NAVY)
    d_hdr.fill = FILL_STRIPE
    d_hdr.alignment = aln("left", "center")
    ws.row_dimensions[15].height = 22

    style_header_row(ws, 16, ["Topic", "Daily (TSK-001)", "7-Day (TSK-002)", "15-Day / 30-Day (TSK-003/004)", "Design Rationale"], fill=FILL_NAVY_MID, height=24)
    sla_rows = [
        ("Due Time (IST)", "11:00 AM\n(Each working day)", "05:00 PM\n(Day 7)", "05:00 PM\n(Day 15 / Day 30)", "Morning ops sync vs end-of-day portal ticket cutoffs."),
        ("Proof Method", "Tier 1: 1-Click Checkbox\n(+ optional WA link)\nTier 2: 2-tap Google Form\nTier 3: WA Webhook stub", "Portal Ticket ID\n(Regex validated)", "Portal Ticket ID\n(Regex validated)", "Balances low friction for daily WhatsApp tasks with strict auditability."),
        ("Pre-Due Reminder", "10:00 AM (-1 hr)\nMax 1/cycle", "04:00 PM (-1 hr)\nMax 1/cycle", "04:00 PM (-1 hr)\nMax 1/cycle", "Prevents avoidable misses before triggering manager alerts."),
        ("L1 Same-Day Mgr Alert", "12:00 PM (+1 hr)\nSame day", "06:00 PM (+1 hr)\nSame day", "06:00 PM (+1 hr)\nSame day", "Guarantees same-day manager visibility while giving 1 hr grace."),
        ("Manager Ack SLA", "2 working hours\n(by 02:00 PM)", "2 working hours\n(next AM 11:30)", "4 working hours\n(next working day)", "Working-hour math ignores overnight/Sunday hours — no unfair 2 AM alerts!"),
        ("L2 Leadership Escalation", "+3 working hrs post-L1\n(or No-Ack > 2 hrs)", "+8 working hrs post-L1\n(or No-Ack > 2 hrs)", "+10 / +18 working hrs\n(or No-Ack > 4 hrs)", "Protects leadership inbox: escalates ONLY genuine SLA/ack failures."),
        ("Anti-Spam Dedup", "1 Alert per (Cycle, Stage)\n+ Digest Emailing", "1 Alert per (Cycle, Stage)\n+ Digest Emailing", "1 Alert per (Cycle, Stage)\n+ Digest Emailing", "Alert_Log Dedup_Key + LockService guarantees zero duplicate emails/cycles."),
    ]
    for idx, sr in enumerate(sla_rows, start=17):
        bg = FILL_WHITE if idx % 2 == 1 else FILL_LIGHT
        for col, val in enumerate(sr, start=1):
            c = ws.cell(row=idx, column=col, value=val)
            c.font = fnt(9, bold=(col == 1), color=SLATE_DARK if col == 1 else SLATE_TEXT)
            c.fill = bg
            c.border = CELL_BORDER
            c.alignment = aln("left", "center", wrap=True)
        ws.row_dimensions[idx].height = 40

    ws.row_dimensions[24].height = 12
    ws.merge_cells("A25:E25")
    note = ws.cell(
        row=25, column=1,
        value="QUICK START AFTER IMPORTING TO GOOGLE SHEETS:  1) Extensions → Apps Script → paste apps-script/ALL_IN_ONE_Code.gs (+ AckPage.html)  →  2) Reload Sheet  →  3) Menu 'Allo Task Ops' → 'Run All 8 Verification Tests'  →  4) Live emails: menu → 'Go Live Setup' (sets emails, real clock, 15-min trigger, sends a test email)."
    )
    note.font = fnt(9.5, bold=True, color=GREEN_FG)
    note.fill = FILL_GREEN
    note.alignment = aln("left", "center", wrap=True)
    note.border = CELL_BORDER
    ws.row_dimensions[25].height = 36


def build_my_pending_tasks(wb):
    ws = wb.create_sheet("My_Pending_Tasks")
    ws.sheet_properties.tabColor = "2563EB"
    set_widths(ws, [25, 10, 26, 15, 20, 13, 10, 13, 21, 22, 12, 24, 34])

    style_banner(
        ws, 13,
        "MY PENDING TASKS — Single-Point Employee Operating View",
        "Work ONLY in this tab. Yellow cells are editable: enter Ticket ID (Col J) OR check Mark Done (Col K) for Daily WhatsApp tasks. Cycle closes & next cycle queues automatically!",
    )

    ws.row_dimensions[3].height = 8

    # Row 4 Controls
    ws.row_dimensions[4].height = 24
    labels_and_vals = [
        (1, "Employee Filter:", False, FILL_STRIPE),
        (2, "ALL", True, FILL_EDIT),
        (3, "View Mode:", False, FILL_STRIPE),
        (4, "OPEN_ONLY", True, FILL_EDIT),
        (5, "Open Tasks:", False, FILL_STRIPE),
        (6, '=COUNTIFS(Task_Tracker!J2:J1000,"PENDING")+COUNTIFS(Task_Tracker!J2:J1000,"DUE_TODAY")+COUNTIFS(Task_Tracker!J2:J1000,"OVERDUE")+COUNTIFS(Task_Tracker!J2:J1000,"ESCALATED")', False, FILL_BLUE),
        (7, "Overdue / Esc:", False, FILL_STRIPE),
        (8, '=COUNTIFS(Task_Tracker!J2:J1000,"OVERDUE")+COUNTIFS(Task_Tracker!J2:J1000,"ESCALATED")', False, FILL_RED),
    ]
    for col, val, is_input, fill in labels_and_vals:
        c = ws.cell(row=4, column=col, value=val)
        c.fill = fill
        c.border = INPUT_BORDER if is_input else CELL_BORDER
        c.font = fnt(9.5, bold=True, color=RED_FG if col == 8 else (BLUE_FG if col == 6 else SLATE_DARK))
        c.alignment = aln("center", "center", wrap=False)

    ws.merge_cells("I4:M4")
    tip = ws.cell(row=4, column=9, value="💡 Tip: After changing Filter (B4/D4), Apps Script auto-refreshes rows. Do NOT edit Col A–I or Col M.")
    tip.font = fnt(8.8, italic=True, color=SLATE_MUTED)
    tip.fill = FILL_LIGHT
    tip.alignment = aln("left", "center", wrap=False)
    tip.border = CELL_BORDER

    ws.row_dimensions[5].height = 8

    headers = [
        "Cycle_Key\n(Locked)", "Task_ID", "Task_Name", "Assigned_To", "Frequency",
        "Due_Date", "Due_Time", "Status", "Proof_Required",
        "Ticket_ID_Or_Proof\n(EDIT HERE)", "Mark_Done\n(DAILY 1-CLICK)", "Notes\n(Optional)", "Feedback\n(Auto)"
    ]
    style_header_row(ws, 6, headers, fill=FILL_NAVY, height=32)
    ws.freeze_panes = "A7"

    # Initial Minimum Scenario open rows (synced with Task_Tracker Cycle 1)
    initial_rows = [
        ["TSK-001|C0001|2026-12-19", "TSK-001", "Daily Operations Update", "Employee A", "Daily (Working Days)", "2026-12-19", "11:00", "DUE_TODAY", "Checkbox / WA Link", "", False, "", "After WA update, check Col K (or paste link in J)"],
        ["TSK-002|C0001|2026-12-21", "TSK-002", "Portal Task A", "Employee B", "Every 7 Days", "2026-12-21", "17:00", "PENDING", "Ticket ID", "", False, "", "Enter Ticket ID in Col J"],
        ["TSK-003|C0001|2026-12-28", "TSK-003", "Portal Task B", "Employee C", "Every 15 Days", "2026-12-28", "17:00", "PENDING", "Ticket ID", "", False, "", "Enter Ticket ID in Col J"],
        ["TSK-004|C0001|2027-01-12", "TSK-004", "Portal Task C", "Employee D", "Every 30 Days", "2027-01-12", "17:00", "PENDING", "Ticket ID", "", False, "", "Enter Ticket ID in Col J"],
    ]
    for idx, rdata in enumerate(initial_rows, start=7):
        for col, val in enumerate(rdata, start=1):
            c = ws.cell(row=idx, column=col, value=val)
            is_edit = col in (10, 11, 12)
            c.fill = FILL_EDIT if is_edit else (FILL_STRIPE if idx % 2 == 0 else FILL_WHITE)
            c.border = INPUT_BORDER if is_edit else CELL_BORDER
            c.font = fnt(9.2, bold=(col in (3, 8)), color=SLATE_MUTED if col in (1, 13) else SLATE_DARK)
            c.alignment = aln("center" if col in (2, 5, 6, 7, 8, 9, 11) else "left", "center", wrap=True)
        ws.row_dimensions[idx].height = 24

    # Format additional ready rows visually (7..30)
    for idx in range(11, 25):
        for col in range(1, 14):
            c = ws.cell(row=idx, column=col)
            c.border = CELL_BORDER
            if col in (10, 11, 12):
                c.fill = FILL_EDIT
        ws.row_dimensions[idx].height = 20

    add_status_cf(ws, "H7:H100")

    dv_emp = DataValidation(type="list", formula1='"ALL,Employee A,Employee B,Employee C,Employee D"', allow_blank=False)
    dv_view = DataValidation(type="list", formula1='"OPEN_ONLY,INCLUDE_RECENT_DONE"', allow_blank=False)
    dv_bool = DataValidation(type="list", formula1='"TRUE,FALSE"', allow_blank=True)
    ws.add_data_validation(dv_emp)
    ws.add_data_validation(dv_view)
    ws.add_data_validation(dv_bool)
    dv_emp.add("B4")
    dv_view.add("D4")
    dv_bool.add("K7:K100")


def build_manager_dashboard(wb):
    ws = wb.create_sheet("Manager_Dashboard")
    ws.sheet_properties.tabColor = "1D4ED8"
    ws.views.sheetView[0].showGridLines = False
    set_widths(ws, [20, 26, 15, 13, 13, 13, 13, 15, 15, 14, 15])

    style_banner(
        ws, 11,
        "MANAGER DASHBOARD — Team Pending Reports, Overdue Visibility & SLA Health",
        "100% live formula view reading from Task_Tracker, Task_Master & Manager_Review. No manual checking of individual employees needed.",
    )
    ws.row_dimensions[3].height = 10

    # KPI Strip (Rows 4-5)
    kpis = [
        (1, "TOTAL OPEN", '=COUNTIFS(Task_Tracker!J2:J1000,"PENDING")+COUNTIFS(Task_Tracker!J2:J1000,"DUE_TODAY")+COUNTIFS(Task_Tracker!J2:J1000,"OVERDUE")+COUNTIFS(Task_Tracker!J2:J1000,"ESCALATED")', BLUE_BG, BLUE_FG),
        (2, "DUE TODAY", '=COUNTIFS(Task_Tracker!J2:J1000,"DUE_TODAY")', AMBER_BG, AMBER_FG),
        (3, "OVERDUE", '=COUNTIFS(Task_Tracker!J2:J1000,"OVERDUE")', RED_BG, RED_FG),
        (4, "ESCALATED (L2)", '=COUNTIFS(Task_Tracker!J2:J1000,"ESCALATED")', RED_BG, RED_FG),
        (6, "PENDING MGR ACK", '=COUNTIFS(Task_Tracker!R2:R1000,"PENDING_ACK")', AMBER_BG, AMBER_FG),
        (8, "COMPLETED CYCLES", '=COUNTIFS(Task_Tracker!J2:J1000,"COMPLETED")', GREEN_BG, GREEN_FG),
        (10, "ON-TIME RATE", '=IFERROR(COUNTIFS(Task_Tracker!O2:O1000,"YES")/(COUNTIFS(Task_Tracker!O2:O1000,"YES")+COUNTIFS(Task_Tracker!O2:O1000,"LATE")),1)', GREEN_BG, GREEN_FG),
    ]
    spans = [(1, 1), (2, 2), (3, 3), (4, 5), (6, 7), (8, 9), (10, 11)]
    ws.row_dimensions[4].height = 19
    ws.row_dimensions[5].height = 30
    for (col_s, col_e), (_, label, formula, bg, fg) in zip(spans, kpis):
        if col_e > col_s:
            ws.merge_cells(start_row=4, start_column=col_s, end_row=4, end_column=col_e)
            ws.merge_cells(start_row=5, start_column=col_s, end_row=5, end_column=col_e)
        cl = ws.cell(row=4, column=col_s, value=label)
        cl.font = fnt(8.5, bold=True, color=fg)
        cl.fill = PatternFill("solid", fgColor=bg)
        cl.alignment = aln("center", "center", wrap=False)
        cv = ws.cell(row=5, column=col_s, value=formula)
        cv.font = fnt(16, bold=True, color=fg)
        cv.fill = PatternFill("solid", fgColor=bg)
        cv.alignment = aln("center", "center", wrap=False)
        if label == "ON-TIME RATE":
            cv.number_format = "0%"
        for c_i in range(col_s, col_e + 1):
            ws.cell(row=4, column=c_i).border = CELL_BORDER
            ws.cell(row=5, column=c_i).border = CELL_BORDER
            ws.cell(row=4, column=c_i).fill = PatternFill("solid", fgColor=bg)
            ws.cell(row=5, column=c_i).fill = PatternFill("solid", fgColor=bg)

    ws.row_dimensions[6].height = 12

    # Section A: Team Accountability Matrix
    ws.merge_cells("A7:K7")
    sa = ws.cell(row=7, column=1, value="A. TEAM ACCOUNTABILITY MATRIX (LIVE BY EMPLOYEE)")
    sa.font = fnt(10, bold=True, color=NAVY)
    sa.fill = FILL_STRIPE
    sa.alignment = aln("left", "center")
    ws.row_dimensions[7].height = 22

    style_header_row(
        ws, 8,
        ["Employee", "Email", "Active Open", "Pending", "Due Today", "Overdue", "Escalated (L2)", "Awaiting Ack", "Completed", "On-Time %", "Health"],
        fill=FILL_NAVY_MID, height=26,
    )
    employees = [
        ("Employee A", "employee.a@allo-example.com"),
        ("Employee B", "employee.b@allo-example.com"),
        ("Employee C", "employee.c@allo-example.com"),
        ("Employee D", "employee.d@allo-example.com"),
    ]
    for idx, (ename, email) in enumerate(employees, start=9):
        bg = FILL_WHITE if idx % 2 == 1 else FILL_LIGHT
        vals = [
            ename,
            email,
            f'=D{idx}+E{idx}+F{idx}+G{idx}',
            f'=COUNTIFS(Task_Tracker!$E$2:$E$1000,A{idx},Task_Tracker!$J$2:$J$1000,"PENDING")',
            f'=COUNTIFS(Task_Tracker!$E$2:$E$1000,A{idx},Task_Tracker!$J$2:$J$1000,"DUE_TODAY")',
            f'=COUNTIFS(Task_Tracker!$E$2:$E$1000,A{idx},Task_Tracker!$J$2:$J$1000,"OVERDUE")',
            f'=COUNTIFS(Task_Tracker!$E$2:$E$1000,A{idx},Task_Tracker!$J$2:$J$1000,"ESCALATED")',
            f'=COUNTIFS(Task_Tracker!$E$2:$E$1000,A{idx},Task_Tracker!$R$2:$R$1000,"PENDING_ACK")',
            f'=COUNTIFS(Task_Tracker!$E$2:$E$1000,A{idx},Task_Tracker!$J$2:$J$1000,"COMPLETED")',
            f'=IFERROR(COUNTIFS(Task_Tracker!$E$2:$E$1000,A{idx},Task_Tracker!$O$2:$O$1000,"YES")/(COUNTIFS(Task_Tracker!$E$2:$E$1000,A{idx},Task_Tracker!$O$2:$O$1000,"YES")+COUNTIFS(Task_Tracker!$E$2:$E$1000,A{idx},Task_Tracker!$O$2:$O$1000,"LATE")),1)',
            f'=IF(G{idx}>0,"AT RISK",IF(F{idx}>0,"WATCH","HEALTHY"))',
        ]
        for col, v in enumerate(vals, start=1):
            c = ws.cell(row=idx, column=col, value=v)
            c.fill = bg
            c.border = CELL_BORDER
            c.font = fnt(9.2, bold=(col in (1, 11)), color=SLATE_DARK if col == 1 else SLATE_TEXT)
            c.alignment = aln("left" if col in (1, 2) else "center", "center", wrap=False)
            if col == 10:
                c.number_format = "0%"
        ws.row_dimensions[idx].height = 22

    # Total row
    ws.cell(row=13, column=1, value="TOTAL").font = fnt(9.2, bold=True, color=NAVY)
    ws.cell(row=13, column=2, value="All Active Team Members").font = fnt(9, italic=True, color=SLATE_MUTED)
    for col in range(3, 10):
        cl = get_column_letter(col)
        c = ws.cell(row=13, column=col, value=f"=SUM({cl}9:{cl}12)")
        c.font = fnt(9.5, bold=True, color=NAVY)
        c.alignment = aln("center", "center")
    c_ot = ws.cell(row=13, column=10, value='=IFERROR(COUNTIFS(Task_Tracker!$O$2:$O$1000,"YES")/(COUNTIFS(Task_Tracker!$O$2:$O$1000,"YES")+COUNTIFS(Task_Tracker!$O$2:$O$1000,"LATE")),1)')
    c_ot.number_format = "0%"
    c_ot.font = fnt(9.5, bold=True, color=NAVY)
    c_ot.alignment = aln("center", "center")
    ws.cell(row=13, column=11, value='=IF(G13>0,"AT RISK",IF(F13>0,"WATCH","HEALTHY"))').alignment = aln("center", "center")
    for col in range(1, 12):
        ws.cell(row=13, column=col).fill = FILL_STRIPE
        ws.cell(row=13, column=col).border = CELL_BORDER
    ws.row_dimensions[13].height = 23

    add_status_cf(ws, "K9:K13")
    ws.row_dimensions[14].height = 12

    # Section B: Recurring Task Health (linked from Task_Master)
    ws.merge_cells("A15:K15")
    sb = ws.cell(row=15, column=1, value="B. RECURRING TASK CADENCE HEALTH (LINKED TO TASK_MASTER)")
    sb.font = fnt(10, bold=True, color=NAVY)
    sb.fill = FILL_STRIPE
    sb.alignment = aln("left", "center")
    ws.row_dimensions[15].height = 22

    style_header_row(
        ws, 16,
        ["Task_ID", "Task_Name", "Owner", "Freq (Days)", "Anchor", "Cycle #", "Next Due", "Proof Type", "L1 Delay (h)", "Ack SLA (h)", "L2 After L1 (h)"],
        fill=FILL_NAVY_MID, height=25,
    )
    for i in range(4):
        tm_r = 2 + i
        dr = 17 + i
        bg = FILL_WHITE if dr % 2 == 1 else FILL_LIGHT
        refs = [
            f"=IF(Task_Master!A{tm_r}=\"\",\"\",Task_Master!A{tm_r})",
            f"=IF(Task_Master!B{tm_r}=\"\",\"\",Task_Master!B{tm_r})",
            f"=IF(Task_Master!D{tm_r}=\"\",\"\",Task_Master!D{tm_r})",
            f"=IF(Task_Master!H{tm_r}=\"\",\"\",Task_Master!H{tm_r})",
            f"=IF(Task_Master!J{tm_r}=\"\",\"\",Task_Master!J{tm_r})",
            f"=IF(Task_Master!Q{tm_r}=\"\",\"\",Task_Master!Q{tm_r})",
            f"=IF(Task_Master!S{tm_r}=\"\",\"\",Task_Master!S{tm_r})",
            f"=IF(Task_Master!L{tm_r}=\"\",\"\",Task_Master!L{tm_r})",
            f"=IF(Task_Master!M{tm_r}=\"\",\"\",Task_Master!M{tm_r})",
            f"=IF(Task_Master!N{tm_r}=\"\",\"\",Task_Master!N{tm_r})",
            f"=IF(Task_Master!O{tm_r}=\"\",\"\",Task_Master!O{tm_r})",
        ]
        for col, v in enumerate(refs, start=1):
            c = ws.cell(row=dr, column=col, value=v)
            c.fill = bg
            c.border = CELL_BORDER
            c.font = fnt(9.2, bold=(col == 1), color=SLATE_TEXT)
            c.alignment = aln("left" if col in (2, 3) else "center", "center", wrap=False)
        ws.row_dimensions[dr].height = 21

    ws.row_dimensions[21].height = 12

    # Section C: Live Escalation & Manager Review Watchlist (linked directly to Manager_Review)
    ws.merge_cells("A22:K22")
    sc = ws.cell(row=22, column=1, value="C. LIVE ACTION WATCHLIST — OVERDUE, ESCALATED & AWAITING MANAGER ACK (MIRRORS MANAGER_REVIEW)")
    sc.font = fnt(10, bold=True, color=NAVY)
    sc.fill = FILL_STRIPE
    sc.alignment = aln("left", "center")
    ws.row_dimensions[22].height = 22

    style_header_row(
        ws, 23,
        ["Cycle_Key", "Task_Name", "Assigned_To", "Due (IST)", "Task Status", "L1 Sent At", "Ack SLA Due", "Ack Status", "Ack By / At", "L2 Escalation", "Mgr Note"],
        fill=FILL_NAVY_MID, height=25,
    )
    mr_map = [1, 3, 4, 5, 6, 7, 8, 9, 12, 13, 11]
    for i in range(10):
        mr_r = 5 + i
        dr = 24 + i
        bg = FILL_WHITE if dr % 2 == 1 else FILL_LIGHT
        for col, mr_c in enumerate(mr_map, start=1):
            cl = get_column_letter(mr_c)
            c = ws.cell(row=dr, column=col, value=f'=IF(Manager_Review!{cl}{mr_r}="","",Manager_Review!{cl}{mr_r})')
            c.fill = bg
            c.border = CELL_BORDER
            c.font = fnt(8.8, color=SLATE_TEXT)
            c.alignment = aln("center" if col in (4, 5, 6, 7, 8) else "left", "center", wrap=True)
        ws.row_dimensions[dr].height = 21

    add_status_cf(ws, "E24:E33")
    add_status_cf(ws, "H24:H33")


def build_manager_review(wb):
    ws = wb.create_sheet("Manager_Review")
    ws.sheet_properties.tabColor = "0369A1"
    set_widths(ws, [25, 10, 24, 15, 18, 13, 18, 18, 15, 13, 26, 26, 28])

    style_banner(
        ws, 13,
        "MANAGER REVIEW & ACKNOWLEDGEMENT QUEUE — Single-Point Manager Action",
        "Acknowledge L1 alerts either via (1) 1-click button in the Gmail Manager Alert email, OR (2) checking Col J below (optional note in Col K). Auto-stamps Ack_By & Ack_At.",
    )
    ws.row_dimensions[3].height = 8

    headers = [
        "Cycle_Key", "Task_ID", "Task_Name", "Assigned_To", "Due_DateTime",
        "Task_Status", "L1_Alert_Sent_At", "Ack_SLA_Due_At", "Ack_Status",
        "Acknowledge\n(CHECKBOX)", "Manager_Note\n(Optional)", "Ack_By_And_At\n(Auto)", "L2_Escalation_Status"
    ]
    style_header_row(ws, 4, headers, fill=FILL_NAVY, height=32)
    ws.freeze_panes = "A5"

    for r in range(5, 25):
        for col in range(1, 14):
            c = ws.cell(row=r, column=col)
            is_edit = col in (10, 11)
            c.fill = FILL_EDIT if is_edit else (FILL_STRIPE if r % 2 == 0 else FILL_WHITE)
            c.border = INPUT_BORDER if is_edit else CELL_BORDER
        ws.row_dimensions[r].height = 22

    add_status_cf(ws, "F5:F100")
    add_status_cf(ws, "I5:I100")
    dv_bool = DataValidation(type="list", formula1='"TRUE,FALSE"', allow_blank=True)
    ws.add_data_validation(dv_bool)
    dv_bool.add("J5:J100")


def build_task_master(wb):
    ws = wb.create_sheet("Task_Master")
    ws.sheet_properties.tabColor = GREEN_TAB
    set_widths(ws, [10, 26, 13, 14, 27, 18, 27, 11, 13, 12, 10, 18, 12, 12, 13, 9, 10, 18, 13, 24])

    headers = [
        "Task_ID", "Task_Name", "Category", "Assigned_To", "Employee_Email",
        "Manager_Name", "Manager_Email", "Freq_Days", "Work_Days_Only", "Anchor_Mode",
        "Due_Time", "Proof_Type", "L1_Delay_Hrs", "Ack_SLA_Hrs", "L2_After_L1_Hrs",
        "Active", "Cycle_No", "Last_Completed_At", "Next_Due_Date", "Portal_Or_Channel_Ref"
    ]
    style_header_row(ws, 1, headers, fill=PatternFill("solid", fgColor=GREEN_TAB), height=30)
    ws.freeze_panes = "C2"

    # Exact Section 3 Minimum Scenario rows
    rows = [
        ["TSK-001", "Daily Operations Update", "Daily Ops", "Employee A", "employee.a@allo-example.com", "Operations Manager", "manager.demo@allo-example.com", 1, True, "SCHEDULE", "11:00", "CHECKBOX_OR_LINK", 1, 2, 3, True, 1, "", "2026-12-19", "WhatsApp Ops Group"],
        ["TSK-002", "Portal Task A", "Portal Ops", "Employee B", "employee.b@allo-example.com", "Operations Manager", "manager.demo@allo-example.com", 7, True, "SCHEDULE", "17:00", "TICKET_ID", 1, 2, 8, True, 1, "", "2026-12-21", "Internal / External Portal"],
        ["TSK-003", "Portal Task B", "Portal Ops", "Employee C", "employee.c@allo-example.com", "Operations Manager", "manager.demo@allo-example.com", 15, True, "SCHEDULE", "17:00", "TICKET_ID", 1, 4, 10, True, 1, "", "2026-12-28", "Internal / External Portal"],
        ["TSK-004", "Portal Task C", "Portal Ops", "Employee D", "employee.d@allo-example.com", "Operations Manager", "manager.demo@allo-example.com", 30, True, "SCHEDULE", "17:00", "TICKET_ID", 1, 4, 18, True, 1, "", "2027-01-12", "Internal / External Portal"],
    ]
    for idx, rdata in enumerate(rows, start=2):
        bg = FILL_WHITE if idx % 2 == 0 else FILL_LIGHT
        for col, val in enumerate(rdata, start=1):
            c = ws.cell(row=idx, column=col, value=val)
            c.fill = bg
            c.border = CELL_BORDER
            c.font = fnt(9.2, bold=(col in (1, 2)), color=SLATE_DARK if col == 1 else SLATE_TEXT)
            c.alignment = aln("center" if col in (1, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 19) else "left", "center", wrap=True)
        ws.row_dimensions[idx].height = 24

    # Data validations for easy extension (e.g., adding Allo Innoware CSAT/Returns/Redelivery tasks later)
    dv_anchor = DataValidation(type="list", formula1='"SCHEDULE,COMPLETION"', allow_blank=False)
    dv_proof = DataValidation(type="list", formula1='"TICKET_ID,CHECKBOX_OR_LINK,TEXT_OR_LINK"', allow_blank=False)
    dv_bool = DataValidation(type="list", formula1='"TRUE,FALSE"', allow_blank=False)
    ws.add_data_validation(dv_anchor)
    ws.add_data_validation(dv_proof)
    ws.add_data_validation(dv_bool)
    dv_anchor.add("J2:J100")
    dv_proof.add("L2:L100")
    dv_bool.add("I2:I100")
    dv_bool.add("P2:P100")


def build_task_tracker(wb):
    ws = wb.create_sheet("Task_Tracker")
    ws.sheet_properties.tabColor = GREEN_TAB
    set_widths(ws, [25, 10, 9, 24, 14, 25, 10, 12, 9, 12, 18, 22, 15, 18, 9, 24, 18, 15, 18, 18, 18, 22, 25, 18])

    headers = [
        "Cycle_Key", "Task_ID", "Cycle_No", "Task_Name", "Assigned_To", "Employee_Email",
        "Freq_Days", "Due_Date", "Due_Time", "Status", "Proof_Type", "Ticket_ID_Or_Proof",
        "Completed_By", "Completed_At", "On_Time", "Completion_Notes", "L1_Alert_Sent_At",
        "Mgr_Ack_Status", "Mgr_Ack_By", "Mgr_Ack_At", "L2_Escalated_At", "Escalation_Reason",
        "Next_Cycle_Key", "Created_At"
    ]
    style_header_row(ws, 1, headers, fill=PatternFill("solid", fgColor=GREEN_TAB), height=30)
    ws.freeze_panes = "B2"

    rows = [
        ["TSK-001|C0001|2026-12-19", "TSK-001", 1, "Daily Operations Update", "Employee A", "employee.a@allo-example.com", 1, "2026-12-19", "11:00", "DUE_TODAY", "CHECKBOX_OR_LINK", "", "", "", "", "", "", "NONE", "", "", "", "", "", "2026-12-19 09:45"],
        ["TSK-002|C0001|2026-12-21", "TSK-002", 1, "Portal Task A", "Employee B", "employee.b@allo-example.com", 7, "2026-12-21", "17:00", "PENDING", "TICKET_ID", "", "", "", "", "", "", "NONE", "", "", "", "", "", "2026-12-19 09:45"],
        ["TSK-003|C0001|2026-12-28", "TSK-003", 1, "Portal Task B", "Employee C", "employee.c@allo-example.com", 15, "2026-12-28", "17:00", "PENDING", "TICKET_ID", "", "", "", "", "", "", "NONE", "", "", "", "", "", "2026-12-19 09:45"],
        ["TSK-004|C0001|2027-01-12", "TSK-004", 1, "Portal Task C", "Employee D", "employee.d@allo-example.com", 30, "2027-01-12", "17:00", "PENDING", "TICKET_ID", "", "", "", "", "", "", "NONE", "", "", "", "", "", "2026-12-19 09:45"],
    ]
    for idx, rdata in enumerate(rows, start=2):
        bg = FILL_WHITE if idx % 2 == 0 else FILL_LIGHT
        for col, val in enumerate(rdata, start=1):
            c = ws.cell(row=idx, column=col, value=val)
            c.fill = bg
            c.border = CELL_BORDER
            c.font = fnt(9, color=SLATE_TEXT)
            c.alignment = aln("center" if col in (2, 3, 7, 8, 9, 10, 15, 18) else "left", "center", wrap=False)
        ws.row_dimensions[idx].height = 22

    add_status_cf(ws, "J2:J1000")
    add_status_cf(ws, "O2:O1000")
    add_status_cf(ws, "R2:R1000")


def build_completion_log(wb):
    ws = wb.create_sheet("Completion_Log")
    ws.sheet_properties.tabColor = GREEN_TAB
    set_widths(ws, [12, 26, 10, 9, 25, 18, 19, 18, 25, 17, 9, 30])
    headers = [
        "Log_ID", "Cycle_Key", "Task_ID", "Cycle_No", "Task_Name", "Completed_By",
        "Completed_At", "Proof_Type", "Ticket_ID_Or_Proof", "Source_Channel", "On_Time", "Notes"
    ]
    style_header_row(ws, 1, headers, fill=PatternFill("solid", fgColor=GREEN_TAB), height=28)
    ws.freeze_panes = "B2"
    add_status_cf(ws, "K2:K1000")


def build_alert_log(wb):
    ws = wb.create_sheet("Alert_Log")
    ws.sheet_properties.tabColor = GREEN_TAB
    set_widths(ws, [38, 25, 10, 24, 14, 20, 26, 18, 16, 40, 22, 18, 38])
    headers = [
        "Dedup_Key", "Cycle_Key", "Task_ID", "Task_Name", "Assigned_To", "Alert_Stage",
        "Recipient_Email", "Sent_At", "Delivery_Mode", "Subject", "Escalation_Reason",
        "Ack_Token", "Message_Summary"
    ]
    style_header_row(ws, 1, headers, fill=PatternFill("solid", fgColor=GREEN_TAB), height=28)
    ws.freeze_panes = "B2"


def build_config(wb):
    ws = wb.create_sheet("Config")
    ws.sheet_properties.tabColor = AMBER_TAB
    set_widths(ws, [28, 30, 52, 4, 16, 28])

    style_header_row(ws, 1, ["Setting_Key", "Value", "Description", "", "Holiday_Date", "Holiday_Name"], fill=PatternFill("solid", fgColor=AMBER_TAB), height=26)
    ws.cell(row=1, column=4).fill = FILL_WHITE
    ws.cell(row=1, column=4).border = Border()
    ws.freeze_panes = "A2"

    settings = [
        ("TIMEZONE", "Asia/Kolkata", "System timezone (IST) for all due times, SLA hours, and timestamps."),
        ("COMPANY_NAME", "Allo Innoware", "Displayed in alert emails and acknowledgement portal."),
        ("SYSTEM_MANAGER_NAME", "Operations Manager", "Default fallback manager name."),
        ("SYSTEM_MANAGER_EMAIL", "manager.demo@allo-example.com", "Default L1 manager alert email (replace with live email)."),
        ("LEADERSHIP_EMAIL", "leadership.demo@allo-example.com", "L2 leadership escalation email (replace with live email)."),
        ("WORK_DAYS", "MON,TUE,WED,THU,FRI,SAT", "Working days for Daily tasks & working-hour SLA math."),
        ("WORK_START_HOUR", "09:30", "Business day start (IST) for SLA hour counting."),
        ("WORK_END_HOUR", "18:30", "Business day end (IST) for SLA hour counting."),
        ("PRE_DUE_REMINDER_ENABLED", "TRUE", "Send 1 soft reminder to employee before due time."),
        ("PRE_DUE_REMINDER_HOURS", "1", "Hours before due time for soft pre-due reminder."),
        ("EMAIL_DELIVERY_MODE", "DIGEST", "DIGEST (1 combined email per recipient per sweep) or PER_EVENT."),
        ("DRY_RUN_EMAIL", "TRUE", "TRUE = log alerts in Alert_Log only (safe demo). FALSE = send real Gmail."),
        ("OVERRIDE_RECIPIENT_EMAIL", "", "Optional: route ALL emails to one evaluator test address."),
        ("SIMULATION_NOW", "2026-12-19 09:45", "Blank = live clock. Set YYYY-MM-DD HH:MM to fast-forward for testing."),
        ("TICKET_ID_REGEX", "^[A-Za-z0-9][A-Za-z0-9-_/#]{2,31}$", "Regex validation for Ticket IDs (blocks 'done'/'ok'/spaces)."),
        ("L2_REPEAT_REMINDER_HOURS", "0", "0 = never re-spam leadership after L2 escalation."),
        ("WEB_APP_URL", "", "Optional: paste deployed Apps Script Web App URL for 1-click email Ack."),
        ("AUTO_SYNC_WORKSPACE", "TRUE", "TRUE = automatically refresh My_Pending_Tasks & Manager_Review."),
        ("KEEP_RECENT_COMPLETED_DAYS", "2", "Days to keep completed items visible when View Mode = INCLUDE_RECENT_DONE."),
        ("WHATSAPP_WEBHOOK_SECRET", "CHANGE_ME_SECRET", "Shared secret for optional doPost() WhatsApp webhook."),
        ("MORNING_DIGEST_ENABLED", "TRUE", "Each working morning, email every employee ONE list of tasks due today / overdue / upcoming."),
        ("DIGEST_LOOKAHEAD_DAYS", "2", "Morning digest also shows tasks due within this many days."),
        ("EOD_SUMMARY_ENABLED", "TRUE", "Email the manager an end-of-day team scorecard (open, overdue, on-time %)."),
        ("EOD_SUMMARY_TIME", "18:00", "Time (IST) after which the end-of-day summary is sent (once per working day)."),
        ("WEEKLY_REPORT_ENABLED", "TRUE", "First working day of each week: leadership scorecard (on-time %, L1/L2 counts, ack rate)."),
    ]
    holidays = [
        ("2026-12-25", "Christmas Day (Sample)"),
        ("2027-01-01", "New Year's Day (Sample)"),
        ("2027-01-26", "Republic Day (Sample)"),
    ]
    for i, (k, v, desc) in enumerate(settings, start=2):
        bg = FILL_WHITE if i % 2 == 0 else FILL_LIGHT
        ck = ws.cell(row=i, column=1, value=k)
        cv = ws.cell(row=i, column=2, value=v)
        cd = ws.cell(row=i, column=3, value=desc)
        ck.font = fnt(9.2, bold=True, color=SLATE_DARK)
        cv.font = fnt(9.2, bold=True, color=BLUE_FG)
        cd.font = fnt(8.9, color=SLATE_MUTED)
        ck.fill = bg
        cv.fill = FILL_EDIT
        cd.fill = bg
        ck.border = CELL_BORDER
        cv.border = INPUT_BORDER
        cd.border = CELL_BORDER
        ck.alignment = aln("left", "center", wrap=False)
        cv.alignment = aln("left", "center", wrap=False)
        cd.alignment = aln("left", "center", wrap=True)
        ws.row_dimensions[i].height = 21

        if i - 2 < len(holidays):
            hd, hn = holidays[i - 2]
            chd = ws.cell(row=i, column=5, value=hd)
            chn = ws.cell(row=i, column=6, value=hn)
            chd.fill = FILL_EDIT
            chn.fill = FILL_EDIT
            chd.border = INPUT_BORDER
            chn.border = INPUT_BORDER
            chd.font = fnt(9, color=SLATE_DARK)
            chn.font = fnt(9, color=SLATE_DARK)
            chd.alignment = aln("center", "center")
            chn.alignment = aln("left", "center")


def build_test_cases(wb):
    ws = wb.create_sheet("Test_Cases")
    ws.sheet_properties.tabColor = AMBER_TAB
    set_widths(ws, [10, 26, 36, 36, 40, 28, 11, 18])

    style_banner(
        ws, 8,
        "VERIFICATION TEST SUITE — All 8 Assignment Requirements (Section 6)",
        "Run Menu 'Allo Task Ops' → 'Run All 8 Verification Tests' in Google Sheets to execute automatically and stamp live PASS/FAIL + Evidence Keys below.",
    )
    ws.row_dimensions[3].height = 24
    ws.merge_cells("A3:F3")
    note = ws.cell(row=3, column=1, value="Automated deterministic verification using Section 3 Minimum Scenario + Config.SIMULATION_NOW clock control.")
    note.font = fnt(9, italic=True, color=SLATE_MUTED)
    note.fill = FILL_LIGHT
    note.alignment = aln("left", "center")
    ws.cell(row=3, column=7, value="PASSED:").font = fnt(9.5, bold=True, color=NAVY)
    ws.cell(row=3, column=7).fill = FILL_STRIPE
    ws.cell(row=3, column=7).alignment = aln("right", "center")
    cp = ws.cell(row=3, column=8, value='=COUNTIF(G5:G12,"PASS") & " / " & COUNTA(A5:A12)')
    cp.font = fnt(10, bold=True, color=GREEN_FG)
    cp.fill = FILL_GREEN
    cp.alignment = aln("center", "center")
    for c_i in range(1, 9):
        ws.cell(row=3, column=c_i).border = CELL_BORDER

    headers = ["Test_ID", "Requirement_Name", "Scenario_Tested", "Expected_Outcome", "Actual_Result", "Evidence_Keys", "Status", "Last_Run_At"]
    style_header_row(ws, 4, headers, fill=PatternFill("solid", fgColor=AMBER_TAB), height=28)
    ws.freeze_panes = "A5"

    tests = [
        ("TEST-1", "Recurring Cycle Logic", "Complete 7-day Portal Task A (TSK-002, due 2026-12-21) with TKT-7001.", "Cycle 1 closes; Cycle 2 auto-created due 2026-12-28 (+7 days)."),
        ("TEST-2", "Single-Point Completion", "Employee C enters TKT-1501 once in My_Pending_Tasks for TSK-003.", "Updates Task_Tracker, Completion_Log & queues next cycle without duplication."),
        ("TEST-3", "Daily Task Completion Method", "Employee A checks Mark Done (no Ticket ID) for Saturday Daily Ops Update (TSK-001).", "Auto-generates Proof ID (DLY-...), skips Sunday, rolls next due to Mon 2026-12-21."),
        ("TEST-4", "Same-Day Manager Alert (L1)", "Clock at Mon 2026-12-21 12:15 IST (TSK-001 due 11:00 IST untouched).", "Triggers 1 same-day L1 Manager Alert; sets Mgr_Ack_Status = PENDING_ACK."),
        ("TEST-5", "Manager Acknowledgement", "Manager acknowledges TSK-001 L1 alert at 12:45 IST (within 2h Ack SLA).", "Mgr_Ack_Status = ACKNOWLEDGED with actor & timestamp; logged in Alert_Log."),
        ("TEST-6", "Leadership Escalation (L2)", "Clock at Mon 2026-12-21 15:30 IST (TSK-001 unresolved 3h15m after L1).", "Auto-escalates to leadership (UNRESOLVED_OVERDUE); status = ESCALATED."),
        ("TEST-7", "Escalation Timing / Working-Hour SLA", "TSK-002 due 2026-12-28 17:00: check 17:30, 18:10, and next day 12:00.", "Grace=0 alerts; L1 at 18:10; overnight skipped; L2 MANAGER_NO_ACK at 12:00."),
        ("TEST-8", "No Duplicate Alerts / Cycles / Logs", "Re-run sweep twice AND replay completed TSK-002 C0001.", "0 duplicate cycles, 0 duplicate completion logs, 0 duplicate L1/L2 emails."),
    ]
    for idx, (tid, req, scen, exp) in enumerate(tests, start=5):
        bg = FILL_WHITE if idx % 2 == 1 else FILL_LIGHT
        row_vals = [tid, req, scen, exp, "Click 'Allo Task Ops → Run All 8 Verification Tests' to populate live.", "", "READY", ""]
        for col, val in enumerate(row_vals, start=1):
            c = ws.cell(row=idx, column=col, value=val)
            c.fill = bg
            c.border = CELL_BORDER
            c.font = fnt(9, bold=(col in (1, 2, 7)), color=SLATE_DARK if col in (1, 2) else SLATE_TEXT)
            c.alignment = aln("center" if col in (1, 7, 8) else "left", "center", wrap=True)
        ws.row_dimensions[idx].height = 38

    add_status_cf(ws, "G5:G12")


def bundle_apps_script():
    order = [
        "Config.gs",
        "Utils.gs",
        "CoreEngine.gs",
        "EscalationEngine.gs",
        "TriggersAndUI.gs",
        "Notifications.gs",
        "ScenarioPresets.gs",
        "TestSuite.gs",
    ]
    parts = [
        "/**",
        " * ALLO INNOWARE — Recurring Task Tracking, Pending Reports & Escalation System",
        " * ALL_IN_ONE_Code.gs — Auto-bundled single-file version for fast copy-paste into Google Apps Script.",
        " * (Also add AckPage.html in Apps Script for the 1-click Email Manager Acknowledgement portal.)",
        " */",
        "",
    ]
    for name in order:
        p = APPS_SCRIPT_DIR / name
        parts.append(f"// ==================== {name} ====================")
        parts.append(p.read_text(encoding="utf-8").strip())
        parts.append("")
    out = APPS_SCRIPT_DIR / "ALL_IN_ONE_Code.gs"
    out.write_text("\n".join(parts), encoding="utf-8")
    print(f"Bundled {out.name} ({len(parts)} blocks)")


def main():
    wb = openpyxl.Workbook()
    build_start_here(wb)
    build_my_pending_tasks(wb)
    build_manager_dashboard(wb)
    build_manager_review(wb)
    build_task_master(wb)
    build_task_tracker(wb)
    build_completion_log(wb)
    build_alert_log(wb)
    build_config(wb)
    build_test_cases(wb)

    # Set print setup cleanly for key sheets
    for sh_name in ["Start_Here", "Manager_Dashboard", "My_Pending_Tasks", "Test_Cases"]:
        ws = wb[sh_name]
        ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0

    wb.save(OUT_XLSX)
    print(f"Generated {OUT_XLSX} with sheets: {wb.sheetnames}")
    bundle_apps_script()


if __name__ == "__main__":
    main()
