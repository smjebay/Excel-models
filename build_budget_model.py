"""
Home Budget Cash Flow Model Builder
Creates a comprehensive Excel workbook for household budgeting.
"""

import openpyxl
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side, GradientFill
)
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import CellIsRule
import datetime

# ── Colour palette ─────────────────────────────────────────────────────────────
C_DARK_BLUE   = "1F3864"   # header background
C_MID_BLUE    = "2E75B6"   # section header
C_LIGHT_BLUE  = "BDD7EE"   # alternating row
C_WHITE       = "FFFFFF"
C_GREEN       = "375623"   # positive / income
C_LIGHT_GREEN = "E2EFDA"
C_RED         = "C00000"   # negative / expense
C_LIGHT_RED   = "FFCCCC"
C_YELLOW      = "FFF2CC"   # summary highlight
C_ORANGE      = "ED7D31"   # sub-total rows
C_GREY        = "F2F2F2"
C_DARK_GREY   = "404040"

MONTHS = ["Jan","Feb","Mar","Apr","May","Jun",
          "Jul","Aug","Sep","Oct","Nov","Dec"]

# ── Helper: thin border ────────────────────────────────────────────────────────
def thin_border(top=True, bottom=True, left=True, right=True):
    s = Side(style="thin", color="BBBBBB")
    n = None
    return Border(
        top=s if top else n,
        bottom=s if bottom else n,
        left=s if left else n,
        right=s if right else n,
    )

def thick_border_bottom():
    return Border(bottom=Side(style="medium", color=C_DARK_BLUE))

# ── Helper: apply fill ─────────────────────────────────────────────────────────
def fill(hex_color):
    return PatternFill("solid", fgColor=hex_color)

# ── Helper: format currency column width ───────────────────────────────────────
def currency_fmt():
    return '#,##0.00;[Red]-#,##0.00'

def pct_fmt():
    return '0.0%'

# ── Helper: write a styled header cell ────────────────────────────────────────
def hdr(ws, row, col, value, bg=C_DARK_BLUE, fg=C_WHITE,
        bold=True, size=11, align="center", wrap=False):
    c = ws.cell(row=row, column=col, value=value)
    c.font  = Font(bold=bold, color=fg, size=size, name="Calibri")
    c.fill  = fill(bg)
    c.alignment = Alignment(horizontal=align, vertical="center",
                             wrap_text=wrap)
    c.border = thin_border()
    return c

# ── Helper: plain data cell ───────────────────────────────────────────────────
def cell(ws, row, col, value=None, fmt=None, bold=False,
         bg=None, fg=C_DARK_GREY, align="right", wrap=False):
    c = ws.cell(row=row, column=col, value=value)
    c.font  = Font(bold=bold, color=fg, size=10, name="Calibri")
    if bg:
        c.fill = fill(bg)
    if fmt:
        c.number_format = fmt
    c.alignment = Alignment(horizontal=align, vertical="center",
                             wrap_text=wrap)
    c.border = thin_border()
    return c


# ══════════════════════════════════════════════════════════════════════════════
# SHEET 1 – ASSUMPTIONS / SETTINGS
# ══════════════════════════════════════════════════════════════════════════════
def build_assumptions(wb):
    ws = wb.create_sheet("Assumptions")
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 32
    ws.column_dimensions["B"].width = 20
    ws.column_dimensions["C"].width = 28

    # Title
    ws.row_dimensions[1].height = 36
    ws.merge_cells("A1:C1")
    c = ws["A1"]
    c.value = "HOME BUDGET — ASSUMPTIONS & SETTINGS"
    c.font  = Font(bold=True, color=C_WHITE, size=14, name="Calibri")
    c.fill  = fill(C_DARK_BLUE)
    c.alignment = Alignment(horizontal="center", vertical="center")

    rows = [
        (3,  "General Settings",      None,           None),
        (4,  "Budget Year",           2026,           "Year"),
        (5,  "Currency Symbol",       "$",            "e.g. $, £, €"),
        (6,  "Pay Frequency",         "Monthly",      "Monthly / Bi-weekly / Weekly"),
        (7,  "Savings Goal (%)",      0.20,           "Target % of net income to save"),
        (8,  "Emergency Fund Target", 10000,          "3–6 months of expenses"),
        (9,  "Tax Rate (estimate)",   0.22,           "For gross→net conversion"),
        (11, "Household Info",        None,           None),
        (12, "Number of Adults",      2,              ""),
        (13, "Number of Children",    1,              ""),
        (14, "Home Ownership",        "Own",          "Own / Rent / Other"),
        (15, "Number of Vehicles",    2,              ""),
        (17, "Inflation Assumption",  0.03,           "Annual cost increase estimate"),
    ]

    for r, label, value, note in rows:
        is_section = value is None
        bg = C_MID_BLUE if is_section else None
        fg = C_WHITE    if is_section else C_DARK_GREY
        bld = is_section
        ws.row_dimensions[r].height = 22 if is_section else 20

        lc = ws.cell(row=r, column=1, value=label)
        lc.font = Font(bold=bld, color=fg, size=10 if not is_section else 11,
                       name="Calibri")
        if is_section:
            lc.fill = fill(bg)
        lc.alignment = Alignment(horizontal="left", vertical="center")
        lc.border = thin_border()

        if not is_section:
            vc = ws.cell(row=r, column=2, value=value)
            vc.font = Font(bold=True, color=C_MID_BLUE, size=10, name="Calibri")
            vc.alignment = Alignment(horizontal="center", vertical="center")
            vc.border = thin_border()
            if isinstance(value, float) and value < 1:
                vc.number_format = pct_fmt()
            elif isinstance(value, (int, float)) and value >= 100:
                vc.number_format = currency_fmt()

            nc = ws.cell(row=r, column=3, value=note)
            nc.font = Font(italic=True, color="888888", size=9, name="Calibri")
            nc.alignment = Alignment(horizontal="left", vertical="center")
            nc.border = thin_border()
            nc.fill = fill(C_GREY)

    # Named ranges hint
    ws.cell(row=19, column=1, value="Named cells used in formulas:").font = \
        Font(bold=True, italic=True, color=C_DARK_GREY, size=9)
    hints = [
        (20, "Budget Year",   "Assumptions!B4"),
        (21, "Savings Goal",  "Assumptions!B7"),
        (22, "Tax Rate",      "Assumptions!B9"),
        (23, "Inflation",     "Assumptions!B17"),
    ]
    for r, nm, ref in hints:
        ws.cell(row=r, column=1, value=nm).font  = Font(size=9, name="Calibri")
        ws.cell(row=r, column=2, value=ref).font = Font(size=9, color="888888",
                                                         name="Calibri", italic=True)


# ══════════════════════════════════════════════════════════════════════════════
# SHEET 2 – MONTHLY CASH FLOW (main model)
# ══════════════════════════════════════════════════════════════════════════════

INCOME_CATS = [
    ("Primary Salary / Wages",       5000),
    ("Secondary Salary / Wages",     2500),
    ("Freelance / Side Income",         0),
    ("Rental Income",                   0),
    ("Investment Dividends",          100),
    ("Government Benefits",             0),
    ("Other Income",                    0),
]

EXPENSE_SECTIONS = [
    ("HOUSING", [
        ("Mortgage / Rent",           1800),
        ("Property Tax (monthly)",     250),
        ("Home Insurance",             120),
        ("HOA Fees",                     0),
        ("Home Maintenance / Repairs",  80),
        ("Utilities – Electric",        90),
        ("Utilities – Gas / Heating",   60),
        ("Utilities – Water & Sewer",   40),
        ("Trash & Recycling",           20),
        ("Internet",                    60),
        ("Phone / Mobile",              80),
        ("Cable / Streaming Services",  50),
    ]),
    ("FOOD & GROCERIES", [
        ("Groceries",                  600),
        ("Dining Out / Takeaway",      200),
        ("Coffee Shops",                50),
        ("Work Lunches",                80),
        ("Alcohol & Beverages",         60),
    ]),
    ("TRANSPORTATION", [
        ("Car Payment 1",              450),
        ("Car Payment 2",                0),
        ("Car Insurance",              180),
        ("Fuel / Petrol",              150),
        ("Vehicle Maintenance",         50),
        ("Parking & Tolls",             30),
        ("Public Transport",             0),
        ("Ride Share / Taxis",          20),
    ]),
    ("HEALTHCARE", [
        ("Health Insurance Premium",   300),
        ("Dental Insurance",            30),
        ("Vision Insurance",            15),
        ("Doctor / Co-pays",            40),
        ("Prescriptions",               30),
        ("Gym / Fitness",               50),
        ("Mental Health / Therapy",      0),
    ]),
    ("CHILDREN & EDUCATION", [
        ("Childcare / Daycare",          0),
        ("School Tuition / Fees",        0),
        ("School Supplies",              20),
        ("Extracurricular Activities",   80),
        ("Kids Clothing & Shoes",        40),
        ("Toys & Entertainment",         30),
        ("Student Loan Payments",         0),
    ]),
    ("PERSONAL & LIFESTYLE", [
        ("Clothing & Accessories",      100),
        ("Personal Care / Grooming",     60),
        ("Hair & Beauty",                40),
        ("Subscriptions (non-streaming)",30),
        ("Hobbies & Recreation",         80),
        ("Gifts & Celebrations",         50),
        ("Vacation / Travel",           150),
        ("Pet Care & Supplies",           0),
        ("Books & Education",            30),
    ]),
    ("SAVINGS & INVESTMENTS", [
        ("Emergency Fund Contribution", 200),
        ("401(k) / Pension",           400),
        ("IRA / ROTH Contribution",    200),
        ("Brokerage / Investments",    100),
        ("College Savings (529)",        0),
        ("Other Savings Goals",          0),
    ]),
    ("DEBT & FINANCIAL", [
        ("Credit Card 1 Payment",       150),
        ("Credit Card 2 Payment",         0),
        ("Personal Loan Payment",         0),
        ("Other Debt Payment",            0),
        ("Accountant / Tax Prep",         0),
        ("Bank Fees",                     5),
        ("Life Insurance",               30),
        ("Disability Insurance",          0),
    ]),
    ("MISCELLANEOUS", [
        ("Charitable Donations",         50),
        ("Political / Causes",            0),
        ("Home Office Supplies",          0),
        ("Unexpected / Buffer",          50),
        ("Other Expenses",                0),
    ]),
]

SECTION_COLORS = {
    "HOUSING":               ("1F4E79", "BDD7EE"),
    "FOOD & GROCERIES":      ("375623", "E2EFDA"),
    "TRANSPORTATION":        ("7B2D00", "FCE4D6"),
    "HEALTHCARE":            ("4B0082", "E8D5F5"),
    "CHILDREN & EDUCATION":  ("7B3F00", "FFF2CC"),
    "PERSONAL & LIFESTYLE":  ("006064", "E0F7FA"),
    "SAVINGS & INVESTMENTS": ("1B5E20", "C8E6C9"),
    "DEBT & FINANCIAL":      ("B71C1C", "FFCCCC"),
    "MISCELLANEOUS":         ("37474F", "ECEFF1"),
}

def build_cashflow(wb):
    ws = wb.create_sheet("Monthly Cash Flow")
    ws.sheet_view.showGridLines = False
    ws.freeze_panes = "C4"   # freeze label cols and month headers

    # Column widths
    ws.column_dimensions["A"].width = 3   # indent
    ws.column_dimensions["B"].width = 30  # category label
    for i, _ in enumerate(MONTHS):
        ws.column_dimensions[get_column_letter(3 + i)].width = 12
    ws.column_dimensions[get_column_letter(15)].width = 13  # Annual Total
    ws.column_dimensions[get_column_letter(16)].width = 10  # % of Income

    # ── Row 1: Big title ──────────────────────────────────────────────────────
    ws.row_dimensions[1].height = 38
    ws.merge_cells(f"A1:{get_column_letter(16)}1")
    c = ws["A1"]
    c.value = "HOME BUDGET — MONTHLY CASH FLOW MODEL"
    c.font  = Font(bold=True, color=C_WHITE, size=16, name="Calibri")
    c.fill  = fill(C_DARK_BLUE)
    c.alignment = Alignment(horizontal="center", vertical="center")

    # ── Row 2: Sub-title / year ───────────────────────────────────────────────
    ws.row_dimensions[2].height = 20
    ws.merge_cells(f"A2:{get_column_letter(16)}2")
    c = ws["A2"]
    c.value = f"Budget Year: {datetime.date.today().year}  |  All figures in $"
    c.font  = Font(italic=True, color=C_WHITE, size=10, name="Calibri")
    c.fill  = fill(C_MID_BLUE)
    c.alignment = Alignment(horizontal="center", vertical="center")

    # ── Row 3: Column headers ─────────────────────────────────────────────────
    ws.row_dimensions[3].height = 28
    hdr(ws, 3, 1, "",  bg=C_DARK_BLUE)
    hdr(ws, 3, 2, "Category", bg=C_DARK_BLUE, align="left")
    for i, m in enumerate(MONTHS):
        hdr(ws, 3, 3 + i, m, bg=C_DARK_BLUE)
    hdr(ws, 3, 15, "Annual Total", bg=C_DARK_BLUE)
    hdr(ws, 3, 16, "% Income",     bg=C_DARK_BLUE)

    current_row = 4

    # ════════════════════════════════
    # INCOME SECTION
    # ════════════════════════════════
    ws.row_dimensions[current_row].height = 22
    ws.merge_cells(f"A{current_row}:{get_column_letter(16)}{current_row}")
    c = ws.cell(row=current_row, column=1, value="INCOME")
    c.font  = Font(bold=True, color=C_WHITE, size=11, name="Calibri")
    c.fill  = fill("1A5276")   # deep teal-blue
    c.alignment = Alignment(horizontal="left", vertical="center",
                             indent=1)
    c.border = thin_border()
    income_header_row = current_row
    current_row += 1

    income_data_rows = []
    for label, monthly_default in INCOME_CATS:
        ws.row_dimensions[current_row].height = 18
        # indent cell
        cell(ws, current_row, 1, bg=C_LIGHT_GREEN)
        # label
        lc = cell(ws, current_row, 2, label, align="left", bg=C_LIGHT_GREEN)
        lc.font = Font(size=10, name="Calibri", color=C_DARK_GREY)
        # monthly values
        for m in range(12):
            c = cell(ws, current_row, 3 + m, monthly_default,
                     fmt=currency_fmt(),
                     bg=C_WHITE if m % 2 == 0 else C_LIGHT_GREEN)
        # annual total
        row_ref = current_row
        sum_formula = f"=SUM({get_column_letter(3)}{row_ref}:{get_column_letter(14)}{row_ref})"
        c = cell(ws, current_row, 15, sum_formula,
                 fmt=currency_fmt(), bold=True, bg=C_LIGHT_GREEN)
        # % income placeholder (will be relative to total income later)
        cell(ws, current_row, 16, "—", align="center", bg=C_LIGHT_GREEN)
        income_data_rows.append(current_row)
        current_row += 1

    # Total Income row
    ws.row_dimensions[current_row].height = 22
    total_income_row = current_row
    cell(ws, current_row, 1, bg=C_GREEN)
    c = cell(ws, current_row, 2, "TOTAL INCOME", bold=True,
             bg=C_GREEN, fg=C_WHITE, align="left")
    for m in range(12):
        col = 3 + m
        refs = ",".join(f"{get_column_letter(col)}{r}" for r in income_data_rows)
        formula = f"=SUM({get_column_letter(col)}{income_data_rows[0]}:{get_column_letter(col)}{income_data_rows[-1]})"
        c = cell(ws, current_row, col, formula, fmt=currency_fmt(),
                 bold=True, bg=C_GREEN, fg=C_WHITE)
    # Annual
    cell(ws, current_row, 15,
         f"=SUM({get_column_letter(3)}{current_row}:{get_column_letter(14)}{current_row})",
         fmt=currency_fmt(), bold=True, bg=C_GREEN, fg=C_WHITE)
    cell(ws, current_row, 16, "100%", bold=True, align="center",
         bg=C_GREEN, fg=C_WHITE)
    current_row += 1

    # spacer
    ws.row_dimensions[current_row].height = 6
    ws.merge_cells(f"A{current_row}:{get_column_letter(16)}{current_row}")
    ws.cell(row=current_row, column=1).fill = fill(C_DARK_BLUE)
    current_row += 1

    # ════════════════════════════════
    # EXPENSES SECTIONS
    # ════════════════════════════════
    expense_section_total_rows = []   # (section_name, subtotal_row)
    all_expense_rows = []

    for section_name, categories in EXPENSE_SECTIONS:
        sec_fg, sec_light = SECTION_COLORS.get(section_name, (C_MID_BLUE, C_LIGHT_BLUE))

        # Section header
        ws.row_dimensions[current_row].height = 20
        ws.merge_cells(f"A{current_row}:{get_column_letter(16)}{current_row}")
        c = ws.cell(row=current_row, column=1, value=f"  {section_name}")
        c.font  = Font(bold=True, color=C_WHITE, size=10, name="Calibri")
        c.fill  = fill(sec_fg)
        c.alignment = Alignment(horizontal="left", vertical="center")
        c.border = thin_border()
        current_row += 1

        section_data_rows = []
        for idx, (label, monthly_default) in enumerate(categories):
            ws.row_dimensions[current_row].height = 18
            row_bg = C_WHITE if idx % 2 == 0 else sec_light

            cell(ws, current_row, 1, bg=row_bg)
            lc = cell(ws, current_row, 2, label, align="left", bg=row_bg)
            lc.font = Font(size=10, name="Calibri", color=C_DARK_GREY)

            for m in range(12):
                cell(ws, current_row, 3 + m, monthly_default,
                     fmt=currency_fmt(), bg=row_bg)

            # Annual
            row_ref = current_row
            cell(ws, current_row, 15,
                 f"=SUM({get_column_letter(3)}{row_ref}:{get_column_letter(14)}{row_ref})",
                 fmt=currency_fmt(), bold=True, bg=sec_light)
            # % of income
            ti_col = get_column_letter(15)
            cell(ws, current_row, 16,
                 f"={ti_col}{current_row}/{ti_col}{total_income_row}",
                 fmt=pct_fmt(), bg=sec_light)

            section_data_rows.append(current_row)
            all_expense_rows.append(current_row)
            current_row += 1

        # Section sub-total
        ws.row_dimensions[current_row].height = 20
        cell(ws, current_row, 1, bg=sec_fg)
        c = cell(ws, current_row, 2, f"  Subtotal – {section_name}",
                 bold=True, bg=sec_fg, fg=C_WHITE, align="left")

        for m in range(12):
            col = 3 + m
            cell(ws, current_row, col,
                 f"=SUM({get_column_letter(col)}{section_data_rows[0]}:{get_column_letter(col)}{section_data_rows[-1]})",
                 fmt=currency_fmt(), bold=True, bg=sec_fg, fg=C_WHITE)

        cell(ws, current_row, 15,
             f"=SUM({get_column_letter(15)}{section_data_rows[0]}:{get_column_letter(15)}{section_data_rows[-1]})",
             fmt=currency_fmt(), bold=True, bg=sec_fg, fg=C_WHITE)
        cell(ws, current_row, 16,
             f"={get_column_letter(15)}{current_row}/{get_column_letter(15)}{total_income_row}",
             fmt=pct_fmt(), bold=True, bg=sec_fg, fg=C_WHITE)

        expense_section_total_rows.append(current_row)
        current_row += 1

        # mini spacer between sections
        ws.row_dimensions[current_row].height = 4
        current_row += 1

    # ── TOTAL EXPENSES ────────────────────────────────────────────────────────
    ws.row_dimensions[current_row].height = 24
    total_expense_row = current_row
    cell(ws, current_row, 1, bg=C_RED)
    c = cell(ws, current_row, 2, "TOTAL EXPENSES", bold=True,
             bg=C_RED, fg=C_WHITE, align="left")
    c.font = Font(bold=True, color=C_WHITE, size=11, name="Calibri")

    for m in range(12):
        col = 3 + m
        refs = "+".join(f"{get_column_letter(col)}{r}"
                        for r in expense_section_total_rows)
        cell(ws, current_row, col,
             f"={refs}",
             fmt=currency_fmt(), bold=True, bg=C_RED, fg=C_WHITE)

    cell(ws, current_row, 15,
         f"=SUM({get_column_letter(15)}{all_expense_rows[0]}:{get_column_letter(15)}{all_expense_rows[-1]})",
         fmt=currency_fmt(), bold=True, bg=C_RED, fg=C_WHITE)
    cell(ws, current_row, 16,
         f"={get_column_letter(15)}{current_row}/{get_column_letter(15)}{total_income_row}",
         fmt=pct_fmt(), bold=True, bg=C_RED, fg=C_WHITE)
    current_row += 1

    # ── NET CASH FLOW ─────────────────────────────────────────────────────────
    ws.row_dimensions[current_row].height = 26
    net_row = current_row
    cell(ws, current_row, 1, bg=C_DARK_BLUE)
    c = cell(ws, current_row, 2, "NET CASH FLOW  (Income − Expenses)",
             bold=True, bg=C_DARK_BLUE, fg=C_WHITE, align="left")
    c.font = Font(bold=True, color=C_WHITE, size=12, name="Calibri")

    for m in range(12):
        col = 3 + m
        formula = (f"={get_column_letter(col)}{total_income_row}"
                   f"-{get_column_letter(col)}{total_expense_row}")
        c = cell(ws, current_row, col, formula,
                 fmt=currency_fmt(), bold=True, bg=C_DARK_BLUE, fg=C_WHITE)

    cell(ws, current_row, 15,
         f"={get_column_letter(15)}{total_income_row}-{get_column_letter(15)}{total_expense_row}",
         fmt=currency_fmt(), bold=True, bg=C_DARK_BLUE, fg=C_WHITE)
    cell(ws, current_row, 16,
         f"={get_column_letter(15)}{net_row}/{get_column_letter(15)}{total_income_row}",
         fmt=pct_fmt(), bold=True, bg=C_DARK_BLUE, fg=C_WHITE)
    current_row += 1

    # ── SAVINGS RATE ──────────────────────────────────────────────────────────
    ws.row_dimensions[current_row].height = 20
    savings_row = current_row
    cell(ws, current_row, 1, bg=C_YELLOW)
    cell(ws, current_row, 2, "Savings Rate (Net / Income)",
         bold=True, bg=C_YELLOW, fg=C_DARK_GREY, align="left")
    for m in range(12):
        col = 3 + m
        formula = (f"=IF({get_column_letter(col)}{total_income_row}=0,0,"
                   f"{get_column_letter(col)}{net_row}/"
                   f"{get_column_letter(col)}{total_income_row})")
        cell(ws, current_row, col, formula,
             fmt=pct_fmt(), bold=True, bg=C_YELLOW)
    cell(ws, current_row, 15,
         f"=IF({get_column_letter(15)}{total_income_row}=0,0,"
         f"{get_column_letter(15)}{net_row}/{get_column_letter(15)}{total_income_row})",
         fmt=pct_fmt(), bold=True, bg=C_YELLOW)
    cell(ws, current_row, 16, "Target ≥ 20%", align="center",
         bg=C_YELLOW, fg=C_DARK_GREY)
    current_row += 1

    # ── RUNNING BALANCE ───────────────────────────────────────────────────────
    ws.row_dimensions[current_row].height = 20
    cell(ws, current_row, 1, bg=C_LIGHT_BLUE)
    cell(ws, current_row, 2, "Cumulative Surplus / Deficit (YTD)",
         bold=True, bg=C_LIGHT_BLUE, fg=C_DARK_GREY, align="left")
    for m in range(12):
        col = 3 + m
        if m == 0:
            formula = f"={get_column_letter(col)}{net_row}"
        else:
            formula = (f"={get_column_letter(col)}{net_row}"
                       f"+{get_column_letter(col - 1)}{current_row}")
        cell(ws, current_row, col, formula,
             fmt=currency_fmt(), bold=True, bg=C_LIGHT_BLUE)
    cell(ws, current_row, 15, "↑ Dec cumulative",
         align="center", bg=C_LIGHT_BLUE, fg="888888")
    cell(ws, current_row, 16, "", bg=C_LIGHT_BLUE)

    return ws, total_income_row, total_expense_row, net_row


# ══════════════════════════════════════════════════════════════════════════════
# SHEET 3 – ANNUAL SUMMARY DASHBOARD
# ══════════════════════════════════════════════════════════════════════════════
def build_summary(wb, cf_ws, total_income_row, total_expense_row, net_row):
    ws = wb.create_sheet("Annual Summary")
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 28
    ws.column_dimensions["B"].width = 16
    ws.column_dimensions["C"].width = 14
    ws.column_dimensions["D"].width = 18
    ws.column_dimensions["E"].width = 3

    # Title
    ws.merge_cells("A1:D1")
    ws.row_dimensions[1].height = 36
    c = ws["A1"]
    c.value = "ANNUAL BUDGET SUMMARY DASHBOARD"
    c.font  = Font(bold=True, color=C_WHITE, size=14, name="Calibri")
    c.fill  = fill(C_DARK_BLUE)
    c.alignment = Alignment(horizontal="center", vertical="center")

    ws.merge_cells("A2:D2")
    c = ws["A2"]
    c.value = f"Auto-calculated from Monthly Cash Flow sheet"
    c.font  = Font(italic=True, color=C_WHITE, size=10, name="Calibri")
    c.fill  = fill(C_MID_BLUE)
    c.alignment = Alignment(horizontal="center", vertical="center")

    # ── Key Metrics block ─────────────────────────────────────────────────────
    ws.row_dimensions[4].height = 22
    for col, txt, bg in [(1, "Metric", C_DARK_BLUE),
                          (2, "Annual ($)", C_DARK_BLUE),
                          (3, "Monthly Avg", C_DARK_BLUE),
                          (4, "% of Income", C_DARK_BLUE)]:
        hdr(ws, 4, col, txt, bg=bg)

    cf = "'Monthly Cash Flow'"
    metrics = [
        ("Total Income",
         f"={cf}!O{total_income_row}",
         f"={cf}!O{total_income_row}/12",
         "100%", C_LIGHT_GREEN),
        ("Total Expenses",
         f"={cf}!O{total_expense_row}",
         f"={cf}!O{total_expense_row}/12",
         f"={cf}!O{total_expense_row}/{cf}!O{total_income_row}",
         C_LIGHT_RED),
        ("Net Cash Flow",
         f"={cf}!O{net_row}",
         f"={cf}!O{net_row}/12",
         f"={cf}!O{net_row}/{cf}!O{total_income_row}",
         C_YELLOW),
    ]

    for r_offset, (label, annual, monthly, pct, bg) in enumerate(metrics):
        r = 5 + r_offset
        ws.row_dimensions[r].height = 24
        c = ws.cell(row=r, column=1, value=label)
        c.font = Font(bold=True, size=11, name="Calibri")
        c.fill = fill(bg); c.border = thin_border()
        c.alignment = Alignment(horizontal="left", vertical="center", indent=1)

        for col, val, fmt in [(2, annual, currency_fmt()),
                               (3, monthly, currency_fmt()),
                               (4, pct, pct_fmt())]:
            c2 = ws.cell(row=r, column=col, value=val if val != "100%" else 1.0)
            c2.number_format = fmt
            c2.font = Font(bold=True, size=11, name="Calibri")
            c2.fill = fill(bg); c2.border = thin_border()
            c2.alignment = Alignment(horizontal="center", vertical="center")

    # ── Expense Breakdown table ───────────────────────────────────────────────
    ws.row_dimensions[9].height = 22
    hdr(ws, 9, 1, "Expense Category",  bg=C_MID_BLUE, align="left")
    hdr(ws, 9, 2, "Annual ($)",         bg=C_MID_BLUE)
    hdr(ws, 9, 3, "Monthly Avg",        bg=C_MID_BLUE)
    hdr(ws, 9, 4, "% of Total Expenses",bg=C_MID_BLUE, wrap=True)

    # We need to reference expense section subtotal rows from the cash flow sheet.
    # Since we built the CF sheet already, we query cf_ws for subtotal rows.
    subtotal_rows_info = []
    for r in range(1, cf_ws.max_row + 1):
        v = cf_ws.cell(row=r, column=2).value
        if v and isinstance(v, str) and v.startswith("  Subtotal"):
            # e.g. "  Subtotal – HOUSING"
            name = v.replace("  Subtotal – ", "").strip()
            subtotal_rows_info.append((name, r))

    for idx, (name, cf_row) in enumerate(subtotal_rows_info):
        r = 10 + idx
        ws.row_dimensions[r].height = 18
        bg = C_WHITE if idx % 2 == 0 else C_GREY
        sec_fg, _ = SECTION_COLORS.get(name, (C_MID_BLUE, C_LIGHT_BLUE))

        c = ws.cell(row=r, column=1, value=name)
        c.font = Font(size=10, name="Calibri", color=C_WHITE, bold=True)
        c.fill = fill(sec_fg); c.border = thin_border()
        c.alignment = Alignment(horizontal="left", vertical="center", indent=1)

        annual_formula  = f"={cf}!O{cf_row}"
        monthly_formula = f"={cf}!O{cf_row}/12"
        pct_formula     = (f"=IF({cf}!O{total_expense_row}=0,0,"
                           f"{cf}!O{cf_row}/{cf}!O{total_expense_row})")

        for col, val, fmt in [(2, annual_formula,  currency_fmt()),
                               (3, monthly_formula, currency_fmt()),
                               (4, pct_formula,     pct_fmt())]:
            c2 = ws.cell(row=r, column=col, value=val)
            c2.number_format = fmt
            c2.font = Font(size=10, name="Calibri", color=C_WHITE)
            c2.fill = fill(sec_fg); c2.border = thin_border()
            c2.alignment = Alignment(horizontal="center", vertical="center")

    # ── Quick health checks ───────────────────────────────────────────────────
    hc_start = 10 + len(subtotal_rows_info) + 2
    ws.row_dimensions[hc_start - 1].height = 22
    ws.merge_cells(f"A{hc_start-1}:D{hc_start-1}")
    c = ws.cell(row=hc_start - 1, column=1,
                value="BUDGET HEALTH CHECKS")
    c.font = Font(bold=True, color=C_WHITE, size=11, name="Calibri")
    c.fill = fill(C_DARK_BLUE)
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    c.border = thin_border()

    checks = [
        ("Savings Rate ≥ 20%?",
         f"=IF({cf}!O{net_row}/{cf}!O{total_income_row}>=0.2,\"✓ On Track\",\"✗ Below Target\")"),
        ("Expenses < 80% of Income?",
         f"=IF({cf}!O{total_expense_row}/{cf}!O{total_income_row}<0.8,\"✓ On Track\",\"✗ Over Budget\")"),
        ("Housing < 30% of Income?",
         f"=IF({cf}!O{subtotal_rows_info[0][1]}/{cf}!O{total_income_row}<0.3,\"✓ On Track\",\"✗ High\")"),
        ("Transport < 15% of Income?",
         f"=IF({cf}!O{subtotal_rows_info[2][1]}/{cf}!O{total_income_row}<0.15,\"✓ On Track\",\"✗ High\")"),
    ]

    for idx, (chk, formula) in enumerate(checks):
        r = hc_start + idx
        ws.row_dimensions[r].height = 20
        bg = C_GREY if idx % 2 == 0 else C_WHITE

        c = ws.cell(row=r, column=1, value=chk)
        c.font = Font(size=10, name="Calibri"); c.fill = fill(bg)
        c.border = thin_border()
        c.alignment = Alignment(horizontal="left", vertical="center", indent=1)

        ws.merge_cells(f"B{r}:D{r}")
        c2 = ws.cell(row=r, column=2, value=formula)
        c2.font = Font(bold=True, size=10, name="Calibri")
        c2.fill = fill(bg); c2.border = thin_border()
        c2.alignment = Alignment(horizontal="center", vertical="center")


# ══════════════════════════════════════════════════════════════════════════════
# SHEET 4 – INSTRUCTIONS
# ══════════════════════════════════════════════════════════════════════════════
def build_instructions(wb):
    ws = wb.create_sheet("Instructions")
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 4
    ws.column_dimensions["B"].width = 60

    ws.merge_cells("A1:B1")
    ws.row_dimensions[1].height = 36
    c = ws["A1"]
    c.value = "HOW TO USE THIS WORKBOOK"
    c.font  = Font(bold=True, color=C_WHITE, size=14, name="Calibri")
    c.fill  = fill(C_DARK_BLUE)
    c.alignment = Alignment(horizontal="center", vertical="center")

    steps = [
        ("", ""),
        ("STEP 1 – Review Assumptions", None),
        ("", "Open the 'Assumptions' sheet and set your budget year, household details, "
             "tax rate, savings goal, and inflation rate. These settings provide context "
             "but do not drive calculations automatically — they are reference values."),
        ("", ""),
        ("STEP 2 – Enter Your Monthly Figures", None),
        ("", "Go to the 'Monthly Cash Flow' sheet. All white/lightly shaded cells in the "
             "Jan–Dec columns are INPUT cells — enter your actual or expected amounts "
             "for each month. You can enter different amounts per month to reflect "
             "seasonal variation (e.g. higher heating costs in winter, holiday spending "
             "in December)."),
        ("", ""),
        ("STEP 3 – Review Totals", None),
        ("", "The Annual Total column (column O) sums all 12 months. The % Income column "
             "shows each line as a share of total annual income. Section subtotals and "
             "overall totals are calculated automatically — do NOT edit those cells."),
        ("", ""),
        ("STEP 4 – Check the Annual Summary", None),
        ("", "The 'Annual Summary' sheet pulls all totals automatically and shows: "
             "key income / expense / net metrics, a breakdown of spending by category, "
             "and four budget health checks (savings rate, overall spend, housing ratio, "
             "transport ratio)."),
        ("", ""),
        ("TIPS", None),
        ("", "• Green cells in the Monthly Cash Flow sheet = INCOME rows."),
        ("", "• Red header rows = EXPENSE totals — do not edit."),
        ("", "• Net Cash Flow = Income minus Expenses. Positive = surplus; Negative = deficit."),
        ("", "• Savings & Investments are counted as EXPENSES here (money you set aside). "
             "This keeps the model conservative — your 'Net' is true discretionary leftover."),
        ("", "• Add rows by inserting within a section and copying formulas from adjacent rows."),
        ("", "• The model does NOT protect cells — be careful not to overwrite formulas."),
        ("", "• Save a backup copy before making structural changes."),
    ]

    for idx, (title, body) in enumerate(steps):
        r = 2 + idx
        ws.row_dimensions[r].height = 14 if body else 22 if title else 8

        is_section = title and body is None
        is_tip = body and body.startswith("•")

        if is_section:
            ws.merge_cells(f"A{r}:B{r}")
            c = ws.cell(row=r, column=1, value=title)
            c.font = Font(bold=True, color=C_WHITE, size=11, name="Calibri")
            c.fill = fill(C_MID_BLUE)
            c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
            c.border = thin_border()
        elif body:
            ws.row_dimensions[r].height = 40 if len(body) > 80 else 20
            c = ws.cell(row=r, column=2, value=body)
            c.font = Font(size=10, name="Calibri", color=C_DARK_GREY,
                          italic=is_tip)
            c.alignment = Alignment(horizontal="left", vertical="center",
                                     wrap_text=True, indent=1)
            if is_tip:
                c.fill = fill(C_GREY)
            c.border = thin_border()


# ══════════════════════════════════════════════════════════════════════════════
# MAIN
# ══════════════════════════════════════════════════════════════════════════════
def main():
    wb = openpyxl.Workbook()
    # Remove default sheet
    wb.remove(wb.active)

    build_instructions(wb)
    build_assumptions(wb)
    cf_ws, total_income_row, total_expense_row, net_row = build_cashflow(wb)
    build_summary(wb, cf_ws, total_income_row, total_expense_row, net_row)

    # Sheet order: Instructions first, then Assumptions, then main model, then Summary
    # Already in correct order from creation sequence

    out_path = "/home/user/Excel-models/Home_Budget_Cash_Flow.xlsx"
    wb.save(out_path)
    print(f"Workbook saved: {out_path}")
    print(f"Sheets: {wb.sheetnames}")


if __name__ == "__main__":
    main()
