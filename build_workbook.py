from openpyxl import Workbook
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side, GradientFill
)
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.series import DataPoint
from openpyxl.chart.label import DataLabelList
import random

# ── Palette ──────────────────────────────────────────────────────────────────
DARK_BLUE   = "1F3864"
MID_BLUE    = "2E75B6"
LIGHT_BLUE  = "BDD7EE"
ACCENT_TEAL = "00B0F0"
WHITE       = "FFFFFF"
LIGHT_GRAY  = "F2F2F2"
MED_GRAY    = "D6D6D6"
DARK_GRAY   = "595959"
GREEN       = "70AD47"
RED         = "FF0000"
AMBER       = "FFC000"
BLACK       = "000000"
INPUT_BLUE  = "0000FF"   # hardcoded inputs
FORMULA_BLK = "000000"   # formulas stay black
LINK_GREEN  = "008000"   # cross-sheet links

def side(style="thin", color=MED_GRAY):
    return Side(style=style, color=color)

THIN_BORDER = Border(left=side(), right=side(), top=side(), bottom=side())
THICK_BOTTOM = Border(bottom=side("medium", DARK_BLUE))
NO_BORDER = Border()

def fill(hex_color):
    return PatternFill("solid", fgColor=hex_color)

def font(bold=False, color=BLACK, size=11, italic=False, name="Arial"):
    return Font(bold=bold, color=color, size=size, italic=italic, name=name)

def align(h="left", v="center", wrap=False):
    return Alignment(horizontal=h, vertical=v, wrap_text=wrap)

def money_fmt(negative_parens=True):
    return '$#,##0;($#,##0);"-"' if negative_parens else '$#,##0'

def pct_fmt(): return '0.0%;(0.0%);"-"'

def apply_header_style(ws, row, col, value, bg=DARK_BLUE, fg=WHITE, size=11, bold=True, h="center"):
    c = ws.cell(row=row, column=col, value=value)
    c.font = font(bold=bold, color=fg, size=size)
    c.fill = fill(bg)
    c.alignment = align(h=h)
    c.border = THIN_BORDER
    return c

def section_title(ws, row, col, value, span=1):
    c = ws.cell(row=row, column=col, value=value)
    c.font = font(bold=True, color=WHITE, size=12)
    c.fill = fill(MID_BLUE)
    c.alignment = align(h="left")
    c.border = THIN_BORDER
    if span > 1:
        ws.merge_cells(start_row=row, start_column=col, end_row=row, end_column=col+span-1)

def kpi_card(ws, row, col, label, value_cell_ref, fmt, trend_ref=None, good_is_up=True):
    """Write a KPI label + value block (3 rows tall, 2 cols wide)."""
    ws.merge_cells(start_row=row, start_column=col, end_row=row, end_column=col+1)
    lc = ws.cell(row=row, column=col, value=label)
    lc.font = font(bold=True, color=WHITE, size=9)
    lc.fill = fill(MID_BLUE)
    lc.alignment = align(h="center")

    ws.merge_cells(start_row=row+1, start_column=col, end_row=row+1, end_column=col+1)
    vc = ws.cell(row=row+1, column=col, value=f"={value_cell_ref}")
    vc.font = font(bold=True, color=DARK_BLUE, size=20)
    vc.fill = fill(LIGHT_GRAY)
    vc.alignment = align(h="center")
    vc.number_format = fmt

    ws.merge_cells(start_row=row+2, start_column=col, end_row=row+2, end_column=col+1)
    if trend_ref:
        tc = ws.cell(row=row+2, column=col, value=f"={trend_ref}")
        tc.number_format = pct_fmt()
    else:
        tc = ws.cell(row=row+2, column=col, value="vs prior month")
    tc.font = font(italic=True, color=DARK_GRAY, size=9)
    tc.fill = fill(LIGHT_GRAY)
    tc.alignment = align(h="center")

# ── Seed data ─────────────────────────────────────────────────────────────────
MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun",
          "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
REGIONS = ["North", "South", "East", "West"]
PRODUCTS = ["Product A", "Product B", "Product C", "Product D"]
SALESREPS = ["Alice Chen", "Bob Patel", "Carol Smith", "David Kim",
             "Eva Müller", "Frank Osei", "Grace Liu", "Henry Park"]

random.seed(42)

def rand_rev(): return round(random.uniform(18000, 95000), 2)
def rand_units(): return random.randint(30, 300)

# Monthly base revenues per product (row = product, col = month)
base_monthly = {
    p: [rand_rev() for _ in MONTHS] for p in PRODUCTS
}

# Transactions for raw data
transactions = []
tid = 1001
for m_idx, month in enumerate(MONTHS):
    for rep in SALESREPS:
        region = REGIONS[SALESREPS.index(rep) % len(REGIONS)]
        for _ in range(random.randint(2, 5)):
            prod = random.choice(PRODUCTS)
            units = rand_units()
            price = round(random.uniform(80, 600), 2)
            discount = round(random.uniform(0, 0.15), 3)
            revenue = round(units * price * (1 - discount), 2)
            cogs = round(revenue * random.uniform(0.35, 0.55), 2)
            transactions.append({
                "id": f"TXN-{tid}", "month": month, "month_num": m_idx+1,
                "rep": rep, "region": region, "product": prod,
                "units": units, "price": price, "discount": discount,
                "revenue": revenue, "cogs": cogs,
                "gross_profit": round(revenue - cogs, 2)
            })
            tid += 1

# ── Workbook ──────────────────────────────────────────────────────────────────
wb = Workbook()
wb.remove(wb.active)   # remove default sheet

# ═══════════════════════════════════════════════════════════════════════
# SHEET 1 – RAW DATA
# ═══════════════════════════════════════════════════════════════════════
ws_raw = wb.create_sheet("Raw Data")

raw_headers = ["Transaction ID", "Month", "Month #", "Sales Rep", "Region",
               "Product", "Units", "Unit Price ($)", "Discount (%)",
               "Revenue ($)", "COGS ($)", "Gross Profit ($)"]

# header row
for col, h in enumerate(raw_headers, 1):
    apply_header_style(ws_raw, 1, col, h, bg=DARK_BLUE, fg=WHITE, size=10)

raw_col_widths = [14, 7, 9, 16, 9, 12, 7, 14, 13, 13, 13, 16]
for i, w in enumerate(raw_col_widths, 1):
    ws_raw.column_dimensions[get_column_letter(i)].width = w

# data rows
for r_idx, tx in enumerate(transactions, 2):
    row_bg = WHITE if r_idx % 2 == 0 else LIGHT_GRAY
    vals = [tx["id"], tx["month"], tx["month_num"], tx["rep"],
            tx["region"], tx["product"], tx["units"], tx["price"],
            tx["discount"], tx["revenue"], tx["cogs"], tx["gross_profit"]]
    fmts = [None, None, None, None, None, None, "#,##0", money_fmt(), pct_fmt(),
            money_fmt(), money_fmt(), money_fmt()]
    for col, (val, fmt) in enumerate(zip(vals, fmts), 1):
        c = ws_raw.cell(row=r_idx, column=col, value=val)
        c.fill = fill(row_bg)
        c.font = font(size=10)
        c.border = THIN_BORDER
        c.alignment = align(h="center" if col in (1,2,3,5,6) else "right")
        if fmt:
            c.number_format = fmt

ws_raw.freeze_panes = "A2"
ws_raw.auto_filter.ref = f"A1:{get_column_letter(len(raw_headers))}1"
ws_raw.sheet_view.showGridLines = False

# ═══════════════════════════════════════════════════════════════════════
# SHEET 2 – MONTHLY COMPARISON
# ═══════════════════════════════════════════════════════════════════════
ws_mo = wb.create_sheet("Monthly Comparison")
ws_mo.sheet_view.showGridLines = False

# Title
ws_mo.merge_cells("A1:P1")
tc = ws_mo["A1"]
tc.value = "Monthly Sales & Revenue Comparison — FY 2025"
tc.font = font(bold=True, color=WHITE, size=16)
tc.fill = fill(DARK_BLUE)
tc.alignment = align(h="center")
ws_mo.row_dimensions[1].height = 32

# ── Table 1: Revenue by Product × Month ───────────────────────────────
section_title(ws_mo, 3, 1, "  Revenue by Product ($)", span=14)
ws_mo.row_dimensions[3].height = 20

# Col headers: Product | Jan..Dec | Total | % of Total
apply_header_style(ws_mo, 4, 1, "Product", bg=MID_BLUE)
for m_idx, m in enumerate(MONTHS):
    apply_header_style(ws_mo, 4, m_idx+2, m, bg=MID_BLUE)
apply_header_style(ws_mo, 4, 14, "Total", bg=DARK_BLUE)
apply_header_style(ws_mo, 4, 15, "% Share", bg=DARK_BLUE)

prod_data_rows = {}
for p_idx, prod in enumerate(PRODUCTS):
    row = 5 + p_idx
    prod_data_rows[prod] = row
    ws_mo.cell(row=row, column=1, value=prod).font = font(bold=True)
    ws_mo.cell(row=row, column=1).alignment = align()
    ws_mo.cell(row=row, column=1).border = THIN_BORDER

    for m_idx, month in enumerate(MONTHS):
        # sum from raw data for this product & month
        raw_val = sum(tx["revenue"] for tx in transactions
                      if tx["product"] == prod and tx["month"] == month)
        c = ws_mo.cell(row=row, column=m_idx+2, value=raw_val)
        c.number_format = money_fmt()
        c.font = font(color=INPUT_BLUE)
        c.border = THIN_BORDER
        c.alignment = align(h="right")
        row_bg = LIGHT_GRAY if p_idx % 2 == 0 else WHITE
        c.fill = fill(row_bg)
    ws_mo.cell(row=row, column=1).fill = fill(LIGHT_GRAY if p_idx % 2 == 0 else WHITE)

    # Total formula
    tc2 = ws_mo.cell(row=row, column=14,
                      value=f"=SUM({get_column_letter(2)}{row}:{get_column_letter(13)}{row})")
    tc2.number_format = money_fmt()
    tc2.font = font(bold=True)
    tc2.border = THIN_BORDER
    tc2.alignment = align(h="right")
    tc2.fill = fill(LIGHT_BLUE)

# Grand-total row
gt_row = 5 + len(PRODUCTS)
ws_mo.cell(row=gt_row, column=1, value="Grand Total").font = font(bold=True, color=WHITE)
ws_mo.cell(row=gt_row, column=1).fill = fill(DARK_BLUE)
ws_mo.cell(row=gt_row, column=1).alignment = align()
ws_mo.cell(row=gt_row, column=1).border = THIN_BORDER

for m_idx in range(12):
    col = m_idx + 2
    c = ws_mo.cell(row=gt_row, column=col,
                   value=f"=SUM({get_column_letter(col)}5:{get_column_letter(col)}{gt_row-1})")
    c.number_format = money_fmt()
    c.font = font(bold=True, color=WHITE)
    c.fill = fill(DARK_BLUE)
    c.border = THIN_BORDER
    c.alignment = align(h="right")

total_col_letter = get_column_letter(14)
gt_total = ws_mo.cell(row=gt_row, column=14,
                      value=f"=SUM({total_col_letter}5:{total_col_letter}{gt_row-1})")
gt_total.number_format = money_fmt()
gt_total.font = font(bold=True, color=WHITE)
gt_total.fill = fill(DARK_BLUE)
gt_total.border = THIN_BORDER
gt_total.alignment = align(h="right")

# % share column (for non-total rows)
for p_idx in range(len(PRODUCTS)):
    row = 5 + p_idx
    c = ws_mo.cell(row=row, column=15,
                   value=f"=IF({total_col_letter}{gt_row}=0,\"-\",{total_col_letter}{row}/{total_col_letter}{gt_row})")
    c.number_format = pct_fmt()
    c.font = font()
    c.border = THIN_BORDER
    c.alignment = align(h="center")
    c.fill = fill(LIGHT_GRAY if p_idx % 2 == 0 else WHITE)
ws_mo.cell(row=gt_row, column=15, value="100.0%").font = font(bold=True, color=WHITE)
ws_mo.cell(row=gt_row, column=15).fill = fill(DARK_BLUE)
ws_mo.cell(row=gt_row, column=15).border = THIN_BORDER
ws_mo.cell(row=gt_row, column=15).alignment = align(h="center")

# ── Table 2: MoM Growth ───────────────────────────────────────────────
growth_start = gt_row + 2
section_title(ws_mo, growth_start, 1, "  Month-over-Month Revenue Growth (%)", span=13)
ws_mo.row_dimensions[growth_start].height = 20

apply_header_style(ws_mo, growth_start+1, 1, "Product", bg=MID_BLUE)
for m_idx in range(1, 12):   # Feb..Dec (need prior month)
    apply_header_style(ws_mo, growth_start+1, m_idx+1, MONTHS[m_idx], bg=MID_BLUE)
apply_header_style(ws_mo, growth_start+1, 13, "Full-Year Avg", bg=DARK_BLUE)

for p_idx, prod in enumerate(PRODUCTS):
    data_row = prod_data_rows[prod]
    g_row = growth_start + 2 + p_idx
    ws_mo.cell(row=g_row, column=1, value=prod).font = font(bold=True)
    ws_mo.cell(row=g_row, column=1).border = THIN_BORDER
    ws_mo.cell(row=g_row, column=1).fill = fill(LIGHT_GRAY if p_idx % 2 == 0 else WHITE)
    ws_mo.cell(row=g_row, column=1).alignment = align()

    for m_idx in range(1, 12):
        curr_col = get_column_letter(m_idx + 2)
        prev_col = get_column_letter(m_idx + 1)
        c = ws_mo.cell(row=g_row, column=m_idx+1,
                       value=f"=IF({prev_col}{data_row}=0,\"-\",({curr_col}{data_row}-{prev_col}{data_row})/{prev_col}{data_row})")
        c.number_format = pct_fmt()
        c.font = font()
        c.border = THIN_BORDER
        c.alignment = align(h="center")
        c.fill = fill(LIGHT_GRAY if p_idx % 2 == 0 else WHITE)

    avg_c = ws_mo.cell(row=g_row, column=13,
                       value=f"=AVERAGE(B{g_row}:L{g_row})")
    avg_c.number_format = pct_fmt()
    avg_c.font = font(bold=True)
    avg_c.fill = fill(LIGHT_BLUE)
    avg_c.border = THIN_BORDER
    avg_c.alignment = align(h="center")

# column widths
ws_mo.column_dimensions["A"].width = 16
for i in range(2, 16):
    ws_mo.column_dimensions[get_column_letter(i)].width = 12

ws_mo.freeze_panes = "B5"

# ═══════════════════════════════════════════════════════════════════════
# SHEET 3 – KPI METRICS
# ═══════════════════════════════════════════════════════════════════════
ws_kpi = wb.create_sheet("KPI Metrics")
ws_kpi.sheet_view.showGridLines = False

# Title banner
ws_kpi.merge_cells("A1:L1")
t = ws_kpi["A1"]
t.value = "Sales KPI Dashboard — FY 2025"
t.font = font(bold=True, color=WHITE, size=16)
t.fill = fill(DARK_BLUE)
t.alignment = align(h="center")
ws_kpi.row_dimensions[1].height = 36

# ── KPI calculation area (hidden detail) ──────────────────────────────
# We'll compute helper values in a small block first, then reference
HELPER_ROW = 30   # below visible KPI area

# Monthly totals from Raw Data via sumifs — we'll hardcode the monthly
# totals as blue inputs here and put formulas referencing Monthly sheet
ws_kpi.cell(row=HELPER_ROW, column=1, value="HELPER CALCULATIONS (auto)").font = font(italic=True, color=DARK_GRAY, size=8)

# Total annual revenue
total_rev = sum(tx["revenue"] for tx in transactions)
total_cogs = sum(tx["cogs"] for tx in transactions)
total_gp = sum(tx["gross_profit"] for tx in transactions)
total_units = sum(tx["units"] for tx in transactions)
txn_count = len(transactions)

# Revenue by month
monthly_rev = {}
for m in MONTHS:
    monthly_rev[m] = sum(tx["revenue"] for tx in transactions if tx["month"] == m)

# helper cells (hidden area): monthly revenue
for m_idx, m in enumerate(MONTHS):
    c = ws_kpi.cell(row=HELPER_ROW+1+m_idx, column=1, value=m)
    c.font = font(size=8, color=DARK_GRAY)
    c = ws_kpi.cell(row=HELPER_ROW+1+m_idx, column=2, value=monthly_rev[m])
    c.number_format = money_fmt()
    c.font = font(size=8, color=INPUT_BLUE)

# ── KPI Cards row 1 ───────────────────────────────────────────────────
# We'll build summary cells in row 5 area
ws_kpi.cell(row=3, column=1, value="Annual Overview").font = font(bold=True, color=DARK_BLUE, size=13)
ws_kpi.merge_cells("A3:D3")
ws_kpi["A3"].alignment = align()

# Build summary table
SUMM = [
    ("Total Revenue", total_rev, money_fmt(), None),
    ("Total COGS", total_cogs, money_fmt(), None),
    ("Gross Profit", total_gp, money_fmt(), None),
    ("Gross Margin", total_gp/total_rev if total_rev else 0, pct_fmt(), None),
    ("Total Units Sold", total_units, "#,##0", None),
    ("Total Transactions", txn_count, "#,##0", None),
    ("Avg Deal Size ($)", total_rev / txn_count if txn_count else 0, money_fmt(), None),
    ("Revenue / Unit ($)", total_rev / total_units if total_units else 0, money_fmt(), None),
]

headers_kpi = ["KPI", "Value", "Benchmark", "Status"]
for col, h in enumerate(headers_kpi, 1):
    apply_header_style(ws_kpi, 4, col, h, bg=MID_BLUE)

benchmarks = [4000000, 2000000, 2000000, "50.0%", 20000, 1000, 3500, 350]
for r_idx, (label, val, fmt, _) in enumerate(SUMM):
    row = 5 + r_idx
    row_bg = LIGHT_GRAY if r_idx % 2 == 0 else WHITE
    c1 = ws_kpi.cell(row=row, column=1, value=label)
    c1.font = font(bold=True)
    c1.fill = fill(row_bg)
    c1.border = THIN_BORDER
    c1.alignment = align()

    c2 = ws_kpi.cell(row=row, column=2, value=val)
    c2.number_format = fmt
    c2.font = font(color=FORMULA_BLK)
    c2.fill = fill(row_bg)
    c2.border = THIN_BORDER
    c2.alignment = align(h="right")

    bm = benchmarks[r_idx]
    c3 = ws_kpi.cell(row=row, column=3, value=bm)
    if isinstance(bm, str):
        c3.number_format = pct_fmt()
        c3.value = float(bm.strip('%'))/100
    else:
        c3.number_format = fmt
    c3.font = font(color=INPUT_BLUE)
    c3.fill = fill(row_bg)
    c3.border = THIN_BORDER
    c3.alignment = align(h="right")

    # Status: ✓ or ✗ via formula
    if r_idx < 3 or r_idx == 4 or r_idx == 5:
        status_formula = f'=IF(B{row}>=C{row},"✓ On Track","✗ Below Target")'
    else:
        status_formula = f'=IF(B{row}>=C{row},"✓ On Track","✗ Below Target")'
    c4 = ws_kpi.cell(row=row, column=4, value=status_formula)
    c4.font = font()
    c4.fill = fill(row_bg)
    c4.border = THIN_BORDER
    c4.alignment = align(h="center")

# ── Regional KPI ──────────────────────────────────────────────────────
reg_start = 15
ws_kpi.cell(row=reg_start, column=1, value="Revenue by Region").font = font(bold=True, color=DARK_BLUE, size=13)
ws_kpi.merge_cells(f"A{reg_start}:F{reg_start}")
ws_kpi[f"A{reg_start}"].alignment = align()

reg_headers = ["Region", "Revenue ($)", "COGS ($)", "Gross Profit ($)", "Gross Margin (%)", "# Transactions"]
for col, h in enumerate(reg_headers, 1):
    apply_header_style(ws_kpi, reg_start+1, col, h, bg=MID_BLUE)

for r_idx, reg in enumerate(REGIONS):
    row = reg_start + 2 + r_idx
    row_bg = LIGHT_GRAY if r_idx % 2 == 0 else WHITE
    rev  = sum(tx["revenue"] for tx in transactions if tx["region"] == reg)
    cogs = sum(tx["cogs"] for tx in transactions if tx["region"] == reg)
    gp   = sum(tx["gross_profit"] for tx in transactions if tx["region"] == reg)
    cnt  = sum(1 for tx in transactions if tx["region"] == reg)
    gm   = gp/rev if rev else 0

    for col, (val, fmt, clr) in enumerate([
        (reg, None, FORMULA_BLK),
        (rev, money_fmt(), FORMULA_BLK),
        (cogs, money_fmt(), FORMULA_BLK),
        (gp, money_fmt(), FORMULA_BLK),
        (gm, pct_fmt(), FORMULA_BLK),
        (cnt, "#,##0", FORMULA_BLK),
    ], 1):
        c = ws_kpi.cell(row=row, column=col, value=val)
        if fmt: c.number_format = fmt
        c.font = font(bold=(col==1), color=clr)
        c.fill = fill(row_bg)
        c.border = THIN_BORDER
        c.alignment = align(h="left" if col==1 else "right")

# Rep leaderboard
rep_start = reg_start + 2 + len(REGIONS) + 2
ws_kpi.cell(row=rep_start, column=1, value="Sales Rep Leaderboard").font = font(bold=True, color=DARK_BLUE, size=13)
ws_kpi.merge_cells(f"A{rep_start}:E{rep_start}")
ws_kpi[f"A{rep_start}"].alignment = align()

rep_headers = ["Rank", "Sales Rep", "Revenue ($)", "Units Sold", "Transactions"]
for col, h in enumerate(rep_headers, 1):
    apply_header_style(ws_kpi, rep_start+1, col, h, bg=MID_BLUE)

rep_perf = []
for rep in SALESREPS:
    rev  = sum(tx["revenue"] for tx in transactions if tx["rep"] == rep)
    units= sum(tx["units"] for tx in transactions if tx["rep"] == rep)
    cnt  = sum(1 for tx in transactions if tx["rep"] == rep)
    rep_perf.append((rep, rev, units, cnt))
rep_perf.sort(key=lambda x: -x[1])

medals = ["🥇", "🥈", "🥉"]
for r_idx, (rep, rev, units, cnt) in enumerate(rep_perf):
    row = rep_start + 2 + r_idx
    row_bg = LIGHT_GRAY if r_idx % 2 == 0 else WHITE
    rank_label = medals[r_idx] if r_idx < 3 else str(r_idx+1)
    for col, (val, fmt) in enumerate([
        (rank_label, None),
        (rep, None),
        (rev, money_fmt()),
        (units, "#,##0"),
        (cnt, "#,##0"),
    ], 1):
        c = ws_kpi.cell(row=row, column=col, value=val)
        if fmt: c.number_format = fmt
        c.font = font(bold=(col==2))
        c.fill = fill(row_bg)
        c.border = THIN_BORDER
        c.alignment = align(h="center" if col in (1,) else ("left" if col==2 else "right"))

# column widths
widths_kpi = [22, 16, 16, 14, 14, 14]
for i, w in enumerate(widths_kpi, 1):
    ws_kpi.column_dimensions[get_column_letter(i)].width = w

# ═══════════════════════════════════════════════════════════════════════
# SHEET 4 – CHARTS & VISUALS
# ═══════════════════════════════════════════════════════════════════════
ws_ch = wb.create_sheet("Charts & Visuals")
ws_ch.sheet_view.showGridLines = False

ws_ch.merge_cells("A1:Q1")
t = ws_ch["A1"]
t.value = "Sales & Revenue — Charts & Visuals"
t.font = font(bold=True, color=WHITE, size=16)
t.fill = fill(DARK_BLUE)
t.alignment = align(h="center")
ws_ch.row_dimensions[1].height = 36

# ── Data block for charts ─────────────────────────────────────────────
# Monthly totals for line/bar chart
section_title(ws_ch, 3, 1, "  Chart Data (auto-calculated)", span=5)
ws_ch.row_dimensions[3].height = 20

chart_data_headers = ["Month", "Revenue ($)", "COGS ($)", "Gross Profit ($)"]
for col, h in enumerate(chart_data_headers, 1):
    apply_header_style(ws_ch, 4, col, h, bg=MID_BLUE)

for m_idx, m in enumerate(MONTHS):
    row = 5 + m_idx
    rev  = monthly_rev[m]
    cogs = sum(tx["cogs"] for tx in transactions if tx["month"] == m)
    gp   = sum(tx["gross_profit"] for tx in transactions if tx["month"] == m)
    vals = [m, rev, cogs, gp]
    fmts = [None, money_fmt(), money_fmt(), money_fmt()]
    row_bg = LIGHT_GRAY if m_idx % 2 == 0 else WHITE
    for col, (val, fmt) in enumerate(zip(vals, fmts), 1):
        c = ws_ch.cell(row=row, column=col, value=val)
        if fmt: c.number_format = fmt
        c.font = font(color=(INPUT_BLUE if col > 1 else FORMULA_BLK))
        c.fill = fill(row_bg)
        c.border = THIN_BORDER
        c.alignment = align(h="center" if col==1 else "right")

# totals row
total_row = 17
ws_ch.cell(row=total_row, column=1, value="Total").font = font(bold=True, color=WHITE)
ws_ch.cell(row=total_row, column=1).fill = fill(DARK_BLUE)
ws_ch.cell(row=total_row, column=1).border = THIN_BORDER
ws_ch.cell(row=total_row, column=1).alignment = align(h="center")
for col in range(2, 5):
    c = ws_ch.cell(row=total_row, column=col,
                   value=f"=SUM({get_column_letter(col)}5:{get_column_letter(col)}{total_row-1})")
    c.number_format = money_fmt()
    c.font = font(bold=True, color=WHITE)
    c.fill = fill(DARK_BLUE)
    c.border = THIN_BORDER
    c.alignment = align(h="right")

# Product revenue block for pie/bar chart
section_title(ws_ch, 3, 7, "  Product Revenue", span=3)
apply_header_style(ws_ch, 4, 7, "Product", bg=MID_BLUE)
apply_header_style(ws_ch, 4, 8, "Revenue ($)", bg=MID_BLUE)
apply_header_style(ws_ch, 4, 9, "% Share", bg=MID_BLUE)

prod_total = sum(tx["revenue"] for tx in transactions)
for p_idx, prod in enumerate(PRODUCTS):
    row = 5 + p_idx
    rev = sum(tx["revenue"] for tx in transactions if tx["product"] == prod)
    row_bg = LIGHT_GRAY if p_idx % 2 == 0 else WHITE
    c1 = ws_ch.cell(row=row, column=7, value=prod)
    c1.font = font(bold=True)
    c1.fill = fill(row_bg)
    c1.border = THIN_BORDER
    c1.alignment = align()

    c2 = ws_ch.cell(row=row, column=8, value=rev)
    c2.number_format = money_fmt()
    c2.font = font(color=INPUT_BLUE)
    c2.fill = fill(row_bg)
    c2.border = THIN_BORDER
    c2.alignment = align(h="right")

    c3 = ws_ch.cell(row=row, column=9,
                    value=f"=H{row}/SUM(H5:H{5+len(PRODUCTS)-1})")
    c3.number_format = pct_fmt()
    c3.font = font()
    c3.fill = fill(row_bg)
    c3.border = THIN_BORDER
    c3.alignment = align(h="center")

# Region data
section_title(ws_ch, 3, 11, "  Region Revenue", span=2)
apply_header_style(ws_ch, 4, 11, "Region", bg=MID_BLUE)
apply_header_style(ws_ch, 4, 12, "Revenue ($)", bg=MID_BLUE)
for r_idx, reg in enumerate(REGIONS):
    row = 5 + r_idx
    rev = sum(tx["revenue"] for tx in transactions if tx["region"] == reg)
    row_bg = LIGHT_GRAY if r_idx % 2 == 0 else WHITE
    c1 = ws_ch.cell(row=row, column=11, value=reg)
    c1.font = font(bold=True)
    c1.fill = fill(row_bg)
    c1.border = THIN_BORDER
    c1.alignment = align()
    c2 = ws_ch.cell(row=row, column=12, value=rev)
    c2.number_format = money_fmt()
    c2.font = font(color=INPUT_BLUE)
    c2.fill = fill(row_bg)
    c2.border = THIN_BORDER
    c2.alignment = align(h="right")

# ── Chart 1: Monthly Revenue Bar Chart ────────────────────────────────
bar = BarChart()
bar.type = "col"
bar.grouping = "clustered"
bar.title = "Monthly Revenue vs. Gross Profit"
bar.y_axis.title = "Amount ($)"
bar.x_axis.title = "Month"
bar.style = 10
bar.width = 18
bar.height = 12

data_rev = Reference(ws_ch, min_col=2, min_row=4, max_row=16)
data_gp  = Reference(ws_ch, min_col=4, min_row=4, max_row=16)
cats = Reference(ws_ch, min_col=1, min_row=5, max_row=16)

bar.add_data(data_rev, titles_from_data=True)
bar.add_data(data_gp, titles_from_data=True)
bar.set_categories(cats)
bar.series[0].graphicalProperties.solidFill = MID_BLUE
bar.series[1].graphicalProperties.solidFill = GREEN
ws_ch.add_chart(bar, "A20")

# ── Chart 2: Line Chart – Monthly Revenue Trend ───────────────────────
line = LineChart()
line.title = "Revenue Trend (Monthly)"
line.y_axis.title = "Revenue ($)"
line.x_axis.title = "Month"
line.style = 10
line.width = 18
line.height = 12

rev_data = Reference(ws_ch, min_col=2, min_row=4, max_row=16)
line.add_data(rev_data, titles_from_data=True)
line.set_categories(cats)
line.series[0].graphicalProperties.line.solidFill = ACCENT_TEAL
line.series[0].graphicalProperties.line.width = 25000
ws_ch.add_chart(line, "J20")

# ── Chart 3: Bar chart by Product ─────────────────────────────────────
prod_bar = BarChart()
prod_bar.type = "bar"
prod_bar.grouping = "clustered"
prod_bar.title = "Revenue by Product"
prod_bar.x_axis.title = "Revenue ($)"
prod_bar.style = 10
prod_bar.width = 18
prod_bar.height = 12

prod_data_ref = Reference(ws_ch, min_col=8, min_row=4, max_row=8)
prod_cats     = Reference(ws_ch, min_col=7, min_row=5, max_row=8)
prod_bar.add_data(prod_data_ref, titles_from_data=True)
prod_bar.set_categories(prod_cats)
colors_prod = [MID_BLUE, ACCENT_TEAL, GREEN, AMBER]
for i, c in enumerate(colors_prod):
    pt = DataPoint(idx=i)
    pt.graphicalProperties.solidFill = c
    prod_bar.series[0].dPt.append(pt)
ws_ch.add_chart(prod_bar, "A40")

# ── Chart 4: Region bar ────────────────────────────────────────────────
reg_bar = BarChart()
reg_bar.type = "col"
reg_bar.grouping = "clustered"
reg_bar.title = "Revenue by Region"
reg_bar.y_axis.title = "Revenue ($)"
reg_bar.style = 10
reg_bar.width = 18
reg_bar.height = 12

reg_data_ref = Reference(ws_ch, min_col=12, min_row=4, max_row=8)
reg_cats     = Reference(ws_ch, min_col=11, min_row=5, max_row=8)
reg_bar.add_data(reg_data_ref, titles_from_data=True)
reg_bar.set_categories(reg_cats)
ws_ch.add_chart(reg_bar, "J40")

# column widths
ws_ch.column_dimensions["A"].width = 12
for i in range(2, 13):
    ws_ch.column_dimensions[get_column_letter(i)].width = 14

# ═══════════════════════════════════════════════════════════════════════
# SHEET 5 – SUMMARY DASHBOARD (index / cover)
# ═══════════════════════════════════════════════════════════════════════
ws_dash = wb.create_sheet("Dashboard", 0)   # insert at front
ws_dash.sheet_view.showGridLines = False

# Banner
ws_dash.merge_cells("A1:K3")
banner = ws_dash["A1"]
banner.value = "📊  Sales & Revenue Automated Report — FY 2025"
banner.font = font(bold=True, color=WHITE, size=20)
banner.fill = fill(DARK_BLUE)
banner.alignment = align(h="center", v="center")
ws_dash.row_dimensions[1].height = 20
ws_dash.row_dimensions[2].height = 32
ws_dash.row_dimensions[3].height = 20

# KPI summary tiles (reference KPI sheet)
kpi_tiles = [
    ("Total Revenue", f"='KPI Metrics'!B5", money_fmt(), "FY 2025 Target: $4,000,000"),
    ("Gross Profit",  f"='KPI Metrics'!B7", money_fmt(), "FY 2025 Target: $2,000,000"),
    ("Gross Margin",  f"='KPI Metrics'!B8", pct_fmt(),   "Benchmark: 50%"),
    ("Transactions",  f"='KPI Metrics'!B10", "#,##0",    "Benchmark: 1,000"),
]

tile_cols = [1, 4, 7, 10]
for t_idx, (label, formula, fmt, note) in enumerate(kpi_tiles):
    col = tile_cols[t_idx]
    # label
    ws_dash.merge_cells(start_row=5, start_column=col, end_row=5, end_column=col+2)
    lc = ws_dash.cell(row=5, column=col, value=label)
    lc.font = font(bold=True, color=WHITE, size=10)
    lc.fill = fill(MID_BLUE)
    lc.alignment = align(h="center")
    lc.border = THIN_BORDER

    # value
    ws_dash.merge_cells(start_row=6, start_column=col, end_row=6, end_column=col+2)
    vc = ws_dash.cell(row=6, column=col, value=formula)
    vc.number_format = fmt
    vc.font = font(bold=True, color=DARK_BLUE, size=22)
    vc.fill = fill(LIGHT_GRAY)
    vc.alignment = align(h="center")
    vc.border = THIN_BORDER

    # note
    ws_dash.merge_cells(start_row=7, start_column=col, end_row=7, end_column=col+2)
    nc = ws_dash.cell(row=7, column=col, value=note)
    nc.font = font(italic=True, color=DARK_GRAY, size=9)
    nc.fill = fill(LIGHT_GRAY)
    nc.alignment = align(h="center")
    nc.border = THIN_BORDER

for r in range(5, 8):
    ws_dash.row_dimensions[r].height = 28

ws_dash.row_dimensions[8].height = 12  # spacer

# Navigation links section
section_title(ws_dash, 9, 1, "  Workbook Navigation", span=5)
nav_items = [
    ("📋  Raw Data",          "Raw Data",           "All individual transaction records with filters"),
    ("📅  Monthly Comparison","Monthly Comparison",  "Revenue by product × month with MoM growth"),
    ("📌  KPI Metrics",       "KPI Metrics",         "Annual KPIs, regional breakdown & rep leaderboard"),
    ("📈  Charts & Visuals",  "Charts & Visuals",    "Bar, line, and product/region charts"),
]
apply_header_style(ws_dash, 10, 1, "Sheet", bg=MID_BLUE)
apply_header_style(ws_dash, 10, 2, "Description", bg=MID_BLUE)

for n_idx, (label, sheet, desc) in enumerate(nav_items):
    row = 11 + n_idx
    row_bg = LIGHT_GRAY if n_idx % 2 == 0 else WHITE
    c1 = ws_dash.cell(row=row, column=1, value=label)
    c1.font = font(bold=True, color=MID_BLUE)
    c1.fill = fill(row_bg)
    c1.border = THIN_BORDER
    c1.alignment = align()

    c2 = ws_dash.cell(row=row, column=2, value=desc)
    c2.font = font()
    c2.fill = fill(row_bg)
    c2.border = THIN_BORDER
    c2.alignment = align()

# Instructions
section_title(ws_dash, 16, 1, "  How to Use This Workbook", span=7)
instructions = [
    "1.  Go to Raw Data — paste or update transaction records. Keep all column headers intact.",
    "2.  Monthly Comparison auto-calculates from the data you enter above.",
    "3.  KPI Metrics pulls from the Monthly Comparison sheet — no edits needed.",
    "4.  Charts & Visuals refresh automatically when data changes.",
    "5.  Blue values = inputs you can change.  Black values = formulas — do not overwrite.",
    "6.  Green values = cross-sheet formula links.",
]
for i_idx, inst in enumerate(instructions):
    row = 17 + i_idx
    ws_dash.merge_cells(start_row=row, start_column=1, end_row=row, end_column=10)
    c = ws_dash.cell(row=row, column=1, value=inst)
    c.font = font(size=10)
    c.fill = fill(LIGHT_GRAY if i_idx % 2 == 0 else WHITE)
    c.border = THIN_BORDER
    c.alignment = align(wrap=True)
    ws_dash.row_dimensions[row].height = 18

# color legend
legend_row = 24
section_title(ws_dash, legend_row, 1, "  Color Legend", span=5)
legend_items = [
    (INPUT_BLUE, "Blue — Hardcoded inputs (safe to change)"),
    (FORMULA_BLK, "Black — Formula outputs (do not overwrite)"),
    (LINK_GREEN, "Green — Cross-sheet formula links"),
]
for l_idx, (color, desc) in enumerate(legend_items):
    row = legend_row + 1 + l_idx
    c1 = ws_dash.cell(row=row, column=1, value="■")
    c1.font = font(bold=True, color=color, size=14)
    c1.fill = fill(LIGHT_GRAY)
    c1.border = THIN_BORDER
    c1.alignment = align(h="center")
    ws_dash.merge_cells(start_row=row, start_column=2, end_row=row, end_column=6)
    c2 = ws_dash.cell(row=row, column=2, value=desc)
    c2.font = font(color=color)
    c2.fill = fill(LIGHT_GRAY)
    c2.border = THIN_BORDER
    c2.alignment = align()

# footer
footer_row = 29
ws_dash.merge_cells(f"A{footer_row}:K{footer_row}")
fc = ws_dash.cell(row=footer_row, column=1,
                  value="Generated automatically — update Raw Data sheet to refresh all calculations.")
fc.font = font(italic=True, color=DARK_GRAY, size=9)
fc.alignment = align(h="center")

# column widths
ws_dash.column_dimensions["A"].width = 26
ws_dash.column_dimensions["B"].width = 50
for i in range(3, 12):
    ws_dash.column_dimensions[get_column_letter(i)].width = 11
ws_dash.row_dimensions[6].height = 44

OUTPUT = "/mnt/user-data/outputs/Sales_Revenue_Report_FY2025.xlsx"
wb.save(OUTPUT)
print(f"Saved: {OUTPUT}")
