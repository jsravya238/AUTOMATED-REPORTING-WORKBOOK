# Build-an-automated-reporting-workbook
# 📊 Sales & Revenue Automated Reporting Workbook

An automated Excel workbook for tracking and visualizing sales performance across products, regions, and sales reps — covering KPIs, monthly comparisons, and charts, all linked so updating raw data refreshes everything instantly.

---

## 📁 File

| File | Description |
|------|-------------|
| `Sales_Revenue_Report_FY2025.xlsx` | The main reporting workbook |

---

## 🗂️ Sheets Overview

### 1. Dashboard
Top-level summary intended as the entry point. Contains:
- 4 KPI tiles: **Total Revenue**, **Gross Profit**, **Gross Margin**, **Total Transactions**
- Navigation links to all sheets
- Color legend and usage instructions

### 2. Raw Data
The single source of truth. Paste or update your transaction records here.

| Column | Description |
|--------|-------------|
| Transaction ID | Unique ID per sale (e.g. `TXN-1001`) |
| Month | Month name (e.g. `Jan`) |
| Month # | Month number 1–12 |
| Sales Rep | Name of the rep |
| Region | North / South / East / West |
| Product | Product name |
| Units | Units sold |
| Unit Price ($) | Price per unit |
| Discount (%) | Discount applied |
| Revenue ($) | Calculated revenue |
| COGS ($) | Cost of goods sold |
| Gross Profit ($) | Revenue minus COGS |

> Auto-filter is enabled on all columns. Freeze panes lock the header row.

### 3. Monthly Comparison
Two auto-calculated tables:
- **Revenue by Product × Month** — full Jan–Dec matrix with totals and % share
- **Month-over-Month Growth** — percentage change per product per month, with full-year average

### 4. KPI Metrics
- Annual KPI table with benchmark vs. actual and ✓ / ✗ status flags
- Regional revenue breakdown (Revenue, COGS, Gross Profit, Gross Margin, Transaction count)
- Sales Rep leaderboard ranked by revenue (🥇🥈🥉)

### 5. Charts & Visuals
Four embedded charts driven by the data blocks on this sheet:

| Chart | Type | Shows |
|-------|------|-------|
| Monthly Revenue vs. Gross Profit | Clustered Bar | Side-by-side monthly comparison |
| Revenue Trend | Line | Monthly revenue across the year |
| Revenue by Product | Horizontal Bar | Per-product revenue contribution |
| Revenue by Region | Column | Regional revenue breakdown |

---

## 🚀 How to Use

1. **Open** `Sales_Revenue_Report_FY2025.xlsx` in Microsoft Excel or LibreOffice Calc.
2. **Go to the Raw Data sheet** and replace the sample transactions with your own data. Keep all column headers exactly as-is.
3. **All other sheets update automatically** — no manual edits required on Monthly Comparison, KPI Metrics, Charts, or the Dashboard.
4. To add new months or products, extend the Raw Data table and update the source ranges in Monthly Comparison accordingly.

---

## 🎨 Color Conventions

This workbook follows industry-standard financial model color coding:

| Color | Meaning |
|-------|---------|
| 🔵 Blue text | Hardcoded inputs — safe to change |
| ⚫ Black text | Formula outputs — do not overwrite |
| 🟢 Green text | Cross-sheet formula links |

---

## 🔧 Regenerating the Workbook (Developer)

The workbook is generated from a Python script using `openpyxl`.

### Requirements

```bash
pip install openpyxl
```

### Generate

```bash
python build_workbook.py
```

Output is saved to `Sales_Revenue_Report_FY2025.xlsx`.

### Recalculate Formulas (LibreOffice required)

After generation, run formula recalculation to bake in computed values:

```bash
python scripts/recalc.py Sales_Revenue_Report_FY2025.xlsx
```

The script returns a JSON summary. A successful run looks like:

```json
{
  "status": "success",
  "total_errors": 0,
  "total_formulas": 88,
  "error_summary": {}
}
```

---

## 📦 Repository Structure

```
├── build_workbook.py                  # Script to generate the workbook
├── scripts/
│   ├── recalc.py                      # Formula recalculation via LibreOffice
│   └── office/
│       └── soffice.py                 # LibreOffice subprocess helper
├── Sales_Revenue_Report_FY2025.xlsx   # Generated workbook
└── README.md
```

---

## ✅ Validation

The workbook ships with zero formula errors across all sheets, verified by `scripts/recalc.py` after generation:

- No `#REF!` errors
- No `#DIV/0!` errors (all division formulas guarded with `IF(...=0, "-", ...)`)
- No `#VALUE!` or `#NAME?` 
