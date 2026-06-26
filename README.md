# 📊 Automated Report Generator

> **Python · Pandas · python-pptx · python-docx · Matplotlib**
> Drop in a CSV → get a branded PowerPoint + Word report in under 5 seconds.

---

## What This Project Does

This is a **fully automated business reporting pipeline** built entirely in Python.  
It reads raw sales data from a CSV (or Excel) file, processes it with Pandas, generates five Matplotlib charts, and produces two client-ready output files — a PowerPoint presentation and a Word report — with zero manual effort.

| Input | Output |
|-------|--------|
| `data/sales_data.csv` | `output/Sales_Report.pptx` — 6-slide branded deck |
| *(any CSV matching the schema)* | `output/Sales_Report.docx` — structured Word report |

**Time saved:** ~5 hours of manual report prep → **< 5 seconds automated**.

---

## Why This Was Built

This project was created as a **portfolio piece** to demonstrate real-world Python skills directly relevant to data-driven roles. It covers:

- **Document automation** with `python-pptx` and `python-docx`
- **Data processing pipelines** with `pandas`
- **Data visualisation** with `matplotlib`
- **Modular software design** — each concern in its own file
- **Configuration-driven** branding — change one file, whole report updates

---

## Project Structure

```
automated-report-generator/
│
├── report_generator.py      ← Main entry point (run this)
├── config.py                ← Colours, paths, thresholds — edit here
├── data_processor.py        ← Pandas: load, clean, KPIs, MoM growth
├── chart_builder.py         ← Matplotlib: 5 chart types → PNG files
├── pptx_generator.py        ← python-pptx: 6-slide PowerPoint
├── docx_generator.py        ← python-docx: structured Word report
│
├── data/
│   └── sales_data.csv       ← Your input data goes here
│
├── output/                  ← Generated reports appear here
│   ├── Sales_Report.pptx
│   └── Sales_Report.docx
│
├── charts/                  ← Intermediate chart PNGs (auto-created)
│
├── requirements.txt
└── README.md
```

---

## Quick Start

### 1. Install dependencies

```bash
pip install -r requirements.txt
```

### 2. Add your data

Place your CSV in the `data/` folder.  
It must have these columns (extras are ignored):

| Column | Type | Description |
|--------|------|-------------|
| `Month` | str | Abbreviated month name: `Jan`, `Feb`, … |
| `Region` | str | Sales region name |
| `Product` | str | Product or service name |
| `Units_Sold` | int | Number of units sold |
| `Revenue` | float | Revenue in your currency |
| `Target` | float | Revenue target for the period |
| `Customer_Count` | int | Number of customers |
| `Returns` *(optional)* | int | Number of returns |
| `Expenses` *(optional)* | float | Associated costs |

### 3. Run the generator

```bash
python report_generator.py
```

That's it. Two report files appear in `output/`.

---

## Command-Line Options

```bash
# Default — generates both PPTX and DOCX
python report_generator.py

# Use a custom CSV file
python report_generator.py data/q1_sales.csv

# Generate only the PowerPoint
python report_generator.py --pptx-only

# Generate only the Word report
python report_generator.py --docx-only
```

---

## What Gets Generated

### PowerPoint (`Sales_Report.pptx`) — 6 Slides

| Slide | Content |
|-------|---------|
| 1 | **Title slide** — company name, period, tech stack badges |
| 2 | **KPI Dashboard** — 4 metric cards, best month highlight, bar + donut charts |
| 3 | **Regional Breakdown** — color-coded table + horizontal bar chart |
| 4 | **Monthly Trends** — profit margin line chart + MoM growth bars + summary table |
| 5 | **Product Analysis** — per-product metric cards with revenue share |
| 6 | **Pipeline Overview** — 5-step automation diagram |

### Word Report (`Sales_Report.docx`) — 5 Sections

1. **Executive Summary** — narrative overview + KPI summary table
2. **Monthly Revenue & Profit Trends** — full monthly table + 2 embedded charts
3. **Regional Performance Analysis** — regional table + chart
4. **Product Performance Analysis** — product table + 2 embedded charts
5. **Automation Methodology** — module descriptions + tech stack table

---

## Customisation

Everything visual is controlled by `config.py`:

```python
# Change company name
COMPANY_NAME = "Your Company"

# Change the reporting period label
REPORT_PERIOD = "Q1 2025"

# Adjust KPI thresholds
ACHIEVEMENT_EXCELLENT = 110    # >= green ✅
ACHIEVEMENT_GOOD      = 100    # >= amber
ACHIEVEMENT_POOR      = 90     # < red ❌

# Change output filenames
PPTX_FILENAME = "Q1_Sales_Report.pptx"
DOCX_FILENAME = "Q1_Sales_Report.docx"
```

---

## Charts Generated

| Chart | File | Used In |
|-------|------|---------|
| Monthly Revenue vs Target (grouped bar) | `revenue_vs_target.png` | PPTX Slide 2, DOCX Section 4 |
| Regional Performance (horizontal bar) | `regional_performance.png` | PPTX Slide 3, DOCX Section 3 |
| Product Revenue Mix (donut) | `product_donut.png` | PPTX Slide 2, DOCX Section 4 |
| Revenue & Profit Margin Trend (dual-axis line) | `profit_margin_trend.png` | PPTX Slide 4, DOCX Section 2 |
| Month-over-Month Growth (bar) | `mom_growth.png` | PPTX Slide 4, DOCX Section 2 |

---

## Requirements

```
pandas>=2.0
python-pptx>=0.6.21
python-docx>=1.0.0
matplotlib>=3.7
openpyxl>=3.1
```

Install all:
```bash
pip install -r requirements.txt
```

Python **3.10+** required (uses `X | Y` union type hints).

---

## How the Pipeline Works

```
sales_data.csv
      │
      ▼
data_processor.py  ──► KPIs, monthly trends, regional & product aggregations
      │
      ▼
chart_builder.py   ──► 5 × Matplotlib PNG charts (150 DPI)
      │
      ├──► pptx_generator.py  ──► Sales_Report.pptx  (6 slides)
      │
      └──► docx_generator.py  ──► Sales_Report.docx  (5 sections)
```

Each module is independently importable — you can call `process_all()`, `build_all_charts()`, `generate_pptx()`, or `generate_docx()` separately in your own scripts.

---

## Sample Output (Console)

```
══════════════════════════════════════════════════════════
  🚀  AUTOMATED REPORT GENERATOR  v2.0
══════════════════════════════════════════════════════════

📊  Step 1 — Data Processing (Pandas)
──────────────────────────────────────────────────────────
   Rows loaded      : 24
   Months covered   : Jan, Feb, Mar, Apr, May, Jun
   Regions          : East, North, West, South
   Total Revenue    : ₹8,544,500
   Target Achieved  : 116.4%  →  Excellent ✅
   Profit Margin    : 79.9%
   Best Month       : Jun (₹1,749,000)
   Done in 0.04s

📉  Step 2 — Chart Generation (Matplotlib)
──────────────────────────────────────────────────────────
   ✓ revenue_vs_target       → revenue_vs_target.png
   ✓ regional                → regional_performance.png
   ✓ product_donut           → product_donut.png
   ✓ profit_margin           → profit_margin_trend.png
   ✓ mom_growth              → mom_growth.png
   Done in 1.23s

📑  Step 3 — PowerPoint Report (python-pptx)
──────────────────────────────────────────────────────────
   ✅ Saved → output/Sales_Report.pptx
   Done in 0.89s

📝  Step 4 — Word Report (python-docx)
──────────────────────────────────────────────────────────
   ✅ Saved → output/Sales_Report.docx
   Done in 0.74s

══════════════════════════════════════════════════════════
  ✅  ALL REPORTS GENERATED  (2.94s total)
══════════════════════════════════════════════════════════
  📑  Sales_Report.pptx               (487 KB)
  📝  Sales_Report.docx               (312 KB)
  📂  Output folder: /your/path/output
══════════════════════════════════════════════════════════
```

---

## Resume Bullet Points

```
• Developed an automated reporting pipeline using Python to generate PowerPoint
  presentations and Word reports from CSV/Excel datasets.

• Processed and transformed sales data using Pandas — including KPI aggregation,
  MoM growth calculation, and regional achievement benchmarking.

• Generated 5 data visualisations using Matplotlib (bar, horizontal bar, donut,
  dual-axis line) embedded in both PPTX and DOCX output files.

• Reduced manual report preparation time from ~5 hours to under 5 seconds using
  python-pptx and python-docx with a fully modular, config-driven architecture.

• Designed reusable report templates supporting any CSV input — no code changes
  required to switch datasets, periods, or company branding.
```

---

## License

MIT — free to use, modify, and include in your portfolio.
