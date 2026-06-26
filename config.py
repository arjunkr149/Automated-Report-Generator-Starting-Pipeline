"""
config.py — Central configuration for the Automated Report Generator.
Change these settings to customise branding, paths, and report content.
"""

from pathlib import Path

# ── Paths ──────────────────────────────────────────────────────────────────
BASE_DIR     = Path(__file__).parent
DATA_DIR     = BASE_DIR / "data"
OUTPUT_DIR   = BASE_DIR / "output"
CHARTS_DIR   = BASE_DIR / "charts"

# ── Branding ───────────────────────────────────────────────────────────────
COMPANY_NAME   = "Marsh Analytics"
REPORT_TITLE   = "Business Sales Analytics Report"
REPORT_PERIOD  = "Jan – Jun 2025"
LOGO_PATH      = None          # Set to Path("logo.png") if you have a logo

# ── Colour Palette (hex strings, no #) ────────────────────────────────────
COLORS = {
    "primary":    "1A2C5B",   # Deep navy
    "secondary":  "2563EB",   # Vivid blue
    "accent":     "F59E0B",   # Amber
    "success":    "059669",   # Emerald green
    "warning":    "D97706",   # Orange
    "danger":     "DC2626",   # Red
    "light_blue": "DBEAFE",
    "slate":      "475569",
    "dark":       "1E293B",
    "white":      "FFFFFF",
    "off_white":  "F8FAFF",
    "light_gray": "F1F5F9",
    "border":     "E2E8F0",
}

# ── KPI Thresholds ─────────────────────────────────────────────────────────
ACHIEVEMENT_EXCELLENT  = 110   # >= green ✅
ACHIEVEMENT_GOOD       = 100   # >= amber ✅
ACHIEVEMENT_POOR       = 90    # <  red   ❌

# ── Chart Settings ─────────────────────────────────────────────────────────
CHART_DPI    = 150
CHART_STYLE  = "seaborn-v0_8-whitegrid"

# ── Output File Names ──────────────────────────────────────────────────────
PPTX_FILENAME = "Sales_Report.pptx"
DOCX_FILENAME = "Sales_Report.docx"
