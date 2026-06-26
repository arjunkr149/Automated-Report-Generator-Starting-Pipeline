"""
report_generator.py
====================
Main orchestrator for the Automated Report Generator.

Usage:
    python report_generator.py                        # uses default CSV
    python report_generator.py data/my_sales.csv     # custom CSV path
    python report_generator.py --pptx-only            # skip Word report
    python report_generator.py --docx-only            # skip PowerPoint

Tech Stack: Python · Pandas · python-pptx · python-docx · Matplotlib
Author    : Marsh Portfolio Project
"""

import sys
import time
from pathlib import Path

# ── make sure the project root is importable ──────────────────────────────────
sys.path.insert(0, str(Path(__file__).parent))

from config import DATA_DIR, OUTPUT_DIR, CHARTS_DIR, PPTX_FILENAME, DOCX_FILENAME
from data_processor import process_all
from chart_builder import build_all_charts
from pptx_generator import generate_pptx
from docx_generator import generate_docx

DIVIDER = "─" * 58


def parse_args():
    args   = sys.argv[1:]
    csv    = DATA_DIR / "sales_data.csv"
    do_pptx = True
    do_docx = True
    for a in args:
        if a == "--pptx-only": do_docx = False
        elif a == "--docx-only": do_pptx = False
        elif not a.startswith("--"): csv = Path(a)
    return csv, do_pptx, do_docx


def main():
    csv_path, do_pptx, do_docx = parse_args()

    print(f"\n{'='*58}")
    print("  🚀  AUTOMATED REPORT GENERATOR  v2.0")
    print(f"{'='*58}\n")

    if not csv_path.exists():
        print(f"❌  CSV not found: {csv_path}")
        print(f"    Place your data file at: {DATA_DIR / 'sales_data.csv'}")
        sys.exit(1)

    OUTPUT_DIR.mkdir(exist_ok=True)
    CHARTS_DIR.mkdir(exist_ok=True)

    t0 = time.perf_counter()

    # ── Step 1: Data Processing ──────────────────────────────────────────────
    print(f"📊  Step 1 — Data Processing (Pandas)\n{DIVIDER}")
    data = process_all(csv_path)
    t1 = time.perf_counter()
    print(f"    Done in {t1-t0:.2f}s\n")

    # ── Step 2: Chart Generation ─────────────────────────────────────────────
    print(f"📉  Step 2 — Chart Generation (Matplotlib)\n{DIVIDER}")
    chart_paths = build_all_charts(data)
    t2 = time.perf_counter()
    print(f"    Done in {t2-t1:.2f}s\n")

    # ── Step 3: PowerPoint ───────────────────────────────────────────────────
    if do_pptx:
        print(f"📑  Step 3 — PowerPoint Report (python-pptx)\n{DIVIDER}")
        pptx_out = OUTPUT_DIR / PPTX_FILENAME
        generate_pptx(data, chart_paths, pptx_out)
        t3 = time.perf_counter()
        print(f"    Done in {t3-t2:.2f}s\n")
    else:
        t3 = time.perf_counter()
        print("📑  Step 3 — PowerPoint skipped (--docx-only)\n")

    # ── Step 4: Word Report ──────────────────────────────────────────────────
    if do_docx:
        print(f"📝  Step 4 — Word Report (python-docx)\n{DIVIDER}")
        docx_out = OUTPUT_DIR / DOCX_FILENAME
        generate_docx(data, chart_paths, docx_out)
        t4 = time.perf_counter()
        print(f"    Done in {t4-t3:.2f}s\n")
    else:
        t4 = time.perf_counter()
        print("📝  Step 4 — Word Report skipped (--pptx-only)\n")

    # ── Summary ──────────────────────────────────────────────────────────────
    total = time.perf_counter() - t0
    print(f"{'='*58}")
    print(f"  ✅  ALL REPORTS GENERATED  ({total:.2f}s total)")
    print(f"{'='*58}")
    if do_pptx:
        size = (OUTPUT_DIR / PPTX_FILENAME).stat().st_size / 1024
        print(f"  📑  {PPTX_FILENAME:<30} ({size:.0f} KB)")
    if do_docx:
        size = (OUTPUT_DIR / DOCX_FILENAME).stat().st_size / 1024
        print(f"  📝  {DOCX_FILENAME:<30} ({size:.0f} KB)")
    print(f"  📂  Output folder: {OUTPUT_DIR.resolve()}")
    print(f"{'='*58}\n")


if __name__ == "__main__":
    main()
