"""
chart_builder.py
================
Generates high-quality Matplotlib charts and saves them as PNG files.
These PNGs are embedded in both the PPTX and DOCX reports.
"""

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
import numpy as np
from pathlib import Path
from config import CHARTS_DIR, COLORS, CHART_DPI

CHARTS_DIR.mkdir(exist_ok=True)

# Consistent colour sequence for multi-series charts
PALETTE = ["#2563EB","#059669","#F59E0B","#DC2626",
           "#7C3AED","#0891B2","#D97706","#DB2777"]


def _save(fig, name: str) -> Path:
    path = CHARTS_DIR / name
    fig.savefig(path, dpi=CHART_DPI, bbox_inches="tight",
                facecolor="white", edgecolor="none")
    plt.close(fig)
    return path


# ─────────────────────────────────────────────────────────────────────────────
def revenue_vs_target_bar(monthly) -> Path:
    """Grouped bar: monthly revenue vs target."""
    months = monthly["Month"].astype(str).tolist()
    rev    = monthly["Revenue"].tolist()
    tgt    = monthly["Target"].tolist()
    x      = np.arange(len(months))
    w      = 0.38

    fig, ax = plt.subplots(figsize=(11, 5))
    bars1 = ax.bar(x - w/2, rev, w, label="Revenue",
                   color="#2563EB", zorder=3, alpha=0.92)
    bars2 = ax.bar(x + w/2, tgt, w, label="Target",
                   color="#BFDBFE", zorder=3, alpha=0.92)

    ax.set_xticks(x)
    ax.set_xticklabels(months, fontsize=11)
    ax.yaxis.set_major_formatter(
        matplotlib.ticker.FuncFormatter(lambda v, _: f"₹{v/1e5:.0f}L"))
    ax.set_ylabel("Revenue (₹ Lakhs)", fontsize=11, color="#475569")
    ax.set_xlabel("")
    ax.set_title("Monthly Revenue vs Target", fontsize=14, fontweight="bold",
                 color="#1E293B", pad=14)
    ax.legend(fontsize=10, framealpha=0.9)
    ax.spines[["top","right"]].set_visible(False)
    ax.tick_params(colors="#475569")
    ax.yaxis.grid(True, linestyle="--", alpha=0.5, zorder=0)
    ax.set_axisbelow(True)

    # Value labels on revenue bars
    for bar in bars1:
        h = bar.get_height()
        ax.text(bar.get_x() + bar.get_width()/2, h + max(rev)*0.01,
                f"₹{h/1e5:.1f}L", ha="center", va="bottom",
                fontsize=8, color="#1E293B", fontweight="bold")
    fig.tight_layout()
    return _save(fig, "revenue_vs_target.png")


def regional_performance_bar(regional) -> Path:
    """Horizontal bar chart: regional revenue sorted by performance."""
    fig, ax = plt.subplots(figsize=(9, 4))
    regions = regional["Region"].tolist()
    revenue = regional["Revenue"].tolist()
    targets = regional["Target"].tolist()
    achs    = regional["Achievement_%"].tolist()
    colors  = ["#059669" if a >= 100 else ("#F59E0B" if a >= 90 else "#DC2626")
               for a in achs]

    y = np.arange(len(regions))
    ax.barh(y, revenue, color=colors, alpha=0.88, zorder=3, height=0.55)
    ax.barh(y, targets, color="#E2E8F0", alpha=0.5, zorder=2, height=0.55)

    ax.set_yticks(y)
    ax.set_yticklabels(regions, fontsize=12)
    ax.xaxis.set_major_formatter(
        matplotlib.ticker.FuncFormatter(lambda v, _: f"₹{v/1e6:.1f}M"))
    ax.set_title("Regional Revenue vs Target", fontsize=13, fontweight="bold",
                 color="#1E293B", pad=12)
    ax.spines[["top","right","left"]].set_visible(False)
    ax.xaxis.grid(True, linestyle="--", alpha=0.4, zorder=0)
    ax.set_axisbelow(True)

    for i, (rev, ach) in enumerate(zip(revenue, achs)):
        ax.text(rev + max(revenue)*0.01, i, f"{ach}%",
                va="center", fontsize=10, fontweight="bold",
                color="#059669" if ach >= 100 else "#DC2626")

    legend_patches = [
        mpatches.Patch(color="#059669", label="Excellent (≥110%)"),
        mpatches.Patch(color="#F59E0B", label="On Track (≥90%)"),
        mpatches.Patch(color="#DC2626", label="Below Target (<90%)"),
    ]
    ax.legend(handles=legend_patches, loc="lower right", fontsize=9, framealpha=0.9)
    fig.tight_layout()
    return _save(fig, "regional_performance.png")


def product_donut(product) -> Path:
    """Donut chart: product revenue share."""
    fig, ax = plt.subplots(figsize=(6, 5))
    sizes  = product["Revenue_Share_%"].tolist()
    labels = product["Product"].tolist()
    colors = PALETTE[:len(labels)]

    wedges, texts, autotexts = ax.pie(
        sizes, labels=None, colors=colors,
        autopct="%1.1f%%", startangle=90,
        pctdistance=0.78, wedgeprops=dict(width=0.55, edgecolor="white", linewidth=2)
    )
    for at in autotexts:
        at.set_fontsize(11)
        at.set_fontweight("bold")
        at.set_color("white")

    ax.legend(wedges, [f"{l}  (₹{r/1e6:.1f}M)"
                       for l, r in zip(labels, product["Revenue"].tolist())],
              loc="lower center", bbox_to_anchor=(0.5, -0.12),
              ncol=2, fontsize=10, framealpha=0.9)
    ax.set_title("Product Revenue Mix", fontsize=13, fontweight="bold",
                 color="#1E293B", pad=12)
    fig.tight_layout()
    return _save(fig, "product_donut.png")


def profit_margin_line(monthly) -> Path:
    """Dual-axis line: revenue + profit margin trend."""
    months = monthly["Month"].astype(str).tolist()
    rev    = monthly["Revenue"].tolist()
    margin = monthly["Profit_Margin_%"].tolist()

    fig, ax1 = plt.subplots(figsize=(11, 4.5))
    ax2 = ax1.twinx()

    ax1.fill_between(months, rev, alpha=0.15, color="#2563EB")
    l1, = ax1.plot(months, rev, "o-", color="#2563EB", linewidth=2.5,
                   markersize=7, label="Revenue", zorder=3)
    l2, = ax2.plot(months, margin, "s--", color="#F59E0B", linewidth=2,
                   markersize=6, label="Profit Margin %", zorder=3)

    ax1.set_ylabel("Revenue (₹)", fontsize=11, color="#2563EB")
    ax2.set_ylabel("Profit Margin (%)", fontsize=11, color="#F59E0B")
    ax1.yaxis.set_major_formatter(
        matplotlib.ticker.FuncFormatter(lambda v, _: f"₹{v/1e5:.0f}L"))
    ax2.set_ylim(0, max(margin)*1.4 if margin else 40)

    ax1.spines[["top"]].set_visible(False)
    ax2.spines[["top"]].set_visible(False)
    ax1.yaxis.grid(True, linestyle="--", alpha=0.35)
    ax1.set_title("Revenue & Profit Margin Trend", fontsize=13, fontweight="bold",
                  color="#1E293B", pad=12)
    ax1.tick_params(axis="x", rotation=0, labelsize=10)
    lines  = [l1, l2]
    labels = [l.get_label() for l in lines]
    ax1.legend(lines, labels, loc="upper left", fontsize=10, framealpha=0.9)
    fig.tight_layout()
    return _save(fig, "profit_margin_trend.png")


def mom_growth_bars(monthly) -> Path:
    """Bar chart showing MoM revenue growth %."""
    data   = monthly.dropna(subset=["MoM_Growth_%"])
    months = data["Month"].astype(str).tolist()
    growth = data["MoM_Growth_%"].tolist()
    colors = ["#059669" if g >= 0 else "#DC2626" for g in growth]

    fig, ax = plt.subplots(figsize=(9, 4))
    ax.bar(months, growth, color=colors, alpha=0.88, zorder=3, width=0.55)
    ax.axhline(0, color="#94A3B8", linewidth=1, linestyle="-")
    ax.set_ylabel("MoM Growth (%)", fontsize=11, color="#475569")
    ax.set_title("Month-over-Month Revenue Growth", fontsize=13,
                 fontweight="bold", color="#1E293B", pad=12)
    ax.spines[["top","right"]].set_visible(False)
    ax.yaxis.grid(True, linestyle="--", alpha=0.4, zorder=0)
    ax.set_axisbelow(True)

    for i, (m, g) in enumerate(zip(months, growth)):
        va = "bottom" if g >= 0 else "top"
        offset = 0.3 if g >= 0 else -0.3
        ax.text(i, g + offset, f"{g:+.1f}%", ha="center", va=va,
                fontsize=9, fontweight="bold",
                color="#059669" if g >= 0 else "#DC2626")
    fig.tight_layout()
    return _save(fig, "mom_growth.png")


def build_all_charts(data: dict) -> dict:
    """Generate all charts and return a dict of {name: Path}."""
    print("   Generating charts...")
    paths = {
        "revenue_vs_target": revenue_vs_target_bar(data["monthly"]),
        "regional":          regional_performance_bar(data["regional"]),
        "product_donut":     product_donut(data["product"]),
        "profit_margin":     profit_margin_line(data["monthly"]),
        "mom_growth":        mom_growth_bars(data["monthly"]),
    }
    for name, p in paths.items():
        print(f"     ✓ {name:25s} → {p.name}")
    return paths
