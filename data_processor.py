"""
data_processor.py
=================
Handles all data loading, cleaning, and KPI computation using Pandas.
Called by report_generator.py — can also be used standalone.
"""

import pandas as pd
import numpy as np
from pathlib import Path
from datetime import datetime
from config import (DATA_DIR, ACHIEVEMENT_EXCELLENT,
                    ACHIEVEMENT_GOOD, ACHIEVEMENT_POOR,
                    REPORT_PERIOD, COMPANY_NAME)


MONTH_ORDER = ["Jan","Feb","Mar","Apr","May","Jun",
               "Jul","Aug","Sep","Oct","Nov","Dec"]


# ─────────────────────────────────────────────────────────────────────────────
def load_data(csv_path: Path | str) -> pd.DataFrame:
    """Load and validate the sales CSV."""
    df = pd.read_csv(csv_path)

    required = {"Month","Region","Product","Units_Sold",
                "Revenue","Target","Customer_Count"}
    missing = required - set(df.columns)
    if missing:
        raise ValueError(f"CSV missing columns: {missing}")

    # Optional columns — fill with 0 if absent
    for col in ["Returns", "Expenses"]:
        if col not in df.columns:
            df[col] = 0

    df["Revenue"]  = pd.to_numeric(df["Revenue"],  errors="coerce").fillna(0)
    df["Target"]   = pd.to_numeric(df["Target"],   errors="coerce").fillna(0)
    df["Expenses"] = pd.to_numeric(df["Expenses"], errors="coerce").fillna(0)
    df["Returns"]  = pd.to_numeric(df["Returns"],  errors="coerce").fillna(0)
    df["Profit"]   = df["Revenue"] - df["Expenses"]
    df["Net_Revenue"] = df["Revenue"] - (df["Returns"] * (df["Revenue"] / df["Units_Sold"].replace(0, 1)))

    return df


def compute_monthly(df: pd.DataFrame) -> pd.DataFrame:
    """Aggregate by month, sort correctly, compute MoM growth."""
    cols = ["Revenue","Target","Units_Sold","Profit","Expenses","Customer_Count"]
    monthly = df.groupby("Month")[cols].sum().reset_index()

    # Keep only months present in data and sort chronologically
    existing = [m for m in MONTH_ORDER if m in monthly["Month"].values]
    monthly = monthly[monthly["Month"].isin(existing)].copy()
    monthly["Month"] = pd.Categorical(monthly["Month"],
                                      categories=existing, ordered=True)
    monthly = monthly.sort_values("Month").reset_index(drop=True)

    monthly["MoM_Growth_%"] = (
        monthly["Revenue"].pct_change().mul(100).round(1)
    )
    monthly["Achievement_%"] = (
        (monthly["Revenue"] / monthly["Target"] * 100).round(1)
    )
    monthly["Profit_Margin_%"] = (
        (monthly["Profit"] / monthly["Revenue"].replace(0, np.nan) * 100).round(1)
    )
    return monthly


def compute_regional(df: pd.DataFrame) -> pd.DataFrame:
    """Aggregate by region, compute achievement and profit."""
    regional = (df.groupby("Region")
                  .agg(Revenue=("Revenue","sum"),
                       Target=("Target","sum"),
                       Units_Sold=("Units_Sold","sum"),
                       Customer_Count=("Customer_Count","sum"),
                       Profit=("Profit","sum"),
                       Returns=("Returns","sum"))
                  .reset_index())
    regional["Achievement_%"]   = (regional["Revenue"] / regional["Target"] * 100).round(1)
    regional["Profit_Margin_%"] = (regional["Profit"] / regional["Revenue"] * 100).round(1)
    regional["Status"] = regional["Achievement_%"].apply(_status)
    return regional.sort_values("Revenue", ascending=False).reset_index(drop=True)


def compute_product(df: pd.DataFrame) -> pd.DataFrame:
    """Revenue and unit share by product."""
    product = (df.groupby("Product")
                 .agg(Revenue=("Revenue","sum"),
                      Units_Sold=("Units_Sold","sum"),
                      Target=("Target","sum"),
                      Profit=("Profit","sum"))
                 .reset_index()
                 .sort_values("Revenue", ascending=False)
                 .reset_index(drop=True))
    total_rev = product["Revenue"].sum()
    product["Revenue_Share_%"] = (product["Revenue"] / total_rev * 100).round(1)
    product["Achievement_%"]   = (product["Revenue"] / product["Target"] * 100).round(1)
    return product


def compute_kpis(df: pd.DataFrame, monthly: pd.DataFrame) -> dict:
    """Top-level KPI dictionary for dashboard cards."""
    total_revenue    = df["Revenue"].sum()
    total_target     = df["Target"].sum()
    total_units      = df["Units_Sold"].sum()
    total_customers  = df["Customer_Count"].sum()
    total_profit     = df["Profit"].sum()
    total_returns    = df["Returns"].sum()
    achievement_pct  = round(total_revenue / total_target * 100, 1) if total_target else 0
    profit_margin    = round(total_profit / total_revenue * 100, 1) if total_revenue else 0
    avg_mom_growth   = round(monthly["MoM_Growth_%"].dropna().mean(), 1)
    best_idx         = monthly["Revenue"].idxmax()
    best_month       = f"{monthly.loc[best_idx,'Month']} (₹{monthly.loc[best_idx,'Revenue']:,.0f})"

    return {
        "total_revenue":   total_revenue,
        "total_target":    total_target,
        "total_units":     int(total_units),
        "total_customers": int(total_customers),
        "total_profit":    total_profit,
        "total_returns":   int(total_returns),
        "achievement_pct": achievement_pct,
        "profit_margin":   profit_margin,
        "avg_mom_growth":  avg_mom_growth,
        "best_month":      best_month,
        "report_date":     datetime.now().strftime("%B %d, %Y"),
        "period":          REPORT_PERIOD,
        "company":         COMPANY_NAME,
        "status":          _status(achievement_pct),
    }


def _status(pct: float) -> str:
    if pct >= ACHIEVEMENT_EXCELLENT:  return "Excellent ✅"
    if pct >= ACHIEVEMENT_GOOD:       return "On Track ✅"
    if pct >= ACHIEVEMENT_POOR:       return "At Risk ⚠️"
    return "Below Target ❌"


def process_all(csv_path: Path | str) -> dict:
    """Main entry point — returns complete analytics bundle."""
    df       = load_data(csv_path)
    monthly  = compute_monthly(df)
    regional = compute_regional(df)
    product  = compute_product(df)
    kpis     = compute_kpis(df, monthly)

    print(f"   Rows loaded      : {len(df)}")
    print(f"   Months covered   : {', '.join(monthly['Month'].astype(str).tolist())}")
    print(f"   Regions          : {', '.join(regional['Region'].tolist())}")
    print(f"   Total Revenue    : ₹{kpis['total_revenue']:,.0f}")
    print(f"   Target Achieved  : {kpis['achievement_pct']}%  →  {kpis['status']}")
    print(f"   Profit Margin    : {kpis['profit_margin']}%")
    print(f"   Best Month       : {kpis['best_month']}")

    return {"df": df, "monthly": monthly,
            "regional": regional, "product": product, **kpis}
