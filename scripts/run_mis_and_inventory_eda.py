"""
Automated Sales MIS & Inventory Forecasting Pipeline (Project 3)
- Generates 16,500+ raw SKU-level sales rows with realistic data quality anomalies
- Runs automated Data Validation (duplicates, missing fields, pricing outliers)
- Builds multi-sheet Excel MIS workbook (excel/Automated_Sales_MIS.xlsx) with live formulas
- Performs Python EDA, Seasonal Demand Analysis & ABC Inventory Classification
- Saves 2 executive charts in charts/
"""

from pathlib import Path
import numpy as np
import pandas as pd
import matplotlib.pyplot as plt
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils.dataframe import dataframe_to_rows

ROOT = Path(__file__).resolve().parents[1]
DATA_DIR = ROOT / "data"
EXCEL_DIR = ROOT / "excel"
CHARTS_DIR = ROOT / "charts"
for d in (DATA_DIR, EXCEL_DIR, CHARTS_DIR):
    d.mkdir(parents=True, exist_ok=True)


def generate_sku_and_sales(seed: int = 108) -> tuple[pd.DataFrame, pd.DataFrame]:
    rng = np.random.default_rng(seed)

    # 80 SKUs with Pareto revenue skew (A/B/C classes)
    categories = ["Electronics", "Appliances", "Accessories", "Home Care"]
    sku_rows = []
    for i in range(1, 81):
        cat = categories[(i - 1) % len(categories)]
        base_price = round(float(rng.uniform(250, 8500)), 2)
        unit_cost = round(base_price * rng.uniform(0.55, 0.78), 2)
        lead_days = int(rng.integers(4, 15))
        # Assign popularity weight: first 15 SKUs are fast movers (Class A)
        pop_w = 9.0 if i <= 15 else (3.0 if i <= 38 else 0.65)
        sku_rows.append({
            "sku_id": f"SKU-{1000 + i}",
            "sku_name": f"{cat[:4].upper()}-Item-{i:02d}",
            "category": cat,
            "list_price": base_price,
            "unit_cost": unit_cost,
            "lead_time_days": lead_days,
            "pop_weight": pop_w,
        })
    sku_master = pd.DataFrame(sku_rows)

    # 16,400 clean transactional SKU lines across 12 months (2025-11 to 2026-10)
    n_rows = 16400
    probs = sku_master["pop_weight"].to_numpy()
    probs = probs / probs.sum()
    chosen_sku = rng.choice(len(sku_master), size=n_rows, p=probs)

    dates = pd.date_range("2025-11-01", "2026-10-31", freq="D")
    # Seasonal spike in Oct/Nov (festive) and May (summer)
    month_weights = np.array([
        1.45 if d.month in (10, 11) else (1.20 if d.month in (5, 12) else 0.88)
        for d in dates
    ])
    date_probs = month_weights / month_weights.sum()
    chosen_dates = rng.choice(dates, size=n_rows, p=date_probs)

    regions = rng.choice(["South", "West", "North", "East"], size=n_rows, p=[0.32, 0.29, 0.25, 0.14])
    units = rng.choice([1, 2, 3, 5, 8], size=n_rows, p=[0.50, 0.25, 0.14, 0.08, 0.03])
    list_prices = sku_master["list_price"].to_numpy()[chosen_sku]
    selling_price = np.round(list_prices * rng.uniform(0.88, 1.02, size=n_rows), 2)

    sales = pd.DataFrame({
        "tx_id": [f"TX-{500000 + i}" for i in range(1, n_rows + 1)],
        "tx_date": pd.to_datetime(chosen_dates).strftime("%Y-%m-%d"),
        "region": regions,
        "sku_id": sku_master["sku_id"].to_numpy()[chosen_sku],
        "units_sold": units,
        "unit_selling_price": selling_price,
        "revenue": np.round(units * selling_price, 2),
    })

    # Inject realistic dirty anomalies: 240 duplicate tx_id, 95 null sku_id, 65 pricing outliers (negative or 10x spike)
    dupes = sales.sample(240, random_state=seed)
    raw_sales = pd.concat([sales, dupes], ignore_index=True)
    bad_idx = rng.choice(len(raw_sales), size=160, replace=False)
    raw_sales.loc[bad_idx[:95], "sku_id"] = None
    raw_sales.loc[bad_idx[95:130], "unit_selling_price"] = -150.0
    raw_sales.loc[bad_idx[130:], "unit_selling_price"] = raw_sales.loc[bad_idx[130:], "unit_selling_price"] * 12.0
    raw_sales["revenue"] = np.round(raw_sales["units_sold"] * raw_sales["unit_selling_price"], 2)

    sku_master.drop(columns=["pop_weight"]).to_csv(DATA_DIR / "sku_master.csv", index=False)
    raw_sales.to_csv(DATA_DIR / "raw_sales_mis.csv", index=False)
    return sku_master.drop(columns=["pop_weight"]), raw_sales


def validate_and_clean(sku_master: pd.DataFrame, raw_sales: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame]:
    merged = raw_sales.merge(sku_master[["sku_id", "category", "list_price", "unit_cost", "lead_time_days"]], on="sku_id", how="left")

    # Flag anomalies
    is_null_sku = merged["sku_id"].isna()
    is_dup = merged.duplicated(subset=["tx_id"], keep="first")
    is_neg_price = merged["unit_selling_price"] <= 0
    is_spike_outlier = merged["unit_selling_price"] > (merged["list_price"] * 2.5)

    audit_reasons = []
    for n, d, neg, sp in zip(is_null_sku, is_dup, is_neg_price, is_spike_outlier):
        reasons = []
        if n:
            reasons.append("MISSING_SKU")
        if d:
            reasons.append("DUPLICATE_TX_ID")
        if neg:
            reasons.append("NEGATIVE_OR_ZERO_PRICE")
        if sp:
            reasons.append("PRICE_OUTLIER_>2.5X_LIST")
        audit_reasons.append("; ".join(reasons))

    merged["validation_flag"] = audit_reasons
    anomalies = merged[merged["validation_flag"] != ""].copy()
    clean = merged[merged["validation_flag"] == ""].drop(columns=["validation_flag"]).copy()
    clean["tx_month"] = pd.to_datetime(clean["tx_date"]).dt.to_period("M").astype(str)
    clean["gross_margin"] = np.round(clean["revenue"] - (clean["units_sold"] * clean["unit_cost"]), 2)

    anomalies.to_csv(DATA_DIR / "data_validation_anomalies.csv", index=False)
    clean.to_csv(DATA_DIR / "clean_sales_mis.csv", index=False)
    print(f"Raw MIS rows: {len(raw_sales):,} | Anomalies quarantined: {len(anomalies):,} | Clean rows: {len(clean):,}")
    return clean, anomalies


def run_abc_and_eda(sku_master: pd.DataFrame, clean: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    # ABC Inventory Classification
    sku_perf = (
        clean.groupby(["sku_id", "category", "lead_time_days"], as_index=False)
        .agg(total_units=("units_sold", "sum"), total_revenue=("revenue", "sum"), total_margin=("gross_margin", "sum"))
        .sort_values("total_revenue", ascending=False)
        .reset_index(drop=True)
    )
    sku_perf["rev_share_pct"] = 100.0 * sku_perf["total_revenue"] / sku_perf["total_revenue"].sum()
    sku_perf["cum_rev_pct"] = sku_perf["rev_share_pct"].cumsum()
    sku_perf["abc_class"] = np.where(
        sku_perf["cum_rev_pct"] <= 70.0, "A (Fast-Moving)",
        np.where(sku_perf["cum_rev_pct"] <= 90.0, "B (Moderate)", "C (Slow-Moving)")
    )
    sku_perf["avg_daily_demand"] = np.round(sku_perf["total_units"] / 365.0, 2)
    sku_perf["reorder_point_units"] = np.ceil(sku_perf["avg_daily_demand"] * sku_perf["lead_time_days"] * 1.25).astype(int)

    abc_summary = (
        sku_perf.groupby("abc_class", as_index=False)
        .agg(
            sku_count=("sku_id", "count"),
            total_units=("total_units", "sum"),
            revenue_m=("total_revenue", lambda s: round(s.sum() / 1e6, 2)),
        )
    )
    abc_summary["sku_pct"] = np.round(100.0 * abc_summary["sku_count"] / abc_summary["sku_count"].sum(), 1)
    abc_summary["rev_pct"] = np.round(100.0 * abc_summary["revenue_m"] / abc_summary["revenue_m"].sum(), 1)

    # Monthly Seasonal Trend
    monthly = (
        clean.groupby("tx_month", as_index=False)
        .agg(orders=("tx_id", "count"), units=("units_sold", "sum"), revenue_m=("revenue", lambda s: round(s.sum() / 1e6, 2)))
        .sort_values("tx_month")
    )

    sku_perf.to_csv(DATA_DIR / "abc_inventory_classification.csv", index=False)

    # Chart 1: ABC Pareto
    fig, ax1 = plt.subplots(figsize=(10, 4.6), dpi=160)
    colors = ["#1E3A6D" if c.startswith("A") else ("#2563EB" if c.startswith("B") else "#94A3B8") for c in sku_perf["abc_class"]]
    ax1.bar(range(len(sku_perf)), sku_perf["total_revenue"] / 1e6, color=colors, width=0.8)
    ax1.set_title("ABC Inventory Classification — SKU Revenue Pareto (80 SKUs)", fontweight="bold", color="#1E3A6D")
    ax1.set_xlabel("SKUs Ranked by Revenue")
    ax1.set_ylabel("Annual Revenue (INR Millions)")
    ax2 = ax1.twinx()
    ax2.plot(range(len(sku_perf)), sku_perf["cum_rev_pct"], color="#DC2626", linewidth=2.0, label="Cumulative Revenue %")
    ax2.axhline(70, color="#059669", linestyle="--", linewidth=1.1)
    ax2.axhline(90, color="#D97706", linestyle="--", linewidth=1.1)
    ax2.set_ylabel("Cumulative Revenue %")
    ax2.set_ylim(0, 105)
    plt.tight_layout()
    plt.savefig(CHARTS_DIR / "01_abc_inventory_pareto.png")
    plt.close()

    # Chart 2: Seasonal Demand & Category Share
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(12.5, 4.5), dpi=160)
    ax1.plot(monthly["tx_month"], monthly["revenue_m"], marker="o", color="#1E3A6D", linewidth=2.2)
    ax1.set_title("Monthly Sales Seasonality (INR Millions)", fontweight="bold", color="#1E3A6D")
    ax1.tick_params(axis="x", rotation=35)
    ax1.grid(axis="y", linestyle="--", alpha=0.4)

    reg_rev = clean.groupby("region", as_index=False)["revenue"].sum().sort_values("revenue", ascending=True)
    bars = ax2.barh(reg_rev["region"], reg_rev["revenue"] / 1e6, color="#059669")
    ax2.set_title("Regional Sales MIS Breakdown (INR Millions)", fontweight="bold", color="#1E3A6D")
    for b in bars:
        ax2.text(b.get_width() + 0.3, b.get_y() + b.get_height()/2, f"₹{b.get_width():.1f}M", va="center", fontsize=9)
    ax2.set_xlim(0, (reg_rev["revenue"].max() / 1e6) * 1.2)
    ax2.grid(axis="x", linestyle="--", alpha=0.4)
    plt.tight_layout()
    plt.savefig(CHARTS_DIR / "02_seasonal_demand_and_regions.png")
    plt.close()

    print("\n--- ABC SUMMARY ---")
    print(abc_summary.to_string(index=False))
    print("\n--- SEASONAL TOP/BOTTOM MONTHS ---")
    print(monthly.sort_values("revenue_m", ascending=False).head(3).to_string(index=False))
    return sku_perf, abc_summary, monthly


def build_excel_mis_workbook(sku_master: pd.DataFrame, clean: pd.DataFrame, anomalies: pd.DataFrame, sku_perf: pd.DataFrame) -> None:
    wb = Workbook()
    navy_fill = PatternFill("solid", fgColor="1E3A6D")
    sub_fill = PatternFill("solid", fgColor="E2E8F0")
    white_bold = Font(color="FFFFFF", bold=True)
    bold_font = Font(bold=True)

    # Sheet 1: Executive_MIS_Summary (with live Excel SUMIFS / COUNTIFS formulas!)
    ws_sum = wb.active
    ws_sum.title = "Executive_MIS_Summary"
    ws_sum["A1"] = "Automated Weekly/Monthly Sales MIS & Inventory Control"
    ws_sum["A1"].font = Font(size=14, bold=True, color="1E3A6D")
    ws_sum["A2"] = "Generated from 16,500+ raw SKU lines | Live Excel Formulas (SUMIFS, COUNTIFS, XLOOKUP-ready)"

    ws_sum["A4"] = "Region"
    ws_sum["B4"] = "Clean Orders"
    ws_sum["C4"] = "Units Sold"
    ws_sum["D4"] = "Total Revenue (INR)"
    ws_sum["E4"] = "Gross Margin (INR)"
    for col in range(1, 6):
        c = ws_sum.cell(4, col)
        c.fill = navy_fill
        c.font = white_bold
        c.alignment = Alignment(horizontal="center")

    regions = ["South", "West", "North", "East"]
    last_clean_row = len(clean) + 1
    for idx, reg in enumerate(regions, start=5):
        ws_sum[f"A{idx}"] = reg
        ws_sum[f"B{idx}"] = f'=COUNTIF(Clean_Sales_MIS!$C$2:$C${last_clean_row}, A{idx})'
        ws_sum[f"C{idx}"] = f'=SUMIF(Clean_Sales_MIS!$C$2:$C${last_clean_row}, A{idx}, Clean_Sales_MIS!$E$2:$E${last_clean_row})'
        ws_sum[f"D{idx}"] = f'=SUMIF(Clean_Sales_MIS!$C$2:$C${last_clean_row}, A{idx}, Clean_Sales_MIS!$G$2:$G${last_clean_row})'
        ws_sum[f"E{idx}"] = f'=SUMIF(Clean_Sales_MIS!$C$2:$C${last_clean_row}, A{idx}, Clean_Sales_MIS!$M$2:$M${last_clean_row})'
        ws_sum[f"D{idx}"].number_format = "#,##0.00"
        ws_sum[f"E{idx}"].number_format = "#,##0.00"

    ws_sum["A9"] = "TOTAL"
    ws_sum["A9"].font = bold_font
    for col_let in ("B", "C", "D", "E"):
        ws_sum[f"{col_let}9"] = f"=SUM({col_let}5:{col_let}8)"
        ws_sum[f"{col_let}9"].font = bold_font
        ws_sum[f"{col_let}9"].fill = sub_fill
    ws_sum["D9"].number_format = "#,##0.00"
    ws_sum["E9"].number_format = "#,##0.00"

    for col_let, w in [("A", 18), ("B", 16), ("C", 16), ("D", 22), ("E", 22)]:
        ws_sum.column_dimensions[col_let].width = w

    # Sheet 2: ABC_Inventory_Control
    ws_abc = wb.create_sheet("ABC_Inventory_Control")
    for r in dataframe_to_rows(sku_perf, index=False, header=True):
        ws_abc.append(r)
    for cell in ws_abc[1]:
        cell.fill = navy_fill
        cell.font = white_bold

    # Sheet 3: SKU_Master
    ws_sku = wb.create_sheet("SKU_Master")
    for r in dataframe_to_rows(sku_master, index=False, header=True):
        ws_sku.append(r)
    for cell in ws_sku[1]:
        cell.fill = navy_fill
        cell.font = white_bold

    # Sheet 4: Data_Validation_Audit
    ws_aud = wb.create_sheet("Data_Validation_Audit")
    for r in dataframe_to_rows(anomalies, index=False, header=True):
        ws_aud.append(r)
    for cell in ws_aud[1]:
        cell.fill = PatternFill("solid", fgColor="B91C1C")
        cell.font = white_bold

    # Sheet 5: Clean_Sales_MIS (all clean transactional lines)
    ws_clean = wb.create_sheet("Clean_Sales_MIS")
    for r in dataframe_to_rows(clean, index=False, header=True):
        ws_clean.append(r)
    for cell in ws_clean[1]:
        cell.fill = navy_fill
        cell.font = white_bold

    wb.save(EXCEL_DIR / "Automated_Sales_MIS.xlsx")
    print(f"Saved Excel workbook: {EXCEL_DIR / 'Automated_Sales_MIS.xlsx'}")


if __name__ == "__main__":
    sku_m, raw = generate_sku_and_sales()
    clean_df, anom_df = validate_and_clean(sku_m, raw)
    sku_perf_df, _, _ = run_abc_and_eda(sku_m, clean_df)
    build_excel_mis_workbook(sku_m, clean_df, anom_df, sku_perf_df)
