"""
analysis_companies.py

Usage:
    - Install requirements: pip install pandas matplotlib openpyxl
    - Place your Excel file path into the variable `xlsx_path` below and run.

Outputs:
    - Prints summary answers to the console.
    - Saves several CSVs to disk with the summary tables.
    - Saves PNG charts to disk for quick inspection.
"""

import os
from pathlib import Path
import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
import seaborn as sns
import matplotlib.pyplot as plt
from datetime import datetime

# -------------------------
# User config: point to your file
# -------------------------
xlsx_path = "Data.xlsx"  # <<-- change this to your file path
sheet_name = "Data"
output_dir = Path("analysis_output")
output_dir.mkdir(exist_ok=True)

# -------------------------
# Utilities & load
# -------------------------
def load_and_prepare(path, sheet="Data"):
    df = pd.read_excel(path, sheet_name=sheet, engine="openpyxl")
    # Normalize column names (trim)
    df.columns = df.columns.str.strip()
    # Parse dates
    date_cols = ["Company Closed Date", "IncorporationDate", "Accounts Last Made Date"]
    for c in date_cols:
        if c in df.columns:
            df[c] = pd.to_datetime(df[c], errors="coerce")
    # Turnover columns: coerce to numeric
    tcols = [c for c in df.columns if c.strip().endswith("Turnover")]
    for c in tcols:
        df[c] = pd.to_numeric(df[c], errors="coerce")
    return df

df = load_and_prepare(xlsx_path, sheet=sheet_name)

# Create convenience columns
if "Company Type" not in df.columns:
    raise KeyError("Missing required column 'Company Type' in sheet Data")

# derive postcode area (first 2-4 chars) for geographic grouping (tweakable)
if "Postcode" in df.columns:
    df["Postcode_area"] = df["Postcode"].astype(str).str.strip().str[:4].str.upper().fillna("Unknown")
else:
    df["Postcode_area"] = "Unknown"

# Year columns mapping - adaptable if other names present
turnover_cols = {
    2020: "2020 Turnover",
    2021: "2021 Turnover",
    2022: "2022 Turnover",
    2023: "2023 Turnover",
    2024: "2024 Turnover",
}
# Validate present columns
available_years = [y for y, col in turnover_cols.items() if col in df.columns]
if len(available_years) < 2:
    raise ValueError("Need at least two turnover years to compute growth. Found: " + ", ".join(map(str, available_years)))

# -------------------------
# 1) Which sector shows the most consistent year-on-year turnover growth or decline?
# -------------------------
def sector_consistency(df, turnover_cols_map):
    # Build growths per company for consecutive years
    years = sorted([y for y in turnover_cols_map if turnover_cols_map[y] in df.columns])
    growth_records = []
    for i in range(len(years)-1):
        y1, y2 = years[i], years[i+1]
        c1, c2 = turnover_cols_map[y1], turnover_cols_map[y2]
        tmp = df[["Company Reference", "Company Type", c1, c2]].copy()
        tmp = tmp.dropna(subset=[c1, c2])
        # compute growth rate (relative change) as (y2 - y1) / abs(y1) when y1 != 0 else np.nan
        tmp["growth_{}_to_{}".format(y1, y2)] = np.where(tmp[c1] != 0, (tmp[c2] - tmp[c1]) / tmp[c1], np.nan)
        tmp = tmp[["Company Type", "growth_{}_to_{}".format(y1,y2)]]
        tmp = tmp.rename(columns={tmp.columns[1]: "growth"})
        tmp["period"] = f"{y1}->{y2}"
        growth_records.append(tmp)
    all_growth = pd.concat(growth_records, ignore_index=True)
    # Remove inf/nan
    all_growth = all_growth.replace([np.inf, -np.inf], np.nan).dropna(subset=["growth"])
    # Aggregate by Company Type
    agg = all_growth.groupby("Company Type").agg(
        mean_growth = ("growth", "mean"),
        median_growth = ("growth", "median"),
        std_growth = ("growth", "std"),
        count = ("growth", "count"),
    ).reset_index().sort_values("std_growth")
    # Determine most consistent: lowest std_growth (with reasonable count)
    # Filter to company types that have at least some minimum observations (e.g., 30) to avoid tiny-sample results
    MIN_COUNT = 10
    agg["consistency_rank"] = agg["std_growth"].rank(method="min")
    most_consistent = agg[agg["count"] >= MIN_COUNT].sort_values("std_growth").head(5)
    return agg, most_consistent, all_growth

agg_sector, most_consistent_sectors, all_growth = sector_consistency(df, turnover_cols)

# Output 1 summary
print("\n1) Sector consistency summary (lowest std dev of YoY growth indicates most consistent):")
print(most_consistent_sectors.to_string(index=False))
agg_sector.to_csv(output_dir/"sector_growth_stats.csv", index=False)
all_growth.to_csv(output_dir/"all_growth_rates.csv", index=False)

# Interpret direction for the top sector (lowest std)
if not most_consistent_sectors.empty:
    top = most_consistent_sectors.iloc[0]
    dir_text = "growth" if top["mean_growth"] > 0 else "decline" if top["mean_growth"] < 0 else "flat"
    print(f"\nTop consistent sector: {top['Company Type']}. Mean YoY: {top['mean_growth']:.3f}, std: {top['std_growth']:.3f} -> overall {dir_text} on average.")
else:
    print("No sector meets the minimum observation count for reliable consistency judgement.")

# Optional plot: std dev vs mean
plt.figure()
plt.scatter(agg_sector["std_growth"], agg_sector["mean_growth"])
for i, row in agg_sector.iterrows():
    plt.text(row["std_growth"], row["mean_growth"], str(row["Company Type"]), fontsize=8)
plt.xlabel("Std dev of YoY growth")
plt.ylabel("Mean YoY growth")
plt.title("Sector growth mean vs consistency")
plt.savefig(output_dir/"sector_consistency_scatter.png", bbox_inches="tight")
plt.close()

# -------------------------
# 2) Most common month to incorporate a business; and is this true for all Company Types?
# -------------------------
def incorporation_months(df):
    if "IncorporationDate" not in df.columns:
        raise KeyError("IncorporationDate column missing")
    df["incorp_month"] = df["IncorporationDate"].dt.month
    df["incorp_month_name"] = df["IncorporationDate"].dt.month_name()
    # Overall most common month
    month_counts = df["incorp_month_name"].value_counts().rename_axis("month").reset_index(name="count")
    overall_top = month_counts.iloc[0]
    # Per Company Type
    per_type = df.groupby(["Company Type", "incorp_month_name"]).size().reset_index(name="count")
    # For each Company Type find top month
    top_per_type = per_type.sort_values(["Company Type", "count"], ascending=[True, False]).groupby("Company Type").first().reset_index()
    return month_counts, overall_top, top_per_type

month_counts, overall_top, top_per_type = incorporation_months(df)
print("\n2) Most common month to incorporate (overall):")
print(f" - {overall_top['month']}: {int(overall_top['count'])} incorporations")
top_per_type.to_csv(output_dir/"top_incorp_month_per_company_type.csv", index=False)

# Show whether same top month across all types
unique_top_months = top_per_type["incorp_month_name"].unique()
if len(unique_top_months) == 1:
    print(f"All company types share the same top month: {unique_top_months[0]}")
else:
    print("Different company types prefer different incorporation months. Top months per Company Type saved to CSV.")

# Save overall counts
month_counts.to_csv(output_dir/"incorporation_month_counts.csv", index=False)

# Plot: top months bar
plt.figure()
# Force month order to calendar months
calendar_months = pd.date_range("2000-01-01", periods=12, freq="MS").strftime("%B")

# Reindex with all 12 months, even if some have zero counts
month_counts_sorted = (
    month_counts.set_index("month")
    .reindex(calendar_months, fill_value=0)
    .reset_index()
    .rename(columns={"index": "month"})
)

# Plot
plt.figure()
plt.bar(month_counts_sorted["month"], month_counts_sorted["count"])
plt.xticks(rotation=45)
plt.title("Incorporations by month (overall)")
plt.tight_layout()
plt.savefig(output_dir/"incorporations_by_month.png")
plt.close()

# -------------------------
# 3) How has the number of Closed companies changed over time?
# -------------------------
def closed_companies_over_time(df):
    # Use Company Closed Date if present.
    df_closed = df[df["CompanyStatus"].str.strip().str.lower() == "closed"] if "CompanyStatus" in df.columns else pd.DataFrame()
    # Prefer use of explicit Closed Date
    if "Company Closed Date" in df.columns:
        df_closed = df[df["CompanyStatus"].str.strip().str.lower() == "closed"]
        df_closed = df_closed.copy()
        df_closed["closed_year"] = df_closed["Company Closed Date"].dt.year
        # fallback: if closed_status but no closed date, use Accounts Last Made Date year
        no_closed_date = df_closed["Company Closed Date"].isna()
        if no_closed_date.any() and "Accounts Last Made Date" in df.columns:
            df_closed.loc[no_closed_date, "closed_year"] = df_closed.loc[no_closed_date, "Accounts Last Made Date"].dt.year
    else:
        # If no closed date column, rely on Accounts Last Made Date for those flagged closed
        df_closed = df[df["CompanyStatus"].str.strip().str.lower() == "closed"].copy()
        if "Accounts Last Made Date" in df.columns:
            df_closed["closed_year"] = df_closed["Accounts Last Made Date"].dt.year
        else:
            df_closed["closed_year"] = np.nan

    closed_by_year = df_closed.dropna(subset=["closed_year"]).groupby("closed_year").size().reset_index(name="count").sort_values("closed_year")
    # Also breakdown by Company Type and Postcode_area
    closed_by_year_type = df_closed.dropna(subset=["closed_year"]).groupby(["closed_year","Company Type"]).size().reset_index(name="count")
    closed_by_year_area = df_closed.dropna(subset=["closed_year"]).groupby(["closed_year","Postcode_area"]).size().reset_index(name="count")
    return df_closed, closed_by_year, closed_by_year_type, closed_by_year_area

df_closed, closed_by_year, closed_by_year_type, closed_by_year_area = closed_companies_over_time(df)
print("\n3) Closed companies over time (counts by year):")
print(closed_by_year.to_string(index=False))
closed_by_year.to_csv(output_dir/"closed_companies_by_year.csv", index=False)
closed_by_year_type.to_csv(output_dir/"closed_companies_by_year_and_type.csv", index=False)

# Plot closed companies by year
plt.figure()
plt.plot(closed_by_year["closed_year"], closed_by_year["count"], marker='o')
plt.xlabel("Year")
plt.ylabel("Number of Closed companies")
plt.title("Closed companies by year")
plt.grid(True)
plt.savefig(output_dir/"closed_companies_by_year.png", bbox_inches="tight")
plt.close()

# -------------------------
# 4) Other conclusions: trends over time, comparisons between geographic areas
# -------------------------
def additional_trends(df, turnover_cols_map):
    years = sorted([y for y in turnover_cols_map if turnover_cols_map[y] in df.columns])
    # 1) Aggregate median turnover per sector per year (robust to outliers)
    sector_year_list = []
    for y in years:
        col = turnover_cols_map[y]
        tmp = df.groupby("Company Type")[col].median().reset_index().rename(columns={col:"median_turnover"})
        tmp["year"] = y
        sector_year_list.append(tmp)
    sector_year = pd.concat(sector_year_list, ignore_index=True)
    sector_year.to_csv(output_dir/"sector_median_turnover_by_year.csv", index=False)

    # 2) Geographic: median turnover per Postcode_area per year
    geo_year_list = []
    for y in years:
        col = turnover_cols_map[y]
        tmp = df.groupby("Postcode_area")[col].median().reset_index().rename(columns={col:"median_turnover"})
        tmp["year"] = y
        geo_year_list.append(tmp)
    geo_year = pd.concat(geo_year_list, ignore_index=True)
    geo_year.to_csv(output_dir/"postcode_area_median_turnover_by_year.csv", index=False)

    # 3) Top sectors by total turnover each year
    top_by_year_list = []
    for y in years:
        col = turnover_cols_map[y]
        tmp = df.groupby("Company Type")[col].sum().reset_index().rename(columns={col:"total_turnover"})
        tmp["year"] = y
        tmp = tmp.sort_values("total_turnover", ascending=False).head(10)
        top_by_year_list.append(tmp)
    top_by_year = pd.concat(top_by_year_list, ignore_index=True)
    top_by_year.to_csv(output_dir/"top_sectors_total_turnover_by_year.csv", index=False)

    # 4) Change in number of active companies by area over time
    if "CompanyStatus" in df.columns:
        active = df[df["CompanyStatus"].str.strip().str.lower() == "active"].copy()
        # Use Incorporation year primarily, fallback to Accounts Last Made Date if available
        if "Accounts Last Made Date" in active.columns:
            active["status_year"] = active["IncorporationDate"].dt.year.fillna(
                active["Accounts Last Made Date"].dt.year
            )
        else:
            active["status_year"] = active["IncorporationDate"].dt.year

        active_by_area_year = (
            active.dropna(subset=["status_year"])
                .groupby(["status_year", "Postcode_area"])
                .size()
                .reset_index(name="count")
        )
        active_by_area_year.to_csv(output_dir / "active_by_area_year.csv", index=False)
    else:
        active_by_area_year = pd.DataFrame()


# --- Q4 Heatmap of Active Companies by Area ---
    if not active_by_area_year.empty:
        heatmap_data = active_by_area_year.pivot(
            index="Postcode_area",
            columns="status_year",
            values="count"
        ).fillna(0)

        plt.figure(figsize=(12, 8))
        sns.heatmap(
            heatmap_data,
            cmap="Blues",
            linewidths=0.5,
            linecolor="grey",
            cbar_kws={"label": "Number of Active Companies"}
        )
        plt.title("Active Companies by Postcode Area Over Time", fontsize=14)
        plt.xlabel("Year")
        plt.ylabel("Postcode Area")
        plt.tight_layout()
        plt.savefig(output_dir / "active_by_area_heatmap.png", bbox_inches="tight")
        plt.close()
        print("\n - Heatmap saved as active_by_area_heatmap.png") 

        
    # 5) Age vs turnover: company age at latest year vs 2024 turnover (if available)
    if "IncorporationDate" in df.columns and 2024 in years:
        df_age = df.copy()
        df_age["incorp_year"] = df_age["IncorporationDate"].dt.year
        df_age["age_in_2024"] = 2024 - df_age["incorp_year"]
        df_age = df_age.dropna(subset=["age_in_2024", turnover_cols_map[2024]])
        corr_age_turnover = df_age["age_in_2024"].corr(df_age[turnover_cols_map[2024]])
    else:
        corr_age_turnover = np.nan

    return {
        "sector_year": sector_year,
        "geo_year": geo_year,
        "top_by_year": top_by_year,
        "active_by_area_year": active_by_area_year,
        "corr_age_turnover": corr_age_turnover
    }

extras = additional_trends(df, turnover_cols)

print("\n4) Additional findings saved to CSV files in folder:", output_dir.resolve())
if not np.isnan(extras["corr_age_turnover"]):
    print(f" - Correlation between company age (in 2024) and 2024 turnover: {extras['corr_age_turnover']:.3f} (positive means older companies tend to have higher turnover)")
else:
    print(" - Not enough data to compute age vs turnover correlation.")

# Example plot: median turnover for top 5 sectors over time
sector_median = extras["sector_year"]
top_overall_sectors = sector_median.groupby("Company Type")["median_turnover"].mean().sort_values(ascending=False).head(5).index.tolist()
plt.figure()
for s in top_overall_sectors:
    sub = sector_median[sector_median["Company Type"]==s].sort_values("year")
    plt.plot(sub["year"], sub["median_turnover"], marker='o', label=s)
plt.xlabel("Year")
plt.ylabel("Median Turnover")
plt.legend()
plt.title("Median turnover over time for top 5 sectors")
plt.grid(True)
plt.savefig(output_dir/"median_turnover_top5_sectors.png", bbox_inches="tight")
plt.close()

# Geographic comparison example: area with largest decline/growth in median turnover between earliest and latest year
geo = extras["geo_year"]
min_year, max_year = sorted(geo["year"].unique())[0], sorted(geo["year"].unique())[-1]
geo_pivot = geo.pivot(index="Postcode_area", columns="year", values="median_turnover").dropna(how="all")
if str(min_year) in geo_pivot.columns and str(max_year) in geo_pivot.columns:
    pass  # pivot may have string columns; we'll reindex properly below

# Ensure numeric columns for years
try:
    geo_pivot2 = geo.pivot(index="Postcode_area", columns="year", values="median_turnover")
    if min_year in geo_pivot2.columns and max_year in geo_pivot2.columns:
        geo_pivot2["change"] = geo_pivot2[max_year] - geo_pivot2[min_year]
        worst_decline = geo_pivot2.sort_values("change").head(5)
        best_growth = geo_pivot2.sort_values("change", ascending=False).head(5)
        worst_decline.reset_index().to_csv(output_dir/"areas_largest_declines.csv", index=False)
        best_growth.reset_index().to_csv(output_dir/"areas_largest_growths.csv", index=False)
        print("\n - Top 5 postcode areas with largest increases and decreases in median turnover between", min_year, "and", max_year)
    else:
        print("\n - Not enough matching yearly data per postcode_area to compute area-level changes.")
except Exception as e:
    print("\n - Error computing geographic pivot:", e)

print("\nFinished. Look in the folder:", output_dir.resolve(), "for CSVs and charts. Adjust `xlsx_path` at top if needed.")
