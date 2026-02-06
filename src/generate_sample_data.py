"""
Generate realistic sample Russian budget data for 2026.
Creates Budget and Actuals Excel files with multiple departments and cost categories.
Replace these with real files for production analysis.
"""

import pandas as pd
import numpy as np
from pathlib import Path
import openpyxl

DEPARTMENTS = [
    "Sales & Marketing",
    "Operations",
    "Finance & Admin",
    "IT & Technology",
    "Human Resources",
    "Logistics & Supply Chain",
]

COST_CATEGORIES = {
    "Personnel": ["Salaries", "Bonuses", "Social Contributions", "Training"],
    "Operations": ["Rent & Utilities", "Office Supplies", "Travel & Transport", "Communications"],
    "Marketing": ["Advertising", "Events & Sponsorship", "Digital Marketing", "PR & Media"],
    "Technology": ["Software Licenses", "Hardware", "Cloud Services", "IT Support"],
    "Other": ["Legal & Consulting", "Insurance", "Depreciation", "Miscellaneous"],
}

MONTHS = [
    "Jan", "Feb", "Mar", "Apr", "May", "Jun",
    "Jul", "Aug", "Sep", "Oct", "Nov", "Dec",
]

CURRENCY = "RUB (thousands)"


def generate_budget_data(seed=42):
    """Generate budget plan data."""
    rng = np.random.default_rng(seed)
    rows = []

    for dept in DEPARTMENTS:
        for category, lines in COST_CATEGORIES.items():
            for line_item in lines:
                # Base monthly budget varies by department and category
                base = rng.integers(500, 8000)
                # Some seasonal variation
                seasonal = np.array([
                    0.85, 0.90, 1.00, 1.05, 1.10, 1.05,
                    0.90, 0.85, 1.00, 1.10, 1.15, 1.20,
                ])
                monthly = (base * seasonal).astype(int)

                for i, month in enumerate(MONTHS):
                    rows.append({
                        "Department": dept,
                        "Category": category,
                        "Line Item": line_item,
                        "Month": month,
                        "Month_Num": i + 1,
                        "Budget_RUB_K": int(monthly[i]),
                    })

    return pd.DataFrame(rows)


def generate_actuals_data(budget_df, seed=99):
    """Generate actuals data with realistic variances from budget."""
    rng = np.random.default_rng(seed)
    actuals = budget_df.copy()

    # Only generate actuals for Jan-Jun (first half of 2026)
    actuals = actuals[actuals["Month_Num"] <= 6].copy()

    variance_factors = []
    for _, row in actuals.iterrows():
        dept = row["Department"]
        category = row["Category"]

        # Different departments have different spending patterns
        if dept == "Sales & Marketing" and category == "Marketing":
            # Marketing tends to overspend
            factor = rng.normal(1.15, 0.12)
        elif dept == "IT & Technology" and category == "Technology":
            # IT projects often go over budget
            factor = rng.normal(1.10, 0.15)
        elif dept == "Finance & Admin":
            # Finance is disciplined
            factor = rng.normal(0.97, 0.05)
        elif dept == "Operations" and category == "Operations":
            # Operations has high utility costs (energy prices)
            factor = rng.normal(1.08, 0.10)
        elif dept == "Logistics & Supply Chain":
            # Supply chain under pressure
            factor = rng.normal(1.12, 0.08)
        else:
            factor = rng.normal(1.02, 0.08)

        variance_factors.append(max(factor, 0.5))  # floor at 50%

    actuals["Actual_RUB_K"] = (actuals["Budget_RUB_K"] * np.array(variance_factors)).astype(int)
    actuals["Variance_RUB_K"] = actuals["Actual_RUB_K"] - actuals["Budget_RUB_K"]
    actuals["Variance_Pct"] = ((actuals["Variance_RUB_K"] / actuals["Budget_RUB_K"]) * 100).round(1)

    return actuals


def save_budget_file(df, output_dir):
    """Save budget plan to Excel with formatted worksheets."""
    path = output_dir / "2026_Russia_Budget_Plan.xlsx"
    with pd.ExcelWriter(path, engine="xlsxwriter") as writer:
        # Summary sheet
        summary = df.groupby(["Department", "Category"]).agg(
            Annual_Budget=("Budget_RUB_K", "sum")
        ).reset_index()
        summary.to_excel(writer, sheet_name="Annual Summary", index=False)

        # Monthly detail
        pivot = df.pivot_table(
            index=["Department", "Category", "Line Item"],
            columns="Month",
            values="Budget_RUB_K",
            aggfunc="sum",
        )[MONTHS]  # ensure month order
        pivot["Annual Total"] = pivot.sum(axis=1)
        pivot.to_excel(writer, sheet_name="Monthly Detail")

        # Per-department sheets
        for dept in DEPARTMENTS:
            dept_df = df[df["Department"] == dept].pivot_table(
                index=["Category", "Line Item"],
                columns="Month",
                values="Budget_RUB_K",
                aggfunc="sum",
            )[MONTHS]
            dept_df["Annual Total"] = dept_df.sum(axis=1)
            sheet_name = dept[:31]  # Excel 31 char limit
            dept_df.to_excel(writer, sheet_name=sheet_name)

    print(f"  Budget file: {path}")
    return path


def save_actuals_file(df, output_dir):
    """Save actuals + variance to Excel."""
    path = output_dir / "2026_Russia_Actuals_H1.xlsx"
    with pd.ExcelWriter(path, engine="xlsxwriter") as writer:
        # Variance summary
        var_summary = df.groupby(["Department", "Category"]).agg(
            Budget=("Budget_RUB_K", "sum"),
            Actual=("Actual_RUB_K", "sum"),
            Variance=("Variance_RUB_K", "sum"),
        ).reset_index()
        var_summary["Variance_Pct"] = ((var_summary["Variance"] / var_summary["Budget"]) * 100).round(1)
        var_summary.to_excel(writer, sheet_name="Variance Summary", index=False)

        # Monthly actuals detail
        months_h1 = MONTHS[:6]
        pivot_actual = df.pivot_table(
            index=["Department", "Category", "Line Item"],
            columns="Month",
            values="Actual_RUB_K",
            aggfunc="sum",
        )[months_h1]
        pivot_actual["H1 Total"] = pivot_actual.sum(axis=1)
        pivot_actual.to_excel(writer, sheet_name="Actuals Detail")

        # Variance detail
        pivot_var = df.pivot_table(
            index=["Department", "Category", "Line Item"],
            columns="Month",
            values="Variance_Pct",
            aggfunc="mean",
        )[months_h1]
        pivot_var.to_excel(writer, sheet_name="Variance % Detail")

        # Raw data
        df.to_excel(writer, sheet_name="Raw Data", index=False)

    print(f"  Actuals file: {path}")
    return path


def main():
    output_dir = Path(__file__).parent.parent / "data"
    output_dir.mkdir(exist_ok=True)

    print("Generating 2026 Russia Budget sample data...")
    budget_df = generate_budget_data()
    actuals_df = generate_actuals_data(budget_df)

    print("Saving Excel files...")
    save_budget_file(budget_df, output_dir)
    save_actuals_file(actuals_df, output_dir)

    print(f"Done. {len(budget_df)} budget rows, {len(actuals_df)} actuals rows generated.")
    return budget_df, actuals_df


if __name__ == "__main__":
    main()
