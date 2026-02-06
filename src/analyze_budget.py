"""
Core budget analysis engine for 2026 Russia Budget.
Performs variance analysis, trend detection, anomaly identification, and strategic insights.
"""

import pandas as pd
import numpy as np
from pathlib import Path
from dataclasses import dataclass, field


@dataclass
class AnalysisResults:
    """Container for all analysis outputs."""
    # Variance analysis
    dept_variance: pd.DataFrame = None
    category_variance: pd.DataFrame = None
    top_overruns: pd.DataFrame = None
    top_underruns: pd.DataFrame = None
    top_variance_pct: pd.DataFrame = None

    # Trend analysis
    monthly_trend: pd.DataFrame = None
    dept_monthly_trend: pd.DataFrame = None
    burn_rate: pd.DataFrame = None

    # Strategic insights
    insights: list = field(default_factory=list)
    risks: list = field(default_factory=list)
    opportunities: list = field(default_factory=list)
    recommendations: list = field(default_factory=list)

    # Summary stats
    total_budget_h1: float = 0
    total_actual_h1: float = 0
    total_variance: float = 0
    total_variance_pct: float = 0
    annual_budget: float = 0
    projected_annual: float = 0


def load_data(data_dir: Path):
    """Load budget and actuals from Excel files."""
    budget_path = data_dir / "2026_Russia_Budget_Plan.xlsx"
    actuals_path = data_dir / "2026_Russia_Actuals_H1.xlsx"

    # Load raw actuals data (has both budget and actual columns)
    actuals_raw = pd.read_excel(actuals_path, sheet_name="Raw Data")

    # Load full-year budget for projections
    budget_summary = pd.read_excel(budget_path, sheet_name="Annual Summary")

    return actuals_raw, budget_summary


def analyze_variances(df: pd.DataFrame) -> dict:
    """Comprehensive variance analysis."""
    # Department-level variance
    dept_var = df.groupby("Department").agg(
        Budget=("Budget_RUB_K", "sum"),
        Actual=("Actual_RUB_K", "sum"),
        Variance=("Variance_RUB_K", "sum"),
    ).reset_index()
    dept_var["Variance_Pct"] = ((dept_var["Variance"] / dept_var["Budget"]) * 100).round(1)
    dept_var = dept_var.sort_values("Variance", ascending=False)

    # Category-level variance
    cat_var = df.groupby(["Department", "Category"]).agg(
        Budget=("Budget_RUB_K", "sum"),
        Actual=("Actual_RUB_K", "sum"),
        Variance=("Variance_RUB_K", "sum"),
    ).reset_index()
    cat_var["Variance_Pct"] = ((cat_var["Variance"] / cat_var["Budget"]) * 100).round(1)

    # Line-item level variance
    line_var = df.groupby(["Department", "Category", "Line Item"]).agg(
        Budget=("Budget_RUB_K", "sum"),
        Actual=("Actual_RUB_K", "sum"),
        Variance=("Variance_RUB_K", "sum"),
    ).reset_index()
    line_var["Variance_Pct"] = ((line_var["Variance"] / line_var["Budget"]) * 100).round(1)

    # Top 10 overruns (positive variance = overspend)
    top_overruns = line_var.nlargest(10, "Variance")

    # Top 10 underruns
    top_underruns = line_var.nsmallest(10, "Variance")

    # Top 10 by variance percentage (absolute)
    line_var["Abs_Var_Pct"] = line_var["Variance_Pct"].abs()
    top_var_pct = line_var.nlargest(10, "Abs_Var_Pct").drop(columns=["Abs_Var_Pct"])

    return {
        "dept": dept_var,
        "category": cat_var,
        "line_item": line_var,
        "top_overruns": top_overruns,
        "top_underruns": top_underruns,
        "top_variance_pct": top_var_pct,
    }


def analyze_trends(df: pd.DataFrame) -> dict:
    """Monthly trend analysis."""
    # Overall monthly trend
    monthly = df.groupby("Month_Num").agg(
        Budget=("Budget_RUB_K", "sum"),
        Actual=("Actual_RUB_K", "sum"),
    ).reset_index()
    monthly["Variance"] = monthly["Actual"] - monthly["Budget"]
    monthly["Variance_Pct"] = ((monthly["Variance"] / monthly["Budget"]) * 100).round(1)
    monthly["Cumulative_Budget"] = monthly["Budget"].cumsum()
    monthly["Cumulative_Actual"] = monthly["Actual"].cumsum()

    month_names = {1: "Jan", 2: "Feb", 3: "Mar", 4: "Apr", 5: "May", 6: "Jun"}
    monthly["Month"] = monthly["Month_Num"].map(month_names)

    # Department monthly trend
    dept_monthly = df.groupby(["Department", "Month_Num"]).agg(
        Budget=("Budget_RUB_K", "sum"),
        Actual=("Actual_RUB_K", "sum"),
    ).reset_index()
    dept_monthly["Variance_Pct"] = (
        (dept_monthly["Actual"] - dept_monthly["Budget"]) / dept_monthly["Budget"] * 100
    ).round(1)

    # Burn rate: average monthly spend
    months_elapsed = df["Month_Num"].nunique()
    dept_burn = df.groupby("Department").agg(
        H1_Actual=("Actual_RUB_K", "sum"),
    ).reset_index()
    dept_burn["Monthly_Burn"] = (dept_burn["H1_Actual"] / months_elapsed).astype(int)
    dept_burn["Projected_Annual"] = dept_burn["Monthly_Burn"] * 12

    return {
        "monthly": monthly,
        "dept_monthly": dept_monthly,
        "burn_rate": dept_burn,
    }


def analyze_volatility(df: pd.DataFrame) -> pd.DataFrame:
    """Identify budget lines with highest month-to-month volatility."""
    monthly_var = df.groupby(["Department", "Category", "Line Item", "Month_Num"]).agg(
        Variance_Pct=("Variance_Pct", "mean"),
    ).reset_index()

    volatility = monthly_var.groupby(["Department", "Category", "Line Item"]).agg(
        Mean_Variance=("Variance_Pct", "mean"),
        Std_Variance=("Variance_Pct", "std"),
        Min_Variance=("Variance_Pct", "min"),
        Max_Variance=("Variance_Pct", "max"),
    ).reset_index()
    volatility["Range"] = volatility["Max_Variance"] - volatility["Min_Variance"]
    volatility = volatility.sort_values("Std_Variance", ascending=False)

    return volatility


def generate_strategic_insights(variances, trends, volatility, budget_summary, df):
    """Generate strategic insights, risks, opportunities, and recommendations."""
    results = AnalysisResults()

    # Summary stats
    results.total_budget_h1 = df["Budget_RUB_K"].sum()
    results.total_actual_h1 = df["Actual_RUB_K"].sum()
    results.total_variance = results.total_actual_h1 - results.total_budget_h1
    results.total_variance_pct = round(
        (results.total_variance / results.total_budget_h1) * 100, 1
    )
    results.annual_budget = budget_summary["Annual_Budget"].sum()
    results.projected_annual = int(trends["burn_rate"]["Projected_Annual"].sum())

    # Store dataframes
    results.dept_variance = variances["dept"]
    results.category_variance = variances["category"]
    results.top_overruns = variances["top_overruns"]
    results.top_underruns = variances["top_underruns"]
    results.top_variance_pct = variances["top_variance_pct"]
    results.monthly_trend = trends["monthly"]
    results.dept_monthly_trend = trends["dept_monthly"]
    results.burn_rate = trends["burn_rate"]

    # --- INSIGHTS ---
    dept_var = variances["dept"]
    worst_dept = dept_var.iloc[0]
    best_dept = dept_var.iloc[-1]

    results.insights.append(
        f"Overall H1 spend is {results.total_variance_pct:+.1f}% vs budget "
        f"(₽{results.total_actual_h1:,}K actual vs ₽{results.total_budget_h1:,}K budget)."
    )
    results.insights.append(
        f"Highest overspend department: {worst_dept['Department']} "
        f"at {worst_dept['Variance_Pct']:+.1f}% (₽{int(worst_dept['Variance']):,}K over)."
    )
    results.insights.append(
        f"Best-performing department: {best_dept['Department']} "
        f"at {best_dept['Variance_Pct']:+.1f}% variance."
    )

    # Trend insight
    monthly = trends["monthly"]
    if monthly["Variance_Pct"].is_monotonic_increasing:
        results.insights.append("Warning: Overspend trend is accelerating month-over-month.")
    elif monthly["Variance_Pct"].iloc[-1] > monthly["Variance_Pct"].iloc[0]:
        results.insights.append(
            f"Variance grew from {monthly['Variance_Pct'].iloc[0]:+.1f}% (Jan) "
            f"to {monthly['Variance_Pct'].iloc[-1]:+.1f}% (Jun) — trending worse."
        )

    # Projection insight
    if results.projected_annual > results.annual_budget:
        overrun = results.projected_annual - results.annual_budget
        results.insights.append(
            f"At current burn rate, projected annual spend is ₽{results.projected_annual:,}K — "
            f"₽{overrun:,}K ({round(overrun/results.annual_budget*100,1)}%) over annual budget."
        )

    # --- RISKS ---
    high_var_depts = dept_var[dept_var["Variance_Pct"] > 5]
    for _, row in high_var_depts.iterrows():
        results.risks.append(
            f"{row['Department']}: {row['Variance_Pct']:+.1f}% over budget "
            f"(₽{int(row['Variance']):,}K). Requires immediate review."
        )

    top_volatile = volatility.head(5)
    for _, row in top_volatile.iterrows():
        results.risks.append(
            f"High volatility: {row['Department']} / {row['Line Item']} — "
            f"variance ranges {row['Min_Variance']:.1f}% to {row['Max_Variance']:.1f}%."
        )

    # --- OPPORTUNITIES ---
    underspend_depts = dept_var[dept_var["Variance_Pct"] < -2]
    for _, row in underspend_depts.iterrows():
        results.opportunities.append(
            f"{row['Department']}: {row['Variance_Pct']:+.1f}% under budget. "
            f"₽{abs(int(row['Variance'])):,}K potentially available for reallocation."
        )

    cat_var = variances["category"]
    underspend_cats = cat_var[cat_var["Variance_Pct"] < -5].sort_values("Variance")
    for _, row in underspend_cats.head(5).iterrows():
        results.opportunities.append(
            f"{row['Department']} / {row['Category']}: ₽{abs(int(row['Variance'])):,}K "
            f"underspent ({row['Variance_Pct']:+.1f}%). Review if budget is oversized."
        )

    # --- RECOMMENDATIONS ---
    results.recommendations = [
        f"URGENT: Conduct spending review for {worst_dept['Department']} — "
        f"largest overrun at ₽{int(worst_dept['Variance']):,}K. "
        f"Identify root causes and implement controls.",

        "Implement monthly variance review cadence with department heads, "
        "escalating items >5% variance for executive approval.",

        f"Reallocate underspend from {best_dept['Department']} "
        f"(₽{abs(int(best_dept['Variance'])):,}K available) to cover critical overruns.",

        "Review Marketing & Advertising budgets — consistent overspend pattern "
        "suggests budget needs to be rebased to realistic levels.",

        "Establish quarterly re-forecasting process to improve H2 budget accuracy "
        "using H1 actuals as baseline.",

        "Investigate Supply Chain/Logistics cost drivers — overspend may reflect "
        "structural changes (sanctions impact, rerouted logistics) requiring permanent budget adjustment.",

        "Create early-warning dashboard with automated alerts for items "
        "exceeding ±10% monthly variance threshold.",
    ]

    return results


def run_analysis(data_dir: Path) -> AnalysisResults:
    """Main analysis pipeline."""
    print("Loading data...")
    actuals_df, budget_summary = load_data(data_dir)

    print("Analyzing variances...")
    variances = analyze_variances(actuals_df)

    print("Analyzing trends...")
    trends = analyze_trends(actuals_df)

    print("Analyzing volatility...")
    volatility = analyze_volatility(actuals_df)

    print("Generating strategic insights...")
    results = generate_strategic_insights(
        variances, trends, volatility, budget_summary, actuals_df
    )

    return results


if __name__ == "__main__":
    data_dir = Path(__file__).parent.parent / "data"
    results = run_analysis(data_dir)
    print(f"\nTotal H1 Variance: {results.total_variance_pct:+.1f}%")
    print(f"Insights: {len(results.insights)}")
    print(f"Risks: {len(results.risks)}")
    print(f"Opportunities: {len(results.opportunities)}")
    print(f"Recommendations: {len(results.recommendations)}")
