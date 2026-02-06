"""
Generate executive summary markdown report and Excel dashboard with charts.
"""

import pandas as pd
import numpy as np
from pathlib import Path
from datetime import datetime

try:
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    HAS_MATPLOTLIB = True
except ImportError:
    HAS_MATPLOTLIB = False


def generate_markdown_report(results, output_dir: Path) -> Path:
    """Generate executive summary as markdown."""
    path = output_dir / "Executive_Summary_2026_Russia_H1.md"

    lines = []
    lines.append("# 2026 Russia Budget Analysis — H1 Executive Summary")
    lines.append(f"\n*Generated: {datetime.now().strftime('%Y-%m-%d %H:%M')}*")
    lines.append(f"\n*Currency: RUB (thousands)*\n")

    # --- Overview ---
    lines.append("## 1. Overview\n")
    lines.append("| Metric | Value |")
    lines.append("|--------|-------|")
    lines.append(f"| H1 Budget | ₽{results.total_budget_h1:,}K |")
    lines.append(f"| H1 Actual | ₽{results.total_actual_h1:,}K |")
    lines.append(f"| H1 Variance | ₽{results.total_variance:,}K ({results.total_variance_pct:+.1f}%) |")
    lines.append(f"| Annual Budget | ₽{results.annual_budget:,}K |")
    lines.append(f"| Projected Annual (at current burn) | ₽{results.projected_annual:,}K |")
    proj_var = results.projected_annual - results.annual_budget
    lines.append(f"| Projected Annual Variance | ₽{proj_var:,}K ({round(proj_var/results.annual_budget*100,1):+.1f}%) |")

    # --- Where Are We? ---
    lines.append("\n## 2. Where Are We? (Current State)\n")
    for insight in results.insights:
        lines.append(f"- {insight}")

    # --- Department Performance ---
    lines.append("\n## 3. Department Performance\n")
    lines.append("| Department | H1 Budget | H1 Actual | Variance | Var % |")
    lines.append("|-----------|-----------|-----------|----------|-------|")
    for _, row in results.dept_variance.iterrows():
        flag = " ⚠️" if row["Variance_Pct"] > 5 else ""
        lines.append(
            f"| {row['Department']}{flag} | ₽{int(row['Budget']):,}K | "
            f"₽{int(row['Actual']):,}K | ₽{int(row['Variance']):,}K | "
            f"{row['Variance_Pct']:+.1f}% |"
        )

    # --- Top 10 Overruns ---
    lines.append("\n## 4. Top 10 Budget Overruns (by Amount)\n")
    lines.append("| Department | Category | Line Item | Budget | Actual | Variance | Var % |")
    lines.append("|-----------|----------|-----------|--------|--------|----------|-------|")
    for _, row in results.top_overruns.iterrows():
        lines.append(
            f"| {row['Department']} | {row['Category']} | {row['Line Item']} | "
            f"₽{int(row['Budget']):,}K | ₽{int(row['Actual']):,}K | "
            f"₽{int(row['Variance']):,}K | {row['Variance_Pct']:+.1f}% |"
        )

    # --- Monthly Trend ---
    lines.append("\n## 5. Monthly Variance Trend\n")
    lines.append("| Month | Budget | Actual | Variance | Var % | Cum Budget | Cum Actual |")
    lines.append("|-------|--------|--------|----------|-------|------------|------------|")
    for _, row in results.monthly_trend.iterrows():
        lines.append(
            f"| {row['Month']} | ₽{int(row['Budget']):,}K | ₽{int(row['Actual']):,}K | "
            f"₽{int(row['Variance']):,}K | {row['Variance_Pct']:+.1f}% | "
            f"₽{int(row['Cumulative_Budget']):,}K | ₽{int(row['Cumulative_Actual']):,}K |"
        )

    # --- Burn Rate ---
    lines.append("\n## 6. Burn Rate & Projections\n")
    lines.append("| Department | H1 Actual | Monthly Burn | Projected Annual |")
    lines.append("|-----------|-----------|-------------|-----------------|")
    for _, row in results.burn_rate.iterrows():
        lines.append(
            f"| {row['Department']} | ₽{int(row['H1_Actual']):,}K | "
            f"₽{int(row['Monthly_Burn']):,}K | ₽{int(row['Projected_Annual']):,}K |"
        )

    # --- Risks ---
    lines.append("\n## 7. Where Are We Going? (Risks & Red Flags)\n")
    for risk in results.risks:
        lines.append(f"- 🔴 {risk}")

    # --- Opportunities ---
    lines.append("\n## 8. Opportunities\n")
    for opp in results.opportunities:
        lines.append(f"- 🟢 {opp}")

    # --- Recommendations ---
    lines.append("\n## 9. How Do We Get There? (Recommendations)\n")
    for i, rec in enumerate(results.recommendations, 1):
        lines.append(f"{i}. {rec}")

    # --- Seasonal patterns ---
    lines.append("\n## 10. Seasonal Patterns\n")
    lines.append("Monthly spending patterns show:")
    monthly = results.monthly_trend
    peak_month = monthly.loc[monthly["Actual"].idxmax()]
    low_month = monthly.loc[monthly["Actual"].idxmin()]
    lines.append(f"- **Peak spend month:** {peak_month['Month']} (₽{int(peak_month['Actual']):,}K)")
    lines.append(f"- **Lowest spend month:** {low_month['Month']} (₽{int(low_month['Actual']):,}K)")
    lines.append(f"- **Variance trend:** {'Worsening' if monthly['Variance_Pct'].iloc[-1] > monthly['Variance_Pct'].iloc[0] else 'Improving'} over H1")

    lines.append("\n---\n*This report was auto-generated. Verify against source data before taking action.*\n")

    path.write_text("\n".join(lines), encoding="utf-8")
    print(f"  Executive summary: {path}")
    return path


def generate_excel_dashboard(results, output_dir: Path) -> Path:
    """Generate Excel dashboard with charts."""
    path = output_dir / "2026_Russia_Dashboard.xlsx"

    with pd.ExcelWriter(path, engine="xlsxwriter") as writer:
        workbook = writer.book

        # --- Formats ---
        header_fmt = workbook.add_format({
            "bold": True, "bg_color": "#2F5496", "font_color": "white",
            "border": 1, "text_wrap": True, "align": "center",
        })
        money_fmt = workbook.add_format({"num_format": "#,##0", "border": 1})
        pct_fmt = workbook.add_format({"num_format": "+0.0%;-0.0%", "border": 1})
        red_fmt = workbook.add_format({
            "num_format": "#,##0", "border": 1, "bg_color": "#FFC7CE", "font_color": "#9C0006",
        })
        green_fmt = workbook.add_format({
            "num_format": "#,##0", "border": 1, "bg_color": "#C6EFCE", "font_color": "#006100",
        })
        title_fmt = workbook.add_format({
            "bold": True, "font_size": 14, "font_color": "#2F5496",
        })

        # ========== SHEET 1: KPI Summary ==========
        ws = workbook.add_worksheet("KPI Summary")
        writer.sheets["KPI Summary"] = ws
        ws.set_column("A:A", 35)
        ws.set_column("B:B", 20)

        ws.write("A1", "2026 Russia Budget — H1 KPI Dashboard", title_fmt)
        ws.write("A3", "Metric", header_fmt)
        ws.write("B3", "Value", header_fmt)

        kpis = [
            ("H1 Budget (₽K)", results.total_budget_h1),
            ("H1 Actual (₽K)", results.total_actual_h1),
            ("H1 Variance (₽K)", results.total_variance),
            ("H1 Variance %", results.total_variance_pct / 100),
            ("Annual Budget (₽K)", results.annual_budget),
            ("Projected Annual (₽K)", results.projected_annual),
            ("Projected Annual Variance (₽K)", results.projected_annual - results.annual_budget),
        ]
        for i, (label, value) in enumerate(kpis, 3):
            ws.write(i, 0, label)
            if "%" in label:
                ws.write(i, 1, value, pct_fmt)
            else:
                fmt = red_fmt if (isinstance(value, (int, float)) and "Variance" in label and value > 0) else money_fmt
                ws.write(i, 1, value, fmt)

        # ========== SHEET 2: Dept Variance ==========
        dept_df = results.dept_variance.copy()
        dept_df.to_excel(writer, sheet_name="Dept Variance", index=False, startrow=1)
        ws2 = writer.sheets["Dept Variance"]
        ws2.write("A1", "Department Variance Analysis — H1 2026", title_fmt)
        ws2.set_column("A:A", 30)
        ws2.set_column("B:E", 15)

        # Chart: Department variance bar chart
        chart1 = workbook.add_chart({"type": "column"})
        n_depts = len(dept_df)
        chart1.add_series({
            "name": "Budget",
            "categories": ["Dept Variance", 2, 0, 1 + n_depts, 0],
            "values": ["Dept Variance", 2, 1, 1 + n_depts, 1],
            "fill": {"color": "#2F5496"},
        })
        chart1.add_series({
            "name": "Actual",
            "categories": ["Dept Variance", 2, 0, 1 + n_depts, 0],
            "values": ["Dept Variance", 2, 2, 1 + n_depts, 2],
            "fill": {"color": "#C00000"},
        })
        chart1.set_title({"name": "H1 Budget vs Actual by Department (₽K)"})
        chart1.set_y_axis({"name": "RUB (thousands)"})
        chart1.set_size({"width": 720, "height": 400})
        ws2.insert_chart("A" + str(n_depts + 5), chart1)

        # ========== SHEET 3: Monthly Trend ==========
        monthly_df = results.monthly_trend.copy()
        monthly_df.to_excel(writer, sheet_name="Monthly Trend", index=False, startrow=1)
        ws3 = writer.sheets["Monthly Trend"]
        ws3.write("A1", "Monthly Budget vs Actual Trend — H1 2026", title_fmt)

        # Chart: Monthly trend line
        chart2 = workbook.add_chart({"type": "line"})
        n_months = len(monthly_df)
        chart2.add_series({
            "name": "Budget",
            "categories": ["Monthly Trend", 2, 7, 1 + n_months, 7],  # Month column
            "values": ["Monthly Trend", 2, 1, 1 + n_months, 1],
            "line": {"color": "#2F5496", "width": 2.5},
            "marker": {"type": "circle", "size": 5},
        })
        chart2.add_series({
            "name": "Actual",
            "categories": ["Monthly Trend", 2, 7, 1 + n_months, 7],
            "values": ["Monthly Trend", 2, 2, 1 + n_months, 2],
            "line": {"color": "#C00000", "width": 2.5},
            "marker": {"type": "diamond", "size": 5},
        })
        chart2.set_title({"name": "Monthly Spending Trend (₽K)"})
        chart2.set_y_axis({"name": "RUB (thousands)"})
        chart2.set_size({"width": 720, "height": 400})
        ws3.insert_chart("A" + str(n_months + 5), chart2)

        # Chart: Cumulative
        chart3 = workbook.add_chart({"type": "area"})
        chart3.add_series({
            "name": "Cumulative Budget",
            "categories": ["Monthly Trend", 2, 7, 1 + n_months, 7],
            "values": ["Monthly Trend", 2, 5, 1 + n_months, 5],
            "fill": {"color": "#B4C7E7", "transparency": 50},
            "line": {"color": "#2F5496"},
        })
        chart3.add_series({
            "name": "Cumulative Actual",
            "categories": ["Monthly Trend", 2, 7, 1 + n_months, 7],
            "values": ["Monthly Trend", 2, 6, 1 + n_months, 6],
            "fill": {"color": "#F4B084", "transparency": 50},
            "line": {"color": "#C00000"},
        })
        chart3.set_title({"name": "Cumulative Budget vs Actual (₽K)"})
        chart3.set_y_axis({"name": "RUB (thousands)"})
        chart3.set_size({"width": 720, "height": 400})
        ws3.insert_chart("A" + str(n_months + 27), chart3)

        # ========== SHEET 4: Top Overruns ==========
        results.top_overruns.to_excel(writer, sheet_name="Top Overruns", index=False, startrow=1)
        ws4 = writer.sheets["Top Overruns"]
        ws4.write("A1", "Top 10 Budget Overruns — H1 2026", title_fmt)
        ws4.set_column("A:C", 25)
        ws4.set_column("D:G", 15)

        # Chart: Horizontal bar for top overruns
        chart4 = workbook.add_chart({"type": "bar"})
        n_over = len(results.top_overruns)
        chart4.add_series({
            "name": "Variance (₽K)",
            "categories": ["Top Overruns", 2, 2, 1 + n_over, 2],  # Line Item
            "values": ["Top Overruns", 2, 5, 1 + n_over, 5],  # Variance
            "fill": {"color": "#C00000"},
        })
        chart4.set_title({"name": "Top 10 Overruns by Amount (₽K)"})
        chart4.set_size({"width": 720, "height": 400})
        ws4.insert_chart("A" + str(n_over + 5), chart4)

        # ========== SHEET 5: Burn Rate ==========
        results.burn_rate.to_excel(writer, sheet_name="Burn Rate", index=False, startrow=1)
        ws5 = writer.sheets["Burn Rate"]
        ws5.write("A1", "Burn Rate & Annual Projections", title_fmt)
        ws5.set_column("A:A", 30)
        ws5.set_column("B:D", 18)

        # Chart: Burn rate
        chart5 = workbook.add_chart({"type": "column"})
        n_burn = len(results.burn_rate)
        chart5.add_series({
            "name": "Monthly Burn (₽K)",
            "categories": ["Burn Rate", 2, 0, 1 + n_burn, 0],
            "values": ["Burn Rate", 2, 2, 1 + n_burn, 2],
            "fill": {"color": "#ED7D31"},
        })
        chart5.set_title({"name": "Monthly Burn Rate by Department (₽K)"})
        chart5.set_y_axis({"name": "RUB (thousands) per month"})
        chart5.set_size({"width": 720, "height": 400})
        ws5.insert_chart("A" + str(n_burn + 5), chart5)

        # ========== SHEET 6: Category Detail ==========
        results.category_variance.to_excel(writer, sheet_name="Category Detail", index=False, startrow=1)
        ws6 = writer.sheets["Category Detail"]
        ws6.write("A1", "Variance by Department & Category — H1 2026", title_fmt)
        ws6.set_column("A:B", 25)
        ws6.set_column("C:F", 15)

        # ========== SHEET 7: Recommendations ==========
        ws7 = workbook.add_worksheet("Recommendations")
        writer.sheets["Recommendations"] = ws7
        ws7.set_column("A:A", 5)
        ws7.set_column("B:B", 80)
        ws7.write("A1", "Actionable Recommendations", title_fmt)
        ws7.write("A3", "#", header_fmt)
        ws7.write("B3", "Recommendation", header_fmt)
        for i, rec in enumerate(results.recommendations, 1):
            ws7.write(i + 2, 0, i)
            ws7.write(i + 2, 1, rec)

    print(f"  Dashboard: {path}")
    return path


def generate_charts(results, output_dir: Path):
    """Generate PNG charts using matplotlib (if available)."""
    if not HAS_MATPLOTLIB:
        print("  matplotlib not available, skipping PNG chart generation.")
        return

    charts_dir = output_dir / "charts"
    charts_dir.mkdir(exist_ok=True)

    plt.style.use("seaborn-v0_8-whitegrid")

    # Chart 1: Department variance
    fig, ax = plt.subplots(figsize=(10, 6))
    dept = results.dept_variance
    x = range(len(dept))
    width = 0.35
    ax.bar([i - width/2 for i in x], dept["Budget"], width, label="Budget", color="#2F5496")
    ax.bar([i + width/2 for i in x], dept["Actual"], width, label="Actual", color="#C00000")
    ax.set_xticks(list(x))
    ax.set_xticklabels(dept["Department"], rotation=30, ha="right")
    ax.set_ylabel("RUB (thousands)")
    ax.set_title("H1 2026: Budget vs Actual by Department")
    ax.legend()
    plt.tight_layout()
    fig.savefig(charts_dir / "dept_variance.png", dpi=150)
    plt.close()

    # Chart 2: Monthly trend
    fig, ax = plt.subplots(figsize=(10, 5))
    monthly = results.monthly_trend
    ax.plot(monthly["Month"], monthly["Budget"], "o-", color="#2F5496", linewidth=2, label="Budget")
    ax.plot(monthly["Month"], monthly["Actual"], "D-", color="#C00000", linewidth=2, label="Actual")
    ax.fill_between(monthly["Month"], monthly["Budget"], monthly["Actual"],
                    where=monthly["Actual"] > monthly["Budget"],
                    alpha=0.2, color="red", label="Overspend")
    ax.set_ylabel("RUB (thousands)")
    ax.set_title("Monthly Spending Trend — H1 2026")
    ax.legend()
    plt.tight_layout()
    fig.savefig(charts_dir / "monthly_trend.png", dpi=150)
    plt.close()

    # Chart 3: Cumulative
    fig, ax = plt.subplots(figsize=(10, 5))
    ax.fill_between(monthly["Month"], 0, monthly["Cumulative_Budget"],
                    alpha=0.3, color="#2F5496", label="Cumulative Budget")
    ax.fill_between(monthly["Month"], 0, monthly["Cumulative_Actual"],
                    alpha=0.3, color="#C00000", label="Cumulative Actual")
    ax.plot(monthly["Month"], monthly["Cumulative_Budget"], color="#2F5496", linewidth=2)
    ax.plot(monthly["Month"], monthly["Cumulative_Actual"], color="#C00000", linewidth=2)
    ax.set_ylabel("RUB (thousands)")
    ax.set_title("Cumulative Budget vs Actual — H1 2026")
    ax.legend()
    plt.tight_layout()
    fig.savefig(charts_dir / "cumulative.png", dpi=150)
    plt.close()

    # Chart 4: Variance % by department (waterfall-like)
    fig, ax = plt.subplots(figsize=(10, 5))
    colors = ["#C00000" if v > 0 else "#006100" for v in dept["Variance_Pct"]]
    ax.barh(dept["Department"], dept["Variance_Pct"], color=colors)
    ax.axvline(x=0, color="black", linewidth=0.5)
    ax.set_xlabel("Variance %")
    ax.set_title("H1 Variance % by Department")
    plt.tight_layout()
    fig.savefig(charts_dir / "variance_pct.png", dpi=150)
    plt.close()

    print(f"  Charts saved to: {charts_dir}/")
