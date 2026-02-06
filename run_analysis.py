#!/usr/bin/env python3
"""
2026 Russia Budget Analysis — Main Runner
==========================================

Usage:
    python run_analysis.py              # Run with sample data
    python run_analysis.py --data-dir /path/to/your/excels  # Run with real data

To use with your real budget files:
    1. Place your Excel files in the data/ folder (or specify --data-dir)
    2. Ensure files are named:
       - *Budget*.xlsx (budget plan with 'Annual Summary' and 'Monthly Detail' sheets)
       - *Actuals*.xlsx (actuals with 'Raw Data' sheet containing columns:
         Department, Category, Line Item, Month, Month_Num,
         Budget_RUB_K, Actual_RUB_K, Variance_RUB_K, Variance_Pct)
    3. Run this script

Outputs are saved to the output/ directory:
    - Executive_Summary_2026_Russia_H1.md  (markdown report)
    - 2026_Russia_Dashboard.xlsx           (Excel dashboard with charts)
    - charts/*.png                         (PNG visualizations)
"""

import sys
import argparse
from pathlib import Path

# Add src to path
sys.path.insert(0, str(Path(__file__).parent / "src"))

from generate_sample_data import main as generate_data
from analyze_budget import run_analysis
from generate_report import generate_markdown_report, generate_excel_dashboard, generate_charts


def main():
    parser = argparse.ArgumentParser(description="2026 Russia Budget Analysis")
    parser.add_argument(
        "--data-dir", type=Path, default=Path(__file__).parent / "data",
        help="Directory containing budget Excel files",
    )
    parser.add_argument(
        "--output-dir", type=Path, default=Path(__file__).parent / "output",
        help="Directory for output files",
    )
    parser.add_argument(
        "--skip-sample", action="store_true",
        help="Skip sample data generation (use existing files in data-dir)",
    )
    args = parser.parse_args()

    args.output_dir.mkdir(exist_ok=True)

    # Step 1: Generate sample data if needed
    if not args.skip_sample:
        print("=" * 60)
        print("STEP 1: Generating sample budget data")
        print("=" * 60)
        generate_data()
    else:
        print("Skipping sample data generation (--skip-sample)")

    # Step 2: Run analysis
    print("\n" + "=" * 60)
    print("STEP 2: Running budget analysis")
    print("=" * 60)
    results = run_analysis(args.data_dir)

    # Step 3: Generate outputs
    print("\n" + "=" * 60)
    print("STEP 3: Generating reports & dashboard")
    print("=" * 60)
    generate_markdown_report(results, args.output_dir)
    generate_excel_dashboard(results, args.output_dir)
    generate_charts(results, args.output_dir)

    # Step 4: Print summary to console
    print("\n" + "=" * 60)
    print("ANALYSIS COMPLETE")
    print("=" * 60)
    print(f"\n📊 H1 2026 Russia Budget Summary:")
    print(f"   Budget:    ₽{results.total_budget_h1:>12,}K")
    print(f"   Actual:    ₽{results.total_actual_h1:>12,}K")
    print(f"   Variance:  ₽{results.total_variance:>12,}K ({results.total_variance_pct:+.1f}%)")
    print(f"   Annual:    ₽{results.annual_budget:>12,}K (budget)")
    print(f"   Projected: ₽{results.projected_annual:>12,}K (at current burn)")

    print(f"\n🔍 Key Insights ({len(results.insights)}):")
    for insight in results.insights:
        print(f"   • {insight}")

    print(f"\n🔴 Risks ({len(results.risks)}):")
    for risk in results.risks[:5]:
        print(f"   • {risk}")

    print(f"\n🟢 Opportunities ({len(results.opportunities)}):")
    for opp in results.opportunities[:3]:
        print(f"   • {opp}")

    print(f"\n📋 Recommendations ({len(results.recommendations)}):")
    for i, rec in enumerate(results.recommendations, 1):
        print(f"   {i}. {rec}")

    print(f"\n📁 Output files:")
    for f in sorted(args.output_dir.rglob("*")):
        if f.is_file():
            print(f"   {f}")

    return results


if __name__ == "__main__":
    main()
