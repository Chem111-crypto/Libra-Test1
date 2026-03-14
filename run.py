from pathlib import Path

from src.generate_sample_data import generate_sample_data
from src.read_data import load_all_sheets, summarize_by_product, summarize_by_quarter, summarize_by_region
from src.build_report import build_report


def main():
    Path("data").mkdir(exist_ok=True)
    Path("output").mkdir(exist_ok=True)

    print("Step 1/3: Generating sample data...")
    file_paths = generate_sample_data("data")

    print("\nStep 2/3: Reading and processing data...")
    master_df = load_all_sheets(file_paths)
    print(f"  Loaded {len(master_df):,} total records")

    region_summary = summarize_by_region(master_df)
    product_summary = summarize_by_product(master_df)
    quarter_summary = summarize_by_quarter(master_df)
    print("  Aggregated by region, product, and quarter")

    print("\nStep 3/3: Building formatted report...")
    output_path = build_report(region_summary, product_summary, quarter_summary, "output/sales_report.xlsx")
    print(f"  Created: {output_path}")

    print("\nDone! Open output/sales_report.xlsx to view the report.")


if __name__ == "__main__":
    main()
