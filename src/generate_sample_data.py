import os
import numpy as np
import pandas as pd
from faker import Faker
from pathlib import Path

REGIONS = ["North", "South", "East", "West"]
PRODUCTS = [
    "Widget Pro",
    "Gadget Elite",
    "DataSync",
    "CloudKit",
    "PowerPack",
    "SmartLink",
]
QUARTER_DATE_RANGES = {
    "Q1": ("01-01", "03-31"),
    "Q2": ("04-01", "06-30"),
    "Q3": ("07-01", "09-30"),
    "Q4": ("10-01", "12-31"),
}


def _make_quarter_df(year: int, quarter: str, rng: np.random.Generator, fake: Faker) -> pd.DataFrame:
    start, end = QUARTER_DATE_RANGES[quarter]
    date_start = pd.Timestamp(f"{year}-{start}")
    date_end = pd.Timestamp(f"{year}-{end}")
    n = 200

    dates = pd.to_datetime(
        rng.integers(date_start.value, date_end.value, size=n)
    ).normalize()

    regions = rng.choice(REGIONS, size=n)
    products = rng.choice(PRODUCTS, size=n)
    salespersons = [fake.name() for _ in range(n)]
    units = rng.integers(1, 101, size=n)
    unit_prices = np.round(rng.uniform(10.0, 500.0, size=n), 2)
    revenue = np.round(units * unit_prices, 2)
    cost_ratio = rng.uniform(0.45, 0.65, size=n)
    cost = np.round(revenue * cost_ratio, 2)
    profit = np.round(revenue - cost, 2)

    return pd.DataFrame(
        {
            "Date": dates,
            "Region": regions,
            "Salesperson": salespersons,
            "Product": products,
            "Units Sold": units,
            "Unit Price": unit_prices,
            "Revenue": revenue,
            "Cost": cost,
            "Profit": profit,
        }
    )


def generate_sample_data(output_dir: str = "data") -> list:
    Path(output_dir).mkdir(parents=True, exist_ok=True)
    fake = Faker()
    Faker.seed(42)

    file_paths = []
    for year in [2023, 2024]:
        rng = np.random.default_rng(seed=42 + year)
        file_path = os.path.join(output_dir, f"sales_{year}.xlsx")
        with pd.ExcelWriter(file_path, engine="openpyxl") as writer:
            for quarter in ["Q1", "Q2", "Q3", "Q4"]:
                df = _make_quarter_df(year, quarter, rng, fake)
                df.to_excel(writer, sheet_name=quarter, index=False)
        file_paths.append(file_path)
        print(f"  Created: {file_path} (4 sheets, {4 * 200} rows)")

    return file_paths
