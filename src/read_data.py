import re
import pandas as pd


def load_all_sheets(file_paths: list) -> pd.DataFrame:
    frames = []
    for file_path in file_paths:
        year_match = re.search(r"(\d{4})", file_path)
        year = int(year_match.group(1)) if year_match else 0

        xl = pd.ExcelFile(file_path, engine="openpyxl")
        for sheet_name in xl.sheet_names:
            df = xl.parse(sheet_name)
            df["Year"] = year
            df["Quarter"] = sheet_name
            df["SourceFile"] = file_path
            frames.append(df)

    master = pd.concat(frames, ignore_index=True)

    # Clean up
    master = master.dropna(subset=["Revenue"])
    master = master[master["Revenue"] > 0]
    master["Date"] = pd.to_datetime(master["Date"])

    return master


def summarize_by_region(df: pd.DataFrame) -> pd.DataFrame:
    grouped = (
        df.groupby(["Year", "Quarter", "Region"])
        .agg(
            Revenue=("Revenue", "sum"),
            Profit=("Profit", "sum"),
            Units_Sold=("Units Sold", "sum"),
        )
        .reset_index()
    )
    grouped["Profit_Margin"] = grouped["Profit"] / grouped["Revenue"]
    return grouped


def summarize_by_product(df: pd.DataFrame) -> pd.DataFrame:
    grouped = (
        df.groupby(["Year", "Product"])
        .agg(
            Revenue=("Revenue", "sum"),
            Profit=("Profit", "sum"),
            Units_Sold=("Units Sold", "sum"),
        )
        .reset_index()
    )

    # Compute YoY growth
    pivot = grouped.pivot_table(index="Product", columns="Year", values="Revenue")
    if 2023 in pivot.columns and 2024 in pivot.columns:
        pivot["YoY_Growth"] = (pivot[2024] - pivot[2023]) / pivot[2023]
    else:
        pivot["YoY_Growth"] = None

    growth = pivot[["YoY_Growth"]].reset_index()
    grouped = grouped.merge(growth, on="Product", how="left")
    return grouped


def summarize_by_quarter(df: pd.DataFrame) -> pd.DataFrame:
    grouped = (
        df.groupby(["Year", "Quarter"])
        .agg(
            Revenue=("Revenue", "sum"),
            Profit=("Profit", "sum"),
            Units_Sold=("Units Sold", "sum"),
        )
        .reset_index()
    )
    quarter_order = {"Q1": 1, "Q2": 2, "Q3": 3, "Q4": 4}
    grouped["QOrder"] = grouped["Quarter"].map(quarter_order)
    grouped = grouped.sort_values(["Year", "QOrder"]).drop(columns="QOrder")
    return grouped
