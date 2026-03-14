from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.utils import get_column_letter

from src.styles import (
    ACCENT_FILL,
    CENTER_ALIGN,
    GREEN_FILL,
    HEADER_FILL,
    HEADER_FONT,
    KPI_FILL,
    KPI_FONT,
    KPI_LABEL_FONT,
    LEFT_ALIGN,
    NUMBER_FORMAT,
    PERCENT_FORMAT,
    RED_FILL,
    THIN_BORDER,
    TITLE_FONT,
    TOTAL_FILL,
    TOTAL_FONT,
    WRAP_ALIGN,
    INT_FORMAT,
)


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def _write_headers(ws, headers: list, row: int = 1, start_col: int = 1):
    for i, h in enumerate(headers):
        cell = ws.cell(row=row, column=start_col + i, value=h)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.border = THIN_BORDER
        cell.alignment = CENTER_ALIGN


def _write_data_rows(ws, rows, start_row: int, num_cols: int, number_cols: set = None, int_cols: set = None):
    number_cols = number_cols or set()
    int_cols = int_cols or set()
    for r_idx, row_data in enumerate(rows):
        fill = ACCENT_FILL if r_idx % 2 == 0 else None
        for c_idx, value in enumerate(row_data):
            col = c_idx + 1
            cell = ws.cell(row=start_row + r_idx, column=col, value=value)
            cell.border = THIN_BORDER
            cell.alignment = CENTER_ALIGN
            if fill:
                cell.fill = fill
            if col in number_cols:
                cell.number_format = NUMBER_FORMAT
            if col in int_cols:
                cell.number_format = INT_FORMAT


def _write_totals_row(ws, label: str, row_data: list, row: int, number_cols: set = None, int_cols: set = None):
    number_cols = number_cols or set()
    int_cols = int_cols or set()
    ws.cell(row=row, column=1, value=label).font = TOTAL_FONT
    ws.cell(row=row, column=1).fill = TOTAL_FILL
    ws.cell(row=row, column=1).border = THIN_BORDER
    ws.cell(row=row, column=1).alignment = CENTER_ALIGN
    for c_idx, value in enumerate(row_data):
        col = c_idx + 2
        cell = ws.cell(row=row, column=col, value=value)
        cell.font = TOTAL_FONT
        cell.fill = TOTAL_FILL
        cell.border = THIN_BORDER
        cell.alignment = CENTER_ALIGN
        if col in number_cols:
            cell.number_format = NUMBER_FORMAT
        if col in int_cols:
            cell.number_format = INT_FORMAT


def _auto_fit_columns(ws, min_width: int = 10, max_width: int = 40):
    for col in ws.columns:
        max_len = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            if cell.value is not None:
                max_len = max(max_len, len(str(cell.value)))
        ws.column_dimensions[col_letter].width = min(max(max_len + 4, min_width), max_width)


# ---------------------------------------------------------------------------
# Sheet builders
# ---------------------------------------------------------------------------

def _build_quarterly_trends(wb: Workbook, summary_by_quarter: pd.DataFrame):
    ws = wb.create_sheet("Quarterly Trends")
    ws.sheet_view.showGridLines = False

    headers = ["Year", "Q1 Revenue", "Q2 Revenue", "Q3 Revenue", "Q4 Revenue", "Full Year Total"]
    _write_headers(ws, headers)

    pivot = summary_by_quarter.pivot_table(index="Year", columns="Quarter", values="Revenue", aggfunc="sum")
    for q in ["Q1", "Q2", "Q3", "Q4"]:
        if q not in pivot.columns:
            pivot[q] = 0

    rows = []
    for r_idx, (year, row) in enumerate(pivot.iterrows()):
        q1, q2, q3, q4 = row.get("Q1", 0), row.get("Q2", 0), row.get("Q3", 0), row.get("Q4", 0)
        total = q1 + q2 + q3 + q4
        rows.append([year, q1, q2, q3, q4, total])

    _write_data_rows(ws, rows, start_row=2, num_cols=6, number_cols={2, 3, 4, 5, 6})

    total_row = len(rows) + 2
    totals = [sum(r[i] for r in rows) for i in range(1, 6)]
    totals.append(sum(totals))
    _write_totals_row(ws, "Grand Total", totals, total_row, number_cols={2, 3, 4, 5, 6})

    _auto_fit_columns(ws)
    return ws


def _add_quarterly_chart(ws_summary: Workbook, ws_trends, wb: Workbook, data_rows: int):
    chart = BarChart()
    chart.type = "col"
    chart.grouping = "clustered"
    chart.title = "Quarterly Revenue: 2023 vs 2024"
    chart.y_axis.title = "Revenue ($)"
    chart.x_axis.title = "Quarter"
    chart.style = 10
    chart.width = 20
    chart.height = 12

    # Data is in columns 2-5 (Q1-Q4), rows 2 to data_rows+1
    data_ref = Reference(ws_trends, min_col=2, max_col=5, min_row=1, max_row=1 + data_rows)
    chart.add_data(data_ref, titles_from_data=True)

    # Categories: Q1, Q2, Q3, Q4 from the header row
    cats = Reference(ws_trends, min_col=2, max_col=5, min_row=1)
    chart.set_categories(cats)

    ws_summary.add_chart(chart, "A10")


def _build_executive_summary(wb: Workbook, summary_by_quarter: pd.DataFrame, ws_trends):
    ws = wb.create_sheet("Executive Summary", 0)
    ws.sheet_view.showGridLines = False

    # Title
    ws.merge_cells("A1:J2")
    title_cell = ws["A1"]
    title_cell.value = "Sales Performance Report  |  2023 vs 2024"
    title_cell.font = TITLE_FONT
    title_cell.fill = HEADER_FILL
    title_cell.alignment = CENTER_ALIGN
    ws.row_dimensions[1].height = 30
    ws.row_dimensions[2].height = 20

    # KPI boxes (row 4-6)
    year_2024 = summary_by_quarter[summary_by_quarter["Year"] == 2024]
    year_2023 = summary_by_quarter[summary_by_quarter["Year"] == 2023]
    total_rev_2024 = year_2024["Revenue"].sum()
    total_rev_2023 = year_2023["Revenue"].sum()
    total_profit_2024 = year_2024["Profit"].sum()
    yoy_growth = (total_rev_2024 - total_rev_2023) / total_rev_2023 if total_rev_2023 else 0

    kpis = [
        ("Total Revenue 2024", f"${total_rev_2024:,.0f}", "A"),
        ("Total Profit 2024", f"${total_profit_2024:,.0f}", "C"),
        ("YoY Revenue Growth", f"{yoy_growth:.1%}", "E"),
        ("Data Coverage", "2023 - 2024", "G"),
    ]

    for label, value, col_start in kpis:
        end_col = chr(ord(col_start) + 1)
        ws.merge_cells(f"{col_start}4:{end_col}4")
        label_cell = ws[f"{col_start}4"]
        label_cell.value = label
        label_cell.font = KPI_LABEL_FONT
        label_cell.fill = KPI_FILL
        label_cell.alignment = WRAP_ALIGN

        ws.merge_cells(f"{col_start}5:{end_col}6")
        val_cell = ws[f"{col_start}5"]
        val_cell.value = value
        val_cell.font = KPI_FONT
        val_cell.fill = KPI_FILL
        val_cell.alignment = CENTER_ALIGN

        for r in [4, 5, 6]:
            for c in [col_start, end_col]:
                ws[f"{c}{r}"].border = THIN_BORDER

    ws.row_dimensions[4].height = 20
    ws.row_dimensions[5].height = 30
    ws.row_dimensions[6].height = 20

    # Chart
    data_rows = len(summary_by_quarter["Year"].unique())
    _add_quarterly_chart(ws, ws_trends, wb, data_rows)

    for col in ["A", "B", "C", "D", "E", "F", "G", "H"]:
        ws.column_dimensions[col].width = 14


def _build_regional_breakdown(wb: Workbook, summary_by_region: pd.DataFrame):
    ws = wb.create_sheet("Regional Breakdown")
    ws.sheet_view.showGridLines = False

    current_row = 1
    for year in sorted(summary_by_region["Year"].unique()):
        # Year label
        ws.merge_cells(f"A{current_row}:G{current_row}")
        year_cell = ws[f"A{current_row}"]
        year_cell.value = f"Year {year}"
        year_cell.font = HEADER_FONT
        year_cell.fill = HEADER_FILL
        year_cell.alignment = CENTER_ALIGN
        current_row += 1

        headers = ["Region", "Q1 Revenue", "Q2 Revenue", "Q3 Revenue", "Q4 Revenue", "Annual Total", "Profit Margin"]
        _write_headers(ws, headers, row=current_row)
        current_row += 1

        year_df = summary_by_region[summary_by_region["Year"] == year]
        pivot = year_df.pivot_table(index="Region", columns="Quarter", values="Revenue", aggfunc="sum", fill_value=0)
        profit_pivot = year_df.pivot_table(index="Region", columns="Quarter", values="Profit", aggfunc="sum", fill_value=0)

        rows = []
        for region in sorted(pivot.index):
            q1 = pivot.loc[region].get("Q1", 0)
            q2 = pivot.loc[region].get("Q2", 0)
            q3 = pivot.loc[region].get("Q3", 0)
            q4 = pivot.loc[region].get("Q4", 0)
            annual = q1 + q2 + q3 + q4
            p1 = profit_pivot.loc[region].get("Q1", 0)
            p2 = profit_pivot.loc[region].get("Q2", 0)
            p3 = profit_pivot.loc[region].get("Q3", 0)
            p4 = profit_pivot.loc[region].get("Q4", 0)
            annual_profit = p1 + p2 + p3 + p4
            margin = annual_profit / annual if annual else 0
            rows.append([region, q1, q2, q3, q4, annual, margin])

        _write_data_rows(ws, rows, current_row, num_cols=7, number_cols={2, 3, 4, 5, 6})

        # Format margin column
        for r_idx in range(len(rows)):
            cell = ws.cell(row=current_row + r_idx, column=7)
            cell.number_format = PERCENT_FORMAT

        current_row += len(rows)

        # Totals
        tot_q1 = sum(r[1] for r in rows)
        tot_q2 = sum(r[2] for r in rows)
        tot_q3 = sum(r[3] for r in rows)
        tot_q4 = sum(r[4] for r in rows)
        tot_ann = tot_q1 + tot_q2 + tot_q3 + tot_q4
        tot_margin = sum(r[6] * r[5] for r in rows) / tot_ann if tot_ann else 0
        _write_totals_row(ws, "Total", [tot_q1, tot_q2, tot_q3, tot_q4, tot_ann, tot_margin], current_row, number_cols={2, 3, 4, 5, 6})
        ws.cell(row=current_row, column=7).number_format = PERCENT_FORMAT
        current_row += 2  # blank row between years

    _auto_fit_columns(ws)


def _build_product_analysis(wb: Workbook, summary_by_product: pd.DataFrame):
    ws = wb.create_sheet("Product Analysis")
    ws.sheet_view.showGridLines = False

    headers = ["Product", "2023 Revenue", "2024 Revenue", "2023 Profit", "2024 Profit", "YoY Revenue Growth"]
    _write_headers(ws, headers)

    products = sorted(summary_by_product["Product"].unique())
    rows = []
    for product in products:
        prod_df = summary_by_product[summary_by_product["Product"] == product]
        rev_2023 = prod_df[prod_df["Year"] == 2023]["Revenue"].sum()
        rev_2024 = prod_df[prod_df["Year"] == 2024]["Revenue"].sum()
        prof_2023 = prod_df[prod_df["Year"] == 2023]["Profit"].sum()
        prof_2024 = prod_df[prod_df["Year"] == 2024]["Profit"].sum()
        growth = prod_df["YoY_Growth"].iloc[0] if not prod_df["YoY_Growth"].isna().all() else 0
        rows.append([product, rev_2023, rev_2024, prof_2023, prof_2024, growth])

    _write_data_rows(ws, rows, start_row=2, num_cols=6, number_cols={2, 3, 4, 5})

    for r_idx, row_data in enumerate(rows):
        growth = row_data[5]
        growth_cell = ws.cell(row=2 + r_idx, column=6)
        growth_cell.number_format = PERCENT_FORMAT
        growth_cell.fill = GREEN_FILL if growth >= 0 else RED_FILL

    # Totals
    total_row = 2 + len(rows)
    tot = [
        sum(r[1] for r in rows),
        sum(r[2] for r in rows),
        sum(r[3] for r in rows),
        sum(r[4] for r in rows),
    ]
    _write_totals_row(ws, "Total", tot + [""], total_row, number_cols={2, 3, 4, 5})

    _auto_fit_columns(ws)


# ---------------------------------------------------------------------------
# Public entry point
# ---------------------------------------------------------------------------

def build_report(
    summary_by_region: pd.DataFrame,
    summary_by_product: pd.DataFrame,
    summary_by_quarter: pd.DataFrame,
    output_path: str = "output/sales_report.xlsx",
) -> str:
    Path(output_path).parent.mkdir(parents=True, exist_ok=True)

    wb = Workbook()
    # Remove default sheet
    wb.remove(wb.active)

    # Build Quarterly Trends first (chart references it)
    ws_trends = _build_quarterly_trends(wb, summary_by_quarter)

    # Build remaining sheets
    _build_executive_summary(wb, summary_by_quarter, ws_trends)
    _build_regional_breakdown(wb, summary_by_region)
    _build_product_analysis(wb, summary_by_product)

    wb.save(output_path)
    return output_path
