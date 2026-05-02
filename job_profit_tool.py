#!/usr/bin/env python3
"""Job profit analysis tool.

Reads job line-item data, calculates profitability metrics, and exports an Excel
workbook with a detailed data sheet and a dashboard summary.
"""

from __future__ import annotations

import argparse
import json
from pathlib import Path
from typing import Literal

import pandas as pd

InputType = Literal["csv", "json"]


REQUIRED_COLUMNS = {
    "job_id",
    "job_name",
    "hours",
    "hourly_rate",
    "material_cost",
    "other_cost",
    "price_charged",
}


def read_input(path: Path, input_type: InputType) -> pd.DataFrame:
    if input_type == "csv":
        df = pd.read_csv(path)
    else:
        with path.open("r", encoding="utf-8") as f:
            payload = json.load(f)
        if isinstance(payload, dict) and "jobs" in payload:
            payload = payload["jobs"]
        df = pd.DataFrame(payload)

    missing = REQUIRED_COLUMNS - set(df.columns)
    if missing:
        missing_text = ", ".join(sorted(missing))
        raise ValueError(f"Missing required columns: {missing_text}")

    return df


def calculate_metrics(df: pd.DataFrame) -> pd.DataFrame:
    out = df.copy()
    out["labour_cost"] = out["hours"] * out["hourly_rate"]
    out["total_cost"] = out["labour_cost"] + out["material_cost"] + out["other_cost"]
    out["profit"] = out["price_charged"] - out["total_cost"]
    out["margin_pct"] = (out["profit"] / out["price_charged"]).fillna(0.0)
    out["effective_hourly_rate"] = (out["profit"] / out["hours"]).replace([pd.NA], 0.0).fillna(0.0)
    return out


def build_dashboard(df: pd.DataFrame) -> pd.DataFrame:
    total_revenue = float(df["price_charged"].sum())
    total_cost = float(df["total_cost"].sum())
    total_profit = float(df["profit"].sum())
    total_hours = float(df["hours"].sum())
    overall_margin = (total_profit / total_revenue) if total_revenue else 0.0
    avg_effective_hourly = (total_profit / total_hours) if total_hours else 0.0

    summary = pd.DataFrame(
        {
            "metric": [
                "Total Jobs",
                "Total Revenue",
                "Total Cost",
                "Total Profit",
                "Overall Margin %",
                "Total Hours",
                "Average Effective Hourly Rate",
                "Most Profitable Job",
                "Least Profitable Job",
            ],
            "value": [
                int(df.shape[0]),
                total_revenue,
                total_cost,
                total_profit,
                overall_margin,
                total_hours,
                avg_effective_hourly,
                df.sort_values("profit", ascending=False).iloc[0]["job_name"],
                df.sort_values("profit", ascending=True).iloc[0]["job_name"],
            ],
        }
    )
    return summary


def export_excel(calculated_df: pd.DataFrame, dashboard_df: pd.DataFrame, output_path: Path) -> None:
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        calculated_df.to_excel(writer, sheet_name="Job Analysis", index=False)
        dashboard_df.to_excel(writer, sheet_name="Dashboard", index=False)

        workbook = writer.book
        ws_jobs = writer.sheets["Job Analysis"]
        ws_dash = writer.sheets["Dashboard"]

        currency_cols = {
            "E": "material_cost",
            "F": "other_cost",
            "G": "price_charged",
            "H": "labour_cost",
            "I": "total_cost",
            "J": "profit",
            "L": "effective_hourly_rate",
        }
        for col in currency_cols:
            for cell in ws_jobs[col][1:]:
                cell.number_format = "$#,##0.00"

        for cell in ws_jobs["K"][1:]:
            cell.number_format = "0.00%"

        # Improve readability with auto width.
        for ws in (ws_jobs, ws_dash):
            for column_cells in ws.columns:
                max_len = max(len(str(c.value)) if c.value is not None else 0 for c in column_cells)
                ws.column_dimensions[column_cells[0].column_letter].width = max(12, min(40, max_len + 2))

        # Apply dashboard number formats by metric name (not cell position)
        for row in ws_dash.iter_rows(min_row=2, max_col=2):
            metric = row[0].value
            value_cell = row[1]
            if metric in {"Total Revenue", "Total Cost", "Total Profit", "Average Effective Hourly Rate"}:
                value_cell.number_format = "$#,##0.00"
            elif metric == "Overall Margin %":
                value_cell.number_format = "0.00%"
            elif metric in {"Total Jobs", "Total Hours"}:
                value_cell.number_format = "0.00"


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Job profit analysis workbook generator")
    parser.add_argument("input_file", type=Path, help="Path to input data file")
    parser.add_argument(
        "--input-type",
        choices=["csv", "json"],
        default="csv",
        help="Input format (default: csv)",
    )
    parser.add_argument(
        "--output",
        type=Path,
        default=Path("job_profit_analysis.xlsx"),
        help="Output Excel file path",
    )
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    source_df = read_input(args.input_file, args.input_type)
    calculated = calculate_metrics(source_df)
    dashboard = build_dashboard(calculated)
    export_excel(calculated, dashboard, args.output)
    print(f"Workbook created: {args.output}")


if __name__ == "__main__":
    main()
