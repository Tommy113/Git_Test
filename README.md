# Job Profit Analysis Tool

Automated tool to analyze job profitability and produce a clean Excel workbook you can sell as a business utility.

## What it does

- Reads job data from CSV or JSON.
- Calculates per-job:
  - Labour cost
  - Total cost
  - Profit
  - Margin %
  - Effective hourly rate
- Exports a clean Excel workbook with:
  - `Job Analysis` sheet (detailed line-level results)
  - `Dashboard` sheet (summary metrics)
- Uses code-based calculations and formatting (not fragile spreadsheet formulas/dependencies).

## Input schema

Required columns:

- `job_id`
- `job_name`
- `hours`
- `hourly_rate`
- `material_cost`
- `other_cost`
- `price_charged`

## Quick start

```bash
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
python job_profit_tool.py sample_jobs.csv --output job_profit_analysis.xlsx
```

For JSON input:

```bash
python job_profit_tool.py jobs.json --input-type json --output job_profit_analysis.xlsx
```

JSON can be either:
- a list of job objects, or
- an object containing `jobs` as a list.

## Automation ideas

- Schedule runs daily/weekly with cron (Linux/macOS) or Task Scheduler (Windows).
- Add a small web form or no-code front end that drops files into a watched folder.
- Hook this script into Zapier/Make to trigger on new uploads and email finished reports.
- Package it with PyInstaller to distribute as a desktop executable.
