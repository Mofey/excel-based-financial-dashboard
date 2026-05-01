# Excel-Based Financial Dashboard

A Python project that generates a financial dashboard workbook in Excel using **openpyxl**. The script creates sample financial data, builds a dashboard sheet, adds charts, and applies conditional formatting to help visualize revenue, variance, and performance trends.

## Overview

Running the project produces a workbook named `Financial_Dashboard.xlsx` with three sheets:

- **Actuals Data** — generated sample financial records
- **Budget Forecast** — budget-only values for comparison
- **Dashboard** — summary tables and charts

The project is organized into small modules so the data generation, dashboard setup, chart creation, and formatting logic are separated clearly.

## Features

- Generates dummy financial data for four departments: **Sales, Marketing, HR, and IT**
- Covers monthly data from **January 2022 to December 2023**
- Builds an Excel dashboard with:
  - **Revenue trend line chart**
  - **Average variance bar chart**
  - **Revenue distribution pie chart**
- Adds **conditional formatting** to the Variance column
- Applies basic header styling and dashboard formatting
- Saves the final workbook as `Financial_Dashboard.xlsx`

## Project Structure

```text
excel/
├── main.py
├── data_generator.py
├── dashboard.py
├── charts.py
├── formatting.py
└── Financial_Dashboard.xlsx
```

## How It Works

### `main.py`
The entry point for the project. It:

1. Creates a new workbook
2. Defines the departments and monthly date range
3. Generates the sample data
4. Builds the dashboard layout
5. Adds charts
6. Applies conditional formatting
7. Saves the final Excel file

### `data_generator.py`
Creates the **Actuals Data** and **Budget Forecast** sheets, adds headers, and fills them with generated sample financial values. It also adds formulas for:

- **MoM Growth (%)**
- **YoY Growth (%)**

### `dashboard.py`
Prepares the dashboard sheet by:

- Adding the dashboard title
- Creating a revenue summary table
- Aggregating average variance by department
- Aggregating total revenue by department for the pie chart

### `charts.py`
Creates and inserts the dashboard charts:

- Line chart for revenue trends
- Bar chart for average variance by department
- Pie chart for revenue distribution

### `formatting.py`
Applies simple conditional formatting to highlight positive and negative variance values.

## Requirements

- Python 3.x
- `openpyxl`

Install the dependency with:

```bash
pip install openpyxl
```

## Usage

From the `excel/` folder, run:

```bash
python main.py
```

After the script finishes, the file `Financial_Dashboard.xlsx` will be created in the project directory.

## Output Sheets

### Actuals Data
Contains generated financial data with columns such as:

- Date
- Department
- Revenue
- Expenses
- Net Profit
- Budget
- Variance
- MoM Growth (%)
- YoY Growth (%)

### Budget Forecast
Contains the budget values used for comparison against actual performance.

### Dashboard
Contains the dashboard title, summary tables, charts, and variance legend.

## Notes

- The generated data is randomized each time the script runs.
- If `Financial_Dashboard.xlsx` already exists, the script removes the old file before creating a new one.
- The workbook is designed as a template/demo dashboard and can be extended with real business data.

## Possible Improvements

- Load data from a real CSV, database, or API instead of generating random values
- Add more KPIs such as gross margin, operating profit, or cash flow
- Improve chart styling and layout
- Add filters or slicers for more interactive analysis

## License

No license file was present in the repository at the time of review.
