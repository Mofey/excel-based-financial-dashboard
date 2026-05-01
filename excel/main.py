# main.py
import sys
sys.dont_write_bytecode = True

import os
from openpyxl import Workbook
from data_generator import generate_data
from dashboard import setup_dashboard
from charts import create_line_chart, create_bar_chart, create_pie_chart
from formatting import apply_conditional_formatting



def main():
    # Create workbook and define departments/dates
    wb = Workbook()
    departments = ["Sales", "Marketing", "HR", "IT"]
    dates = [f"{year}-{str(month).zfill(2)}" for year in range(2022, 2024) for month in range(1, 13)]
    
    # Generate data in the Actuals, Budget, and Dashboard sheets
    ws_actuals, ws_budget, ws_dashboard = generate_data(wb, departments, dates)
    
    # Setup the Dashboard sheet (tables, aggregated values, etc.)
    # Returns:
    #   - start_table_row and current_row for the revenue summary table (for the line chart)
    #   - variance_end_row for the variance analysis (for the bar chart)
    #   - pie_end_row for the revenue distribution table (for the pie chart)
    start_table_row, current_row, variance_end_row, pie_end_row = setup_dashboard(ws_dashboard, departments, dates, ws_actuals)
    
    # Create charts on the Dashboard sheet
    create_line_chart(ws_dashboard, start_table_row, current_row, departments)
    create_bar_chart(ws_dashboard, departments, variance_end_row)
    create_pie_chart(ws_dashboard, 6, pie_end_row)
    
    # Apply conditional formatting on the "Variance" column (column 7) in the Actuals sheet
    apply_conditional_formatting(ws_actuals, 7)
    
    # Remove an existing file if it exists (to avoid leaving a cached file) then save the workbook
    file_name = "Financial_Dashboard.xlsx"
    if os.path.exists(file_name):
        os.remove(file_name)
    wb.save(file_name)
    print(f"Excel file '{file_name}' has been created successfully!")

if __name__ == '__main__':
    main()
