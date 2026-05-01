# dashboard.py
from openpyxl.styles import Font

def setup_dashboard(ws_dashboard, departments, dates, ws_actuals):
    """
    Sets up the dashboard worksheet:
      - Adds the dashboard title.
      - Creates a revenue summary table.
      - Aggregates variance analysis data.
      - Prepares revenue distribution data.
    Returns parameters needed by the chart functions.
    """
    # Dashboard Title
    ws_dashboard["A1"] = "Financial Dashboard"
    ws_dashboard["A1"].font = Font(bold=True, size=16)
    
    # ---------------- Revenue Summary Table ----------------
    start_table_row = 20  # Starting row for revenue summary table
    ws_dashboard.cell(row=start_table_row, column=1, value="Date").font = Font(bold=True)
    for i, dept in enumerate(departments, start=2):
        ws_dashboard.cell(row=start_table_row, column=i, value=dept).font = Font(bold=True)
    
    # Build a revenue summary dictionary from the Actuals data
    revenue_summary = {date: {dept: None for dept in departments} for date in dates}
    for row in range(2, ws_actuals.max_row + 1):
        date_val = ws_actuals.cell(row=row, column=1).value
        dept_val = ws_actuals.cell(row=row, column=2).value
        revenue_val = ws_actuals.cell(row=row, column=3).value
        if date_val in revenue_summary:
            revenue_summary[date_val][dept_val] = revenue_val
    
    # Write the revenue summary table to the dashboard
    current_row = start_table_row + 1
    for date in dates:
        ws_dashboard.cell(row=current_row, column=1, value=date)
        for j, dept in enumerate(departments, start=2):
            ws_dashboard.cell(row=current_row, column=j, value=revenue_summary[date][dept])
        current_row += 1

    # ---------------- Variance Analysis Summary ----------------
    ws_dashboard["Q10"] = "Department"
    ws_dashboard["R10"] = "Avg Variance"
    ws_dashboard["Q10"].font = Font(bold=True)
    ws_dashboard["R10"].font = Font(bold=True)
    
    agg_variance = {dept: [] for dept in departments}
    for row in range(2, ws_actuals.max_row + 1):
        dept = ws_actuals.cell(row=row, column=2).value
        variance = ws_actuals.cell(row=row, column=7).value
        if dept in agg_variance and isinstance(variance, (int, float)):
            agg_variance[dept].append(variance)
    
    def clamp(value, min_value, max_value):
        return max(min_value, min(value, max_value))
    
    row_index = 11
    for dept in departments:
        values = agg_variance[dept]
        avg_variance = sum(values) / len(values) if values else 0
        avg_variance = clamp(avg_variance, 0, 100)  # Clamp between 0 and 100
        ws_dashboard.cell(row=row_index, column=17, value=dept)
        ws_dashboard.cell(row=row_index, column=18, value=avg_variance)
        row_index += 1

    # ---------------- Revenue Distribution Table ----------------
    ws_dashboard["J5"] = "Department"
    ws_dashboard["K5"] = "Total Revenue"
    ws_dashboard["J5"].font = Font(bold=True)
    ws_dashboard["K5"].font = Font(bold=True)
    
    agg_revenue = {dept: 0 for dept in departments}
    for row in range(2, ws_actuals.max_row + 1):
        dept_val = ws_actuals.cell(row=row, column=2).value
        revenue_val = ws_actuals.cell(row=row, column=3).value
        if dept_val in agg_revenue and isinstance(revenue_val, (int, float)):
            agg_revenue[dept_val] += revenue_val
            
    pie_row = 6
    for dept in departments:
        ws_dashboard.cell(row=pie_row, column=10, value=dept)
        ws_dashboard.cell(row=pie_row, column=11, value=agg_revenue[dept])
        pie_row += 1

    # Return positions for chart creation:
    # - start_table_row & current_row for the revenue trend line chart
    # - row_index for the variance table (used in the bar chart)
    # - pie_row for the revenue distribution (pie chart)
    return start_table_row, current_row, row_index, pie_row
