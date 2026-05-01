# data_generator.py
from openpyxl.styles import PatternFill, Font
from random import randint

def generate_data(wb, departments, dates):
    """
    Creates the Actuals and Budget sheets in the given workbook,
    adds headers with formatting, and generates dummy financial data.
    Returns the three sheets: actuals, budget, and dashboard.
    """
    # Create worksheets
    ws_actuals = wb.active
    ws_actuals.title = "Actuals Data"
    ws_budget = wb.create_sheet(title="Budget Forecast")
    ws_dashboard = wb.create_sheet(title="Dashboard")
    
    # Define headers for Actuals and Budget Forecast sheets
    headers = ["Date", "Department", "Revenue", "Expenses", "Net Profit", 
               "Budget", "Variance", "MoM Growth (%)", "YoY Growth (%)"]
    for ws in [ws_actuals, ws_budget]:
        ws.append(headers)
    
    # Apply header formatting (blue fill and white bold font)
    header_fill = PatternFill(start_color="4F81BD", end_color="4F81BD", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF")
    for col_num, _ in enumerate(headers, start=1):
        for ws in [ws_actuals, ws_budget]:
            cell = ws.cell(row=1, column=col_num)
            cell.font = header_font
            cell.fill = header_fill

    # Generate dummy data for each date and department
    for date in dates:
        for dept in departments:
            # Adjust revenue based on department
            if dept == "Sales":
                revenue = randint(15000, 30000)
            elif dept == "Marketing":
                revenue = randint(10000, 20000)
            elif dept == "HR":
                revenue = randint(3000, 8000)
            elif dept == "IT":
                revenue = randint(5000, 15000)
            
            # Set lower bound for expenses based on department
            lower_exp = 1000 if dept == "HR" else 3000
            if revenue - 1000 < lower_exp:
                expenses = revenue - 1000
            else:
                expenses = randint(lower_exp, revenue - 1000)
                
            net_profit = revenue - expenses
            budget = revenue * (randint(90, 110) / 100)
            variance = revenue - budget
            
            ws_actuals.append([date, dept, revenue, expenses, net_profit, budget, variance, None, None])
            ws_budget.append([date, dept, None, None, None, budget, None, None, None])
    
    # Add formulas for MoM & YoY Growth in Actuals Data
    for row in range(2, ws_actuals.max_row + 1):
        revenue_cell = f"C{row}"
        prev_month_cell = f"C{row-1}" if row > 2 else "0"
        prev_year_cell = f"C{row-12}" if row > 12 else "0"
        ws_actuals.cell(row=row, column=8, value=f"=IF({prev_month_cell}<>0, ({revenue_cell}-{prev_month_cell})/{prev_month_cell}*100, 0)")
        ws_actuals.cell(row=row, column=9, value=f"=IF({prev_year_cell}<>0, ({revenue_cell}-{prev_year_cell})/{prev_year_cell}*100, 0)")
    
    return ws_actuals, ws_budget, ws_dashboard
