# chart.py
from openpyxl.chart import LineChart, BarChart, PieChart, Reference
from openpyxl.chart.series import DataPoint
from openpyxl.styles import Font, PatternFill

def create_line_chart(ws_dashboard, start_table_row, current_row, departments):
    """
    Creates and adds a multi-series line chart for revenue trends by department.
    """
    line_chart = LineChart()
    line_chart.title = "Revenue Trend by Department"
    line_chart.x_axis.title = "Date"
    line_chart.y_axis.title = "Revenue ($)"
    line_chart.style = 13

    # Reference the data (assuming revenue data starts at col 2)
    data_line = Reference(ws_dashboard, min_col=2, min_row=start_table_row,
                          max_row=current_row-1, max_col=6)
    line_chart.add_data(data_line, titles_from_data=True)

    categories_line = Reference(ws_dashboard, min_col=1, min_row=start_table_row+1,
                                max_row=current_row-1)
    line_chart.set_categories(categories_line)

    # Set custom colors for each department series
    series_colors = ["1F77B4", "FF7F0E", "2CA02C", "D62728"]
    for idx, s in enumerate(line_chart.series):
        if idx < len(series_colors):
            s.graphicalProperties.line.solidFill = series_colors[idx]

    line_chart.legend.position = "r"
    ws_dashboard.add_chart(line_chart, "A4")

def create_bar_chart(ws_dashboard, departments, variance_end_row):
    """
    Creates and adds a bar chart for the average variance by department,
    with custom color ranges and a legend.
    """
    bar_chart = BarChart()
    bar_chart.title = "Average Variance by Department"
    bar_chart.x_axis.title = "Department"
    bar_chart.y_axis.title = "Variance ($)"
    bar_chart.style = 10

    data_bar = Reference(ws_dashboard, min_col=18, min_row=10, max_row=variance_end_row-1)
    cats_bar = Reference(ws_dashboard, min_col=17, min_row=11, max_row=variance_end_row-1)
    bar_chart.add_data(data_bar, titles_from_data=True)
    bar_chart.set_categories(cats_bar)

    # Define color ranges for data points
    color_ranges = {
        "High (>70)": ("00FF00", 70),     # Green
        "Medium (40-70)": ("FFFF00", 40),  # Yellow
        "Low (<0)": ("FF0000", 0)          # Red
    }

    # Apply color to each data point in the bar chart
    for series in bar_chart.series:
        series.graphicalProperties.solidFill = None
        for idx in range(len(departments)):
            dp = DataPoint(idx=idx)
            avg_val = ws_dashboard.cell(row=11+idx, column=18).value
            if avg_val is not None:
                try:
                    avg_val = float(avg_val)
                    for range_name, (color, threshold) in color_ranges.items():
                        if avg_val >= threshold:
                            dp.graphicalProperties.solidFill = color
                            break
                except ValueError:
                    dp.graphicalProperties.solidFill = "FFFFFF"
            series.dPt.append(dp)

    ws_dashboard.add_chart(bar_chart, "J21")

    # Add a legend for variance ranges
    legend_start = 17
    ws_dashboard.cell(row=legend_start, column=17, value="Variance Range Legend").font = Font(bold=True)
    ws_dashboard.cell(row=legend_start+1, column=17, value="High (≥70)").fill = PatternFill(start_color="00FF00", fill_type="solid")
    ws_dashboard.cell(row=legend_start+2, column=17, value="Medium (40-70)").fill = PatternFill(start_color="FFFF00", fill_type="solid")
    ws_dashboard.cell(row=legend_start+3, column=17, value="Low (<40)").fill = PatternFill(start_color="FF0000", fill_type="solid")
    for i in range(legend_start, legend_start+4):
        ws_dashboard.cell(row=i, column=17).font = Font(size=10)

def create_pie_chart(ws_dashboard, pie_table_start, pie_table_end):
    """
    Creates and adds a pie chart for revenue distribution.
    """
    pie_chart = PieChart()
    pie_chart.title = "Revenue Distribution"
    data_pie = Reference(ws_dashboard, min_col=11, min_row=5, max_row=pie_table_end-1)
    cats_pie = Reference(ws_dashboard, min_col=10, min_row=6, max_row=pie_table_end-1)
    pie_chart.add_data(data_pie, titles_from_data=True)
    pie_chart.set_categories(cats_pie)
    ws_dashboard.add_chart(pie_chart, "J38")
