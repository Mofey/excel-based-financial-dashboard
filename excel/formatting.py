# formatting.py
from openpyxl.styles import PatternFill

def apply_conditional_formatting(sheet, col_idx):
    """
    Applies conditional formatting to the specified column of the sheet:
      - Green fill if value > 0.
      - Red fill if value < 0.
    """
    for row in range(2, sheet.max_row + 1):
        cell = sheet.cell(row=row, column=col_idx)
        if cell.value is not None and isinstance(cell.value, (int, float)):
            if cell.value > 0:
                cell.fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
            elif cell.value < 0:
                cell.fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
