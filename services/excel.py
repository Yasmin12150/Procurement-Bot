import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import PatternFill

def generate_comparison_excel(vendor_list, best_vendor_name, request_id):
    filename = f"Vendor_Comparison_{request_id}.xlsx"
    
    # 1. Create the Excel
    df = pd.DataFrame(vendor_list)
    df.to_excel(filename, index=False)
    
    # 2. Re-open to apply styling
    wb = load_workbook(filename)
    ws = wb.active
    yellow_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")

    # --- ADDITION 1: AUTO-FIT COLUMN WIDTH ---
    for col in ws.columns:
        max_length = 0
        column = col[0].column_letter # Get the column name (A, B, C...)
        for cell in col:
            try:
                if len(str(cell.value)) > max_length:
                    max_length = len(str(cell.value))
            except:
                pass
        # Set the width (adding a little extra space)
        adjusted_width = (max_length + 2)
        ws.column_dimensions[column].width = adjusted_width

    # --- ADDITION 2: IMPROVED HIGHLIGHT LOGIC ---
    winner_to_find = str(best_vendor_name).strip().lower()

    for row in range(2, ws.max_row + 1):
        row_matched = False
        # Check EVERY cell in the row to see if the winner name exists
        for cell in ws[row]:
            if str(cell.value).strip().lower() == winner_to_find:
                row_matched = True
                break
        
        # If found anywhere in the row, highlight the whole row
        if row_matched:
            for cell in ws[row]:
                cell.fill = yellow_fill

    wb.save(filename)
    return filename