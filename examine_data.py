#!/usr/bin/env python3
"""
Script to examine the current Excel file and prepare for adding a pie chart
"""
import pandas as pd
from openpyxl import load_workbook

def examine_current_data(filename):
    """Examine the current data structure"""
    print(f"Examining {filename}")
    print("=" * 50)
    
    # Load with pandas
    df = pd.read_excel(filename)
    print("Current data:")
    print(df)
    print(f"\nShape: {df.shape}")
    print(f"Columns: {list(df.columns)}")
    
    # Load with openpyxl to see formulas
    wb = load_workbook(filename)
    ws = wb['Sheet1']
    print(f"\nSheet dimensions: {ws.max_row} rows x {ws.max_column} columns")
    
    print(f"\nFirst few rows with formulas:")
    for row in range(1, min(4, ws.max_row + 1)):
        row_data = []
        for col in range(1, ws.max_column + 1):
            cell_value = ws.cell(row=row, column=col).value
            row_data.append(str(cell_value) if cell_value else "")
        print(f"Row {row}: {row_data}")
    
    return df

if __name__ == "__main__":
    examine_current_data("sale-data.xlsx")