#!/usr/bin/env python3
"""
Simple verification of the pie chart creation
"""
from openpyxl import load_workbook

def simple_verification():
    """Simple verification of the new sheet"""
    print("🔍 KIỂM TRA SHEET PIE CHART")
    print("=" * 40)
    
    wb = load_workbook("sale-data.xlsx")
    
    print("Sheets trong file:")
    for i, sheet in enumerate(wb.sheetnames, 1):
        print(f"  {i}. {sheet}")
    
    if "Regional_Analysis" in wb.sheetnames:
        ws = wb["Regional_Analysis"]
        
        print(f"\n✅ Sheet 'Regional_Analysis' tồn tại!")
        print(f"📊 Kích thước: {ws.max_row} rows x {ws.max_column} columns")
        
        # Check title
        title = ws['A1'].value
        print(f"📝 Tiêu đề: {title}")
        
        # Check if chart exists
        if hasattr(ws, '_charts') and ws._charts:
            print(f"🍰 Pie chart đã được tạo thành công!")
            print(f"📈 Số chart: {len(ws._charts)}")
        
        # Show some data
        print(f"\nDữ liệu mẫu:")
        for row in range(3, 7):  # Headers and first few data rows
            row_data = []
            for col in range(1, 5):
                cell_value = ws.cell(row=row, column=col).value
                row_data.append(str(cell_value) if cell_value else "")
            print(f"  Row {row}: {row_data}")
        
        return True
    else:
        print("❌ Sheet 'Regional_Analysis' không tồn tại!")
        return False

if __name__ == "__main__":
    simple_verification()