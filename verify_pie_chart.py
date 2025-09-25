#!/usr/bin/env python3
"""
Script to verify the new Regional_Analysis sheet and pie chart
"""
from openpyxl import load_workbook
import pandas as pd

def verify_new_sheet(filename):
    """Verify the new sheet was created successfully"""
    print(f"Kiểm tra sheet mới trong {filename}")
    print("=" * 50)
    
    wb = load_workbook(filename)
    
    print(f"Danh sách các sheet:")
    for i, sheet_name in enumerate(wb.sheetnames, 1):
        print(f"  {i}. {sheet_name}")
    
    if "Regional_Analysis" in wb.sheetnames:
        print(f"\n✅ Sheet 'Regional_Analysis' đã được tạo thành công!")
        
        ws = wb["Regional_Analysis"]
        print(f"Kích thước sheet: {ws.max_row} rows x {ws.max_column} columns")
        
        # Check title
        title = ws['A1'].value
        print(f"Tiêu đề: {title}")
        
        # Check data table
        print(f"\nDữ liệu trong bảng:")
        print(f"Headers (Row 3):")
        for col in range(1, 5):
            header = ws.cell(row=3, column=col).value
            print(f"  Column {chr(64+col)}: {header}")
        
        print(f"\nDữ liệu khu vực:")
        for row in range(4, ws.max_row):
            if ws.cell(row=row, column=1).value:
                region = ws.cell(row=row, column=1).value
                revenue = ws.cell(row=row, column=2).value
                percentage = ws.cell(row=row, column=3).value
                transactions = ws.cell(row=row, column=4).value
                
                if region != "TỔNG CỘNG":
                    print(f"  {region}: {revenue:,} ({percentage}%) - {transactions} giao dịch")
                else:
                    print(f"  {region}: {revenue:,} ({percentage}%)")
        
        # Check for charts
        if ws._charts:
            print(f"\n📊 Pie chart đã được thêm vào sheet!")
            for i, chart in enumerate(ws._charts, 1):
                print(f"  Chart {i}: {chart.title}")
        else:
            print(f"\n⚠️  Không tìm thấy chart trong sheet")
            
    else:
        print(f"❌ Sheet 'Regional_Analysis' không tồn tại!")

def show_detailed_analysis():
    """Show detailed analysis of the regional data"""
    print(f"\n" + "="*60)
    print("PHÂN TÍCH CHI TIẾT DỮ LIỆU KHU VỰC")
    print("="*60)
    
    df = pd.read_excel("sale-data.xlsx", sheet_name="Regional_Analysis")
    
    # Filter out the total row and display data
    data_df = df[df['Khu vực'] != 'TỔNG CỘNG'].copy()
    
    print("Bảng dữ liệu trong sheet Regional_Analysis:")
    print(data_df.to_string(index=False))
    
    # Analysis
    total_revenue = data_df['Doanh thu'].sum()
    best_region = data_df.loc[data_df['Doanh thu'].idxmax()]
    worst_region = data_df.loc[data_df['Doanh thu'].idxmin()]
    
    print(f"\n📊 THỐNG KÊ:")
    print(f"   • Tổng doanh thu: {total_revenue:,}")
    print(f"   • Khu vực tốt nhất: {best_region['Khu vực']} ({best_region['Phần trăm (%)']}%)")
    print(f"   • Khu vực cần cải thiện: {worst_region['Khu vực']} ({worst_region['Phần trăm (%)']}%)")
    print(f"   • Chênh lệch: {best_region['Doanh thu'] - worst_region['Doanh thu']:,}")

def main():
    """Main function"""
    filename = "sale-data.xlsx"
    
    try:
        # Verify the new sheet
        verify_new_sheet(filename)
        
        # Show detailed analysis
        show_detailed_analysis()
        
        print(f"\n🎯 KẾT QUẢ:")
        print(f"✅ Đã thêm thành công sheet 'Regional_Analysis'")
        print(f"🍰 Pie chart hiển thị phần trăm doanh thu theo khu vực")
        print(f"📊 Bảng dữ liệu chi tiết với thống kê")
        print(f"📁 Mở file Excel để xem pie chart trực quan!")
        
    except Exception as e:
        print(f"❌ Lỗi: {e}")
        import traceback
        traceback.print_exc()

if __name__ == "__main__":
    main()