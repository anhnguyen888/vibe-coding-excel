#!/usr/bin/env python3
"""
Script to add a new sheet with pie chart showing sales percentage by region
Thêm sheet mới tạo pie chart thể hiện phần trăm bán hàng theo khu vực
"""
import pandas as pd
from openpyxl import load_workbook
from openpyxl.chart import PieChart, Reference
from openpyxl.chart.series import Series
from openpyxl.styles import Font, PatternFill, Alignment

def analyze_sales_by_region(filename):
    """Analyze sales data by region"""
    print("Phân tích dữ liệu bán hàng theo khu vực")
    print("=" * 50)
    
    # Read Excel data
    df = pd.read_excel(filename)
    
    # Calculate revenue for each row
    df['Revenue'] = df['Quantity'] * df['Unit Price']
    
    print("Dữ liệu gốc:")
    print(df[['Product', 'Quantity', 'Unit Price', 'Revenue', 'Region']])
    
    # Group by Region and calculate total revenue
    region_sales = df.groupby('Region').agg({
        'Revenue': 'sum',
        'Quantity': 'sum',
        'Product': 'count'  # Number of transactions
    }).round(0)
    
    region_sales.columns = ['Total_Revenue', 'Total_Quantity', 'Transactions']
    
    # Calculate percentages
    total_revenue = region_sales['Total_Revenue'].sum()
    region_sales['Revenue_Percentage'] = (region_sales['Total_Revenue'] / total_revenue * 100).round(1)
    
    region_sales = region_sales.sort_values('Total_Revenue', ascending=False)
    
    print(f"\nPhân tích theo khu vực:")
    print(region_sales)
    
    print(f"\nTổng doanh thu: {total_revenue:,}")
    
    return region_sales, total_revenue

def create_pie_chart_sheet(filename, region_data, total_revenue):
    """Create a new sheet with pie chart data and chart"""
    print(f"\nTạo sheet mới với pie chart trong {filename}")
    print("=" * 50)
    
    # Load workbook
    wb = load_workbook(filename)
    
    # Create new worksheet for pie chart
    if "Regional_Analysis" in wb.sheetnames:
        del wb["Regional_Analysis"]
    
    ws_chart = wb.create_sheet("Regional_Analysis")
    
    # Add title
    ws_chart['A1'] = "PHÂN TÍCH BÁN HÀNG THEO KHU VỰC"
    ws_chart['A1'].font = Font(size=16, bold=True)
    ws_chart['A1'].alignment = Alignment(horizontal='center')
    
    # Merge cells for title
    ws_chart.merge_cells('A1:D1')
    
    # Add headers for data table
    headers = ['Khu vực', 'Doanh thu', 'Phần trăm (%)', 'Số giao dịch']
    for col, header in enumerate(headers, 1):
        cell = ws_chart.cell(row=3, column=col, value=header)
        cell.font = Font(bold=True)
        cell.fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
        cell.font = Font(bold=True, color="FFFFFF")
        cell.alignment = Alignment(horizontal="center")
    
    # Add data rows
    row_num = 4
    for region, data in region_data.iterrows():
        ws_chart.cell(row=row_num, column=1, value=region)
        ws_chart.cell(row=row_num, column=2, value=data['Total_Revenue'])
        ws_chart.cell(row=row_num, column=3, value=data['Revenue_Percentage'])
        ws_chart.cell(row=row_num, column=4, value=data['Transactions'])
        
        # Format revenue column
        ws_chart.cell(row=row_num, column=2).number_format = '#,##0'
        
        row_num += 1
    
    # Add total row
    ws_chart.cell(row=row_num, column=1, value="TỔNG CỘNG")
    ws_chart.cell(row=row_num, column=2, value=total_revenue)
    ws_chart.cell(row=row_num, column=3, value=100.0)
    ws_chart.cell(row=row_num, column=4, value=region_data['Transactions'].sum())
    
    # Style total row
    for col in range(1, 5):
        cell = ws_chart.cell(row=row_num, column=col)
        cell.font = Font(bold=True)
        cell.fill = PatternFill(start_color="E6E6FA", end_color="E6E6FA", fill_type="solid")
    
    # Format total revenue
    ws_chart.cell(row=row_num, column=2).number_format = '#,##0'
    
    # Auto-adjust column widths
    column_widths = {
        'A': 15,  # Khu vực
        'B': 15,  # Doanh thu  
        'C': 12,  # Phần trăm
        'D': 12   # Số giao dịch
    }
    for col_letter, width in column_widths.items():
        ws_chart.column_dimensions[col_letter].width = width
    
    # Create Pie Chart
    print("Tạo pie chart...")
    
    pie_chart = PieChart()
    pie_chart.title = "Phần trăm Doanh thu theo Khu vực"
    pie_chart.height = 15
    pie_chart.width = 20
    
    # Data for chart (regions and percentages)
    data_range = Reference(ws_chart, min_col=3, min_row=3, max_row=3+len(region_data), max_col=3)
    labels_range = Reference(ws_chart, min_col=1, min_row=4, max_row=3+len(region_data))
    
    pie_chart.add_data(data_range, titles_from_data=True)
    pie_chart.set_categories(labels_range)
    
    # Add chart to worksheet
    ws_chart.add_chart(pie_chart, "F3")
    
    # Add summary information
    summary_start_row = row_num + 3
    ws_chart.cell(row=summary_start_row, column=1, value="THỐNG KÊ TỔNG QUAN:")
    ws_chart.cell(row=summary_start_row, column=1).font = Font(bold=True, size=12)
    
    summary_info = [
        f"• Tổng doanh thu: {total_revenue:,} VND",
        f"• Số khu vực: {len(region_data)} khu vực",
        f"• Khu vực hàng đầu: {region_data.index[0]} ({region_data.iloc[0]['Revenue_Percentage']:.1f}%)",
        f"• Tổng giao dịch: {region_data['Transactions'].sum()} giao dịch",
    ]
    
    for i, info in enumerate(summary_info):
        ws_chart.cell(row=summary_start_row + 1 + i, column=1, value=info)
    
    # Save workbook
    wb.save(filename)
    print(f"✅ Đã tạo sheet 'Regional_Analysis' với pie chart")
    
    return True

def create_regional_breakdown_summary():
    """Create a detailed breakdown summary"""
    print(f"\n" + "="*60)
    print("TÓM TẮT PHÂN TÍCH KHU VỰC")
    print("="*60)
    
    df = pd.read_excel("sale-data.xlsx")
    df['Revenue'] = df['Quantity'] * df['Unit Price']
    
    # Regional analysis
    region_analysis = df.groupby('Region').agg({
        'Revenue': 'sum',
        'Quantity': 'sum',
        'Product': lambda x: ', '.join(x.unique())
    })
    
    total_revenue = df['Revenue'].sum()
    
    print("Chi tiết từng khu vực:")
    print("-" * 40)
    
    for region, data in region_analysis.iterrows():
        pct = (data['Revenue'] / total_revenue) * 100
        print(f"🏪 {region}:")
        print(f"   • Doanh thu: {data['Revenue']:,} ({pct:.1f}%)")
        print(f"   • Số lượng bán: {data['Quantity']}")
        print(f"   • Sản phẩm: {data['Product']}")
        print()

def main():
    """Main function"""
    filename = "sale-data.xlsx"
    
    try:
        print("🍰 TẠO PIE CHART PHẦN TRĂM BÁN HÀNG THEO KHU VỰC")
        print("=" * 70)
        
        # Analyze sales by region
        region_data, total_revenue = analyze_sales_by_region(filename)
        
        # Create pie chart sheet
        success = create_pie_chart_sheet(filename, region_data, total_revenue)
        
        if success:
            # Show summary
            create_regional_breakdown_summary()
            
            print(f"\n🎉 HOÀN THÀNH!")
            print(f"📁 File: {filename}")
            print(f"📊 Sheet mới: 'Regional_Analysis'")
            print(f"🍰 Pie chart hiển thị phần trăm doanh thu theo khu vực")
            print(f"📈 Bảng dữ liệu chi tiết kèm thống kê")
        
    except Exception as e:
        print(f"❌ Lỗi: {e}")
        import traceback
        traceback.print_exc()

if __name__ == "__main__":
    main()