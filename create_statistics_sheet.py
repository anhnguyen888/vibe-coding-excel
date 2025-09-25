#!/usr/bin/env python3
"""
Script tạo sheet Statistics với các công thức thống kê cho dữ liệu Sheet1
Create Statistics sheet with statistical formulas for Sheet1 data
"""
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

def create_statistics_sheet(filename):
    """Tạo sheet Statistics với các công thức thống kê"""
    print(f"Tạo sheet Statistics với công thức thống kê cho {filename}")
    print("=" * 60)
    
    # Load workbook
    wb = load_workbook(filename)
    
    # Xóa sheet Statistics nếu đã tồn tại
    if "Statistics" in wb.sheetnames:
        del wb["Statistics"]
    
    # Tạo sheet mới
    ws_stats = wb.create_sheet("Statistics")
    
    # Định nghĩa styles
    title_font = Font(size=16, bold=True, color="FFFFFF")
    title_fill = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
    section_font = Font(size=12, bold=True, color="1F4E79")
    formula_font = Font(name="Consolas", size=9, color="0070C0")
    
    # Tiêu đề chính
    ws_stats['A1'] = "THỐNG KÊ DỮ LIỆU BÁN HÀNG"
    ws_stats['A1'].font = title_font
    ws_stats['A1'].fill = title_fill
    ws_stats['A1'].alignment = Alignment(horizontal='center', vertical='center')
    ws_stats.merge_cells('A1:F1')
    
    # Phân tích dữ liệu từ Sheet1
    ws_sheet1 = wb['Sheet1']
    data_rows = ws_sheet1.max_row - 1  # Trừ header row
    
    current_row = 3
    
    # SECTION 1: THỐNG KÊ TỔNG QUAN
    ws_stats[f'A{current_row}'] = "1. THỐNG KÊ TỔNG QUAN"
    ws_stats[f'A{current_row}'].font = section_font
    current_row += 2
    
    # Headers cho section 1
    headers_1 = ['Chỉ số', 'Công thức Excel', 'Kết quả', 'Mô tả']
    for col, header in enumerate(headers_1, 1):
        cell = ws_stats.cell(row=current_row, column=col, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center")
    
    current_row += 1
    
    # Các công thức thống kê tổng quan
    general_stats = [
        ("Tổng số giao dịch", f"=COUNTA(Sheet1!B2:B{ws_sheet1.max_row})", "Đếm số dòng dữ liệu"),
        ("Tổng doanh thu", f"=SUM(Sheet1!E2:E{ws_sheet1.max_row})", "Tổng của cột Total"),
        ("Doanh thu trung bình", f"=AVERAGE(Sheet1!E2:E{ws_sheet1.max_row})", "Doanh thu TB mỗi giao dịch"),
        ("Doanh thu cao nhất", f"=MAX(Sheet1!E2:E{ws_sheet1.max_row})", "Giao dịch có doanh thu lớn nhất"),
        ("Doanh thu thấp nhất", f"=MIN(Sheet1!E2:E{ws_sheet1.max_row})", "Giao dịch có doanh thu nhỏ nhất"),
        ("Độ lệch chuẩn", f"=STDEV(Sheet1!E2:E{ws_sheet1.max_row})", "Độ phân tán doanh thu"),
        ("Phương sai", f"=VAR(Sheet1!E2:E{ws_sheet1.max_row})", "Biến thiên của doanh thu")
    ]
    
    for stat_name, formula, description in general_stats:
        ws_stats.cell(row=current_row, column=1, value=stat_name)
        ws_stats.cell(row=current_row, column=2, value=formula)
        ws_stats.cell(row=current_row, column=2).font = formula_font
        ws_stats.cell(row=current_row, column=4, value=description)
        current_row += 1
    
    current_row += 2
    
    # SECTION 2: THỐNG KÊ THEO SỐ LƯỢNG
    ws_stats[f'A{current_row}'] = "2. THỐNG KÊ SỐ LƯỢNG (QUANTITY)"
    ws_stats[f'A{current_row}'].font = section_font
    current_row += 2
    
    # Headers cho section 2
    for col, header in enumerate(headers_1, 1):
        cell = ws_stats.cell(row=current_row, column=col, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center")
    
    current_row += 1
    
    # Thống kê số lượng
    quantity_stats = [
        ("Tổng số lượng bán", f"=SUM(Sheet1!C2:C{ws_sheet1.max_row})", "Tổng sản phẩm đã bán"),
        ("SL trung bình/giao dịch", f"=AVERAGE(Sheet1!C2:C{ws_sheet1.max_row})", "Số lượng TB mỗi đơn hàng"),
        ("SL cao nhất/giao dịch", f"=MAX(Sheet1!C2:C{ws_sheet1.max_row})", "Đơn hàng lớn nhất"),
        ("SL thấp nhất/giao dịch", f"=MIN(Sheet1!C2:C{ws_sheet1.max_row})", "Đơn hàng nhỏ nhất"),
        ("Trung vị số lượng", f"=MEDIAN(Sheet1!C2:C{ws_sheet1.max_row})", "Giá trị giữa của dãy số lượng")
    ]
    
    for stat_name, formula, description in quantity_stats:
        ws_stats.cell(row=current_row, column=1, value=stat_name)
        ws_stats.cell(row=current_row, column=2, value=formula)
        ws_stats.cell(row=current_row, column=2).font = formula_font
        ws_stats.cell(row=current_row, column=4, value=description)
        current_row += 1
    
    current_row += 2
    
    # SECTION 3: THỐNG KÊ GIÁ BÁN
    ws_stats[f'A{current_row}'] = "3. THỐNG KÊ GIÁ BÁN (UNIT PRICE)"
    ws_stats[f'A{current_row}'].font = section_font
    current_row += 2
    
    # Headers cho section 3
    for col, header in enumerate(headers_1, 1):
        cell = ws_stats.cell(row=current_row, column=col, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center")
    
    current_row += 1
    
    # Thống kê giá bán
    price_stats = [
        ("Giá trung bình", f"=AVERAGE(Sheet1!D2:D{ws_sheet1.max_row})", "Giá bán TB các sản phẩm"),
        ("Giá cao nhất", f"=MAX(Sheet1!D2:D{ws_sheet1.max_row})", "Sản phẩm đắt nhất"),
        ("Giá thấp nhất", f"=MIN(Sheet1!D2:D{ws_sheet1.max_row})", "Sản phẩm rẻ nhất"),
        ("Trung vị giá", f"=MEDIAN(Sheet1!D2:D{ws_sheet1.max_row})", "Giá ở vị trí giữa"),
        ("Số loại giá khác nhau", f"=SUMPRODUCT(1/COUNTIF(Sheet1!D2:D{ws_sheet1.max_row},Sheet1!D2:D{ws_sheet1.max_row}))", "Số mức giá unique")
    ]
    
    for stat_name, formula, description in price_stats:
        ws_stats.cell(row=current_row, column=1, value=stat_name)
        ws_stats.cell(row=current_row, column=2, value=formula)
        ws_stats.cell(row=current_row, column=2).font = formula_font
        ws_stats.cell(row=current_row, column=4, value=description)
        current_row += 1
    
    current_row += 2
    
    # SECTION 4: THỐNG KÊ THEO PHÂN LOẠI
    ws_stats[f'A{current_row}'] = "4. THỐNG KÊ PHÂN LOẠI"
    ws_stats[f'A{current_row}'].font = section_font
    current_row += 2
    
    # Headers cho section 4
    for col, header in enumerate(headers_1, 1):
        cell = ws_stats.cell(row=current_row, column=col, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center")
    
    current_row += 1
    
    # Thống kê phân loại
    classification_stats = [
        ("Số sản phẩm khác nhau", f"=SUMPRODUCT(1/COUNTIF(Sheet1!B2:B{ws_sheet1.max_row},Sheet1!B2:B{ws_sheet1.max_row}))", "Số loại sản phẩm unique"),
        ("Số khu vực khác nhau", f"=SUMPRODUCT(1/COUNTIF(Sheet1!F2:F{ws_sheet1.max_row},Sheet1!F2:F{ws_sheet1.max_row}))", "Số khu vực unique"),
        ("Giao dịch 'High'", f"=COUNTIF(Sheet1!G2:G{ws_sheet1.max_row},\"High\")", "Số giao dịch có doanh thu cao"),
        ("Giao dịch 'Low'", f"=COUNTIF(Sheet1!G2:G{ws_sheet1.max_row},\"Low\")", "Số giao dịch có doanh thu thấp"),
        ("% giao dịch High", f"=COUNTIF(Sheet1!G2:G{ws_sheet1.max_row},\"High\")/COUNTA(Sheet1!G2:G{ws_sheet1.max_row})", "Tỷ lệ giao dịch cao"),
    ]
    
    for stat_name, formula, description in classification_stats:
        ws_stats.cell(row=current_row, column=1, value=stat_name)
        ws_stats.cell(row=current_row, column=2, value=formula)
        ws_stats.cell(row=current_row, column=2).font = formula_font
        ws_stats.cell(row=current_row, column=4, value=description)
        current_row += 1
    
    current_row += 2
    
    # SECTION 5: THỐNG KÊ NÂNG CAO
    ws_stats[f'A{current_row}'] = "5. THỐNG KÊ NÂNG CAO"
    ws_stats[f'A{current_row}'].font = section_font
    current_row += 2
    
    # Headers cho section 5
    for col, header in enumerate(headers_1, 1):
        cell = ws_stats.cell(row=current_row, column=col, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center")
    
    current_row += 1
    
    # Thống kê nâng cao
    advanced_stats = [
        ("Hệ số biến thiên CV", f"=STDEV(Sheet1!E2:E{ws_sheet1.max_row})/AVERAGE(Sheet1!E2:E{ws_sheet1.max_row})", "Độ biến động tương đối"),
        ("Quartile 1 (Q1)", f"=QUARTILE(Sheet1!E2:E{ws_sheet1.max_row},1)", "25% doanh thu thấp nhất"),
        ("Quartile 3 (Q3)", f"=QUARTILE(Sheet1!E2:E{ws_sheet1.max_row},3)", "75% doanh thu"),
        ("Khoảng tứ phân vị IQR", f"=QUARTILE(Sheet1!E2:E{ws_sheet1.max_row},3)-QUARTILE(Sheet1!E2:E{ws_sheet1.max_row},1)", "Q3 - Q1"),
        ("Độ lệch (Skewness)", f"=SKEW(Sheet1!E2:E{ws_sheet1.max_row})", "Độ lệch phân phối"),
        ("Độ nhọn (Kurtosis)", f"=KURT(Sheet1!E2:E{ws_sheet1.max_row})", "Độ nhọn phân phối")
    ]
    
    for stat_name, formula, description in advanced_stats:
        ws_stats.cell(row=current_row, column=1, value=stat_name)
        ws_stats.cell(row=current_row, column=2, value=formula)
        ws_stats.cell(row=current_row, column=2).font = formula_font
        ws_stats.cell(row=current_row, column=4, value=description)
        current_row += 1
    
    # Định dạng cột
    column_widths = {
        'A': 25,  # Chỉ số
        'B': 35,  # Công thức Excel
        'C': 15,  # Kết quả  
        'D': 30   # Mô tả
    }
    
    for col_letter, width in column_widths.items():
        ws_stats.column_dimensions[col_letter].width = width
    
    # Định dạng số cho cột kết quả (C)
    for row in range(6, current_row):
        if ws_stats.cell(row=row, column=3).value:
            ws_stats.cell(row=row, column=3).number_format = '#,##0.00'
    
    # Thêm borders
    thin_border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'), 
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )
    
    for row in ws_stats.iter_rows(min_row=1, max_row=current_row, min_col=1, max_col=4):
        for cell in row:
            if cell.value:
                cell.border = thin_border
    
    # Lưu file
    wb.save(filename)
    print(f"✅ Đã tạo sheet 'Statistics' với {current_row-1} dòng thống kê")
    
    return True

def verify_statistics_sheet(filename):
    """Kiểm tra sheet Statistics đã được tạo"""
    print(f"\n" + "="*60)
    print("KIỂM TRA SHEET STATISTICS")
    print("="*60)
    
    wb = load_workbook(filename)
    
    if "Statistics" in wb.sheetnames:
        ws_stats = wb["Statistics"]
        print(f"✅ Sheet 'Statistics' đã được tạo thành công!")
        print(f"📊 Kích thước: {ws_stats.max_row} rows x {ws_stats.max_column} columns")
        
        # Hiển thị tiêu đề
        title = ws_stats['A1'].value
        print(f"📝 Tiêu đề: {title}")
        
        # Đếm số công thức
        formula_count = 0
        for row in ws_stats.iter_rows():
            for cell in row:
                if cell.value and str(cell.value).startswith('='):
                    formula_count += 1
        
        print(f"🧮 Số công thức Excel: {formula_count}")
        
        # Hiển thị một vài công thức mẫu
        print(f"\nMột vài công thức mẫu:")
        sample_rows = [6, 12, 18, 24, 30]  # Các dòng có công thức
        for row_num in sample_rows:
            if row_num <= ws_stats.max_row:
                stat_name = ws_stats.cell(row=row_num, column=1).value
                formula = ws_stats.cell(row=row_num, column=2).value
                if stat_name and formula:
                    print(f"  • {stat_name}: {formula}")
        
        return True
    else:
        print(f"❌ Sheet 'Statistics' không tồn tại!")
        return False

def main():
    """Hàm chính"""
    filename = "sale-data.xlsx"
    
    try:
        print("📊 TẠO SHEET STATISTICS VỚI CÁC CÔNG THỨC THỐNG KÊ")
        print("=" * 70)
        
        # Tạo sheet Statistics
        success = create_statistics_sheet(filename)
        
        if success:
            # Kiểm tra kết quả
            verify_statistics_sheet(filename)
            
            print(f"\n🎉 HOÀN THÀNH!")
            print(f"📁 File: {filename}")
            print(f"📊 Sheet: 'Statistics'")
            print(f"🧮 Các loại thống kê:")
            print(f"   • Thống kê tổng quan (tổng, trung bình, max, min, độ lệch chuẩn)")
            print(f"   • Thống kê số lượng (tổng SL, trung bình, trung vị)")
            print(f"   • Thống kê giá bán (giá TB, max, min, số loại giá)")
            print(f"   • Thống kê phân loại (số sản phẩm, khu vực, tỷ lệ High/Low)")
            print(f"   • Thống kê nâng cao (quartile, skewness, kurtosis)")
            print(f"🔍 Mở Excel để xem các công thức thống kê tự động tính toán!")
        
    except Exception as e:
        print(f"❌ Lỗi: {e}")
        import traceback
        traceback.print_exc()

if __name__ == "__main__":
    main()