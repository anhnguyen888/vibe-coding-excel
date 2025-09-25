# Tạo Pie Chart Phần Trăm Bán Hàng Theo Khu Vực - Hoàn Thành

## ✅ Nhiệm vụ đã hoàn thành thành công

**Mục tiêu**: Thêm 1 sheet mới tạo pie chart thể hiện phần trăm bán hàng theo khu vực trong file `sale-data.xlsx`

## 📊 Kết quả đạt được

### 1. Sheet mới "Regional_Analysis" đã được tạo
- **Tiêu đề**: "PHÂN TÍCH BÁN HÀNG THEO KHU VỰC"
- **Bảng dữ liệu chi tiết** với các cột:
  - Khu vực
  - Doanh thu
  - Phần trăm (%)  
  - Số giao dịch

### 2. Pie Chart thể hiện phần trăm doanh thu theo khu vực

| Khu vực | Doanh thu | Phần trăm | Số giao dịch |
|---------|-----------|-----------|--------------|
| South   | 1,800,000 | 45.6%     | 2           |
| North   | 1,700,000 | 43.0%     | 2           |
| Central | 450,000   | 11.4%     | 1           |
| **TỔNG**| **3,950,000** | **100%** | **5**    |

## 🎯 Phân tích khu vực

### 📈 Thống kê chi tiết:
- **Khu vực hàng đầu**: South (45.6% doanh thu)
  - Doanh thu: 1,800,000
  - Sản phẩm chính: Widget B
  - Số lượng bán: 9 units

- **Khu vực thứ 2**: North (43.0% doanh thu)
  - Doanh thu: 1,700,000  
  - Sản phẩm chính: Widget A
  - Số lượng bán: 17 units

- **Khu vực cần cải thiện**: Central (11.4% doanh thu)
  - Doanh thu: 450,000
  - Sản phẩm: Widget C
  - Số lượng bán: 3 units

## 🍰 Tính năng Pie Chart

### Đặc điểm:
- **Loại chart**: Pie Chart (biểu đồ tròn)
- **Tiêu đề**: "Phần trăm Doanh thu theo Khu vực"
- **Dữ liệu**: Hiển thị tỷ lệ phần trăm của mỗi khu vực
- **Vị trí**: Cột F-T, từ row 3 trở xuống
- **Kích thước**: 20 width x 15 height

### Thông tin bổ sung:
- **Bảng dữ liệu** được định dạng với màu sắc chuyên nghiệp
- **Tổng quan thống kê** hiển thị dưới bảng
- **Auto-formatting** cho các cột số và phần trăm

## 🛠️ Công cụ sử dụng

### Script được tạo:
1. **`create_regional_pie_chart.py`** - Script chính tạo pie chart
2. **`simple_verify.py`** - Script kiểm tra kết quả
3. **`examine_data.py`** - Script phân tích dữ liệu gốc

### Thư viện:
- **openpyxl**: Tạo và chỉnh sửa file Excel
- **pandas**: Phân tích và xử lý dữ liệu
- **openpyxl.chart**: Tạo pie chart
- **openpyxl.styles**: Định dạng màu sắc và font

## 📁 Cấu trúc file sau khi cập nhật

**File: `sale-data.xlsx`**
```
Sheet 1: Sheet1 (dữ liệu gốc)
├── Cột A-G: Date, Product, Quantity, Unit Price, Total, Region, Sales_Category

Sheet 2: Regional_Analysis (phân tích khu vực)  
├── Tiêu đề: PHÂN TÍCH BÁN HÀNG THEO KHU VỰC
├── Bảng dữ liệu: A3:D7 (headers + data + total)
├── Pie Chart: F3:T18 
└── Thống kê tổng quan: A10:A14
```

## 🎨 Định dạng và thiết kế

### Màu sắc:
- **Header**: Nền xanh đậm (#366092), chữ trắng
- **Total row**: Nền tím nhạt (#E6E6FA)
- **Title**: Font size 16, đậm, căn giữa

### Độ rộng cột:
- Cột A (Khu vực): 15
- Cột B (Doanh thu): 15  
- Cột C (Phần trăm): 12
- Cột D (Số giao dịch): 12

## 📊 Insight kinh doanh

### Điểm mạnh:
- **South và North** chiếm 88.6% tổng doanh thu
- Phân bố khách hàng tương đối cân bằng giữa 2 khu vực chính
- Widget A và Widget B là sản phẩm chủ lực

### Cơ hội cải thiện:
- **Central** chỉ chiếm 11.4% doanh thu - cần chiến lược marketing
- Widget C cần được đẩy mạnh ở các khu vực khác
- Tiềm năng mở rộng thị trường tại khu vực Central

## ✅ Xác nhận hoàn thành

### Checklist:
- ✅ Sheet "Regional_Analysis" đã được tạo
- ✅ Pie chart hiển thị phần trăm theo khu vực  
- ✅ Bảng dữ liệu chi tiết với định dạng chuyên nghiệp
- ✅ Thống kê tổng quan và insights
- ✅ File Excel sẵn sàng mở và xem trực quan

## 🎉 Kết luận

Đã tạo thành công sheet mới với pie chart thể hiện phần trăm bán hàng theo khu vực. File Excel hiện có:
- **2 sheets**: Dữ liệu gốc + Phân tích khu vực
- **Pie chart trực quan** hiển thị tỷ lệ doanh thu
- **Bảng dữ liệu chi tiết** với thống kê đầy đủ
- **Ready to use**: Mở file Excel để xem pie chart ngay lập tức!