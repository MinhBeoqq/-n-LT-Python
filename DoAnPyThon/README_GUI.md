# Hệ Thống Quản Lý Rạp Chiếu Phim - GUI

## Giới Thiệu
Giao diện GUI đơn giản để quản lý rạp chiếu phim, xây dựng bằng **PySide6**.

## Cài Đặt

### 1. Kích hoạt Virtual Environment
```powershell
.\.venv\Scripts\Activate.ps1
```

### 2. Cài Đặt Dependencies (nếu chưa có)
```powershell
pip install PySide6 pandas openpyxl
```

## Chạy GUI

Từ thư mục `DoAnPyThon`, chạy:
```powershell
python GUI.py
```

## Tính Năng

### 📽️ Tab 1: Quản Lý Phim
- **➕ Thêm Phim**: Thêm phim mới vào hệ thống
- **✏️ Sửa Giá**: Cập nhật giá vé của phim
- **🗑️ Xóa Phim**: Xóa phim khỏi hệ thống
- **🔄 Tải Lại**: Làm mới dữ liệu

### 🧮 Tab 2: Tính Toán & Tìm Kiếm
- **💰 Tính Tiền**: Tính tổng tiền vé dựa trên mã phim và số lượng
- **🎟️ Tính Chiết Khấu**: Tính tiền sau khi áp dụng chiết khấu
- **🔍 Tìm Kiếm**: Tìm phim theo tên

### 📈 Tab 3: Báo Cáo
- **📊 Xuất Excel**: Xuất báo cáo doanh thu ra file Excel

## Cấu Trúc File

```
DoAnPyThon/
├── DoAnPyThonSV1.py          # Lớp quản lý cơ sở dữ liệu
├── XuLyNghiepVuSV2.py        # Logic xử lý
├── GUI.py                     # Giao diện chính
├── file_JSON.json             # Dữ liệu phim (tự tạo khi chạy)
└── README_GUI.md              # File này
```

## Thao Tác Cơ Bản

### Thêm Phim
1. Nhấp "➕ Thêm Phim"
2. Điền mã phim, tên phim, giá vé
3. Nhấp "Thêm" để xác nhận

### Sửa Giá Phim
1. Chọn phim trong danh sách
2. Nhấp "✏️ Sửa Giá"
3. Nhập giá mới
4. Nhấp "Cập Nhật"

### Xóa Phim
1. Chọn phim trong danh sách
2. Nhấp "🗑️ Xóa Phim"
3. Xác nhận xóa

### Tính Tổng Tiền
1. Nhập mã phim
2. Nhập số lượng vé
3. Nhấp "💰 Tính Tiền"
4. Kết quả sẽ hiển thị

### Tìm Kiếm Phim
1. Nhập tên phim cần tìm
2. Nhấp "🔍 Tìm Kiếm"
3. Xem kết quả trong bảng dưới

### Xuất Báo Cáo
1. Nhấp "📊 Xuất Báo Cáo Excel (Doanh Thu)"
2. File `bao_cao_doanh_thu.xlsx` sẽ được tạo trong thư mục hiện tại

## Xử Lý Sự Cố

### Lỗi: "ModuleNotFoundError: No module named 'PySide6'"
- Chạy: `pip install PySide6`

### Lỗi: "ModuleNotFoundError: No module named 'pandas'"
- Chạy: `pip install pandas`

### Lỗi: "ModuleNotFoundError: No module named 'openpyxl'"
- Chạy: `pip install openpyxl`

### GUI không hiển thị trên Windows
- Đảm bảo virtual environment đã được kích hoạt
- Thử chạy: `python -m GUI`

## Ghi Chú
- Dữ liệu được lưu tự động trong file `file_JSON.json`
- Tất cả giá tiền đều tính bằng VNĐ (Việt Nam Đồng)
- Khi thêm phim mới, hệ thống tự động tạo ma trận ghế 10x10
