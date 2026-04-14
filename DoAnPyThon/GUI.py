# -*- coding: utf-8 -*-
"""
================================================================================
                    HỆ THỐNG QUẢN LÝ RẠP CHIẾU PHIM - GUI
================================================================================
Mục đích: 
    Giao diện người dùng (GUI) để quản lý rạp chiếu phim bằng PySide6

Công nghệ: 
    - PySide6 (Qt for Python) - giao diện
    - QuanLyRapPhim (SV1) - quản lý dữ liệu & lưu trữ JSON
    - XuLyLogic (SV2) - logic xử lý nghiệp vụ

Cơ chế hoạt động:
    1. GUI khởi động → Tự động load dữ liệu từ file_JSON.json
    2. Người dùng thao tác (thêm/sửa/xóa/tìm) → Gọi hàm từ SV1 hoặc SV2
    3. SV1 xử lý dữ liệu → Tự động lưu vào file_JSON.json
    4. GUI hiển thị kết quả lên các bảng và form

Các hàm được sử dụng:
    SV1 - QuanLyRapPhim:
    - nhap_lai_du_lieu()     : Nạp lại dữ liệu từ file JSON
    - them_phim_moi()        : Thêm phim mới
    - cap_nhat_phim()        : Cập nhật giá phim
    - xoa_phim()             : Xóa phim
    - xuat_excel_doanh_thu() : Xuất báo cáo Excel
    
    SV2 - XuLyLogic:
    - tinh_tong_tien()       : Tính tổng tiền vé
    - tinh_chiet_khau()      : Tính tiền sau chiết khấu
    - tim_kiem_phim()        : Tìm kiếm phim
    - sap_xep_phim()         : Sắp xếp danh sách phim
    - kiem_tra_du_lieu_phim(): Kiểm tra dữ liệu phim hợp lệ

Lưu ý: 
    - Không chỉnh sửa file DoAnPyThonSV1.py và XuLyNghiepVuSV2.py
    - Tất cả dữ liệu tự động lưu trong file_JSON.json
    - Mỗi lần thay đổi dữ liệu, file JSON sẽ được cập nhật tức thì

================================================================================
"""

import os
import sys
import re
import random
from datetime import datetime, timedelta
from textwrap import shorten

import pandas as pd
import seaborn as sns
from matplotlib.backends.backend_qtagg import FigureCanvasQTAgg as FigureCanvas
from matplotlib.figure import Figure
from matplotlib.ticker import MultipleLocator, StrMethodFormatter
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from PySide6.QtGui import QColor, QBrush
from PySide6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QTabWidget, QTableWidget, QTableWidgetItem, QLabel, QLineEdit,
    QPushButton, QSpinBox, QDoubleSpinBox, QMessageBox, QDialog,
    QFormLayout, QHeaderView, QComboBox, QGroupBox, QGridLayout, QAbstractItemView
)
from PySide6.QtCore import Qt, QTimer
from DoAnPyThonSV1 import QuanLyRapPhim      # Import lớp quản lý từ SV1
from XuLyNghiepVuSV2 import XuLyLogic       # Import lớp logic từ SV2


# ==============================================================================
#                    DIALOG THÊM PHIM MỚI
# ==============================================================================
class ThemPhimDialog(QDialog):
    """
    [DIALOG] Giao diện để người dùng nhập thông tin phim mới
    
    Chứa 3 trường nhập dữ liệu:
    - Mã Phim      : Định danh duy nhất, không được trùng lặp
    - Tên Phim     : Tên bộ phim
    - Giá Vé (VNĐ) : Giá vé đơn vị, tính bằng đồng Việt Nam
    
    Nút chức năng:
    - Thêm : Xác nhận thêm phim (gọi hàm accept())
    - Hủy  : Đóng dialog mà không lưu (gọi hàm reject())
    """
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Thêm Phim Mới")
        self.setGeometry(100, 100, 400, 250)
        
        # ========== LAYOUT FORM ==========
        # Sử dụng QFormLayout để hiển thị các trường nhập dạng label-input
        layout = QFormLayout()
        
        # TRƯỜNG 1: Mã Phim - QLineEdit (nhập chuỗi văn bản)
        self.ma_phim = QLineEdit()
        layout.addRow("Mã Phim:", self.ma_phim)
        
        # TRƯỜNG 2: Tên Phim - QLineEdit (nhập chuỗi văn bản)
        self.ten_phim = QLineEdit()
        layout.addRow("Tên Phim:", self.ten_phim)
        
        # TRƯỜNG 3: Giá Vé - QDoubleSpinBox (nhập số thực, có spinner)
        self.gia_ve = QDoubleSpinBox()
        self.gia_ve.setMaximum(999999)  # Giá tối đa để phòng trường hợp
        self.gia_ve.setMinimum(10000)
        self.gia_ve.setDecimals(0)
        layout.addRow("Giá Vé (VNĐ):", self.gia_ve)

        # TRƯỜNG 4: Trạng Thái Phim - QComboBox để hỗ trợ lọc nâng cao
        self.trang_thai = QComboBox()
        self.trang_thai.addItems(["Đang chiếu", "Sắp chiếu", "Ngừng chiếu"])
        layout.addRow("Trạng Thái:", self.trang_thai)
        
        # ========== LAYOUT NÚT XÁC NHẬN ==========
        # Tạo layout ngang để chứa nút Thêm và Hủy
        button_layout = QHBoxLayout()
        
        # NÚT THÊM: Xác nhận thêm phim mới
        btn_ok = QPushButton("Thêm")
        btn_ok.clicked.connect(self.accept)  # Khi click → emit accepted signal
        button_layout.addWidget(btn_ok)
        
        # NÚT HỦY: Đóng dialog mà không lưu
        btn_cancel = QPushButton("Hủy")
        btn_cancel.clicked.connect(self.reject)  # Khi click → emit rejected signal
        button_layout.addWidget(btn_cancel)
        
        # Thêm layout nút vào form
        layout.addRow(button_layout)
        
        self.setLayout(layout)


# ==============================================================================
#                    DIALOG SỬA GIÁ PHIM
# ==============================================================================
class SuaPhimDialog(QDialog):
    """
    [DIALOG] Giao diện để người dùng cập nhật giá vé của phim
    
    Tham số:
    - ma_phim      : Mã phim cần sửa (chỉ hiển thị, không cho sửa)
    - gia_hien_tai : Giá hiện tại của phim (được load sẵn vào input)
    - trang_thai_hien_tai : Trạng thái hiện tại của phim (được load sẵn vào combobox)
    
    Chức năng:
    - Cho phép người dùng nhập giá mới và chọn trạng thái chiếu
    - Khi xác nhận → Sẽ gọi hàm cap_nhat_phim() từ SV1
    
    Nút chức năng:
    - Cập Nhật : Xác nhận (gọi hàm accept())
    - Hủy      : Đóng dialog (gọi hàm reject())
    """
    def __init__(self, ma_phim, gia_hien_tai, trang_thai_hien_tai="Đang chiếu", parent=None):
        super().__init__(parent)
        self.setWindowTitle(f"Sửa Phim: {ma_phim}")
        self.setGeometry(100, 100, 420, 260)
        
        # Lưu mã phim để sử dụng sau
        self.ma_phim = ma_phim
        
        # ========== LAYOUT FORM ==========
        layout = QFormLayout()
        
        # HIỂN THỊ MÃ PHIM: Chỉ hiển thị, không cho sửa
        layout.addRow(f"Mã Phim: {ma_phim}", QLabel())
        
        # TRƯỜNG NHẬP GIÁ MỚI: QDoubleSpinBox (số thực)
        self.gia_ve = QDoubleSpinBox()
        self.gia_ve.setMaximum(999999)
        self.gia_ve.setMinimum(1)
        self.gia_ve.setDecimals(0)
        self.gia_ve.setValue(gia_hien_tai)  # Load giá hiện tại vào input
        layout.addRow("Giá Vé Mới (VNĐ):", self.gia_ve)

        # TRƯỜNG TRẠNG THÁI: QComboBox để chọn thay vì gõ tay
        self.trang_thai = QComboBox()
        self.trang_thai.addItems(["Đang chiếu", "Sắp chiếu", "Ngừng chiếu"])
        vi_tri = self.trang_thai.findText(trang_thai_hien_tai)
        if vi_tri >= 0:
            self.trang_thai.setCurrentIndex(vi_tri)
        layout.addRow("Trạng Thái:", self.trang_thai)
        
        # ========== LAYOUT NÚT XÁC NHẬN ==========
        button_layout = QHBoxLayout()
        
        # NÚT CẬP NHẬT: Xác nhận cập nhật giá
        btn_ok = QPushButton("Cập Nhật")
        btn_ok.clicked.connect(self.accept)
        button_layout.addWidget(btn_ok)
        
        # NÚT HỦY: Đóng dialog không lưu
        btn_cancel = QPushButton("Hủy")
        btn_cancel.clicked.connect(self.reject)
        button_layout.addWidget(btn_cancel)
        
        layout.addRow(button_layout)
        
        self.setLayout(layout)


# ==============================================================================
#                    CỬA SỔ CHÍNH (GUI)
# ==============================================================================
class QLRapPhimGUI(QMainWindow):
    """
    [MAIN WINDOW] Cửa sổ chính của hệ thống
    
    Khởi tạo:
    1. Load dữ liệu từ file_JSON.json thông qua QuanLyRapPhim
    2. Khởi tạo lớp XuLyLogic để xử lý logic
    3. Tạo 3 tab: Quản Lý Phim, Tính Toán & Tìm Kiếm, Báo Cáo
    4. Hiển thị danh sách phim ban đầu
    
    Dữ liệu hay dùng:
    - self.he_thong: Đối tượng QuanLyRapPhim (quản lý dữ liệu)
    - self.logic   : Đối tượng XuLyLogic (xử lý logic)
    """
    
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Hệ Thống Quản Lý Rạp Chiếu Phim")
        self.setGeometry(100, 100, 1200, 700)

        # Đường dẫn JSON được ghim theo vị trí file GUI.py để chạy từ đâu cũng đọc đúng dữ liệu
        self.duong_dan_json = os.path.join(os.path.dirname(os.path.abspath(__file__)), "file_JSON.json")
        
        # ========== KHỞI TẠO HỆ THỐNG QUẢN LÝ ==========
        # Khởi tạo QuanLyRapPhim từ SV1 → Tự động load dữ liệu từ file_JSON.json
        self.he_thong = QuanLyRapPhim(self.duong_dan_json)
        
        # Khởi tạo XuLyLogic từ SV2 → Passs đối tượng he_thong để xử lý logic
        self.logic = XuLyLogic(self.he_thong)

        # Trạng thái giao diện cho gợi ý tìm kiếm và chọn ghế
        self.ghe_da_chon = set()
        self.ma_phim_hien_tai_ghe = None
        self._bao_cao_doanh_thu_cache = None

        # Bổ sung trạng thái mặc định cho dữ liệu cũ để dùng được bộ lọc nâng cao
        self._dong_bo_trang_thai_mac_dinh()
        self._dong_bo_bao_cao_tu_excel_vao_he_thong()
        self._bao_cao_excel_mtime = self._lay_mtime_bao_cao_excel()
        
        # ========== TẠO GIAO DIỆN ==========
        self.create_ui()
        
    # ~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~
    #               PHẦN 1: TẠO GIAO DIỆN CHÍNH (create_ui)
    # ~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~
    def create_ui(self):
        """
        [PHƯƠNG THỨC] Xây dựng toàn bộ giao diện chính
        
        Cấu trúc:
        ├─ Central Widget (QWidget)
        │  └─ Main Layout (QVBoxLayout)
        │     └─ Tab Widget (QTabWidget)
        │        ├─ Tab 1: Quản Lý Phim
        │        ├─ Tab 2: Tính Toán & Tìm Kiếm
        │        └─ Tab 3: Báo Cáo
        
        Quy trình:
        1. Tạo widget trung tâm và layout chính
        2. Tạo 3 tab với chức năng khác nhau
        3. Thêm tab vào tab widget
        4. Set central widget
        5. Load dữ liệu ban đầu
        """
        
        # Tạo widget trung tâm (sẽ chứa toàn bộ giao diện)
        central_widget = QWidget()
        main_layout = QVBoxLayout()
        
        # Tạo QTabWidget (container chứa nhiều tab/trang)
        self.tabs_widget = QTabWidget()
        
        # ====== TAB 1: TÌM KIẾM / QUẢN LÝ PHIM ======
        tab_tinh_toan = self._create_tab_tinh_toan()
        self.tabs_widget.addTab(tab_tinh_toan, "🔎 Tìm Kiếm")

        # ====== TAB 2: CHỌN GHẾ & TÍNH TIỀN ======
        self.tab_ghe = self._create_tab_chon_ghe_va_tinh_tien()
        self.tabs_widget.addTab(self.tab_ghe, "🎟️ Chọn Ghế & Tính Tiền")
        
        # ====== TAB 3: BÁO CÁO ======
        self.tab_bao_cao = self._create_tab_bao_cao()
        self.tabs_widget.addTab(self.tab_bao_cao, "📈 Báo Cáo")

        # ====== TAB 4: THỐNG KÊ ======
        self.tab_thong_ke = self._create_tab_thong_ke()
        self.tabs_widget.addTab(self.tab_thong_ke, "📊 Thống Kê")

        self.tabs_widget.currentChanged.connect(self._dong_bo_bao_cao_khi_chuyen_tab)
        
        # Thêm tab widget vào layout chính
        main_layout.addWidget(self.tabs_widget)
        
        # Set layout cho widget trung tâm
        central_widget.setLayout(main_layout)
        self.setCentralWidget(central_widget)
        
        # ========== LOAD DỮ LIỆU BAN ĐẦU ==========
        # Tự động load danh sách phim vào bảng khi khởi động
        self.load_danh_sach_phim()

        # Cập nhật trạng thái để xác nhận dữ liệu đã được nạp từ JSON
        self.label_info.setText(f"Đã nạp {len(self.he_thong.danh_sach_phim)} phim từ file JSON.")

        self._khoi_dong_giam_sat_excel()
    
    # ~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~
    #               TAB 2: TÍNH TOÁN & TÌM KIẾM
    # ~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~
    def _create_tab_tinh_toan(self):
        """
          [TAB 1] Giao diện quản lý, tìm kiếm, lọc và sắp xếp phim
        
          Chứa 4 phần chính:

          1. DANH SÁCH PHIM / CRUD:
              - Bảng phim hiện có
              - Thêm / sửa / xóa / tải lại
        
          2. TÌM KIẾM / LỌC / SẮP XẾP PHIM:
              - Nhập: Tên phim, giá tối đa, trạng thái
              - Hàm xử lý: tim_kiem_phim(), loc_phim(), sap_xep_phim() từ SV2
              - Output: Danh sách phim matching (hiển thị trong bảng)
        """
        
        tab_tinh_toan = QWidget()
        tab_tinh_toan_layout = QVBoxLayout()

        # ========== DANH SÁCH PHIM HIỆN CÓ + CRUD ==========
        phim_group = QGroupBox("Danh Sách Phim")
        phim_layout = QVBoxLayout()

        self.table_phim = QTableWidget()
        self.table_phim.setColumnCount(4)
        self.table_phim.setHorizontalHeaderLabels(["Mã Phim", "Tên Phim", "Giá Vé (VNĐ)", "Trạng Thái"])
        self.table_phim.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.table_phim.horizontalHeader().setSectionResizeMode(1, QHeaderView.Stretch)

        phim_button_layout = QHBoxLayout()
        btn_them = QPushButton("➕ Thêm Phim")
        btn_them.clicked.connect(self.them_phim)
        phim_button_layout.addWidget(btn_them)

        btn_sua = QPushButton("✏️ Chỉnh sửa")
        btn_sua.clicked.connect(self.sua_phim)
        phim_button_layout.addWidget(btn_sua)

        btn_xoa = QPushButton("🗑️ Xóa Phim")
        btn_xoa.clicked.connect(self.xoa_phim)
        phim_button_layout.addWidget(btn_xoa)

        btn_reload = QPushButton("🔄 Tải Lại")
        btn_reload.clicked.connect(self.load_danh_sach_phim)
        phim_button_layout.addWidget(btn_reload)

        phim_layout.addWidget(self.table_phim)
        phim_layout.addLayout(phim_button_layout)
        phim_group.setLayout(phim_layout)
        tab_tinh_toan_layout.addWidget(phim_group)
        
        # ========== PHẦN 3: TÌM KIẾM / LỌC NÂNG CAO ==========
        loc_group = QGroupBox("Tìm Kiếm / Lọc Nâng Cao")
        loc_layout = QGridLayout()

        # INPUT: Tên phim cần tìm
        loc_layout.addWidget(QLabel("Tên Phim:"), 0, 0)
        self.input_tim_kiem = QLineEdit()
        self.input_tim_kiem.setPlaceholderText("Nhập mã hoặc tên phim...")
        self.input_tim_kiem.textChanged.connect(self.cap_nhat_goi_y_tim_kiem)
        loc_layout.addWidget(self.input_tim_kiem, 0, 1)

        # INPUT: Giá tối đa
        loc_layout.addWidget(QLabel("Giá Tối Đa:"), 0, 2)
        self.input_gia_toi_da = QDoubleSpinBox()
        self.input_gia_toi_da.setMaximum(999999999)
        self.input_gia_toi_da.setMinimum(0)
        self.input_gia_toi_da.setDecimals(0)
        self.input_gia_toi_da.setValue(0)
        self.input_gia_toi_da.setSpecialValueText("0 = bỏ qua")
        loc_layout.addWidget(self.input_gia_toi_da, 0, 3)

        # INPUT: Trạng thái
        loc_layout.addWidget(QLabel("Trạng Thái:"), 1, 0)
        self.combo_trang_thai_loc = QComboBox()
        self.combo_trang_thai_loc.addItems(["Tất cả", "Đang chiếu", "Sắp chiếu", "Ngừng chiếu"])
        loc_layout.addWidget(self.combo_trang_thai_loc, 1, 1)

        # INPUT: Sắp xếp theo
        loc_layout.addWidget(QLabel("Sắp Xếp Theo:"), 1, 2)
        self.combo_sap_xep = QComboBox()
        self.combo_sap_xep.addItem("Mã Phim", "ma")
        self.combo_sap_xep.addItem("Tên Phim", "ten")
        self.combo_sap_xep.addItem("Giá Vé", "gia")
        loc_layout.addWidget(self.combo_sap_xep, 1, 3)

        # INPUT: Thứ tự sắp xếp
        loc_layout.addWidget(QLabel("Thứ Tự:"), 2, 0)
        self.combo_thu_tu = QComboBox()
        self.combo_thu_tu.addItem("Tăng dần", False)
        self.combo_thu_tu.addItem("Giảm dần", True)
        loc_layout.addWidget(self.combo_thu_tu, 2, 1)

        # NÚT: Lọc/Tìm
        btn_loc = QPushButton("🔎 Lọc / Tìm")
        btn_loc.clicked.connect(self.tim_kiem_phim)
        loc_layout.addWidget(btn_loc, 2, 2)

        # NÚT: Sắp xếp
        btn_sort = QPushButton("↕ Sắp Xếp")
        btn_sort.clicked.connect(self.sap_xep_phim_gui)
        loc_layout.addWidget(btn_sort, 2, 3)

        # NÚT: Đặt lại
        btn_reset = QPushButton("♻ Đặt Lại")
        btn_reset.clicked.connect(self.dat_lai_tim_kiem)
        loc_layout.addWidget(btn_reset, 3, 3)

        loc_group.setLayout(loc_layout)
        tab_tinh_toan_layout.addWidget(loc_group)

        self.table_phim.setSelectionBehavior(QTableWidget.SelectRows)
        self.table_phim.setSelectionMode(QAbstractItemView.SingleSelection)
        self.table_phim.cellDoubleClicked.connect(self.chon_phim_tu_ket_qua_tim_kiem)

        tab_tinh_toan_layout.addWidget(QLabel("💡 Double click vào phim để chọn cho tab ghế"))

        tab_tinh_toan.setLayout(tab_tinh_toan_layout)
        return tab_tinh_toan

    # ~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~
    #               TAB 3: CHỌN GHẾ & TÍNH TIỀN
    # ~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~
    def _create_tab_chon_ghe_va_tinh_tien(self):
        """
        [TAB 3] Giao diện chọn ghế và tính tiền tự động

        Chức năng:
        - Hiển thị phim đang chọn từ tab tìm kiếm
        - Hiển thị số vé theo số ghế đã chọn
        - Tự động tính tổng tiền theo ghế đã chọn
        - Chọn/huỷ chọn ghế và xác nhận lưu vào JSON
        """

        tab_ghe = QWidget()
        layout = QVBoxLayout()

        # ========== THÔNG TIN PHIM ĐANG CHỌN ==========
        thong_tin_group = QGroupBox("Thông Tin Vé")
        thong_tin_layout = QGridLayout()

        thong_tin_layout.addWidget(QLabel("Mã Phim:"), 0, 0)
        self.input_ma = QLineEdit()
        self.input_ma.setReadOnly(True)
        self.input_ma.setPlaceholderText("Chọn phim từ bảng tìm kiếm")
        thong_tin_layout.addWidget(self.input_ma, 0, 1)

        thong_tin_layout.addWidget(QLabel("Tên Phim:"), 0, 2)
        self.input_ten_phim = QLineEdit()
        self.input_ten_phim.setReadOnly(True)
        self.input_ten_phim.setPlaceholderText("Tên phim sẽ tự điền")
        thong_tin_layout.addWidget(self.input_ten_phim, 0, 3)

        thong_tin_layout.addWidget(QLabel("Số Vé:"), 1, 0)
        self.label_so_ve_hien_tai = QLabel("0")
        thong_tin_layout.addWidget(self.label_so_ve_hien_tai, 1, 1)

        thong_tin_layout.addWidget(QLabel("Tổng Tiền:"), 1, 2)
        self.result_tien = QLineEdit()
        self.result_tien.setReadOnly(True)
        self.result_tien.setPlaceholderText("0 VNĐ")
        thong_tin_layout.addWidget(self.result_tien, 1, 3)

        thong_tin_layout.addWidget(QLabel("Chiết Khấu (%):"), 2, 0)
        self.input_phan_tram = QDoubleSpinBox()
        self.input_phan_tram.setMaximum(100)
        self.input_phan_tram.setValue(0)
        self.input_phan_tram.valueChanged.connect(self.tinh_chiet_khau)
        thong_tin_layout.addWidget(self.input_phan_tram, 2, 1)

        btn_chiet = QPushButton("🎟️ Tính Chiết Khấu")
        btn_chiet.clicked.connect(self.tinh_chiet_khau)
        thong_tin_layout.addWidget(btn_chiet, 2, 2)

        thong_tin_layout.addWidget(QLabel("Sau Chiết Khấu:"), 2, 3)
        self.result_chiet = QLineEdit()
        self.result_chiet.setReadOnly(True)
        self.result_chiet.setPlaceholderText("Kết quả...")
        thong_tin_layout.addWidget(self.result_chiet, 2, 4)

        thong_tin_group.setLayout(thong_tin_layout)
        layout.addWidget(thong_tin_group)

        # ========== CHỌN PHIM VÀ TẢI GHẾ ==========
        phim_group = QGroupBox("Chọn Phim Và Sơ Đồ Ghế")
        phim_layout = QHBoxLayout()

        phim_layout.addWidget(QLabel("Phim:"))
        self.combo_phim_ghe = QComboBox()
        self.combo_phim_ghe.currentIndexChanged.connect(self.tai_so_do_ghe)
        phim_layout.addWidget(self.combo_phim_ghe)

        btn_tai_ghe = QPushButton("Tải Ghế")
        btn_tai_ghe.clicked.connect(self.tai_so_do_ghe)
        phim_layout.addWidget(btn_tai_ghe)

        btn_xac_nhan_ghe = QPushButton("Xác Nhận Ghế")
        btn_xac_nhan_ghe.clicked.connect(self.xac_nhan_chon_ghe)
        phim_layout.addWidget(btn_xac_nhan_ghe)

        phim_layout.addStretch()
        phim_group.setLayout(phim_layout)
        layout.addWidget(phim_group)

        # ========== SƠ ĐỒ GHẾ ==========
        self.label_ghe_da_chon = QLabel("Đã chọn: 0 ghế")
        layout.addWidget(self.label_ghe_da_chon)

        self.table_ghe = QTableWidget(10, 10)
        self.table_ghe.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.table_ghe.setSelectionMode(QAbstractItemView.NoSelection)
        self.table_ghe.setHorizontalHeaderLabels([str(i) for i in range(1, 11)])
        self.table_ghe.setVerticalHeaderLabels([chr(65 + i) for i in range(10)])
        self.table_ghe.cellClicked.connect(self.chon_hoac_bo_chon_ghe)
        layout.addWidget(self.table_ghe)

        tab_ghe.setLayout(layout)
        return tab_ghe
    
    # ~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~
    #               TAB 4: BÁOCÁO
    # ~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~
    def _create_tab_bao_cao(self):
        """
        [TAB 3] Giao diện xuất báo cáo
        
        Chức năng:
                - Hiển thị doanh thu theo từng phim của ngày làm việc hệ thống
                - NÚT: Xuất báo cáo vào file Excel doanh thu hiện có
        """
        
        tab_bao_cao = QWidget()
        tab_bao_cao_layout = QVBoxLayout()

        thong_tin_layout = QHBoxLayout()
        self.label_ngay_he_thong = QLabel(f"Ngày hệ thống: {datetime.now().strftime('%Y-%m-%d')}")
        thong_tin_layout.addWidget(self.label_ngay_he_thong)

        thong_tin_layout.addWidget(QLabel("Ngày báo cáo:"))
        self.combo_bao_cao_ngay = QComboBox()
        self.combo_bao_cao_ngay.currentIndexChanged.connect(self._cap_nhat_bao_cao_doanh_thu)
        thong_tin_layout.addWidget(self.combo_bao_cao_ngay)

        thong_tin_layout.addStretch()
        tab_bao_cao_layout.addLayout(thong_tin_layout)
        
        # ========== NÚT XUẤT EXCEL ==========
        # Khi click → Gọi hàm xuat_excel()
        btn_xuat_excel = QPushButton("📊 Xuất Báo Cáo")
        btn_xuat_excel.clicked.connect(self.xuat_excel)
        tab_bao_cao_layout.addWidget(btn_xuat_excel)

        self.label_info = QLabel("Chọn chức năng để bắt đầu...")
        tab_bao_cao_layout.addWidget(self.label_info)

        self.label_tong_bao_cao = QLabel("Đang tải báo cáo...")
        tab_bao_cao_layout.addWidget(self.label_tong_bao_cao)

        self.table_bao_cao = QTableWidget()
        self.table_bao_cao.setColumnCount(4)
        self.table_bao_cao.setHorizontalHeaderLabels(["Mã Phim", "Tên Phim", "Số Vé", "Doanh Thu (VNĐ)"])
        self.table_bao_cao.horizontalHeader().setSectionResizeMode(1, QHeaderView.Stretch)
        self.table_bao_cao.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.table_bao_cao.setSelectionMode(QAbstractItemView.NoSelection)
        tab_bao_cao_layout.addWidget(self.table_bao_cao)
        
        tab_bao_cao_layout.addStretch()  # Thêm khoảng trống để đẩy nút lên trên
        
        tab_bao_cao.setLayout(tab_bao_cao_layout)
        self._cap_nhat_combo_bao_cao_ngay()
        self._cap_nhat_bao_cao_doanh_thu()
        return tab_bao_cao

    # ~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~
    #               TAB 4: THỐNG KÊ BIỂU ĐỒ
    # ~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~
    def _create_tab_thong_ke(self):
        """
        [TAB 4] Giao diện thống kê và biểu đồ

        Chức năng:
        - Vẽ biểu đồ doanh thu theo ngày bằng Seaborn
        - Hiển thị doanh thu của tất cả phim theo ngày được chọn
        - Hiển thị trực tiếp trong GUI bằng Matplotlib canvas
        """

        tab_thong_ke = QWidget()
        tab_thong_ke_layout = QVBoxLayout()

        control_layout = QHBoxLayout()
        control_layout.addWidget(QLabel("Biểu Đồ:"))

        self.combo_bieu_do = QComboBox()
        self.combo_bieu_do.addItem("Doanh Thu Tất Cả Phim", "doanh_thu")
        self.combo_bieu_do.currentIndexChanged.connect(self.ve_bieu_do)
        control_layout.addWidget(self.combo_bieu_do)

        control_layout.addWidget(QLabel("Ngày:"))
        self.combo_ngay_bieu_do = QComboBox()
        self.combo_ngay_bieu_do.currentIndexChanged.connect(self.ve_bieu_do)
        control_layout.addWidget(self.combo_ngay_bieu_do)

        control_layout.addStretch()

        self.chart_canvas = FigureCanvas(Figure(figsize=(8, 5)))
        self.chart_ax = self.chart_canvas.figure.add_subplot(111)

        tab_thong_ke_layout.addLayout(control_layout)
        tab_thong_ke_layout.addWidget(self.chart_canvas)
        tab_thong_ke.setLayout(tab_thong_ke_layout)

        self._cap_nhat_combo_ngay_bieu_do()

        self.ve_bieu_do()
        return tab_thong_ke
    
    # ~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~
    #           PHẦN 2: CÁC PHƯƠNG THỨC XỬ LÝ SỰ KIỆN (EVENT HANDLERS)
    # ~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~
    
    def load_danh_sach_phim(self):
        """
        [PHƯƠNG THỨC] Tải danh sách phim vào bảng
        
        Cơ chế:
        1. Xóa tất cả dòng hiện tại trong bảng
        2. Lặp qua danh sách phim từ self.he_thong.danh_sach_phim
        3. Thêm mỗi phim thành một dòng trong bảng
        
        Dữ liệu từ: self.he_thong.danh_sach_phim (được load từ file JSON)
        
        Gọi bởi:
        - Khi khởi động (__init__)
        - Khi click nút "🔄 Tải Lại"
        - Sau khi thêm/sửa/xóa phim (để refresh bảng)
        """
        
        self.he_thong.nhap_lai_du_lieu()
        self._dat_lai_bo_loc_tim_kiem()
        self._cap_nhat_bang_phim(self.table_phim, self.he_thong.danh_sach_phim)

        if hasattr(self, "chart_canvas"):
            self.ve_bieu_do()
        if hasattr(self, "combo_ngay_bieu_do"):
            self._cap_nhat_combo_ngay_bieu_do()
        if hasattr(self, "combo_bao_cao_ngay"):
            self._cap_nhat_combo_bao_cao_ngay()
            self._cap_nhat_bao_cao_doanh_thu()
        if hasattr(self, "combo_phim_ghe"):
            self.cap_nhat_combo_phim_ghe()
            self.tai_so_do_ghe()

    def _cap_nhat_bang_phim(self, bang, danh_sach_phim):
        """Hiển thị danh sách phim vào một bảng với các cột chuẩn hóa."""
        bang.setRowCount(0)
        for phim in danh_sach_phim:
            row = bang.rowCount()
            bang.insertRow(row)
            bang.setItem(row, 0, QTableWidgetItem(str(phim.get("ma", ""))))
            bang.setItem(row, 1, QTableWidgetItem(str(phim.get("ten", ""))))
            gia = phim.get("gia", 0)
            bang.setItem(row, 2, QTableWidgetItem(f"{float(gia):,.0f}"))
            bang.setItem(row, 3, QTableWidgetItem(str(phim.get("trang_thai", "Đang chiếu"))))

    def _dong_bo_trang_thai_mac_dinh(self):
        """Bổ sung trạng thái mặc định và sơ đồ ghế cho phim cũ."""
        cap_nhat = False
        for phim in self.he_thong.danh_sach_phim:
            if not phim.get("trang_thai"):
                phim["trang_thai"] = "Đang chiếu"
                cap_nhat = True
            ma_phim = phim.get("ma")
            if ma_phim and ma_phim not in self.he_thong.so_do_ghe_ngoi:
                self.he_thong.so_do_ghe_ngoi[ma_phim] = self._tao_ma_tran_ghe_mac_dinh()
                cap_nhat = True
        if cap_nhat:
            self.he_thong.xac_nhan_luu()

    def _duong_dan_bao_cao_excel(self):
        """Trả về đường dẫn file Excel báo cáo doanh thu."""
        return self.duong_dan_json.replace("file_JSON.json", "bao_cao_doanh_thu.xlsx")

    def _is_sheet_ngay(self, ten_sheet):
        """Kiểm tra một tên sheet có đúng định dạng ngày YYYY-MM-DD không."""
        return bool(re.fullmatch(r"\d{4}-\d{2}-\d{2}", str(ten_sheet).strip()))

    def _lay_mtime_bao_cao_excel(self):
        """Lấy thời điểm sửa đổi gần nhất của file Excel doanh thu."""
        duong_dan_file = self._duong_dan_bao_cao_excel()
        if not os.path.exists(duong_dan_file):
            return None
        try:
            return os.path.getmtime(duong_dan_file)
        except OSError:
            return None

    def _chuyen_so_tu_excel(self, gia_tri, mac_dinh=0):
        """Chuyển dữ liệu đọc từ Excel sang số nguyên an toàn."""
        if gia_tri is None or gia_tri == "":
            return mac_dinh
        if isinstance(gia_tri, bool):
            return int(gia_tri)
        if isinstance(gia_tri, (int, float)):
            return int(round(gia_tri))
        chuoi = str(gia_tri).strip().replace(",", "").replace(" ", "")
        if not chuoi:
            return mac_dinh
        try:
            return int(round(float(chuoi)))
        except ValueError:
            chuoi = re.sub(r"[^\d\-]", "", chuoi)
            if chuoi in {"", "-"}:
                return mac_dinh
            try:
                return int(chuoi)
            except ValueError:
                return mac_dinh

    def _khoi_dong_giam_sat_excel(self):
        """Theo dõi file Excel để tự đồng bộ khi workbook bị sửa bên ngoài GUI."""
        if hasattr(self, "_bao_cao_excel_timer"):
            return

        self._bao_cao_excel_timer = QTimer(self)
        self._bao_cao_excel_timer.setInterval(2000)
        self._bao_cao_excel_timer.timeout.connect(self._kiem_tra_cap_nhat_bao_cao_excel)
        self._bao_cao_excel_timer.start()

    def _kiem_tra_cap_nhat_bao_cao_excel(self):
        """Reload dữ liệu báo cáo khi file Excel thay đổi trên đĩa."""
        mtime_hien_tai = self._lay_mtime_bao_cao_excel()
        if mtime_hien_tai is None:
            return
        if self._bao_cao_excel_mtime == mtime_hien_tai:
            return

        self._bao_cao_excel_mtime = mtime_hien_tai
        self._dong_bo_bao_cao_tu_excel_vao_he_thong()
        if hasattr(self, "combo_bao_cao_ngay"):
            self._cap_nhat_combo_bao_cao_ngay()
        if hasattr(self, "table_bao_cao"):
            self._cap_nhat_bao_cao_doanh_thu()
        if hasattr(self, "combo_ngay_bieu_do"):
            self._cap_nhat_combo_ngay_bieu_do()
        if hasattr(self, "chart_canvas"):
            self.ve_bieu_do()

    def _dong_bo_bao_cao_tu_excel_vao_he_thong(self):
        """Đọc báo cáo từ Excel vào bộ nhớ và JSON để GUI đồng bộ với file Excel."""
        duong_dan_file = self._duong_dan_bao_cao_excel()
        if not os.path.exists(duong_dan_file):
            self.he_thong.nhat_ky_doanh_thu = []
            self.he_thong.xac_nhan_luu()
            return []

        workbook = load_workbook(duong_dan_file)
        doanh_thu = []

        for ten_sheet in workbook.sheetnames:
            if not self._is_sheet_ngay(ten_sheet):
                continue

            sheet = workbook[ten_sheet]
            for row in sheet.iter_rows(min_row=3, values_only=True):
                if not row or len(row) < 7:
                    continue
                ngay, gio, ma_phim, ten_phim, so_ve, gia_ve, tong_tien = row[:7]
                if not ngay or not self._is_sheet_ngay(ngay):
                    continue
                if str(ma_phim).strip().lower() in {"tong cong", "tổng cộng"}:
                    continue
                try:
                    doanh_thu.append({
                        "ngay": str(ngay),
                        "gio": str(gio or ""),
                        "phim": str(ma_phim or ""),
                        "ten_phim": str(ten_phim or ""),
                        "so_ve": self._chuyen_so_tu_excel(so_ve),
                        "gia_ve": self._chuyen_so_tu_excel(gia_ve),
                        "tong_tien": self._chuyen_so_tu_excel(tong_tien),
                    })
                except Exception:
                    continue

        self.he_thong.nhat_ky_doanh_thu = doanh_thu
        self.he_thong.xac_nhan_luu()
        self._bao_cao_excel_mtime = self._lay_mtime_bao_cao_excel()
        return doanh_thu

    def _lay_danh_sach_ngay_doanh_thu(self):
        """Trả về danh sách ngày doanh thu hợp lệ từ nhật ký doanh thu thật."""
        danh_sach_ngay = sorted({str(dong.get("ngay", "")).strip() for dong in self.he_thong.nhat_ky_doanh_thu if self._is_sheet_ngay(dong.get("ngay", ""))})
        ngay_hom_nay = datetime.now().strftime("%Y-%m-%d")
        if ngay_hom_nay not in danh_sach_ngay:
            danh_sach_ngay.append(ngay_hom_nay)
            danh_sach_ngay.sort()
        if danh_sach_ngay:
            return danh_sach_ngay
        return [datetime.now().strftime("%Y-%m-%d")]

    def _cap_nhat_combo_ngay_bieu_do(self):
        """Làm mới combobox ngày cho tab thống kê doanh thu."""
        if not hasattr(self, "combo_ngay_bieu_do"):
            return

        ngay_hien_tai = self.combo_ngay_bieu_do.currentData()
        self.combo_ngay_bieu_do.blockSignals(True)
        self.combo_ngay_bieu_do.clear()
        for ngay in self._lay_danh_sach_ngay_doanh_thu():
            self.combo_ngay_bieu_do.addItem(ngay, ngay)

        if ngay_hien_tai:
            vi_tri = self.combo_ngay_bieu_do.findData(ngay_hien_tai)
            if vi_tri >= 0:
                self.combo_ngay_bieu_do.setCurrentIndex(vi_tri)
        self.combo_ngay_bieu_do.blockSignals(False)

    def _tao_du_lieu_bao_cao_doanh_thu(self):
        """Nhóm nhật ký doanh thu thật theo ngày để phục vụ báo cáo và biểu đồ."""
        tong_hop = []
        chi_tiet_theo_ngay = {}
        ngay_hom_nay = datetime.now().strftime("%Y-%m-%d")

        for giao_dich in self.he_thong.nhat_ky_doanh_thu:
            ngay = str(giao_dich.get("ngay", "")).strip()
            if not self._is_sheet_ngay(ngay):
                continue
            chi_tiet_theo_ngay.setdefault(ngay, []).append({
                "Ngay": ngay,
                "Gio": str(giao_dich.get("gio", "")),
                "Ma Phim": str(giao_dich.get("phim", "")),
                "Ten Phim": str(giao_dich.get("ten_phim", "")),
                "So Ve": int(giao_dich.get("so_ve", 0)),
                "Gia Ve": int(giao_dich.get("gia_ve", 0)),
                "Doanh Thu": int(giao_dich.get("tong_tien", 0)),
            })

        for ngay, rows in sorted(chi_tiet_theo_ngay.items()):
            tong_hop.append({
                "Ngay": ngay,
                "So Giao Dich": len(rows),
                "Tong Ve": sum(int(row.get("So Ve", 0)) for row in rows),
                "Doanh Thu": sum(int(row.get("Doanh Thu", 0)) for row in rows),
            })

        if ngay_hom_nay not in chi_tiet_theo_ngay:
            chi_tiet_theo_ngay[ngay_hom_nay] = []
            tong_hop.append({
                "Ngay": ngay_hom_nay,
                "So Giao Dich": 0,
                "Tong Ve": 0,
                "Doanh Thu": 0,
            })

        tong_hop.sort(key=lambda dong: dong["Ngay"])
        chi_tiet_theo_ngay = dict(sorted(chi_tiet_theo_ngay.items()))

        return tong_hop, chi_tiet_theo_ngay

    def _rut_gon_ten_phim(self, ten_phim, do_dai=16):
        """Rút gọn tên phim để hiển thị gọn trên biểu đồ."""
        ten_phim = str(ten_phim).strip()
        if not ten_phim:
            return ""
        return shorten(ten_phim, width=do_dai, placeholder="...")

    def _lay_bao_cao_theo_ngay(self, ngay):
        """Tạo bảng doanh thu theo từng phim cho một ngày cụ thể."""
        _, chi_tiet_theo_ngay = self._tao_du_lieu_bao_cao_doanh_thu()
        rows = chi_tiet_theo_ngay.get(ngay, [])

        tong_theo_phim = {}
        so_ve_theo_phim = {}
        for row in rows:
            ten_phim = row.get("Ten Phim", "")
            tong_theo_phim[ten_phim] = tong_theo_phim.get(ten_phim, 0) + int(row.get("Doanh Thu", 0))
            so_ve_theo_phim[ten_phim] = so_ve_theo_phim.get(ten_phim, 0) + int(row.get("So Ve", 0))

        bang_bao_cao = []
        for phim in self.he_thong.danh_sach_phim:
            ten_phim = phim.get("ten", "")
            bang_bao_cao.append({
                "Ma Phim": phim.get("ma", ""),
                "Ten Phim": ten_phim,
                "So Ve": so_ve_theo_phim.get(ten_phim, 0),
                "Doanh Thu": tong_theo_phim.get(ten_phim, 0),
            })

        return bang_bao_cao

    def _cap_nhat_bao_cao_doanh_thu(self):
        """Cập nhật tab báo cáo theo ngày làm việc hiện tại."""
        if not hasattr(self, "table_bao_cao") or not hasattr(self, "combo_bao_cao_ngay"):
            return

        ngay_chon = self.combo_bao_cao_ngay.currentData()
        if not ngay_chon:
            self.table_bao_cao.setRowCount(0)
            return

        bang_bao_cao = self._lay_bao_cao_theo_ngay(ngay_chon)
        self.table_bao_cao.setRowCount(0)

        tong_doanh_thu = 0
        tong_so_ve = 0
        for dong in bang_bao_cao:
            row = self.table_bao_cao.rowCount()
            self.table_bao_cao.insertRow(row)
            self.table_bao_cao.setItem(row, 0, QTableWidgetItem(str(dong["Ma Phim"])))
            self.table_bao_cao.setItem(row, 1, QTableWidgetItem(str(dong["Ten Phim"])))
            self.table_bao_cao.setItem(row, 2, QTableWidgetItem(f"{int(dong['So Ve'])}"))
            self.table_bao_cao.setItem(row, 3, QTableWidgetItem(f"{int(dong['Doanh Thu']):,}"))
            tong_doanh_thu += int(dong["Doanh Thu"])
            tong_so_ve += int(dong["So Ve"])

        if hasattr(self, "label_tong_bao_cao"):
            self.label_tong_bao_cao.setText(
                f"Ngày làm việc: {ngay_chon} | Tổng vé: {tong_so_ve} | Tổng doanh thu: {tong_doanh_thu:,} VNĐ"
            )

    def _cap_nhat_combo_bao_cao_ngay(self):
        """Đồng bộ combobox ngày trong tab báo cáo theo dữ liệu hệ thống."""
        if not hasattr(self, "combo_bao_cao_ngay"):
            return

        ngay_he_thong = datetime.now().strftime("%Y-%m-%d")
        ngay_hien_tai = self.combo_bao_cao_ngay.currentData()
        self.combo_bao_cao_ngay.blockSignals(True)
        self.combo_bao_cao_ngay.clear()
        for ngay in self._lay_danh_sach_ngay_doanh_thu():
            self.combo_bao_cao_ngay.addItem(ngay, ngay)

        vi_tri = self.combo_bao_cao_ngay.findData(ngay_he_thong)
        if vi_tri < 0 and ngay_hien_tai:
            vi_tri = self.combo_bao_cao_ngay.findData(ngay_hien_tai)
        if vi_tri < 0 and self.combo_bao_cao_ngay.count() > 0:
            vi_tri = 0
        if vi_tri >= 0:
            self.combo_bao_cao_ngay.setCurrentIndex(vi_tri)
        self.combo_bao_cao_ngay.blockSignals(False)

    def _dong_bo_bao_cao_khi_chuyen_tab(self, index):
        """Làm mới báo cáo khi người dùng chuyển sang tab Báo Cáo hoặc Thống Kê."""
        widget_hien_tai = self.tabs_widget.widget(index)
        if widget_hien_tai not in {getattr(self, "tab_bao_cao", None), getattr(self, "tab_thong_ke", None)}:
            return

        self._dong_bo_bao_cao_tu_excel_vao_he_thong()
        if widget_hien_tai == getattr(self, "tab_bao_cao", None):
            self._cap_nhat_combo_bao_cao_ngay()
            self._cap_nhat_bao_cao_doanh_thu()
        if widget_hien_tai == getattr(self, "tab_thong_ke", None):
            self._cap_nhat_combo_ngay_bieu_do()
            self.ve_bieu_do()

    def _ghi_nhan_doanh_thu_xac_nhan(self, ma_phim, ten_phim, so_ve, tong_tien):
        """Ghi nhận doanh thu sau khi xác nhận ghế để báo cáo cập nhật ngay."""
        ngay_hien_tai = datetime.now().strftime("%Y-%m-%d")
        gio_hien_tai = datetime.now().strftime("%H:%M")
        giao_dich = {
            "ngay": ngay_hien_tai,
            "gio": gio_hien_tai,
            "phim": ma_phim,
            "ten_phim": ten_phim,
            "so_ve": int(so_ve),
            "gia_ve": int(tong_tien // so_ve) if so_ve else 0,
            "tong_tien": int(tong_tien),
        }
        self.he_thong.nhat_ky_doanh_thu.append(giao_dich)
        self.he_thong.xac_nhan_luu()
        self._luu_bao_cao_vao_excel(ngay_hien_tai)

        if hasattr(self, "combo_bao_cao_ngay"):
            self._cap_nhat_combo_bao_cao_ngay()
        if hasattr(self, "table_bao_cao") and hasattr(self, "combo_bao_cao_ngay"):
            if self.combo_bao_cao_ngay.currentData() == ngay_hien_tai:
                self._cap_nhat_bao_cao_doanh_thu()
        if hasattr(self, "label_tong_bao_cao"):
            self.label_tong_bao_cao.setText(f"Đã cập nhật báo cáo ngày {ngay_hien_tai} từ ghế đã xác nhận")

    def _dat_doanh_thu_hom_nay_ve_0(self):
        """Xóa toàn bộ doanh thu hiện có của hôm nay để chỉ ghi mới khi xác nhận ghế."""
        if getattr(self, "_da_reset_doanh_thu_hom_nay", False):
            return

        ngay_hom_nay = datetime.now().strftime("%Y-%m-%d")
        so_luong_truoc = len(self.he_thong.nhat_ky_doanh_thu)
        self.he_thong.nhat_ky_doanh_thu = [
            dong for dong in self.he_thong.nhat_ky_doanh_thu
            if str(dong.get("ngay", "")).strip() != ngay_hom_nay
        ]

        if len(self.he_thong.nhat_ky_doanh_thu) != so_luong_truoc:
            self.he_thong.xac_nhan_luu()

        self._luu_bao_cao_vao_excel(ngay_hom_nay)

    def _luu_bao_cao_vao_excel(self, ngay_bao_cao=None):
        """Ghi báo cáo doanh thu thật vào file Excel hiện có và đồng bộ từ workbook."""
        duong_dan_file = self._duong_dan_bao_cao_excel()

        workbook = load_workbook(duong_dan_file) if os.path.exists(duong_dan_file) else Workbook()
        if "Sheet" in workbook.sheetnames and len(workbook.sheetnames) == 1:
            del workbook["Sheet"]

        tong_hop, chi_tiet_theo_ngay = self._tao_du_lieu_bao_cao_doanh_thu()
        if ngay_bao_cao is None:
            ngay_bao_cao = datetime.now().strftime("%Y-%m-%d")

        if ngay_bao_cao not in chi_tiet_theo_ngay:
            chi_tiet_theo_ngay[ngay_bao_cao] = []
        if not any(dong["Ngay"] == ngay_bao_cao for dong in tong_hop):
            tong_hop.append({
                "Ngay": ngay_bao_cao,
                "So Giao Dich": len(chi_tiet_theo_ngay.get(ngay_bao_cao, [])),
                "Tong Ve": sum(int(row.get("So Ve", 0)) for row in chi_tiet_theo_ngay.get(ngay_bao_cao, [])),
                "Doanh Thu": sum(int(row.get("Doanh Thu", 0)) for row in chi_tiet_theo_ngay.get(ngay_bao_cao, [])),
            })
            tong_hop.sort(key=lambda dong: dong["Ngay"])

        for ten_sheet_tong_hop in ["TongHop", "Báo Cáo"]:
            if ten_sheet_tong_hop in workbook.sheetnames:
                del workbook[ten_sheet_tong_hop]
        for ten_sheet in list(workbook.sheetnames):
            if self._is_sheet_ngay(ten_sheet):
                del workbook[ten_sheet]
        sheet_bao_cao = workbook.create_sheet("TongHop")

        tieu_de_fill = PatternFill("solid", fgColor="1F4E78")
        tieu_de_font = Font(color="FFFFFF", bold=True)
        canh_giua = Alignment(horizontal="center", vertical="center")

        sheet_bao_cao.merge_cells("A1:D1")
        sheet_bao_cao["A1"] = f"BÁO CÁO DOANH THU TỔNG HỢP"
        sheet_bao_cao["A1"].fill = tieu_de_fill
        sheet_bao_cao["A1"].font = tieu_de_font
        sheet_bao_cao["A1"].alignment = canh_giua
        sheet_bao_cao.append(["Ngày", "Số Giao Dịch", "Tổng Vé", "Doanh Thu (VNĐ)"])
        for cell in sheet_bao_cao[2]:
            cell.fill = tieu_de_fill
            cell.font = tieu_de_font
            cell.alignment = canh_giua
        for dong in tong_hop:
            sheet_bao_cao.append([dong["Ngay"], dong["So Giao Dich"], dong["Tong Ve"], dong["Doanh Thu"]])

        for ngay, rows in chi_tiet_theo_ngay.items():
            sheet = workbook.create_sheet(title=ngay)
            sheet.merge_cells("A1:G1")
            sheet["A1"] = f"BÁO CÁO DOANH THU NGÀY {ngay}"
            sheet["A1"].fill = tieu_de_fill
            sheet["A1"].font = tieu_de_font
            sheet["A1"].alignment = canh_giua
            sheet.append(["Ngày", "Giờ", "Mã Phim", "Tên Phim", "Số Vé", "Giá Vé", "Doanh Thu"])
            for cell in sheet[2]:
                cell.fill = tieu_de_fill
                cell.font = tieu_de_font
                cell.alignment = canh_giua
            tong_ngay = 0
            for row in rows:
                sheet.append([row["Ngay"], row["Gio"], row["Ma Phim"], row["Ten Phim"], row["So Ve"], row["Gia Ve"], row["Doanh Thu"]])
                tong_ngay += int(row["Doanh Thu"])
            dong_tong_ngay = sheet.max_row + 1
            sheet.cell(dong_tong_ngay, 6, "Tổng cộng")
            sheet.cell(dong_tong_ngay, 7, tong_ngay)
            sheet.cell(dong_tong_ngay, 6).font = Font(bold=True)
            sheet.cell(dong_tong_ngay, 7).font = Font(bold=True)
            for cot in ["A", "B", "C", "D", "E", "F", "G"]:
                sheet.column_dimensions[cot].width = 18 if cot != "D" else 28

        workbook.save(duong_dan_file)
        self._bao_cao_excel_mtime = self._lay_mtime_bao_cao_excel()
        if hasattr(self, "label_tong_bao_cao"):
            self.label_tong_bao_cao.setText(f"Đã đồng bộ báo cáo Excel từ nhật ký doanh thu thật")
        return duong_dan_file

    def _tao_ma_tran_ghe_mac_dinh(self):
        """Tạo ma trận ghế 10x10 mặc định."""
        return [["0" for _ in range(10)] for _ in range(10)]

    def cap_nhat_goi_y_tim_kiem(self, text=""):
        """Cập nhật danh sách phim hiện có theo mã phim hoặc tên phim đang nhập."""
        if not hasattr(self, "table_phim"):
            return

        ket_qua = self._lay_danh_sach_phim_da_loc(text)
        self._cap_nhat_bang_phim(self.table_phim, ket_qua)

    def chon_phim_tu_ket_qua_tim_kiem(self, row, column):
        """Double click vào kết quả để chọn phim và chuyển sang tab ghế."""
        if not hasattr(self, "table_phim"):
            return

        item_ma = self.table_phim.item(row, 0)
        item_ten = self.table_phim.item(row, 1)
        if item_ma is None:
            return
        ma_phim = item_ma.text().strip()
        ten_phim = item_ten.text().strip() if item_ten is not None else ""

        if ten_phim:
            self.cap_nhat_phim_da_chon(ma_phim, ten_phim)

        if hasattr(self, "tabs_widget") and hasattr(self, "tab_ghe"):
            self.tabs_widget.setCurrentWidget(self.tab_ghe)

    def cap_nhat_phim_da_chon(self, ma_phim, ten_phim):
        """Gán phim được chọn lên thanh trên và đồng bộ khu chọn ghế."""
        self._cap_nhat_thong_tin_phim_hien_tai(ma_phim)

        if hasattr(self, "combo_phim_ghe"):
            vi_tri = self.combo_phim_ghe.findData(ma_phim)
            if vi_tri >= 0:
                self.combo_phim_ghe.setCurrentIndex(vi_tri)
        self.tai_so_do_ghe()

    def cap_nhat_combo_phim_ghe(self):
        """Đồng bộ danh sách phim vào combobox chọn ghế."""
        if not hasattr(self, "combo_phim_ghe"):
            return

        phim_hien_tai = self.combo_phim_ghe.currentData()
        self.combo_phim_ghe.blockSignals(True)
        self.combo_phim_ghe.clear()
        for phim in self.he_thong.danh_sach_phim:
            self.combo_phim_ghe.addItem(f"{phim.get('ma', '')} - {phim.get('ten', '')}", phim.get("ma", ""))

        if phim_hien_tai:
            vi_tri = self.combo_phim_ghe.findData(phim_hien_tai)
            if vi_tri >= 0:
                self.combo_phim_ghe.setCurrentIndex(vi_tri)
        self.combo_phim_ghe.blockSignals(False)

    def _cap_nhat_thong_tin_phim_hien_tai(self, ma_phim):
        """Đồng bộ mã phim và tên phim ở phần trên theo mã phim đang chọn."""
        if not ma_phim:
            return

        ten_phim = ""
        for phim in self.he_thong.danh_sach_phim:
            if phim.get("ma") == ma_phim:
                ten_phim = phim.get("ten", "")
                break

        if hasattr(self, "input_ma"):
            self.input_ma.setText(ma_phim)
        if hasattr(self, "input_ten_phim"):
            self.input_ten_phim.setText(ten_phim)

    def _lay_phim_theo_ma(self, ma_phim):
        """Trả về thông tin phim theo mã phim."""
        for phim in self.he_thong.danh_sach_phim:
            if phim.get("ma") == ma_phim:
                return phim
        return None

    def _phim_dang_ngung_chieu(self, ma_phim):
        """Kiểm tra phim có đang ở trạng thái ngừng chiếu hay không."""
        phim = self._lay_phim_theo_ma(ma_phim)
        return phim is not None and phim.get("trang_thai") == "Ngừng chiếu"

    def tai_so_do_ghe(self, *args):
        """Tải sơ đồ ghế của phim đang chọn ra bảng ghế."""
        if not hasattr(self, "combo_phim_ghe") or not hasattr(self, "table_ghe"):
            return

        ma_phim = self.combo_phim_ghe.currentData()
        if not ma_phim:
            return

        self.ma_phim_hien_tai_ghe = ma_phim
        self._cap_nhat_thong_tin_phim_hien_tai(ma_phim)
        if ma_phim not in self.he_thong.so_do_ghe_ngoi:
            self.he_thong.so_do_ghe_ngoi[ma_phim] = self._tao_ma_tran_ghe_mac_dinh()
            self.he_thong.xac_nhan_luu()

        phim_ngung_chieu = self._phim_dang_ngung_chieu(ma_phim)

        self.ghe_da_chon.clear()
        self.table_ghe.setEnabled(not phim_ngung_chieu)
        self.cap_nhat_thong_tin_ve()

        ma_tran = self.he_thong.so_do_ghe_ngoi.get(ma_phim, self._tao_ma_tran_ghe_mac_dinh())
        for hang in range(10):
            for cot in range(10):
                self._cap_nhat_o_ghe(hang, cot, ma_tran[hang][cot], da_chon=False)

        if phim_ngung_chieu:
            self.label_ghe_da_chon.setText("Đã chọn: 0 ghế - phim này đang ngừng chiếu")
            QMessageBox.information(self, "Phim ngừng chiếu", "Phim này đã ngừng chiếu nên không thể chọn ghế.")

    def cap_nhat_thong_tin_ve(self):
        """Cập nhật số vé và tổng tiền theo số ghế đang chọn."""
        so_ve = len(self.ghe_da_chon)
        if hasattr(self, "label_so_ve_hien_tai"):
            self.label_so_ve_hien_tai.setText(f"Số vé: {so_ve}")
        self.tinh_tong_tien()
        self.tinh_chiet_khau()

    def _cap_nhat_o_ghe(self, hang, cot, trang_thai, da_chon=False):
        """Cập nhật màu và nhãn cho một ô ghế."""
        item = self.table_ghe.item(hang, cot)
        if item is None:
            item = QTableWidgetItem()
            self.table_ghe.setItem(hang, cot, item)

        item.setText(f"{chr(65 + hang)}{cot + 1}")
        item.setTextAlignment(Qt.AlignCenter)

        if trang_thai == "1":
            item.setBackground(QBrush(QColor(140, 50, 50)))
            item.setForeground(QBrush(QColor(255, 255, 255)))
        elif da_chon:
            item.setBackground(QBrush(QColor(180, 140, 40)))
            item.setForeground(QBrush(QColor(255, 255, 255)))
        else:
            item.setBackground(QBrush(QColor(60, 60, 60)))
            item.setForeground(QBrush(QColor(255, 255, 255)))

    def _cap_nhat_giao_dien_ghe(self):
        """Tô lại toàn bộ sơ đồ ghế theo các ghế đã chọn."""
        if not self.ma_phim_hien_tai_ghe:
            return

        ma_tran = self.he_thong.so_do_ghe_ngoi.get(self.ma_phim_hien_tai_ghe, self._tao_ma_tran_ghe_mac_dinh())
        for hang in range(10):
            for cot in range(10):
                self._cap_nhat_o_ghe(hang, cot, ma_tran[hang][cot], da_chon=(hang, cot) in self.ghe_da_chon)
        self.cap_nhat_thong_tin_ve()

    def chon_hoac_bo_chon_ghe(self, hang, cot):
        """Bật/tắt chọn một ghế trên sơ đồ."""
        if not self.ma_phim_hien_tai_ghe:
            QMessageBox.warning(self, "Lỗi", "Vui lòng chọn phim trước khi chọn ghế!")
            return

        if self._phim_dang_ngung_chieu(self.ma_phim_hien_tai_ghe):
            QMessageBox.warning(self, "Lỗi", "Phim này đang ngừng chiếu nên không thể chọn ghế.")
            return

        ma_tran = self.he_thong.so_do_ghe_ngoi.get(self.ma_phim_hien_tai_ghe)
        if not ma_tran:
            QMessageBox.warning(self, "Lỗi", "Không tìm thấy sơ đồ ghế cho phim này!")
            return

        if ma_tran[hang][cot] == "1":
            QMessageBox.information(self, "Ghế đã đặt", "Ghế này đã được đặt trước.")
            return

        ghe = (hang, cot)
        if ghe in self.ghe_da_chon:
            self.ghe_da_chon.remove(ghe)
        else:
            self.ghe_da_chon.add(ghe)

        self._cap_nhat_giao_dien_ghe()

    def xac_nhan_chon_ghe(self):
        """Lưu ghế đã chọn vào JSON như ghế đã đặt."""
        if not self.ma_phim_hien_tai_ghe:
            QMessageBox.warning(self, "Lỗi", "Chưa chọn phim để đặt ghế!")
            return
        if self._phim_dang_ngung_chieu(self.ma_phim_hien_tai_ghe):
            QMessageBox.warning(self, "Lỗi", "Phim này đang ngừng chiếu nên không thể xác nhận ghế.")
            return
        if not self.ghe_da_chon:
            QMessageBox.warning(self, "Lỗi", "Chưa chọn ghế nào!")
            return

        so_ve_da_dat = len(self.ghe_da_chon)
        tong_tien_da_dat = self.logic.tinh_tong_tien(self.ma_phim_hien_tai_ghe, so_ve_da_dat)
        tong_tien_thuc_nhan = tong_tien_da_dat
        if hasattr(self, "result_chiet"):
            chiet_text = self.result_chiet.text().strip()
            chiet_so = int(re.sub(r"[^\d]", "", chiet_text) or 0)
            if chiet_so > 0:
                tong_tien_thuc_nhan = chiet_so
        ten_phim = ""
        for phim in self.he_thong.danh_sach_phim:
            if phim.get("ma") == self.ma_phim_hien_tai_ghe:
                ten_phim = phim.get("ten", "")
                break

        ma_tran = self.he_thong.so_do_ghe_ngoi.get(self.ma_phim_hien_tai_ghe, self._tao_ma_tran_ghe_mac_dinh())
        for hang, cot in self.ghe_da_chon:
            ma_tran[hang][cot] = "1"

        self.he_thong.so_do_ghe_ngoi[self.ma_phim_hien_tai_ghe] = ma_tran
        self.he_thong.xac_nhan_luu()
        self._ghi_nhan_doanh_thu_xac_nhan(self.ma_phim_hien_tai_ghe, ten_phim, so_ve_da_dat, tong_tien_thuc_nhan)
        self.ghe_da_chon.clear()
        self._cap_nhat_giao_dien_ghe()
        QMessageBox.information(self, "Thành Công", "Đã lưu các ghế đã chọn vào file JSON.")
    
    # ========== PHẦN ĐẦU 1: QUẢN LÝ PHIM (CRUD) ==========
    
    def them_phim(self):
        """
        [HÀM SỰ KIỆN] Xử lý sự kiện khi click nút "➕ Thêm Phim"
        
        Bước:
        1. Tạo và hiển thị dialog ThemPhimDialog
        2. Nếu người dùng nhấp "Thêm" (accepted):
           a. Lấy dữ liệu từ dialog (mã, tên, giá)
           b. Kiểm tra dữ liệu hợp lệ (không được trống)
           c. Gọi self.he_thong.them_phim_moi() từ SV1 để thêm
           d. Nếu thành công → Refresh bảng + Hiển thị thông báo
           e. Nếu thất bại (mã trùng) → Hiển thị lỗi
        
        Hàm SV1 dùng: QuanLyRapPhim.them_phim_moi(ma_phim, ten_phim, gia_ve)
        - Return: True (thành công), False (mã trùng)
        """
        
        try:
            dialog = ThemPhimDialog(self)
            if dialog.exec() != QDialog.Accepted:
                return

            ma = dialog.ma_phim.text().strip().upper()
            ten = " ".join(dialog.ten_phim.text().strip().split())
            gia = dialog.gia_ve.value()
            trang_thai = dialog.trang_thai.currentText()

            if not ma or not ten:
                QMessageBox.warning(self, "Lỗi", "Vui lòng nhập đầy đủ thông tin!")
                return
            if not ma.isalnum():
                QMessageBox.warning(self, "Lỗi", "Mã phim chỉ nên gồm chữ và số, không có khoảng trắng.")
                return
            if gia <= 0:
                QMessageBox.warning(self, "Lỗi", "Giá vé phải lớn hơn 0.")
                return

            if self.he_thong.them_phim_moi(ma, ten, gia):
                for phim in self.he_thong.danh_sach_phim:
                    if phim.get("ma") == ma:
                        phim["trang_thai"] = trang_thai
                        break
                self.he_thong.xac_nhan_luu()
                self.load_danh_sach_phim()
                QMessageBox.information(self, "Thành Công", f"Đã thêm phim: {ten}")
            else:
                QMessageBox.warning(self, "Lỗi", f"Mã phim '{ma}' đã tồn tại!")
        except Exception as exc:
            QMessageBox.critical(self, "Lỗi hệ thống", f"Không thể thêm phim: {exc}")
    
    def sua_phim(self):
        """
        [HÀM SỰ KIỆN] Xử lý sự kiện khi click nút "✏️ Sửa Giá"
        
        Bước:
        1. Lấy dòng hiện tại được chọn trong bảng
        2. Kiểm tra xem có dòng nào được chọn không
        3. Lấy mã phim và giá hiện tại từ dòng
        4. Tạo và hiển thị dialog SuaPhimDialog
        5. Nếu người dùng nhấp "Cập Nhật":
           a. Gọi self.he_thong.cap_nhat_phim() từ SV1
           b. Refresh bảng + Hiển thị thông báo
        
        Hàm SV1 dùng: QuanLyRapPhim.cap_nhat_phim(ma_phim, gia_moi)
        - Return: True (thành công), False (không tìm thấy mã)
        """
        
        try:
            row = self.table_phim.currentRow()
            if row < 0:
                QMessageBox.warning(self, "Cảnh báo", "Vui lòng chọn phim cần sửa!")
                return

            ma_phim_item = self.table_phim.item(row, 0)
            gia_phim_item = self.table_phim.item(row, 2)
            trang_thai_item = self.table_phim.item(row, 3)
            if ma_phim_item is None or gia_phim_item is None:
                QMessageBox.warning(self, "Lỗi", "Dòng phim không hợp lệ.")
                return

            ma_phim = ma_phim_item.text().strip().upper()
            gia_cu = float(gia_phim_item.text().replace(',', ''))
            trang_thai_cu = trang_thai_item.text().strip() if trang_thai_item is not None else "Đang chiếu"

            dialog = SuaPhimDialog(ma_phim, gia_cu, trang_thai_cu, self)
            if dialog.exec() != QDialog.Accepted:
                return

            gia_moi = dialog.gia_ve.value()
            trang_thai_moi = dialog.trang_thai.currentText()
            if gia_moi <= 0:
                QMessageBox.warning(self, "Lỗi", "Giá vé phải lớn hơn 0.")
                return

            if self.he_thong.cap_nhat_phim(ma_phim, gia_moi):
                for phim in self.he_thong.danh_sach_phim:
                    if phim.get("ma") == ma_phim:
                        phim["trang_thai"] = trang_thai_moi
                        break
                self.he_thong.xac_nhan_luu()
                self.load_danh_sach_phim()
                QMessageBox.information(self, "Thành Công", f"Đã cập nhật phim {ma_phim}")
            else:
                QMessageBox.warning(self, "Lỗi", f"Không tìm thấy phim mã {ma_phim} để cập nhật.")
        except Exception as exc:
            QMessageBox.critical(self, "Lỗi hệ thống", f"Không thể cập nhật phim: {exc}")
    
    def xoa_phim(self):
        """
        [HÀM SỰ KIỆN] Xử lý sự kiện khi click nút "🗑️ Xóa Phim"
        
        Bước:
        1. Lấy dòng hiện tại được chọn
        2. Kiểm tra xem có dòng nào được chọn
        3. Lấy mã phim và tên phim từ dòng
        4. Hiển thị dialog xác nhận "Bạn có chắc chắn muốn xóa?"
        5. Nếu người dùng chọn "Yes":
           a. Gọi self.he_thong.xoa_phim() từ SV1
           b. Refresh bảng + Hiển thị thông báo
        
        Hàm SV1 dùng: QuanLyRapPhim.xoa_phim(ma_phim)
        - Return: True (thành công), False (không tìm thấy)
        """
        
        try:
            row = self.table_phim.currentRow()
            if row < 0:
                QMessageBox.warning(self, "Cảnh báo", "Vui lòng chọn phim cần xóa!")
                return

            ma_phim_item = self.table_phim.item(row, 0)
            ten_phim_item = self.table_phim.item(row, 1)
            if ma_phim_item is None or ten_phim_item is None:
                QMessageBox.warning(self, "Lỗi", "Dòng phim không hợp lệ.")
                return

            ma_phim = ma_phim_item.text().strip().upper()
            ten_phim = ten_phim_item.text().strip()

            reply = QMessageBox.question(
                self, "Xác Nhận",
                f"Bạn có chắc chắn muốn xóa phim '{ten_phim}'?",
                QMessageBox.Yes | QMessageBox.No
            )

            if reply == QMessageBox.Yes and self.he_thong.xoa_phim(ma_phim):
                self.load_danh_sach_phim()
                QMessageBox.information(self, "Thành Công", "Đã xóa phim")
        except Exception as exc:
            QMessageBox.critical(self, "Lỗi hệ thống", f"Không thể xóa phim: {exc}")
    
    # ========== PHẦN 2: TÍNH TOÁN (SỬ DỤNG HÀM TỪ SV2) ==========
    
    def tinh_tong_tien(self):
        """
        [HÀM] Tính tổng tiền tự động theo số ghế đã chọn.
        """
        
        try:
            if not hasattr(self, "result_tien"):
                return 0

            ma = self.input_ma.text().strip().upper() if hasattr(self, "input_ma") else ""
            so_ve = len(self.ghe_da_chon)

            if not ma or so_ve == 0:
                self.result_tien.setText("0 VNĐ")
                return 0

            tong = self.logic.tinh_tong_tien(ma, so_ve)
            self.result_tien.setText(f"{tong:,.0f} VNĐ")
            return tong
        except Exception as exc:
            QMessageBox.critical(self, "Lỗi hệ thống", f"Không thể tính tổng tiền: {exc}")
            return 0
    
    def tinh_chiet_khau(self):
        """
        [HÀM SỰ KIỆN] Xử lý tính chiết khấu
        
        Bước:
        1. Lấy tổng tiền đã tự cập nhật và phần trăm chiết khấu
        2. Gọi self.logic.tinh_chiet_khau() từ XuLyLogic (SV2)
        3. Hiển thị kết quả trong result_chiet
        
        Hàm SV2 dùng: XuLyLogic.tinh_chiet_khau(tong, phan_tram)
        - Công thức: Tiền sau chiết khấu = Tổng tiền - (Tổng tiền × Chiết khấu %)
        - Return: Tiền sau chiết khấu
        """
        
        try:
            if not hasattr(self, "result_chiet"):
                return 0

            tong_text = self.result_tien.text().strip() if hasattr(self, "result_tien") else ""
            tong = int(re.sub(r"[^\d]", "", tong_text) or 0)
            phan_tram = self.input_phan_tram.value() if hasattr(self, "input_phan_tram") else 0

            if tong <= 0:
                self.result_chiet.setText("0 VNĐ")
                return 0

            result = self.logic.tinh_chiet_khau(tong, phan_tram)
            self.result_chiet.setText(f"{result:,.0f} VNĐ")
            return result
        except Exception as exc:
            QMessageBox.critical(self, "Lỗi hệ thống", f"Không thể tính chiết khấu: {exc}")
            return 0
    
    # ========== PHẦN 3: TÌM KIẾM (SỬ DỤNG HÀM TỪ SV2) ==========
    
    def tim_kiem_phim(self):
        """
        [HÀM SỰ KIỆN] Xử lý tìm kiếm phim
        
        Bước:
        1. Lấy tên phim cần tìm từ input field
        2. Kiểm tra input không được trống
        3. Gọi self.logic.tim_kiem_phim() từ XuLyLogic (SV2)
        4. Hiển thị kết quả trực tiếp trên bảng phim duy nhất self.table_phim
        
        Hàm SV2 dùng: XuLyLogic.tim_kiem_phim(ten=None, gia_max=None)
        - Tìm kiếm phim theo tên (case-insensitive)
        - Có thể kết hợp với gia_max để lọc theo giá
        - Return: Danh sách phim tìm được
        """
        
        try:
            ket_qua = self._lay_danh_sach_phim_da_loc()
            self._cap_nhat_bang_phim(self.table_phim, ket_qua)

            if not ket_qua:
                QMessageBox.information(self, "Kết Quả", "Không tìm thấy phim nào!")
        except Exception as exc:
            QMessageBox.critical(self, "Lỗi hệ thống", f"Không thể tìm kiếm/lọc phim: {exc}")

    def sap_xep_phim_gui(self):
        """Sắp xếp phim theo tiêu chí người dùng chọn rồi áp dụng bộ lọc hiện tại."""
        try:
            key = self.combo_sap_xep.currentData()
            reverse = bool(self.combo_thu_tu.currentData())
            danh_sach_da_loc = self._lay_danh_sach_phim_da_loc()
            ma_hop_le = {phim.get("ma") for phim in danh_sach_da_loc}
            danh_sach = self.logic.sap_xep_phim(key=key, reverse=reverse)
            ket_qua = [phim for phim in danh_sach if phim.get("ma") in ma_hop_le]
            self._cap_nhat_bang_phim(self.table_phim, ket_qua)

            if not ket_qua:
                QMessageBox.information(self, "Kết Quả", "Không có dữ liệu phù hợp để sắp xếp.")
        except Exception as exc:
            QMessageBox.critical(self, "Lỗi hệ thống", f"Không thể sắp xếp phim: {exc}")

    def dat_lai_tim_kiem(self):
        """Đặt lại toàn bộ điều kiện lọc/sắp xếp và hiển thị lại toàn bộ phim."""
        self._dat_lai_bo_loc_tim_kiem()
        self.load_danh_sach_phim()

    def _dat_lai_bo_loc_tim_kiem(self):
        """Đưa toàn bộ ô lọc/tìm kiếm về trạng thái mặc định."""
        if hasattr(self, "input_tim_kiem"):
            self.input_tim_kiem.clear()
        if hasattr(self, "input_gia_toi_da"):
            self.input_gia_toi_da.setValue(0)
        if hasattr(self, "combo_trang_thai_loc"):
            self.combo_trang_thai_loc.setCurrentIndex(0)
        if hasattr(self, "combo_sap_xep"):
            self.combo_sap_xep.setCurrentIndex(0)
        if hasattr(self, "combo_thu_tu"):
            self.combo_thu_tu.setCurrentIndex(0)

    def _lay_danh_sach_phim_da_loc(self, tu_khoa=None):
        """Lấy danh sách phim sau khi áp dụng tìm kiếm và lọc từ các hàm logic có sẵn."""
        tu_khoa_hien_tai = self.input_tim_kiem.text().strip() if tu_khoa is None else str(tu_khoa).strip()
        gia_max = self.input_gia_toi_da.value() if hasattr(self, "input_gia_toi_da") else 0
        gia_max = None if gia_max <= 0 else gia_max
        trang_thai = self.combo_trang_thai_loc.currentText() if hasattr(self, "combo_trang_thai_loc") else "Tất cả"

        ket_qua = self.logic.tim_kiem_phim(ten=tu_khoa_hien_tai or None, gia_max=gia_max)
        if trang_thai != "Tất cả":
            ma_hop_le = {
                phim.get("ma")
                for phim in self.logic.loc_phim(trang_thai)
            }
            ket_qua = [phim for phim in ket_qua if phim.get("ma") in ma_hop_le]

        return ket_qua

    def ve_bieu_do(self):
        """Vẽ biểu đồ thống kê theo lựa chọn của người dùng."""
        try:
            self.chart_ax.clear()
            loai = self.combo_bieu_do.currentData()
            sns.set_theme(style="whitegrid")

            if loai == "doanh_thu":
                tong_hop, chi_tiet_theo_ngay = self._tao_du_lieu_bao_cao_doanh_thu()
                if not chi_tiet_theo_ngay:
                    self.chart_ax.text(0.5, 0.5, "Chưa có dữ liệu doanh thu", ha="center", va="center")
                else:
                    ngay_chon = self.combo_ngay_bieu_do.currentData() if hasattr(self, "combo_ngay_bieu_do") else None
                    if not ngay_chon:
                        ngay_chon = next(iter(chi_tiet_theo_ngay.keys()))

                    rows = chi_tiet_theo_ngay.get(ngay_chon, [])
                    if rows:
                        df = pd.DataFrame(rows)
                        tong_theo_phim = df.groupby("Ten Phim", as_index=False)["Doanh Thu"].sum()
                        tat_ca_phim = [phim.get("ten", "") for phim in self.he_thong.danh_sach_phim if phim.get("ten")]
                        tong_theo_phim = (
                            tong_theo_phim.set_index("Ten Phim")
                            .reindex(tat_ca_phim, fill_value=0)
                            .reset_index()
                            .rename(columns={"index": "Ten Phim"})
                        )
                        tong_theo_phim["Ten Rut Gon"] = tong_theo_phim["Ten Phim"].apply(self._rut_gon_ten_phim)
                        sns.barplot(data=tong_theo_phim, x="Ten Rut Gon", y="Doanh Thu", ax=self.chart_ax, color="#3b82f6")
                        self.chart_ax.set_title(f"Doanh Thu Theo Ngay - {ngay_chon}")
                        self.chart_ax.set_xlabel("Phim")
                        self.chart_ax.set_ylabel("Doanh Thu (VNĐ)")
                        self.chart_ax.yaxis.set_major_locator(MultipleLocator(200000))
                        self.chart_ax.yaxis.set_major_formatter(StrMethodFormatter("{x:,.0f}"))
                        muc_tren = int(tong_theo_phim["Doanh Thu"].max()) if not tong_theo_phim.empty else 0
                        muc_tren = ((muc_tren + 199999) // 200000) * 200000 if muc_tren > 0 else 200000
                        self.chart_ax.set_ylim(0, muc_tren)
                        self.chart_ax.tick_params(axis="x", rotation=60)
                        for label in self.chart_ax.get_xticklabels():
                            label.set_ha("right")
                    else:
                        self.chart_ax.text(0.5, 0.5, "Khong co du lieu cho ngay da chon", ha="center", va="center")

            self.chart_canvas.figure.tight_layout()
            self.chart_canvas.draw()
        except Exception as exc:
            QMessageBox.critical(self, "Lỗi hệ thống", f"Không thể vẽ biểu đồ: {exc}")
    
    # ========== PHẦN 4: XUẤT BÁO CÁO ==========
    
    def xuat_excel(self):
        """
        [HÀM SỰ KIỆN] Xử lý xuất báo cáo Excel
        
        Bước:
        1. Cập nhật báo cáo vào chính file Excel doanh thu hiện có
        2. Nếu sheet ngày cần xuất đã có thì ghi đè, chưa có thì tạo mới
        3. Hiển thị thông báo kết quả
        """
        
        try:
            self._dong_bo_bao_cao_tu_excel_vao_he_thong()
            ngay_bao_cao = self.combo_bao_cao_ngay.currentData() if hasattr(self, "combo_bao_cao_ngay") else None
            duong_dan_file = self._luu_bao_cao_vao_excel(ngay_bao_cao)
            if duong_dan_file and os.path.exists(duong_dan_file):
                try:
                    os.startfile(duong_dan_file)
                except OSError:
                    pass
            QMessageBox.information(self, "Xuất báo cáo", f"Đã xuất báo cáo ra Excel: {duong_dan_file}")
        except Exception as exc:
            QMessageBox.critical(self, "Lỗi hệ thống", f"Không thể xuất báo cáo: {exc}")


# ==============================================================================
#                    PHƯƠNG THỨC MAIN - CHẠY ỨNG DỤNG
# ==============================================================================
def main():
    """
    [HÀM MAIN] Khởi động ứng dụng GUI
    
    Bước:
    1. Tạo QApplication (ứng dụng Qt chính)
    2. Tạo cửa sổ QLRapPhimGUI (cửa sổ chính)
    3. Hiển thị cửa sổ
    4. Chạy event loop (chờ và xử lý sự kiện)
    """
    
    # Tạo ứng dụng Qt
    app = QApplication(sys.argv)
    
    # Tạo cửa sổ chính
    window = QLRapPhimGUI()
    
    # Hiển thị cửa sổ
    window.show()
    
    # Chạy event loop (vòng lặp chính của ứng dụng)
    # Ứng dụng sẽ chạy cho đến khi người dùng đóng cửa sổ
    sys.exit(app.exec())


# ==============================================================================
#                    ENTRY POINT
# ==============================================================================
if __name__ == "__main__":
    # Khi file này được chạy trực tiếp (không phải import)
    # → Gọi hàm main() để khởi động ứng dụng
    main()
