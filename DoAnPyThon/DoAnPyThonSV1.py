import json
import pandas as pd
import os
# lưu trữ cơ sở 
class LuuTruCoSo:
    def __init__(self, duong_dan_file):
        self.duong_dan_file = duong_dan_file

#lưu dữ liệu
    def luu_du_lieu(self, du_lieu):
        try:
            with open(self.duong_dan_file, 'w', encoding='utf-8') as f:
                json.dump(du_lieu, f, ensure_ascii=False, indent=4)
            return True
        except Exception as e:
            print(f" Lỗi khi lưu file: {e}")
            return False
        
#đọc dữ liệu
    def doc_du_lieu(self):
        if not os.path.exists(self.duong_dan_file) or os.stat(self.duong_dan_file).st_size == 0:
            return {"phim": [], "doanh_thu": [], "ma_tran_ghe": {}}
        try:
            with open(self.duong_dan_file, 'r', encoding='utf-8') as f:
                return json.load(f)
        except Exception:
            return {"phim": [], "doanh_thu": [], "ma_tran_ghe": {}}
# tạo lớp con tên Quản lý rạp chiếu phim dựa trên lớp cha lưu trữ cơ sở dữ liệu
class QuanLyRapPhim(LuuTruCoSo):
    def __init__(self, duong_dan_file='file_JSON.json'):
        super().__init__(duong_dan_file)
        self.danh_sach_phim = []     
        self.nhat_ky_doanh_thu = [] 
        self.so_do_ghe_ngoi = {} 
        self.nhap_lai_du_lieu()
#nhập lại dữ liệu
    def nhap_lai_du_lieu(self):
        du_lieu_tho = self.doc_du_lieu() 
        self.danh_sach_phim = du_lieu_tho.get("phim", [])
        self.nhat_ky_doanh_thu = du_lieu_tho.get("doanh_thu", [])
        self.so_do_ghe_ngoi = du_lieu_tho.get("ma_tran_ghe", {})
# xác nhận lại nội dung trước khi lưu dữ liệu
    def xac_nhan_luu(self):
        du_lieu_tong = {
            "phim": self.danh_sach_phim,
            "doanh_thu": self.nhat_ky_doanh_thu,
            "ma_tran_ghe": self.so_do_ghe_ngoi
        }
        self.luu_du_lieu(du_lieu_tong)
# thêm 1 bộ phim mới
    def them_phim_moi(self, ma_phim, ten_phim, gia_ve):
      
        for p in self.danh_sach_phim:
            if p['ma'] == ma_phim:
                print(f"Lỗi: Mã phim '{ma_phim}' đã tồn tại. Không thể thêm trùng!")
                return False

        moi = {"ma": ma_phim, "ten": ten_phim, "gia": gia_ve}
        self.danh_sach_phim.append(moi)
        so_hang, so_cot = 10, 10
        self.so_do_ghe_ngoi[ma_phim] = [["0" for _ in range(so_cot)] for _ in range(so_hang)]
        
        self.xac_nhan_luu()
        print(f"Đã thêm phim: {ten_phim} (Phòng 100 ghế)")
        return True

    def cap_nhat_phim(self, ma_phim, gia_moi):
        for p in self.danh_sach_phim:
            if p['ma'] == ma_phim:
                p['gia'] = gia_moi
                self.xac_nhan_luu()
                print(f"Đã sửa giá phim {ma_phim} thành {gia_moi:,} VNĐ")
                return True
        print(f"Không tìm thấy mã phim {ma_phim} để cập nhật.")
        return False

    def xoa_phim(self, ma_phim):
        if not any(p['ma'] == ma_phim for p in self.danh_sach_phim):
            print(f"Mã phim {ma_phim} không tồn tại để xóa.")
            return False

        self.danh_sach_phim = [p for p in self.danh_sach_phim if p['ma'] != ma_phim]
        if ma_phim in self.so_do_ghe_ngoi:
            del self.so_do_ghe_ngoi[ma_phim]
        self.xac_nhan_luu()
        print(f"Đã xóa sạch dữ liệu phim mã: {ma_phim}")
        return True
# xuất file Excel
    def xuat_excel_doanh_thu(self):
        if self.nhat_ky_doanh_thu:
            try:
                df = pd.DataFrame(self.nhat_ky_doanh_thu)
                df.to_excel("bao_cao_doanh_thu.xlsx", index=False, engine='openpyxl')
                print("Đã xuất file bao_cao_doanh_thu.xlsx thành công!")
            except Exception as e:
                print(f"Lỗi khi xuất Excel: {e}. Hãy cài 'pip install openpyxl'")
        else:
            print("Chưa có dữ liệu doanh thu để xuất.")
