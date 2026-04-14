# -*- coding: utf-8 -*-
"""
Sinh viên 2 - Logic Developer
"""

from datetime import datetime
from DoAnPyThonSV1 import QuanLyRapPhim   # import lớp SV1 (đúng tên file SV1)

class XuLyLogic:
    def __init__(self, he_thong):
        self.he_thong = he_thong   # liên kết với lớp QuanLyRapPhim (SV1)

    # ===== Logic nghiệp vụ =====
    def tinh_tong_tien(self, ma_phim, so_ve):
        for p in self.he_thong.danh_sach_phim:
            if p['ma'] == ma_phim:
                return p['gia'] * so_ve
        return 0

    def tinh_chiet_khau(self, tong, phan_tram):
        return tong - tong * phan_tram/100

    def tinh_luong_thuong(self, luong_co_ban, doanh_thu, he_so_thuong=0.05):
        return luong_co_ban + doanh_thu * he_so_thuong

    def quy_doi_tien_te(self, so_tien, ty_gia):
        return so_tien * ty_gia

    def tinh_ngay_het_han(self, ngay_mua, so_ngay_hieu_luc=7):
        d = datetime.strptime(ngay_mua, "%Y-%m-%d")
        het_han = d.replace(day=d.day + so_ngay_hieu_luc)
        return het_han.strftime("%Y-%m-%d")

    # ===== Thuật toán =====
    def tim_kiem_phim(self, ten=None, gia_max=None):
        return [p for p in self.he_thong.danh_sach_phim
                if (ten is None or ten.lower() in p['ten'].lower())
                and (gia_max is None or p['gia'] <= gia_max)]

    def sap_xep_phim(self, key='gia', reverse=False):
        return sorted(self.he_thong.danh_sach_phim, key=lambda x: x[key], reverse=reverse)

    def loc_phim(self, trang_thai):
        return [p for p in self.he_thong.danh_sach_phim if p.get('trang_thai') == trang_thai]

    # ===== Tiện ích hệ thống =====
    def dang_nhap(self, ds_tk, user, pwd):
        return any(tk['user'] == user and tk['pwd'] == pwd for tk in ds_tk)

    def dang_ky(self, ds_tk, user, pwd):
        if any(tk['user'] == user for tk in ds_tk):
            print("Tài khoản đã tồn tại!")
            return False
        ds_tk.append({'user':user,'pwd':pwd})
        return True

    def kiem_tra_du_lieu_phim(self, phim):
        return phim['gia'] > 0 and phim['ten'] != ""


# ===== Chạy thử =====
if __name__ == "__main__":
    he_thong = QuanLyRapPhim()   # từ SV1
    logic = XuLyLogic(he_thong)
    ds_tk = [{'user':'admin','pwd':'123'}]

    # thêm dữ liệu mẫu để test
 
