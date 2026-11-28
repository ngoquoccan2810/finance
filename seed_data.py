"""
seed_data.py - Chuyển file Excel kế hoạch (v6) thành 6 sheet dữ liệu của app.

Cách dùng:
  python seed_data.py Ke_Hoach.xlsx --out du_lieu_khoi_tao.xlsx      # tạo file để Import vào Google Sheets
  python seed_data.py Ke_Hoach.xlsx --push                           # đẩy thẳng lên Google Sheets (cần secrets)
"""
from __future__ import annotations

import argparse

import openpyxl
import pandas as pd

import core as C

# Lịch kỳ hụi 10 ngày: ngày đóng trong tháng và mức đóng mỗi kỳ (suy ra từ file Excel: 5,25tr/tháng = 3 x 1,75tr)
HUI10_NGAY = (10, 20, 30)
HUI10_MUC = 1_750_000


def _num(v):
    return 0 if v in (None, "") else float(v)


def build_seed(xlsx_path: str) -> dict[str, pd.DataFrame]:
    wb = openpyxl.load_workbook(xlsx_path)  # các ô nhập liệu đều là hằng số, không cần giá trị cache
    ws_q = wb["Tong_Quan_Kich_Ban_B"]
    ws_m = wb["Dong_Tien_Hang_Thang"]
    ws_s = wb["Danh_Muc_So_TK"]

    p = {r: ws_q.cell(r, 2).value for r in range(6, 16)}
    cfg_rows = [
        ("LUONG", "Lương thực lãnh", p[6], "VNĐ/tháng", "Vào ngày LUONG_NGAY mỗi tháng"),
        ("LUONG_NGAY", "Ngày nhận lương", 5, "ngày", ""),
        ("SINH_HOAT", "Sinh hoạt & xe điện", p[7], "VNĐ/tháng", "Phân bổ đều theo ngày trong tháng"),
        ("AIA", "Bảo hiểm AIA", p[8], "VNĐ/tháng", ""),
        ("AIA_NGAY", "Ngày đóng AIA", 5, "ngày", "GIẢ ĐỊNH - sửa theo thực tế"),
        ("TRA_GOP", "Trả góp xe máy", p[9], "VNĐ/tháng", "Còn 15tr / 5 tháng"),
        ("TRA_GOP_NGAY", "Ngày trả góp", 5, "ngày", "GIẢ ĐỊNH - sửa theo thực tế"),
        ("TRA_GOP_DEN", "Trả góp đến hết tháng", "2027-04-30", "ngày", "Tự ngắt từ 05/2027"),
        ("TIEN_DAU_KY", "Tiền mặt đầu kỳ", p[10], "VNĐ", ""),
        ("NGAY_DAU_KY", "Ngày bắt đầu kỳ kế hoạch", "2026-12-01", "ngày", ""),
        ("NGAY_KET_THUC", "Ngày kết thúc kế hoạch", "2028-03-31", "ngày", ""),
        ("DEM_HUI", "Đệm hốt hụi (tiền về)", p[11], "ngày", "Ngày hốt + 2"),
        ("DEM_DAO_HAN", "Đệm đáo hạn sổ tiết kiệm", p[12], "ngày", "Ngày đáo hạn + 2"),
        ("LS_1T", "Lãi suất 1 tháng", p[13], "năm", "x 30/365"),
        ("LS_3T", "Lãi suất 3 tháng", p[14], "năm", "x 91/365"),
        ("LS_6T", "Lãi suất 6 tháng", p[15], "năm", "x 182/365"),
        ("NGUONG_AN_TOAN", "Ngưỡng an toàn tối thiểu của quỹ", 1_000_000, "VNĐ", "Cảnh báo đỏ khi quỹ thấp hơn mức này"),
        ("VON_HUI_TRUOC_KY", "Vốn hụi đã đóng trước ngày đầu kỳ", 0, "VNĐ", "Nhập nếu muốn tính vào tài sản ròng"),
    ]
    cfg = pd.DataFrame(cfg_rows, columns=C.SHEETS["1_Cau_Hinh"])

    # ---- Kế hoạch định kỳ + lịch hụi (đọc từng dòng tháng 6..21) ----
    plan_rows, lich_rows = [], []
    c = C.Cfg()
    n = {"H5": 0, "H3": 0, "H10": 0}

    def add(ma_day, ky, ngay_dong, loai, so_tien, hot=False, ghi=""):
        n[ma_day] += 1
        ngay_ve = ngay_dong + pd.Timedelta(days=2 if hot else 0)
        lich_rows.append(dict(Ma_ky=f"{ma_day}-{n[ma_day]:03d}", Ma_day=ma_day, Ky_thu=ky,
                              Ngay_dong_du_kien=ngay_dong, Ngay_tien_ve_du_kien=ngay_ve, Loai=loai,
                              So_tien_du_kien=so_tien, So_tien_thuc_te=None,
                              Trang_thai="Chưa hốt" if hot else "Chưa đóng", Ghi_chu=ghi))

    for r in range(6, 22):
        m = pd.Timestamp(datetime_from_label(ws_m.cell(r, 1).value))
        y, mo = m.year, m.month
        plan_rows.append(dict(Thang=m, Luong=p[6], Sinh_hoat=_num(ws_m.cell(r, 4).value),
                              BH_AIA=_num(ws_m.cell(r, 5).value), Tra_gop=_num(ws_m.cell(r, 6).value)))
        ky5 = (ws_m.cell(r, 2).value or "").replace("Kỳ ", "")
        d15, d20 = C.clip_day(y, mo, 15), C.clip_day(y, mo, 20)
        # Hụi 5tr (ngày 15; hốt về +2)
        if _num(ws_m.cell(r, 11).value):
            add("H5", ky5, d15, "Đóng sống", _num(ws_m.cell(r, 11).value), ghi="3 chân x 4,3tr khi chưa hốt (theo Excel)")
        if _num(ws_m.cell(r, 12).value):
            add("H5", ky5, d15, "Đóng chết", _num(ws_m.cell(r, 12).value))
        if _num(ws_m.cell(r, 13).value):
            add("H5", ky5, d15, "Hốt hụi", _num(ws_m.cell(r, 13).value), hot=True)
        # Hụi 3tr (ngày 20; hốt về +2)
        if _num(ws_m.cell(r, 7).value):
            add("H3", "", d20, "Đóng sống", _num(ws_m.cell(r, 7).value), ghi="Gộp sống + chết theo Excel")
        if _num(ws_m.cell(r, 8).value):
            add("H3", "", d20, "Hốt hụi", _num(ws_m.cell(r, 8).value), hot=True)
        # Hụi 10 ngày (10/20/30; hốt về +2)
        tong10 = _num(ws_m.cell(r, 9).value)
        so_ky = int(round(tong10 / HUI10_MUC)) if tong10 else 0
        for i in range(so_ky):
            add("H10", "", C.clip_day(y, mo, HUI10_NGAY[i]), "Đóng sống", tong10 / so_ky, ghi="Gộp sống + chết theo Excel")
        if _num(ws_m.cell(r, 10).value):
            add("H10", "", d20, "Hốt hụi", _num(ws_m.cell(r, 10).value), hot=True, ghi="GIẢ ĐỊNH khui ngày 20 - sửa theo thực tế")

    plan = pd.DataFrame(plan_rows)
    lich = pd.DataFrame(lich_rows)

    ds = pd.DataFrame([
        dict(Ma_day="H5", Ten_day="Hụi 5tr", So_chan=3, Tien_moi_phan=5_000_000, Ngay_dong="15", Dem_ngay=2, Trang_thai="Đang chạy"),
        dict(Ma_day="H3", Ten_day="Hụi 3tr", So_chan=3, Tien_moi_phan=3_000_000, Ngay_dong="20", Dem_ngay=2, Trang_thai="Đang chạy"),
        dict(Ma_day="H10", Ten_day="Hụi 10 ngày", So_chan=1, Tien_moi_phan=HUI10_MUC, Ngay_dong="10;20;30", Dem_ngay=2,
             Trang_thai="Đang chạy"),
    ])

    # ---- Sổ tiết kiệm (kế hoạch trong Excel -> trạng thái "Kế hoạch") ----
    cfg_obj = C.load_cfg(cfg)
    books = []
    for r in range(6, 25):
        ma, mo_, kh, goc = (ws_s.cell(r, k).value for k in (1, 2, 4, 7))
        ls = {1: cfg_obj.ls1, 3: cfg_obj.ls3, 6: cfg_obj.ls6}[int(kh)]
        b = C.new_book(ma, pd.Timestamp(mo_), int(kh), goc, ls, cfg_obj, trang_thai="Kế hoạch",
                       muc_dich=ws_s.cell(r, 11).value or "")
        books.append(b)
    so = pd.DataFrame(books)

    return {
        "1_Cau_Hinh": cfg,
        "2_Giao_Dich_Thuc_Te": pd.DataFrame(columns=C.SHEETS["2_Giao_Dich_Thuc_Te"]),
        "3_Danh_Sach_Hui": ds,
        "4_Lich_Ky_Hui": lich,
        "5_So_Tiet_Kiem": pd.DataFrame(columns=C.SHEETS["5_So_Tiet_Kiem"]),
        "_Tham_Khao_So_Excel_Cu": so,
        "6_Ke_Hoach_Dinh_Ky": plan,
    }


def datetime_from_label(label: str):
    mm, yy = str(label).split("/")
    return pd.Timestamp(int(yy), int(mm), 1)


to_text_frame = C.to_text_frame


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("xlsx")
    ap.add_argument("--out", help="Ghi ra file .xlsx để import vào Google Sheets")
    ap.add_argument("--push", action="store_true", help="Đẩy thẳng lên Google Sheets (đọc từ .streamlit/secrets.toml)")
    a = ap.parse_args()
    seed = build_seed(a.xlsx)
    if a.out:
        with pd.ExcelWriter(a.out, engine="openpyxl") as w:
            for k, v in seed.items():
                to_text_frame(k if k in C.SHEETS else "5_So_Tiet_Kiem", v).to_excel(w, sheet_name=k, index=False)
        print("Đã ghi", a.out)
    if a.push:
        from storage import get_store_from_toml
        store = get_store_from_toml()
        for k, v in seed.items():
            if k not in C.SHEETS:
                continue
            store.write(k, to_text_frame(k, v))
            print("Đã đẩy", k, len(v), "dòng")
