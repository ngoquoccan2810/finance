"""
core.py - Logic nghiệp vụ thuần (không phụ thuộc Streamlit) để dễ kiểm thử.

Quy ước:
- Mọi ngày là pd.Timestamp đã chuẩn hóa (00:00).
- Số tiền: VNĐ, dương = tiền vào quỹ, âm = tiền ra khỏi quỹ (trong bảng sự kiện).
- "Quỹ thanh khoản" = tiền mặt + tài khoản thanh toán (chưa gửi sổ).
- Snapshot số dư được tính tại ĐẦU NGÀY `as_of`; mọi sự kiện từ ngày `as_of` trở đi là dự phóng.
"""
from __future__ import annotations

import calendar
import math
import uuid
from dataclasses import dataclass
from datetime import datetime

import pandas as pd
from dateutil.relativedelta import relativedelta

# ----------------------------------------------------------------------------
# 1. SCHEMA 6 SHEET
# ----------------------------------------------------------------------------
SHEETS: dict[str, list[str]] = {
    "1_Cau_Hinh": ["Ma", "Hang_muc", "Gia_tri", "Don_vi", "Ghi_chu"],
    "2_Giao_Dich_Thuc_Te": ["Ma_GD", "Ngay", "Loai", "Nhom", "So_tien", "Nguon", "Ghi_chu"],
    "3_Danh_Sach_Hui": ["Ma_day", "Ten_day", "So_chan", "Tien_moi_phan", "Ngay_dong", "Dem_ngay", "Trang_thai"],
    "4_Lich_Ky_Hui": ["Ma_ky", "Ma_day", "Ky_thu", "Ngay_dong_du_kien", "Ngay_tien_ve_du_kien", "Loai",
                      "So_tien_du_kien", "So_tien_thuc_te", "Trang_thai", "Ghi_chu"],
    "5_So_Tiet_Kiem": ["Ma_so", "Ngay_mo", "Ky_han", "So_ngay_tinh", "Ngay_dao_han_goc", "Ngay_tien_ve",
                       "Goc", "Lai_suat", "Lai_du_kien", "Trang_thai", "Muc_dich"],
    "6_Ke_Hoach_Dinh_Ky": ["Thang", "Luong", "Sinh_hoat", "BH_AIA", "Tra_gop"],
}
DATE_COLS = {
    "2_Giao_Dich_Thuc_Te": ["Ngay"],
    "4_Lich_Ky_Hui": ["Ngay_dong_du_kien", "Ngay_tien_ve_du_kien"],
    "5_So_Tiet_Kiem": ["Ngay_mo", "Ngay_dao_han_goc", "Ngay_tien_ve"],
    "6_Ke_Hoach_Dinh_Ky": ["Thang"],
}
NUM_COLS = {
    "2_Giao_Dich_Thuc_Te": ["So_tien"],
    "3_Danh_Sach_Hui": ["So_chan", "Tien_moi_phan", "Dem_ngay"],
    "4_Lich_Ky_Hui": ["So_tien_du_kien", "So_tien_thuc_te"],
    "5_So_Tiet_Kiem": ["Ky_han", "So_ngay_tinh", "Goc", "Lai_suat", "Lai_du_kien"],
    "6_Ke_Hoach_Dinh_Ky": ["Luong", "Sinh_hoat", "BH_AIA", "Tra_gop"],
}

# Nhóm danh mục giao dịch
N_LUONG, N_SH, N_BH, N_TG = "Lương", "Sinh hoạt & xe điện", "Bảo hiểm", "Trả góp"
N_HUI, N_TK, N_GUI, N_TATTOAN, N_LAI, N_KHAC = "Hụi", "Tiết kiệm", "Gửi tiết kiệm", "Tất toán tiết kiệm", "Lãi tiết kiệm", "Khác"
NHOM_THU = [N_LUONG, N_HUI, N_LAI, N_KHAC]
NHOM_CHI = [N_SH, N_BH, N_TG, N_HUI, N_KHAC]
NHOM_CHUYEN = [N_GUI, N_TATTOAN]
LOAI_TX = ["Thu", "Chi", "Chuyển quỹ"]
NGUON = ["Tiền mặt", "Tài khoản"]

# Nhóm báo cáo của bảng dòng tiền tháng
G_LUONG, G_SH, G_AIA, G_TG = "Lương", "Sinh hoạt & xe", "BH AIA", "Trả góp xe"
G_DONG, G_HOT = "Đóng hụi", "Hốt hụi"
G_MO, G_DAOHAN = "Gửi sổ TK", "Sổ TK đáo hạn"
G_KHAC = "Thu/chi khác"

DONE_HUI = {"Đã đóng", "Đã hốt"}
SO_NGAY = {1: 30, 3: 91, 6: 182}


# ----------------------------------------------------------------------------
# 2. TIỆN ÍCH NGÀY / TIỀN
# ----------------------------------------------------------------------------
def parse_date(x) -> pd.Timestamp:
    """Nhận ISO, dd/mm/yyyy, datetime hoặc serial Google Sheets -> Timestamp chuẩn hóa."""
    if x is None or x is pd.NaT:
        return pd.NaT
    if isinstance(x, float) and math.isnan(x):
        return pd.NaT
    if isinstance(x, (pd.Timestamp, datetime)) or hasattr(x, "year"):
        return pd.Timestamp(x).normalize()
    if isinstance(x, (int, float)):
        return pd.Timestamp("1899-12-30") + pd.Timedelta(days=int(x))
    s = str(x).strip()
    if not s:
        return pd.NaT
    if s.isdigit() and len(s) == 5:
        return pd.Timestamp("1899-12-30") + pd.Timedelta(days=int(s))
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%Y-%m", "%m/%Y"):
        try:
            return pd.Timestamp(datetime.strptime(s, fmt))
        except ValueError:
            continue
    return pd.NaT


def edate(d: pd.Timestamp, months: int) -> pd.Timestamp:
    """Giống EDATE của Excel (cắt về cuối tháng nếu cần)."""
    return pd.Timestamp(d + relativedelta(months=months)).normalize()


def clip_day(y: int, m: int, d: int) -> pd.Timestamp:
    return pd.Timestamp(y, m, min(int(d), calendar.monthrange(y, m)[1]))


def floor_k(x: float, unit: int = 100_000) -> int:
    return int(max(0, math.floor(x / unit) * unit))


def tinh_lai(goc: float, lai_suat: float, so_ngay: int) -> int:
    """Lãi = Gốc × Lãi suất × Số ngày / 365 (làm tròn đồng)."""
    return int(round(goc * lai_suat * so_ngay / 365))


def new_id(prefix: str) -> str:
    return f"{prefix}-{datetime.now():%y%m%d%H%M%S}-{uuid.uuid4().hex[:4]}"


def fmt_vnd(x) -> str:
    if x is None or (isinstance(x, float) and math.isnan(x)):
        return "-"
    return f"{x:,.0f}".replace(",", ".")


def fmt_trieu(x) -> str:
    return f"{x / 1e6:,.2f} tr".replace(",", "X").replace(".", ",").replace("X", ".")


def normalize(name: str, df: pd.DataFrame) -> pd.DataFrame:
    """Đưa DataFrame đọc từ Sheet về đúng cột và kiểu dữ liệu."""
    cols = SHEETS[name]
    df = df.copy() if df is not None else pd.DataFrame()
    for c in cols:
        if c not in df.columns:
            df[c] = None
    df = df[cols]
    for c in DATE_COLS.get(name, []):
        df[c] = df[c].map(parse_date)
        df[c] = pd.to_datetime(df[c])
    for c in NUM_COLS.get(name, []):
        df[c] = pd.to_numeric(df[c], errors="coerce")
    for c in cols:
        if c not in DATE_COLS.get(name, []) + NUM_COLS.get(name, []):
            df[c] = df[c].where(df[c].notna(), "").astype(str).replace({"nan": "", "None": ""})
    return df.reset_index(drop=True)


# ----------------------------------------------------------------------------
# 3. CẤU HÌNH
# ----------------------------------------------------------------------------
@dataclass
class Cfg:
    luong: float = 14_000_000
    luong_ngay: int = 5
    sinh_hoat: float = 2_000_000
    aia: float = 1_000_000
    aia_ngay: int = 5
    tra_gop: float = 3_000_000
    tra_gop_ngay: int = 5
    tra_gop_den: pd.Timestamp = pd.Timestamp("2027-04-30")
    tien_dau_ky: float = 33_500_000
    ngay_dau_ky: pd.Timestamp = pd.Timestamp("2026-12-01")
    ngay_ket_thuc: pd.Timestamp = pd.Timestamp("2028-03-31")
    dem_hui: int = 2
    dem_so: int = 2
    ls1: float = 0.038
    ls3: float = 0.042
    ls6: float = 0.052
    nguong: float = 1_000_000
    von_hui_truoc: float = 0

    def lai_suat(self, ky_han: int) -> float:
        return {1: self.ls1, 3: self.ls3, 6: self.ls6}.get(int(ky_han), self.ls1)


CFG_KEYS = {  # Ma -> (thuộc tính Cfg, kiểu)
    "LUONG": ("luong", float), "LUONG_NGAY": ("luong_ngay", int),
    "SINH_HOAT": ("sinh_hoat", float), "AIA": ("aia", float), "AIA_NGAY": ("aia_ngay", int),
    "TRA_GOP": ("tra_gop", float), "TRA_GOP_NGAY": ("tra_gop_ngay", int), "TRA_GOP_DEN": ("tra_gop_den", "date"),
    "TIEN_DAU_KY": ("tien_dau_ky", float), "NGAY_DAU_KY": ("ngay_dau_ky", "date"),
    "NGAY_KET_THUC": ("ngay_ket_thuc", "date"),
    "DEM_HUI": ("dem_hui", int), "DEM_DAO_HAN": ("dem_so", int),
    "LS_1T": ("ls1", float), "LS_3T": ("ls3", float), "LS_6T": ("ls6", float),
    "NGUONG_AN_TOAN": ("nguong", float), "VON_HUI_TRUOC_KY": ("von_hui_truoc", float),
}


def load_cfg(df: pd.DataFrame) -> Cfg:
    cfg = Cfg()
    for _, r in df.iterrows():
        k = str(r.get("Ma", "")).strip()
        if k not in CFG_KEYS:
            continue
        attr, typ = CFG_KEYS[k]
        v = r.get("Gia_tri")
        try:
            if typ == "date":
                d = parse_date(v)
                if pd.notna(d):
                    setattr(cfg, attr, d)
            else:
                f = float(str(v).replace(",", ".")) if isinstance(v, str) else float(v)
                setattr(cfg, attr, int(f) if typ is int else f)
        except (TypeError, ValueError):
            pass
    return cfg


# ----------------------------------------------------------------------------
# 4. GIAO DỊCH THỰC TẾ -> SỐ DƯ
# ----------------------------------------------------------------------------
def tx_effect(df: pd.DataFrame) -> pd.Series:
    """Tác động của từng giao dịch lên QUỸ THANH KHOẢN."""
    if df.empty:
        return pd.Series(dtype=float)
    amt = df["So_tien"].fillna(0).astype(float)
    sign = pd.Series(0.0, index=df.index)
    sign[df["Loai"] == "Thu"] = 1
    sign[df["Loai"] == "Chi"] = -1
    cq = df["Loai"] == "Chuyển quỹ"
    sign[cq & (df["Nhom"] == N_GUI)] = -1
    sign[cq & (df["Nhom"] == N_TATTOAN)] = 1
    return amt * sign


def tx_group(row) -> str:
    n, loai = row["Nhom"], row["Loai"]
    if loai == "Chuyển quỹ":
        return G_MO if n == N_GUI else G_DAOHAN
    if n == N_LUONG:
        return G_LUONG
    if n == N_SH:
        return G_SH
    if n == N_BH:
        return G_AIA
    if n == N_TG:
        return G_TG
    if n == N_HUI:
        return G_HOT if loai == "Thu" else G_DONG
    return G_KHAC


def opening_balance(cfg: Cfg, tx: pd.DataFrame, as_of: pd.Timestamp) -> float:
    """Quỹ thanh khoản tại ĐẦU NGÀY as_of."""
    t = tx[(tx["Ngay"] >= cfg.ngay_dau_ky) & (tx["Ngay"] < as_of)]
    return float(cfg.tien_dau_ky + tx_effect(t).sum())


# ----------------------------------------------------------------------------
# 5. XÂY BẢNG SỰ KIỆN DỰ PHÓNG
# ----------------------------------------------------------------------------
EV_COLS = ["Ngay", "Mo_ta", "Nhom", "So_tien", "Von_TK"]


def _events_frame(rows: list[dict]) -> pd.DataFrame:
    df = pd.DataFrame(rows, columns=EV_COLS)
    if df.empty:
        df = pd.DataFrame({"Ngay": pd.to_datetime([]), "Mo_ta": [], "Nhom": [], "So_tien": [], "Von_TK": []})
    df["Ngay"] = pd.to_datetime(df["Ngay"])
    df["Von_TK"] = df["Von_TK"].fillna(0)
    return df


def plan_events(cfg: Cfg, plan: pd.DataFrame, tx: pd.DataFrame, as_of: pd.Timestamp, end: pd.Timestamp) -> pd.DataFrame:
    rows: list[dict] = []
    t = tx.copy()
    t["ym"] = t["Ngay"].dt.to_period("M")

    def realized(ym, nhom) -> bool:
        return bool(((t["ym"] == ym) & (t["Nhom"] == nhom)).any())

    for _, r in plan.iterrows():
        m = r["Thang"]
        if pd.isna(m):
            continue
        y, mo = m.year, m.month
        ym = m.to_period("M")
        fixed = [
            (clip_day(y, mo, cfg.luong_ngay), "Lương", G_LUONG, N_LUONG, +(r["Luong"] or 0)),
            (clip_day(y, mo, cfg.aia_ngay), "BH nhân thọ AIA", G_AIA, N_BH, -(r["BH_AIA"] or 0)),
            (clip_day(y, mo, cfg.tra_gop_ngay), "Trả góp xe máy", G_TG, N_TG, -(r["Tra_gop"] or 0)),
        ]
        for d, mota, g, nhom, amt in fixed:
            if pd.isna(amt) or amt == 0 or d < as_of or d > end or realized(ym, nhom):
                continue
            rows.append(dict(Ngay=d, Mo_ta=mota, Nhom=g, So_tien=amt))
        # Sinh hoạt: phân bổ đều theo ngày, trừ phần đã chi thực tế trong tháng
        budget = float(r["Sinh_hoat"] or 0)
        if budget > 0:
            spent = t[(t["ym"] == ym) & (t["Nhom"] == N_SH) & (t["Loai"] == "Chi")]["So_tien"].sum()
            remain = max(0.0, budget - spent)
            first = max(pd.Timestamp(y, mo, 1), as_of)
            last = min(pd.Timestamp(y, mo, calendar.monthrange(y, mo)[1]), end)
            days = pd.date_range(first, last) if first <= last else []
            if len(days) and remain > 0:
                per = int(remain // len(days))
                for i, d in enumerate(days):
                    amt = per + (int(remain) - per * len(days) if i == len(days) - 1 else 0)
                    rows.append(dict(Ngay=d, Mo_ta="Sinh hoạt & xe điện (phân bổ)", Nhom=G_SH, So_tien=-amt))
    return _events_frame(rows)


def hui_events(lich: pd.DataFrame, cfg: Cfg, as_of: pd.Timestamp, end: pd.Timestamp) -> pd.DataFrame:
    rows = []
    for _, r in lich.iterrows():
        if r["Trang_thai"] in DONE_HUI:
            continue
        hot = r["Loai"] == "Hốt hụi"
        d = r["Ngay_tien_ve_du_kien"]
        if pd.isna(d):
            base = r["Ngay_dong_du_kien"]
            if pd.isna(base):
                continue
            d = base + pd.Timedelta(days=cfg.dem_hui if hot else 0)
        d = max(d, as_of)  # quá hạn -> dồn về hôm nay
        if d > end:
            continue
        amt = float(r["So_tien_du_kien"] or 0)
        rows.append(dict(Ngay=d, Mo_ta=f"{r['Ma_day']} {r['Ky_thu']} - {r['Loai']}".replace("  ", " "),
                         Nhom=G_HOT if hot else G_DONG, So_tien=amt if hot else -amt))
    return _events_frame(rows)


def saving_events(so: pd.DataFrame, as_of: pd.Timestamp, include_planned: bool) -> tuple[pd.DataFrame, float]:
    """Trả về (sự kiện, tổng gốc đang khóa tại đầu ngày as_of)."""
    rows, locked0 = [], 0.0
    for _, r in so.iterrows():
        st_ = r["Trang_thai"]
        if st_ == "Đã tất toán" or pd.isna(r["Goc"]):
            continue
        goc = float(r["Goc"])
        lai = r["Lai_du_kien"]
        if pd.isna(lai):
            lai = tinh_lai(goc, float(r["Lai_suat"] or 0), int(r["So_ngay_tinh"] or 30))
        dh = r["Ngay_tien_ve"]
        if pd.isna(dh):
            continue
        dh = max(dh, as_of)
        mo = r["Ngay_mo"]
        if st_ == "Đang gửi":
            if pd.notna(mo) and mo >= as_of:
                rows.append(dict(Ngay=mo, Mo_ta=f"{r['Ma_so']} đã mở", Nhom=G_MO, So_tien=0, Von_TK=goc))
            else:
                locked0 += goc
        elif st_ == "Kế hoạch":
            if not include_planned:
                continue
            od = max(mo, as_of) if pd.notna(mo) else as_of
            rows.append(dict(Ngay=od, Mo_ta=f"Mở {r['Ma_so']} ({int(r['Ky_han'])}T)", Nhom=G_MO, So_tien=-goc, Von_TK=goc))
        else:
            continue
        rows.append(dict(Ngay=dh, Mo_ta=f"Đáo hạn {r['Ma_so']} (gốc+lãi)", Nhom=G_DAOHAN,
                         So_tien=goc + float(lai), Von_TK=-goc))
    return _events_frame(rows), locked0


def tx_future_events(tx: pd.DataFrame, as_of: pd.Timestamp, end: pd.Timestamp) -> pd.DataFrame:
    t = tx[(tx["Ngay"] >= as_of) & (tx["Ngay"] <= end)]
    if t.empty:
        return _events_frame([])
    eff = tx_effect(t)
    return _events_frame([dict(Ngay=r["Ngay"], Mo_ta=f"[Đã ghi] {r['Nhom']} {r['Ghi_chu']}".strip(),
                               Nhom=tx_group(r), So_tien=eff.loc[i]) for i, r in t.iterrows()])


def build_events(data: dict, cfg: Cfg, as_of: pd.Timestamp, end: pd.Timestamp, include_planned: bool = True):
    """Gộp mọi nguồn sự kiện. Trả về (events, locked0)."""
    tx, plan, lich, so = data["tx"], data["plan"], data["lich"], data["so"]
    sv, locked0 = saving_events(so, as_of, include_planned)
    ev = pd.concat([plan_events(cfg, plan, tx, as_of, end), hui_events(lich, cfg, as_of, end),
                    tx_future_events(tx, as_of, end), sv[sv["Ngay"] <= end + pd.Timedelta(days=400)]],
                   ignore_index=True)
    ev["Von_TK"] = ev["Von_TK"].fillna(0)
    return ev.sort_values("Ngay", kind="stable").reset_index(drop=True), locked0


def project(opening: float, events: pd.DataFrame, locked0: float, as_of: pd.Timestamp, end: pd.Timestamp) -> pd.DataFrame:
    """Số dư CUỐI NGÀY cho từng ngày từ as_of đến end."""
    days = pd.date_range(as_of, end)
    ev = events[events["Ngay"].between(as_of, end)]
    flow = ev.groupby("Ngay")["So_tien"].sum().reindex(days, fill_value=0.0)
    lock = ev.groupby("Ngay")["Von_TK"].sum().reindex(days, fill_value=0.0)
    out = pd.DataFrame({"Ngay": days})
    out["Dong_tien"] = flow.values
    out["So_du"] = opening + flow.cumsum().values
    out["Von_TK"] = locked0 + lock.cumsum().values
    out["Tong_thanh_khoan"] = out["So_du"] + out["Von_TK"]
    return out


def run_scenarios(data: dict, cfg: Cfg, as_of: pd.Timestamp, end: pd.Timestamp | None = None) -> dict:
    end = end or cfg.ngay_ket_thuc
    op = opening_balance(cfg, data["tx"], as_of)
    res = {"opening": op, "as_of": as_of, "end": end}
    for key, inc in (("base", False), ("plan", True)):
        ev, l0 = build_events(data, cfg, as_of, end, include_planned=inc)
        res[key] = dict(events=ev, daily=project(op, ev, l0, as_of, end), locked0=l0)
    return res


def liquidity_summary(daily: pd.DataFrame, safety: float) -> dict:
    i = daily["So_du"].idxmin()
    below = daily[daily["So_du"] < safety]
    return dict(min_date=daily.loc[i, "Ngay"], min_val=float(daily.loc[i, "So_du"]),
                n_below=len(below), first_below=below["Ngay"].iloc[0] if len(below) else None,
                days_negative=int((daily["So_du"] < 0).sum()))


# ----------------------------------------------------------------------------
# 6. BẢNG THÁNG (giống layout file Excel)
# ----------------------------------------------------------------------------
GROUP_ORDER = [G_LUONG, G_SH, G_AIA, G_TG, G_DONG, G_HOT, G_KHAC, G_MO, G_DAOHAN]


def monthly_table(events: pd.DataFrame, daily: pd.DataFrame, opening: float) -> pd.DataFrame:
    ev = events[events["Ngay"].between(daily["Ngay"].min(), daily["Ngay"].max())].copy()
    ev["Thang"] = ev["Ngay"].dt.to_period("M")
    piv = ev.pivot_table(index="Thang", columns="Nhom", values="So_tien", aggfunc="sum", fill_value=0.0)
    for g in GROUP_ORDER:
        if g not in piv.columns:
            piv[g] = 0.0
    piv = piv[GROUP_ORDER]
    d = daily.copy()
    d["Thang"] = d["Ngay"].dt.to_period("M")
    last = d.groupby("Thang").tail(1).set_index("Thang")
    low = d.groupby("Thang")["So_du"].min()
    out = piv.reindex(last.index, fill_value=0.0)
    core = [G_LUONG, G_SH, G_AIA, G_TG, G_DONG, G_HOT, G_KHAC]
    out["Dong_tien_rong_goc"] = out[core].sum(axis=1)
    out["Ton_quy_goc_0_lai"] = opening + out["Dong_tien_rong_goc"].cumsum()
    out["Ton_quy_cuoi_thang"] = last["So_du"]
    out["Day_thang"] = low
    out["Von_dang_gui"] = last["Von_TK"]
    out.index = out.index.astype(str)
    return out.reset_index().rename(columns={"index": "Thang"})


# ----------------------------------------------------------------------------
# 7. TỐI ƯU VỐN (gợi ý chia sổ 1T / 3T / 6T)
# ----------------------------------------------------------------------------
def suggest_ladder(daily: pd.DataFrame, cfg: Cfg, on: pd.Timestamp, unit: int = 100_000,
                   horizons: tuple = (30, 91, 182), min_book: int = 0) -> dict:
    """
    L(H) = số tiền có thể khóa H ngày mà quỹ không bao giờ thấp hơn ngưỡng an toàn,
           tính trên đường dòng tiền hiện có. Cửa sổ kiểm tra = H + đệm đáo hạn (tiền chỉ về sau H + 2 ngày).
    Bậc thang: 6T = L(182); 3T = L(91) - L(182); 1T = L(30) - L(91); phần còn lại giữ tiền mặt.
    `horizons` chỉ gồm các kỳ hạn được phép (vd. bỏ 182 nếu đáo hạn vượt quá cuối kế hoạch).
    """
    s = daily.set_index("Ngay")
    bal = s["So_du"]
    cash_now = float(bal.loc[on] - s["Dong_tien"].loc[on])
    L = {}
    for H, ky in ((30, 1), (91, 3), (182, 6)):
        # cửa sổ kiểm tra: từ hôm nay đến ngày TRƯỚC khi tiền về thực tế (EDATE + đệm đáo hạn)
        win = bal.loc[on: edate(on, ky) + pd.Timedelta(days=cfg.dem_so - 1)]
        L[H] = floor_k(win.min() - cfg.nguong, unit) if len(win) else 0
    L[91] = min(L[91], L[30])
    L[182] = min(L[182], L[91])
    amt, taken = {1: 0, 3: 0, 6: 0}, 0
    for H, ky in sorted(((h, k) for h, k in ((30, 1), (91, 3), (182, 6)) if h in horizons), reverse=True):
        x = max(0, L[H] - taken)
        if x >= max(min_book, 1):
            amt[ky] = int(x)
            taken += x
    rows = []
    for ky in (1, 3, 6):
        sn, ls = SO_NGAY[ky], cfg.lai_suat(ky)
        rows.append(dict(Ky_han=ky, So_tien=amt[ky], Lai_suat=ls, So_ngay=sn, Ngay_mo=on,
                         Ngay_tien_ve=edate(on, ky) + pd.Timedelta(days=cfg.dem_so),
                         Lai_du_kien=tinh_lai(amt[ky], ls, sn)))
    sug = pd.DataFrame(rows)
    return dict(table=sug, L=L, cash_now=cash_now, tong_gui=int(sug["So_tien"].sum()),
                giu_tien_mat=cash_now - float(sug["So_tien"].sum()), tong_lai=int(sug["Lai_du_kien"].sum()))


def simulate_optimal(data: dict, cfg: Cfg, as_of: pd.Timestamp, end: pd.Timestamp | None = None,
                     min_book: int = 1_000_000, big_inflow: float = 20_000_000) -> dict:
    """
    Mô phỏng chiến lược gửi sổ cuốn chiếu khả thi theo NGÀY THẬT:
    tại mỗi mốc quyết định (hôm nay, ngày sau lương, ngày tiền hốt hụi lớn về, ngày sổ đáo hạn)
    -> chia tiền nhàn rỗi thành sổ 1T/3T/6T theo suggest_ladder, chỉ nhận kỳ hạn đáo hạn trước `end`.
    """
    end = end or cfg.ngay_ket_thuc
    base_ev, l0 = build_events(data, cfg, as_of, end, include_planned=False)
    op = opening_balance(cfg, data["tx"], as_of)
    cand = {as_of}
    m = as_of.to_period("M")
    while m.to_timestamp() <= end:
        cand.add(clip_day(m.year, m.month, min(cfg.luong_ngay + 1, 28)))
        m += 1
    for _, r in base_ev[(base_ev["Nhom"] == G_HOT) & (base_ev["So_tien"] >= big_inflow)].iterrows():
        cand.add(r["Ngay"])
    done, sim_rows, books = set(), [], []
    while True:
        todo = sorted(d for d in cand if d not in done and as_of <= d <= end)
        if not todo:
            break
        D = todo[0]
        done.add(D)
        ev = pd.concat([base_ev, _events_frame(sim_rows)], ignore_index=True)
        daily = project(op, ev, l0, as_of, end)
        hz = tuple(h for h, ky in ((30, 1), (91, 3), (182, 6)) if edate(D, ky) + pd.Timedelta(days=cfg.dem_so) <= end)
        if not hz:
            continue
        sg = suggest_ladder(daily, cfg, D, horizons=hz, min_book=min_book)
        for _, r in sg["table"].iterrows():
            if r["So_tien"] <= 0:
                continue
            goc, lai = float(r["So_tien"]), float(r["Lai_du_kien"])
            books.append(dict(Ngay_mo=D, Ky_han=int(r["Ky_han"]), Goc=goc, Lai_suat=r["Lai_suat"], Lai_du_kien=lai,
                              Ngay_tien_ve=r["Ngay_tien_ve"]))
            sim_rows.append(dict(Ngay=D, Mo_ta=f"[Mô phỏng] Gửi sổ {int(r['Ky_han'])}T", Nhom=G_MO, So_tien=-goc, Von_TK=goc))
            sim_rows.append(dict(Ngay=r["Ngay_tien_ve"], Mo_ta=f"[Mô phỏng] Đáo hạn sổ {int(r['Ky_han'])}T", Nhom=G_DAOHAN,
                                 So_tien=goc + lai, Von_TK=-goc))
            cand.add(r["Ngay_tien_ve"])
    sim_ev = _events_frame(sim_rows)
    ev = pd.concat([base_ev, sim_ev], ignore_index=True).sort_values("Ngay", kind="stable").reset_index(drop=True)
    daily = project(op, ev, l0, as_of, end)
    bk = pd.DataFrame(books, columns=["Ngay_mo", "Ky_han", "Goc", "Lai_suat", "Lai_du_kien", "Ngay_tien_ve"])
    return dict(events=ev, daily=daily, books=bk, tong_lai=float(bk["Lai_du_kien"].sum()) if len(bk) else 0.0)


def ladder_to_books(sug: pd.DataFrame, start_idx: int, as_of: pd.Timestamp, muc_dich: str = "Gợi ý tối ưu vốn") -> pd.DataFrame:
    rows = []
    n = start_idx
    for _, r in sug[sug["So_tien"] > 0].iterrows():
        n += 1
        rows.append(dict(Ma_so=f"Sổ {n:02d}", Ngay_mo=as_of, Ky_han=int(r["Ky_han"]), So_ngay_tinh=int(r["So_ngay"]),
                         Ngay_dao_han_goc=r["Ngay_tien_ve"] - pd.Timedelta(days=0), Ngay_tien_ve=r["Ngay_tien_ve"],
                         Goc=int(r["So_tien"]), Lai_suat=r["Lai_suat"], Lai_du_kien=int(r["Lai_du_kien"]),
                         Trang_thai="Kế hoạch", Muc_dich=muc_dich))
    return pd.DataFrame(rows, columns=SHEETS["5_So_Tiet_Kiem"])


def new_book(ma: str, ngay_mo: pd.Timestamp, ky_han: int, goc: float, lai_suat: float, cfg: Cfg,
             trang_thai: str = "Đang gửi", muc_dich: str = "") -> dict:
    sn = SO_NGAY.get(int(ky_han), 30 * int(ky_han))
    dh = edate(ngay_mo, int(ky_han))
    return dict(Ma_so=ma, Ngay_mo=ngay_mo, Ky_han=int(ky_han), So_ngay_tinh=sn, Ngay_dao_han_goc=dh,
                Ngay_tien_ve=dh + pd.Timedelta(days=cfg.dem_so), Goc=float(goc), Lai_suat=float(lai_suat),
                Lai_du_kien=tinh_lai(goc, lai_suat, sn), Trang_thai=trang_thai, Muc_dich=muc_dich)


# ----------------------------------------------------------------------------
# 8. LỢI NHUẬN
# ----------------------------------------------------------------------------
def hui_pnl(lich: pd.DataFrame, ds: pd.DataFrame) -> pd.DataFrame:
    rows = []
    for _, d in ds.iterrows():
        k = lich[lich["Ma_day"] == d["Ma_day"]]
        dong = k[k["Loai"].isin(["Đóng sống", "Đóng chết"])]
        hot = k[k["Loai"] == "Hốt hụi"]

        def amt(df):  # thực tế nếu đã xong, ngược lại dự kiến
            a = df["So_tien_thuc_te"].where(df["Trang_thai"].isin(DONE_HUI) & df["So_tien_thuc_te"].notna(), df["So_tien_du_kien"])
            return float(a.fillna(0).sum())

        tong_dong, tong_hot = amt(dong), amt(hot)
        dong_xong = dong[dong["Trang_thai"].isin(DONE_HUI)]
        hot_xong = hot[hot["Trang_thai"].isin(DONE_HUI)]
        rows.append(dict(Ma_day=d["Ma_day"], Ten_day=d["Ten_day"], Tong_dong_ke_hoach=tong_dong, Tong_hot_ke_hoach=tong_hot,
                         Lai_lo_ke_hoach=tong_hot - tong_dong,
                         Ty_suat=(tong_hot - tong_dong) / tong_dong if tong_dong else 0.0,
                         Da_dong=amt(dong_xong), Da_hot=amt(hot_xong), Lai_lo_thuc_te=amt(hot_xong) - amt(dong_xong)))
    return pd.DataFrame(rows)


def saving_interest(so: pd.DataFrame) -> pd.DataFrame:
    d = so.copy()
    d["Lai_tinh_lai"] = d.apply(lambda r: r["Lai_du_kien"] if pd.notna(r["Lai_du_kien"]) else
                                tinh_lai(r["Goc"] or 0, r["Lai_suat"] or 0, int(r["So_ngay_tinh"] or 30)), axis=1)
    return d


# ----------------------------------------------------------------------------
# 9. VIỆC CẦN LÀM 7 NGÀY TỚI
# ----------------------------------------------------------------------------
def todo_list(events: pd.DataFrame, as_of: pd.Timestamp, days: int = 7) -> pd.DataFrame:
    e = events[(events["Ngay"] >= as_of) & (events["Ngay"] <= as_of + pd.Timedelta(days=days))]
    e = e[~e["Nhom"].isin([G_SH]) & (e["So_tien"] != 0)]
    return e[["Ngay", "Mo_ta", "Nhom", "So_tien"]].reset_index(drop=True)


# ----------------------------------------------------------------------------
# 10. CHUẨN HÓA KHI GHI RA SHEET
# ----------------------------------------------------------------------------
def to_text_frame(name: str, df: pd.DataFrame) -> pd.DataFrame:
    """Ngày -> chuỗi ISO (Thang -> YYYY-MM) để Google Sheets không tự đổi kiểu; NaN -> rỗng."""
    d = df.copy()
    for col in DATE_COLS.get(name, []):
        fmt = "%Y-%m" if col == "Thang" else "%Y-%m-%d"
        d[col] = pd.to_datetime(d[col]).dt.strftime(fmt).fillna("")
    d = d.astype(object).where(d.notna(), "")
    return d
