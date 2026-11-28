"""
app.py - Quản lý thu chi, hụi, tiết kiệm & tối ưu dòng tiền (Streamlit + Google Sheets).
Chạy:  streamlit run app.py
"""
from __future__ import annotations

import hmac
import io
import time
from datetime import datetime
from zoneinfo import ZoneInfo

import pandas as pd
import plotly.graph_objects as go
import streamlit as st

import core as C
import report as R
from storage import GSheetStore, LocalStore

st.set_page_config(page_title="Dòng tiền & Hụi", page_icon="💰", layout="wide", initial_sidebar_state="auto")
TZ = ZoneInfo("Asia/Ho_Chi_Minh")
DATE_FMT = "DD/MM/YYYY"
NUM = st.column_config.NumberColumn(format="localized")


def today() -> pd.Timestamp:
    return pd.Timestamp(datetime.now(TZ).date())


def secret(key, default=None):
    try:
        return st.secrets.get(key, default)
    except Exception:
        return default


# ----------------------------------------------------------------------------
# ĐĂNG NHẬP
# ----------------------------------------------------------------------------
def login_gate() -> None:
    pw = secret("app_password")
    remote = bool(secret("gcp_service_account"))
    if not pw:
        if remote:
            st.error("Chưa đặt `app_password` trong Secrets. Vì app đang nối Google Sheets nên bị khóa để bảo vệ dữ liệu.")
            st.stop()
        st.warning("Chế độ thử cục bộ: chưa đặt mật khẩu (`app_password`).")
        return
    if st.session_state.get("auth"):
        return
    st.title("🔒 Đăng nhập")
    with st.form("login"):
        pin = st.text_input("Mật khẩu / mã PIN", type="password")
        if st.form_submit_button("Mở khóa", type="primary"):
            if hmac.compare_digest(str(pin), str(pw)):
                st.session_state["auth"] = True
                st.rerun()
            time.sleep(1.0)  # làm chậm dò mật khẩu
            st.error("Sai mật khẩu.")
    st.stop()


# ----------------------------------------------------------------------------
# DỮ LIỆU (đọc có cache, ghi xong thì xóa cache)
# ----------------------------------------------------------------------------
@st.cache_resource
def get_store():
    creds, sheet = secret("gcp_service_account"), secret("spreadsheet")
    if creds and sheet:
        return GSheetStore(creds, sheet)
    return LocalStore()


@st.cache_data(ttl=300, show_spinner="Đang tải dữ liệu…")
def load_all(_store, kind: str) -> dict:
    return {n: C.normalize(n, _store.read(n)) for n in C.SHEETS}


def save(name: str, df: pd.DataFrame, keep_cache: bool = False) -> None:
    get_store().write(name, df)
    if not keep_cache:
        st.cache_data.clear()


def save_many(items: dict[str, pd.DataFrame]) -> None:
    for n, d in items.items():
        save(n, d, keep_cache=True)
    st.cache_data.clear()


def append_row(df: pd.DataFrame, row: dict) -> pd.DataFrame:
    return pd.concat([df, pd.DataFrame([row])], ignore_index=True) if len(df) else pd.DataFrame([row])


def money_input(label: str, key: str, value: int = 0, step: int = 50_000):
    v = st.number_input(label, min_value=0, step=step, value=int(value), format="%d", key=key)
    st.caption(f"= {C.fmt_vnd(v)} đ")
    return float(v)


def next_book_code(so: pd.DataFrame) -> str:
    nums = pd.to_numeric(so["Ma_so"].str.extract(r"(\d+)")[0], errors="coerce").dropna() if len(so) else pd.Series([0])
    return f"Sổ {int(nums.max() if len(nums) else 0) + 1:02d}"


# ----------------------------------------------------------------------------
# KHỞI TẠO DỮ LIỆU LẦN ĐẦU
# ----------------------------------------------------------------------------
def bootstrap_page() -> None:
    st.title("🚀 Khởi tạo dữ liệu lần đầu")
    st.info("Chưa có dữ liệu cấu hình. Tải lên **file kế hoạch Excel (v6)** hoặc **file `du_lieu_khoi_tao.xlsx`** để nạp 6 sheet.")
    up = st.file_uploader("Chọn file .xlsx", type=["xlsx"])
    if up and st.button("Nạp dữ liệu", type="primary"):
        import openpyxl
        names = openpyxl.load_workbook(io.BytesIO(up.getvalue()), read_only=True).sheetnames
        if "Tong_Quan_Kich_Ban_B" in names:
            from seed_data import build_seed
            seed = build_seed(io.BytesIO(up.getvalue()))
            seed.pop("_Tham_Khao_So_Excel_Cu", None)
        else:
            seed = {n: pd.read_excel(io.BytesIO(up.getvalue()), sheet_name=n, dtype=object)
                    for n in C.SHEETS if n in names}
        for n, d in seed.items():
            save(n, C.normalize(n, d) if n in C.DATE_COLS or n in C.NUM_COLS else d, keep_cache=True)
        st.cache_data.clear()
        st.success("Đã nạp xong.")
        st.rerun()
    st.stop()


# ----------------------------------------------------------------------------
# TIỆN ÍCH HIỂN THỊ
# ----------------------------------------------------------------------------
def tr(x: float) -> str:
    return f"{x / 1e6:,.1f} tr".replace(",", "·").replace(".", ",").replace("·", ".")


def show(df: pd.DataFrame, money: list[str] | None = None, dates: list[str] | None = None, pct: list[str] | None = None,
         rename: dict | None = None, height: int | None = None) -> None:
    cfgc = {c: st.column_config.NumberColumn(rename.get(c, c) if rename else c, format="localized") for c in (money or [])}
    cfgc.update({c: st.column_config.DateColumn(rename.get(c, c) if rename else c, format=DATE_FMT) for c in (dates or [])})
    cfgc.update({c: st.column_config.NumberColumn(rename.get(c, c) if rename else c, format="percent") for c in (pct or [])})
    for c in df.columns:
        if rename and c in rename and c not in cfgc:
            cfgc[c] = st.column_config.Column(rename[c])
    kw = {"height": height} if height else {}
    st.dataframe(df, hide_index=True, width="stretch", column_config=cfgc, **kw)


# ----------------------------------------------------------------------------
# 1. TỔNG QUAN
# ----------------------------------------------------------------------------
def page_dashboard(ctx):
    cfg, so, lich, res, as_of = ctx["cfg"], ctx["so"], ctx["lich"], ctx["res"], ctx["as_of"]
    st.header("🏠 Tổng quan")
    cash = res["opening"]
    tk = float(so.loc[so["Trang_thai"] == "Đang gửi", "Goc"].sum())
    dong = lich[(lich["Loai"].isin(["Đóng sống", "Đóng chết"])) & (lich["Trang_thai"] == "Đã đóng")]["So_tien_thuc_te"].sum()
    hot = lich[(lich["Loai"] == "Hốt hụi") & (lich["Trang_thai"] == "Đã hốt")]["So_tien_thuc_te"].sum()
    cho_hot = lich[(lich["Loai"] == "Hốt hụi") & (lich["Trang_thai"] != "Đã hốt")]["So_tien_du_kien"].sum()
    von_hui = cfg.von_hui_truoc + dong - hot
    tong = cash + tk + von_hui
    c = st.columns(4)
    c[0].metric("Tiền mặt khả dụng", tr(cash), help=f"Đầu ngày {as_of:%d/%m/%Y}: tiền đầu kỳ + giao dịch đã ghi")
    c[1].metric("Gốc tiết kiệm đang gửi", tr(tk))
    c[2].metric("Hụi: đã đóng ròng / chờ hốt", f"{tr(von_hui)} / {tr(cho_hot)}",
                help="Đã đóng ròng = vốn đã đóng − tiền đã hốt (âm = đang 'nợ' dây hụi). Chờ hốt = tổng tiền hốt dự kiến chưa nhận.")
    c[3].metric("Tổng tài sản ròng", tr(tong), help="Tiền mặt + gốc tiết kiệm + giá trị hụi ròng")

    line = ctx["line"]
    s = C.liquidity_summary(line["daily"], cfg.nguong)
    if s["n_below"]:
        st.error(f"⚠️ Quỹ chạm dưới ngưỡng an toàn ({tr(cfg.nguong)}) {s['n_below']} ngày, "
                 f"bắt đầu từ {s['first_below']:%d/%m/%Y}. Thấp nhất {tr(s['min_val'])} vào {s['min_date']:%d/%m/%Y}. Xem tab Dòng tiền.")
    else:
        st.success(f"✅ Không có ngày nào dưới ngưỡng an toàn. Đáy thanh khoản: {tr(s['min_val'])} vào {s['min_date']:%d/%m/%Y}.")

    st.subheader("Việc cần làm trong 7 ngày tới")
    td = C.todo_list(line["events"], as_of, 7)
    if td.empty:
        st.caption("Không có khoản nào đến hạn.")
    else:
        td = td.assign(Loai=td["So_tien"].map(lambda v: "Thu" if v > 0 else "Chi"))
        show(td, money=["So_tien"], dates=["Ngay"], rename={"Ngay": "Ngày", "Mo_ta": "Nội dung", "Nhom": "Nhóm", "So_tien": "Số tiền", "Loai": "Loại"})
    od = lich[(~lich["Trang_thai"].isin(C.DONE_HUI)) & (lich["Ngay_tien_ve_du_kien"] < as_of)]
    if len(od):
        st.warning(f"Có {len(od)} kỳ hụi đã quá hạn chưa xác nhận → vào tab Hụi để xác nhận.")


# ----------------------------------------------------------------------------
# 2. THU - CHI
# ----------------------------------------------------------------------------
def page_txn(ctx):
    tx = ctx["tx"]
    st.header("💸 Thu – Chi")
    loai = st.radio("Loại", C.LOAI_TX, horizontal=True, key="tx_loai")
    nhoms = {"Thu": C.NHOM_THU, "Chi": C.NHOM_CHI, "Chuyển quỹ": C.NHOM_CHUYEN}[loai]
    with st.form("tx_form", clear_on_submit=True):
        c = st.columns(2)
        ngay = c[0].date_input("Ngày", value=today().date(), format="DD/MM/YYYY")
        nhom = c[1].selectbox("Nhóm danh mục", nhoms)
        sotien = st.number_input("Số tiền (VNĐ)", min_value=0, step=50_000, value=0, format="%d")
        c2 = st.columns(2)
        nguon = c2[0].selectbox("Nguồn tiền", C.NGUON)
        ghichu = c2[1].text_input("Ghi chú")
        if st.form_submit_button("Lưu giao dịch", type="primary"):
            if sotien <= 0:
                st.error("Nhập số tiền > 0.")
            else:
                row = dict(Ma_GD=C.new_id("GD"), Ngay=pd.Timestamp(ngay), Loai=loai, Nhom=nhom, So_tien=float(sotien),
                           Nguon=nguon, Ghi_chu=ghichu)
                save("2_Giao_Dich_Thuc_Te", append_row(tx, row))
                st.toast("Đã lưu giao dịch ✅")
                st.rerun()

    st.subheader("Danh sách giao dịch")
    if tx.empty:
        st.caption("Chưa có giao dịch nào.")
        return
    months = ["Tất cả"] + sorted(tx["Ngay"].dt.strftime("%Y-%m").dropna().unique().tolist(), reverse=True)
    f = st.columns(3)
    m = f[0].selectbox("Tháng", months)
    lo = f[1].multiselect("Loại", C.LOAI_TX, default=C.LOAI_TX)
    nh = f[2].multiselect("Nhóm", sorted(tx["Nhom"].unique()))
    v = tx[tx["Loai"].isin(lo)]
    if m != "Tất cả":
        v = v[v["Ngay"].dt.strftime("%Y-%m") == m]
    if nh:
        v = v[v["Nhom"].isin(nh)]
    v = v.sort_values("Ngay", ascending=False)
    thu, chi = v.loc[v["Loai"] == "Thu", "So_tien"].sum(), v.loc[v["Loai"] == "Chi", "So_tien"].sum()
    k = st.columns(3)
    k[0].metric("Tổng thu", tr(thu))
    k[1].metric("Tổng chi", tr(chi))
    k[2].metric("Chênh lệch", tr(thu - chi))
    ed = v.copy()
    ed.insert(0, "Xóa", False)
    edited = st.data_editor(
        ed, hide_index=True, width="stretch", key="tx_editor", disabled=["Ma_GD"],
        column_config={"Ngay": st.column_config.DateColumn("Ngày", format=DATE_FMT),
                       "Loai": st.column_config.SelectboxColumn("Loại", options=C.LOAI_TX),
                       "Nhom": st.column_config.SelectboxColumn("Nhóm", options=sorted(set(C.NHOM_THU + C.NHOM_CHI + C.NHOM_CHUYEN))),
                       "So_tien": st.column_config.NumberColumn("Số tiền", format="localized", min_value=0),
                       "Nguon": st.column_config.SelectboxColumn("Nguồn", options=C.NGUON)})
    st.caption("Giao dịch tự sinh từ Hụi (HUI-…) và Tiết kiệm (TK-…) hãy hoàn tác ở tab tương ứng.")
    if st.button("Lưu thay đổi / xóa các dòng đã tích"):
        full = tx.set_index("Ma_GD")
        cols = [c for c in C.SHEETS["2_Giao_Dich_Thuc_Te"] if c != "Ma_GD"]
        skipped = 0
        for _, r in edited.iterrows():
            if r["Ma_GD"].startswith(("HUI-", "TK-")):
                skipped += r["Xóa"]
                continue
            if r["Xóa"]:
                full = full.drop(r["Ma_GD"], errors="ignore")
            else:
                for c_ in cols:
                    full.at[r["Ma_GD"], c_] = r[c_]
        save("2_Giao_Dich_Thuc_Te", full.reset_index()[C.SHEETS["2_Giao_Dich_Thuc_Te"]])
        if skipped:
            st.warning(f"Bỏ qua {skipped} dòng tự sinh.")
        st.toast("Đã cập nhật ✅")
        st.rerun()


# ----------------------------------------------------------------------------
# 3. HỤI
# ----------------------------------------------------------------------------
def page_hui(ctx):
    ds, lich, tx, cfg = ctx["ds"], ctx["lich"], ctx["tx"], ctx["cfg"]
    st.header("🎲 Hụi")
    if ds.empty:
        st.info("Chưa có dây hụi. Thêm ở tab 'Dây hụi'.")
    t1, t2, t3 = st.tabs(["Kỳ hụi", "Dây hụi", "Lịch kỳ (nâng cao)"])
    with t1:
        if ds.empty:
            return
        ma = st.selectbox("Chọn dây hụi", ds["Ma_day"], format_func=lambda x: f"{x} – {ds.set_index('Ma_day').loc[x, 'Ten_day']}")
        pn = C.hui_pnl(lich, ds).set_index("Ma_day").loc[ma]
        k = st.columns(4)
        k[0].metric("Tổng đóng (kế hoạch)", tr(pn["Tong_dong_ke_hoach"]))
        k[1].metric("Tổng hốt (kế hoạch)", tr(pn["Tong_hot_ke_hoach"]))
        k[2].metric("Lãi/lỗ kế hoạch", tr(pn["Lai_lo_ke_hoach"]), f"{pn['Ty_suat']:.0%} trên vốn đóng")
        k[3].metric("Đã đóng / đã hốt", f"{tr(pn['Da_dong'])} / {tr(pn['Da_hot'])}")
        v = lich[lich["Ma_day"] == ma].sort_values(["Ngay_dong_du_kien", "Loai"])
        show(v.drop(columns=["Ma_day"]), money=["So_tien_du_kien", "So_tien_thuc_te"], dates=["Ngay_dong_du_kien", "Ngay_tien_ve_du_kien"],
             rename={"Ma_ky": "Mã kỳ", "Ky_thu": "Kỳ", "Ngay_dong_du_kien": "Ngày đóng/khui", "Ngay_tien_ve_du_kien": "Ngày tiền về",
                     "Loai": "Loại", "So_tien_du_kien": "Dự kiến", "So_tien_thuc_te": "Thực tế", "Trang_thai": "Trạng thái", "Ghi_chu": "Ghi chú"},
             height=320)
        st.subheader("Xác nhận đã đóng / đã hốt")
        pend = v[~v["Trang_thai"].isin(C.DONE_HUI)]
        if pend.empty:
            st.caption("Không còn kỳ nào chờ xác nhận.")
        else:
            lab = {r.Ma_ky: f"{r.Ngay_tien_ve_du_kien:%d/%m/%Y} · {r.Loai} · {C.fmt_vnd(r.So_tien_du_kien)}đ" for r in pend.itertuples()}
            mk = st.selectbox("Kỳ cần xác nhận", list(lab), format_func=lambda x: lab[x], key="hui_pick")
            r = pend.set_index("Ma_ky").loc[mk]
            c = st.columns(2)
            ngay = c[0].date_input("Ngày thực tế", value=r["Ngay_tien_ve_du_kien"].date(), format="DD/MM/YYYY", key=f"hd_{mk}")
            with c[1]:
                amt = money_input("Số tiền thực tế (VNĐ)", f"ha_{mk}", int(r["So_tien_du_kien"]))
            nguon = st.selectbox("Nguồn tiền", C.NGUON, key=f"hn_{mk}")
            hot = r["Loai"] == "Hốt hụi"
            if st.button("✅ Xác nhận đã hốt" if hot else "✅ Xác nhận đã đóng", type="primary"):
                L = lich.set_index("Ma_ky")
                L.loc[mk, ["Trang_thai", "So_tien_thuc_te"]] = ["Đã hốt" if hot else "Đã đóng", amt]
                row = dict(Ma_GD=f"HUI-{mk}", Ngay=pd.Timestamp(ngay), Loai="Thu" if hot else "Chi", Nhom=C.N_HUI, So_tien=amt,
                           Nguon=nguon, Ghi_chu=f"{ma} {r['Ky_thu']} {r['Loai']}".replace("  ", " "))
                t2_ = tx[tx["Ma_GD"] != row["Ma_GD"]]
                save_many({"4_Lich_Ky_Hui": L.reset_index()[C.SHEETS["4_Lich_Ky_Hui"]], "2_Giao_Dich_Thuc_Te": append_row(t2_, row)})
                st.toast("Đã ghi nhận & đẩy sang Thu – Chi ✅")
                st.rerun()
        done = v[v["Trang_thai"].isin(C.DONE_HUI)]
        if len(done):
            with st.expander("↩️ Hoàn tác một kỳ đã xác nhận"):
                mk2 = st.selectbox("Kỳ", done["Ma_ky"], key="hui_undo")
                if st.button("Hoàn tác"):
                    L = lich.set_index("Ma_ky")
                    hot2 = L.loc[mk2, "Loai"] == "Hốt hụi"
                    L.loc[mk2, ["Trang_thai", "So_tien_thuc_te"]] = ["Chưa hốt" if hot2 else "Chưa đóng", None]
                    save_many({"4_Lich_Ky_Hui": L.reset_index()[C.SHEETS["4_Lich_Ky_Hui"]],
                               "2_Giao_Dich_Thuc_Te": tx[tx["Ma_GD"] != f"HUI-{mk2}"]})
                    st.rerun()
    with t2:
        st.caption("Thêm/sửa dây hụi. Ngày đóng ghi dạng 15 hoặc 10;20;30.")
        e = st.data_editor(ds, num_rows="dynamic", hide_index=True, width="stretch", key="ds_editor")
        if st.button("Lưu danh sách dây hụi"):
            save("3_Danh_Sach_Hui", C.normalize("3_Danh_Sach_Hui", e))
            st.rerun()
    with t3:
        st.caption("Sửa trực tiếp ngày/số tiền/trạng thái, thêm kỳ mới ở dòng cuối. Ngày nhập dạng DD/MM/YYYY.")
        e = st.data_editor(lich, num_rows="dynamic", hide_index=True, width="stretch", key="lich_editor",
                           column_config={"Ngay_dong_du_kien": st.column_config.DateColumn(format=DATE_FMT),
                                          "Ngay_tien_ve_du_kien": st.column_config.DateColumn(format=DATE_FMT),
                                          "Loai": st.column_config.SelectboxColumn(options=["Đóng sống", "Đóng chết", "Hốt hụi"]),
                                          "Trang_thai": st.column_config.SelectboxColumn(options=["Chưa đóng", "Đã đóng", "Chưa hốt", "Đã hốt"]),
                                          "So_tien_du_kien": NUM, "So_tien_thuc_te": NUM})
        if st.button("Lưu lịch kỳ hụi"):
            e = e.copy()
            for i in e.index:
                if not str(e.at[i, "Ma_ky"]).strip():
                    e.at[i, "Ma_ky"] = C.new_id("K")
                if pd.isna(e.at[i, "Ngay_tien_ve_du_kien"]) and pd.notna(e.at[i, "Ngay_dong_du_kien"]):
                    add = cfg.dem_hui if e.at[i, "Loai"] == "Hốt hụi" else 0
                    e.at[i, "Ngay_tien_ve_du_kien"] = e.at[i, "Ngay_dong_du_kien"] + pd.Timedelta(days=add)
            save("4_Lich_Ky_Hui", C.normalize("4_Lich_Ky_Hui", e))
            st.rerun()


# ----------------------------------------------------------------------------
# 4. TIẾT KIỆM
# ----------------------------------------------------------------------------
def page_savings(ctx):
    so, tx, cfg, res = ctx["so"], ctx["tx"], ctx["cfg"], ctx["res"]
    st.header("🏦 Tiết kiệm")
    dg = so[so["Trang_thai"] == "Đang gửi"]
    k = st.columns(3)
    k[0].metric("Số sổ đang gửi", len(dg))
    k[1].metric("Gốc đang gửi", tr(dg["Goc"].sum()))
    k[2].metric("Lãi dự kiến (đang gửi)", tr(dg["Lai_du_kien"].sum()))
    if so.empty:
        st.caption("Chưa có sổ nào. Hãy dùng tab 'Tối ưu vốn' để được gợi ý, hoặc mở sổ mới bên dưới.")
    else:
        show(so.sort_values("Ngay_mo", ascending=False), money=["Goc", "Lai_du_kien"], dates=["Ngay_mo", "Ngay_dao_han_goc", "Ngay_tien_ve"],
             pct=["Lai_suat"], rename={"Ma_so": "Mã sổ", "Ngay_mo": "Ngày mở", "Ky_han": "Kỳ hạn (T)", "So_ngay_tinh": "Số ngày tính",
                                       "Ngay_dao_han_goc": "Đáo hạn gốc", "Ngay_tien_ve": "Tiền về (+đệm)", "Goc": "Gốc", "Lai_suat": "Lãi suất",
                                       "Lai_du_kien": "Lãi dự kiến", "Trang_thai": "Trạng thái", "Muc_dich": "Mục đích"})
    with st.expander("➕ Mở sổ mới", expanded=so.empty):
        c = st.columns(3)
        ngay = c[0].date_input("Ngày mở", value=max(today(), ctx["as_of"]).date(), format="DD/MM/YYYY", key="nb_ngay")
        ky = c[1].selectbox("Kỳ hạn (tháng)", [1, 3, 6], key="nb_ky")
        ls = c[2].number_input("Lãi suất (%/năm)", value=round(cfg.lai_suat(ky) * 100, 2), step=0.05, key=f"nb_ls{ky}") / 100
        goc = money_input("Số tiền gốc (VNĐ)", "nb_goc", 0, 1_000_000)
        md = st.text_input("Mục đích (gắn với kỳ hụi nào…)", key="nb_md")
        b = C.new_book("Sổ ??", pd.Timestamp(ngay), ky, goc, ls, cfg)
        st.info(f"Đáo hạn gốc **{b['Ngay_dao_han_goc']:%d/%m/%Y}** → tiền về **{b['Ngay_tien_ve']:%d/%m/%Y}** (+{cfg.dem_so} ngày đệm) · "
                f"Lãi = {C.fmt_vnd(goc)} × {ls:.2%} × {b['So_ngay_tinh']}/365 = **{C.fmt_vnd(b['Lai_du_kien'])} đ**")
        if st.button("Mở sổ & trừ tiền khỏi quỹ", type="primary"):
            if goc <= 0:
                st.error("Nhập số tiền gốc.")
            else:
                b["Ma_so"] = next_book_code(so)
                b["Muc_dich"] = md
                row = dict(Ma_GD=f"TK-{b['Ma_so']}-M", Ngay=pd.Timestamp(ngay), Loai="Chuyển quỹ", Nhom=C.N_GUI, So_tien=goc,
                           Nguon="Tài khoản", Ghi_chu=f"Mở {b['Ma_so']} {ky}T")
                save_many({"5_So_Tiet_Kiem": append_row(so, b), "2_Giao_Dich_Thuc_Te": append_row(tx, row)})
                st.toast("Đã mở sổ ✅")
                st.rerun()
    plan = so[so["Trang_thai"] == "Kế hoạch"]
    if len(plan):
        with st.expander(f"📌 Kích hoạt sổ kế hoạch ({len(plan)})"):
            mk = st.selectbox("Sổ kế hoạch", plan["Ma_so"], key="act_pick")
            r = plan.set_index("Ma_so").loc[mk]
            nd = st.date_input("Ngày mở thực tế", value=r["Ngay_mo"].date(), format="DD/MM/YYYY", key="act_ngay")
            if st.button("Xác nhận đã mở sổ này"):
                nb = C.new_book(mk, pd.Timestamp(nd), int(r["Ky_han"]), r["Goc"], r["Lai_suat"], cfg, muc_dich=r["Muc_dich"])
                S = so.set_index("Ma_so")
                for kk, vv in nb.items():
                    if kk != "Ma_so":
                        S.at[mk, kk] = vv
                row = dict(Ma_GD=f"TK-{mk}-M", Ngay=pd.Timestamp(nd), Loai="Chuyển quỹ", Nhom=C.N_GUI, So_tien=r["Goc"],
                           Nguon="Tài khoản", Ghi_chu=f"Mở {mk}")
                save_many({"5_So_Tiet_Kiem": C.normalize("5_So_Tiet_Kiem", S.reset_index()),
                           "2_Giao_Dich_Thuc_Te": append_row(tx[tx["Ma_GD"] != row["Ma_GD"]], row)})
                st.rerun()
    if len(dg):
        with st.expander("🔁 Tất toán / Đảo sổ khi đến hạn"):
            mk = st.selectbox("Sổ đang gửi", dg["Ma_so"], format_func=lambda x: f"{x} · {C.fmt_vnd(dg.set_index('Ma_so').loc[x, 'Goc'])}đ", key="st_pick")
            r = dg.set_index("Ma_so").loc[mk]
            c = st.columns(2)
            nd = c[0].date_input("Ngày tiền về thực tế", value=r["Ngay_tien_ve"].date(), format="DD/MM/YYYY", key=f"st_d{mk}")
            with c[1]:
                lai = money_input("Lãi thực nhận (VNĐ)", f"st_l{mk}", int(r["Lai_du_kien"]), 1_000)
            mode = st.radio("Hình thức", ["Chỉ tất toán (tiền về quỹ)", "Đảo sổ (gửi lại ngay)"], horizontal=True, key=f"st_m{mk}")
            nbk = None
            if mode.startswith("Đảo"):
                c = st.columns(3)
                ky2 = c[0].selectbox("Kỳ hạn mới", [1, 3, 6], key=f"st_k{mk}")
                nhap = c[1].checkbox("Nhập lãi vào gốc", value=False, key=f"st_nl{mk}")
                goc2 = float(r["Goc"] + (lai if nhap else 0))
                c[2].metric("Gốc mới", tr(goc2))
                nbk = C.new_book(next_book_code(so), pd.Timestamp(nd), ky2, goc2, cfg.lai_suat(ky2), cfg, muc_dich=f"Đảo từ {mk}")
            if st.button("Xác nhận", type="primary", key="st_ok"):
                S = so.set_index("Ma_so")
                S.loc[mk, ["Trang_thai", "Lai_du_kien"]] = ["Đã tất toán", lai]
                rows = [dict(Ma_GD=f"TK-{mk}-T", Ngay=pd.Timestamp(nd), Loai="Chuyển quỹ", Nhom=C.N_TATTOAN, So_tien=float(r["Goc"]),
                             Nguon="Tài khoản", Ghi_chu=f"Tất toán {mk}")]
                if lai > 0:
                    rows.append(dict(Ma_GD=f"TK-{mk}-L", Ngay=pd.Timestamp(nd), Loai="Thu", Nhom=C.N_LAI, So_tien=lai,
                                     Nguon="Tài khoản", Ghi_chu=f"Lãi {mk}"))
                T = tx
                for rw in rows:
                    T = append_row(T[T["Ma_GD"] != rw["Ma_GD"]], rw)
                S = S.reset_index()
                if nbk:
                    S = append_row(S, nbk)
                    T = append_row(T, dict(Ma_GD=f"TK-{nbk['Ma_so']}-M", Ngay=pd.Timestamp(nd), Loai="Chuyển quỹ", Nhom=C.N_GUI,
                                           So_tien=nbk["Goc"], Nguon="Tài khoản", Ghi_chu=f"Mở {nbk['Ma_so']} (đảo từ {mk})"))
                save_many({"5_So_Tiet_Kiem": C.normalize("5_So_Tiet_Kiem", S), "2_Giao_Dich_Thuc_Te": T})
                st.toast("Đã cập nhật ✅")
                st.rerun()


# ----------------------------------------------------------------------------
# 5. DÒNG TIỀN
# ----------------------------------------------------------------------------
def page_cashflow(ctx):
    cfg, res, as_of = ctx["cfg"], ctx["res"], ctx["as_of"]
    st.header("📈 Dòng tiền")
    sim = ctx["sim"]()
    has_plan = (ctx["so"]["Trang_thai"] == "Kế hoạch").any()
    fig = go.Figure()
    base = res["base"]["daily"]
    fig.add_trace(go.Scatter(x=base["Ngay"], y=base["So_du"] / 1e6, name="Không gửi thêm tiết kiệm", line=dict(color="#C0504D", width=2)))
    fig.add_trace(go.Scatter(x=sim["daily"]["Ngay"], y=sim["daily"]["So_du"] / 1e6, name="Có tối ưu tiết kiệm (mô phỏng)",
                             line=dict(color="#1F77B4", width=2)))
    if has_plan:
        pl = res["plan"]["daily"]
        fig.add_trace(go.Scatter(x=pl["Ngay"], y=pl["So_du"] / 1e6, name="Theo các sổ 'Kế hoạch' đã nhập", line=dict(color="#7F7F7F", dash="dot")))
    fig.add_hline(y=cfg.nguong / 1e6, line_dash="dash", line_color="red", annotation_text="Ngưỡng an toàn")
    sb = C.liquidity_summary(base, cfg.nguong)
    fig.add_trace(go.Scatter(x=[sb["min_date"]], y=[sb["min_val"] / 1e6], mode="markers+text", name="Đáy thanh khoản",
                             marker=dict(color="red", size=11, symbol="diamond"), text=[f"Đáy {sb['min_val'] / 1e6:.1f} tr · {sb['min_date']:%d/%m/%Y}"],
                             textposition="top center"))
    big = res["base"]["events"]
    big = big[(big["Nhom"] == C.G_HOT) & (big["So_tien"] >= 20e6)]
    if len(big):
        yy = base.set_index("Ngay").loc[big["Ngay"], "So_du"] / 1e6
        fig.add_trace(go.Scatter(x=big["Ngay"], y=yy.values, mode="markers", name="Hốt hụi lớn (≥20tr)",
                                 marker=dict(color="green", size=9, symbol="star"), text=big["Mo_ta"] + " +" + (big["So_tien"] / 1e6).round(1).astype(str) + " tr",
                                 hovertemplate="%{text}<extra></extra>"))
    fig.update_layout(height=460, hovermode="x unified", margin=dict(l=10, r=10, t=30, b=10), yaxis_title="Triệu VNĐ",
                      legend=dict(orientation="h", y=-0.2))
    st.plotly_chart(fig, width="stretch")

    ss = C.liquidity_summary(sim["daily"], cfg.nguong)
    k = st.columns(4)
    k[0].metric("Đáy (không gửi TK)", tr(sb["min_val"]), f"{sb['min_date']:%d/%m/%Y}", delta_color="off")
    k[1].metric("Đáy (có tối ưu TK)", tr(ss["min_val"]), f"{ss['min_date']:%d/%m/%Y}", delta_color="off")
    k[2].metric("Ngày dưới ngưỡng", f"{sb['n_below']} / {ss['n_below']}", help="Không gửi / Có tối ưu")
    k[3].metric("Lãi tiết kiệm mô phỏng", tr(sim["tong_lai"]))
    for nm, s_ in (("Không gửi TK", sb), ("Có tối ưu TK", ss)):
        if s_["n_below"]:
            st.error(f"⚠️ {nm}: {s_['n_below']} ngày dưới ngưỡng, đầu tiên {s_['first_below']:%d/%m/%Y}.")
    st.subheader("Bảng dòng tiền theo tháng")
    which = st.radio("Đường dòng tiền", ["Không gửi TK", "Có tối ưu TK"], horizontal=True)
    src = res["base"] if which.startswith("Không") else sim
    m = C.monthly_table(src["events"], src["daily"], res["opening"])
    show(m, money=[c for c in m.columns if c != "Thang"],
         rename={"Thang": "Tháng", "Dong_tien_rong_goc": "Dòng tiền ròng gốc", "Ton_quy_goc_0_lai": "Tồn quỹ gốc (0% lãi)",
                 "Ton_quy_cuoi_thang": "Tồn quỹ cuối tháng", "Day_thang": "Đáy trong tháng", "Von_dang_gui": "Gốc đang gửi"})
    st.caption("Mọi khoản chi ghi đúng ngày đến hạn; tiền hốt hụi và đáo hạn sổ về sau +2 ngày đệm. Sau 31/03/2028 chưa có dữ liệu thu/chi.")


# ----------------------------------------------------------------------------
# 6. LỢI NHUẬN
# ----------------------------------------------------------------------------
def page_profit(ctx):
    so, ds, lich, tx, cfg = ctx["so"], ctx["ds"], ctx["lich"], ctx["tx"], ctx["cfg"]
    st.header("💹 Lợi nhuận")
    sim = ctx["sim"]()
    st.subheader("Hụi – lãi/lỗ từng dây")
    pn = C.hui_pnl(lich, ds)
    if pn.empty:
        st.caption("Chưa có dây hụi.")
    else:
        tot = dict(Ma_day="TỔNG", Ten_day="", Tong_dong_ke_hoach=pn["Tong_dong_ke_hoach"].sum(), Tong_hot_ke_hoach=pn["Tong_hot_ke_hoach"].sum(),
                   Da_dong=pn["Da_dong"].sum(), Da_hot=pn["Da_hot"].sum(), Lai_lo_thuc_te=pn["Lai_lo_thuc_te"].sum())
        tot["Lai_lo_ke_hoach"] = tot["Tong_hot_ke_hoach"] - tot["Tong_dong_ke_hoach"]
        tot["Ty_suat"] = tot["Lai_lo_ke_hoach"] / tot["Tong_dong_ke_hoach"] if tot["Tong_dong_ke_hoach"] else 0
        pn = pd.concat([pn, pd.DataFrame([tot])], ignore_index=True)
        show(pn, money=["Tong_dong_ke_hoach", "Tong_hot_ke_hoach", "Lai_lo_ke_hoach", "Da_dong", "Da_hot", "Lai_lo_thuc_te"], pct=["Ty_suat"],
             rename={"Ma_day": "Mã", "Ten_day": "Dây hụi", "Tong_dong_ke_hoach": "Tổng đóng (sống+chết)", "Tong_hot_ke_hoach": "Tổng tiền hốt",
                     "Lai_lo_ke_hoach": "Lãi/lỗ ròng (kế hoạch)", "Ty_suat": "Tỷ suất / vốn đóng", "Da_dong": "Đã đóng", "Da_hot": "Đã hốt",
                     "Lai_lo_thuc_te": "Lãi/lỗ thực tế"})
        st.caption("Lãi/lỗ ròng = tổng tiền hốt − (đóng sống + đóng chết). Chưa tính giá trị thời gian của tiền.")
    st.subheader("Tiết kiệm – tiền lãi")
    lai_tt = tx.loc[tx["Nhom"] == C.N_LAI, "So_tien"].sum()
    dg = so[so["Trang_thai"] == "Đang gửi"]["Lai_du_kien"].sum()
    k = st.columns(3)
    k[0].metric("Lãi thực nhận (đã ghi)", tr(lai_tt))
    k[1].metric("Lãi dự kiến sổ đang gửi", tr(dg))
    k[2].metric("Lãi dự kiến theo lịch tối ưu mô phỏng", tr(sim["tong_lai"]))
    if len(so):
        d = C.saving_interest(so)
        show(d[["Ma_so", "Ky_han", "Goc", "Lai_suat", "So_ngay_tinh", "Lai_tinh_lai", "Trang_thai"]], money=["Goc", "Lai_tinh_lai"], pct=["Lai_suat"],
             rename={"Ma_so": "Mã sổ", "Ky_han": "Kỳ hạn", "Goc": "Gốc", "Lai_suat": "Lãi suất", "So_ngay_tinh": "Số ngày", "Lai_tinh_lai": "Lãi", "Trang_thai": "Trạng thái"})
    st.subheader("Tỷ suất sinh lời tổng hợp (kế hoạch)")
    von = pn.iloc[-1]["Tong_dong_ke_hoach"] if len(pn) else 0
    lai_hui = pn.iloc[-1]["Lai_lo_ke_hoach"] if len(pn) else 0
    lai_tk = lai_tt + dg + (sim["tong_lai"] if dg == 0 else 0)
    k = st.columns(3)
    k[0].metric("Lãi hụi (kế hoạch)", tr(lai_hui))
    k[1].metric("Lãi tiết kiệm", tr(lai_tk))
    k[2].metric("Tổng lãi / (vốn đóng hụi + vốn đầu kỳ)", f"{(lai_hui + lai_tk) / (von + cfg.tien_dau_ky):.1%}" if (von + cfg.tien_dau_ky) else "-")


# ----------------------------------------------------------------------------
# 7. TỐI ƯU VỐN
# ----------------------------------------------------------------------------
def page_optimize(ctx):
    cfg, res, as_of, so = ctx["cfg"], ctx["res"], ctx["as_of"], ctx["so"]
    st.header("🧮 Tối ưu vốn")
    st.caption("Quét dòng tiền ra 30 / 91 / 182 ngày tới: khoản nhàn rỗi không đụng tới trước mốc nào thì gửi kỳ hạn đó; phần cần bù các ngày đóng hụi giữ ở sổ 1T. "
               f"Mọi kỳ hạn đã cộng +{cfg.dem_so} ngày đệm đáo hạn và giữ quỹ ≥ ngưỡng an toàn {tr(cfg.nguong)}.")
    base = res["base"]["daily"]
    on = pd.Timestamp(st.date_input("Ngày gửi dự kiến", value=as_of.date(), min_value=as_of.date(), max_value=cfg.ngay_ket_thuc.date(), format="DD/MM/YYYY"))
    sg = C.suggest_ladder(base, cfg, on, min_book=1_000_000)
    k = st.columns(4)
    k[0].metric("Tiền mặt ngày gửi", tr(sg["cash_now"]))
    k[1].metric("Nên gửi tổng cộng", tr(sg["tong_gui"]))
    k[2].metric("Giữ lại tiền mặt", tr(sg["giu_tien_mat"]))
    k[3].metric("Lãi dự kiến", tr(sg["tong_lai"]))
    t = sg["table"].copy()
    t["Vai_tro"] = t["Ky_han"].map({1: "Bù các ngày đóng hụi 10/15/20/30", 3: "Nhàn rỗi qua mốc 91 ngày", 6: "Nhàn rỗi qua mốc 182 ngày"})
    show(t[["Ky_han", "So_tien", "Lai_suat", "Ngay_mo", "Ngay_tien_ve", "Lai_du_kien", "Vai_tro"]], money=["So_tien", "Lai_du_kien"], dates=["Ngay_mo", "Ngay_tien_ve"], pct=["Lai_suat"],
         rename={"Ky_han": "Kỳ hạn (T)", "So_tien": "Số tiền nên gửi", "Lai_suat": "Lãi suất", "Ngay_mo": "Ngày mở", "Ngay_tien_ve": "Tiền về", "Lai_du_kien": "Lãi dự kiến", "Vai_tro": "Vai trò"})
    # kiểm chứng: thêm các sổ gợi ý vào đường dòng tiền
    ev = res["base"]["events"]
    add = []
    for _, r in sg["table"].iterrows():
        if r["So_tien"] > 0:
            add += [dict(Ngay=on, Mo_ta="Gợi ý", Nhom=C.G_MO, So_tien=-r["So_tien"], Von_TK=r["So_tien"]),
                    dict(Ngay=r["Ngay_tien_ve"], Mo_ta="Gợi ý", Nhom=C.G_DAOHAN, So_tien=r["So_tien"] + r["Lai_du_kien"], Von_TK=-r["So_tien"])]
    chk = C.project(res["opening"], pd.concat([ev, pd.DataFrame(add, columns=C.EV_COLS)], ignore_index=True), res["base"]["locked0"], as_of, res["end"])
    s2 = C.liquidity_summary(chk, cfg.nguong)
    (st.success if s2["n_below"] == 0 else st.error)(
        f"Kiểm chứng: sau khi gửi theo gợi ý, đáy quỹ = {tr(s2['min_val'])} ({s2['min_date']:%d/%m/%Y}); ngày dưới ngưỡng: {s2['n_below']}.")
    if sg["tong_gui"] > 0 and st.button("Lưu các sổ này vào kế hoạch (trạng thái 'Kế hoạch')"):
        nb = C.ladder_to_books(sg["table"], int(pd.to_numeric(so["Ma_so"].str.extract(r"(\d+)")[0], errors="coerce").max() or 0) if len(so) else 0, on)
        save("5_So_Tiet_Kiem", append_row(so, nb) if len(so) else nb)
        st.toast("Đã thêm sổ kế hoạch ✅")
        st.rerun()
    with st.expander("Lịch gửi cuốn chiếu tối ưu cho toàn kỳ (mô phỏng)"):
        sim = ctx["sim"]()
        b = sim["books"]
        if b.empty:
            st.caption("Không có khoản nhàn rỗi để gửi.")
        else:
            show(b, money=["Goc", "Lai_du_kien"], dates=["Ngay_mo", "Ngay_tien_ve"], pct=["Lai_suat"],
                 rename={"Ngay_mo": "Ngày mở", "Ky_han": "Kỳ hạn (T)", "Goc": "Gốc", "Lai_suat": "Lãi suất", "Lai_du_kien": "Lãi dự kiến", "Ngay_tien_ve": "Tiền về"})
            st.caption(f"Tổng lãi mô phỏng {C.fmt_vnd(sim['tong_lai'])} đ. Mốc quyết định: hôm nay, ngày sau lương, ngày tiền hốt lớn về, ngày sổ đáo hạn.")
    with st.expander("Cách tính"):
        st.write("L(H) = quỹ thấp nhất trong H ngày tới (tính đến ngày tiền về thực tế) − ngưỡng an toàn. "
                 f"L(30) = {C.fmt_vnd(sg['L'][30])}, L(91) = {C.fmt_vnd(sg['L'][91])}, L(182) = {C.fmt_vnd(sg['L'][182])}. "
                 "Sổ 6T = L(182); sổ 3T = L(91) − L(182); sổ 1T = L(30) − L(91). Lãi = Gốc × Lãi suất × Số ngày / 365 (30/91/182).")


# ----------------------------------------------------------------------------
# 8. BÁO CÁO
# ----------------------------------------------------------------------------
def page_report(ctx):
    cfg, res, tx, as_of = ctx["cfg"], ctx["res"], ctx["tx"], ctx["as_of"]
    st.header("📑 Báo cáo")
    c = st.columns(3)
    gran = c[0].radio("Gộp theo", ["Ngày", "Tháng", "Năm"], horizontal=True, index=1)
    src = c[1].radio("Nguồn số liệu", ["Thực tế (đã ghi)", "Dự phóng (kế hoạch)"], horizontal=False)
    freq = {"Ngày": "D", "Tháng": "M", "Năm": "Y"}[gran]
    if src.startswith("Thực"):
        d = tx.copy()
        d["Dong"] = C.tx_effect(d)
        d["Thu"] = d["Dong"].where((d["Loai"] == "Thu"), 0)
        d["Chi"] = (-d["Dong"]).where(d["Loai"] == "Chi", 0)
        d["Chuyen_quy_rong"] = d["Dong"].where(d["Loai"] == "Chuyển quỹ", 0)
        dt = "Ngay"
    else:
        sim = ctx["sim"]()["events"]
        d = sim[sim["Nhom"].isin([C.G_LUONG, C.G_SH, C.G_AIA, C.G_TG, C.G_DONG, C.G_HOT, C.G_KHAC])].copy()
        d["Thu"] = d["So_tien"].clip(lower=0)
        d["Chi"] = (-d["So_tien"]).clip(lower=0)
        d["Chuyen_quy_rong"] = 0
        d = pd.concat([d, sim[sim["Nhom"].isin([C.G_MO, C.G_DAOHAN])].assign(Thu=0, Chi=0, Chuyen_quy_rong=lambda x: x["So_tien"])])
        dt = "Ngay"
    if d.empty:
        st.info("Chưa có dữ liệu.")
        rep = pd.DataFrame(columns=["Ky", "Thu", "Chi", "Thu_tru_chi", "Chuyen_quy_rong"])
    else:
        lo, hi = d[dt].min().date(), d[dt].max().date()
        rng = c[2].date_input("Khoảng ngày", value=(lo, hi), format="DD/MM/YYYY")
        if isinstance(rng, tuple) and len(rng) == 2:
            d = d[(d[dt] >= pd.Timestamp(rng[0])) & (d[dt] <= pd.Timestamp(rng[1]))]
        key = d[dt].dt.to_period(freq)
        rep = d.groupby(key)[["Thu", "Chi", "Chuyen_quy_rong"]].sum().reset_index().rename(columns={dt: "Ky"})
        rep["Ky"] = rep["Ky"].astype(str)
        rep.insert(3, "Thu_tru_chi", rep["Thu"] - rep["Chi"])
        show(rep, money=["Thu", "Chi", "Thu_tru_chi", "Chuyen_quy_rong"],
             rename={"Ky": gran, "Thu_tru_chi": "Thu − Chi", "Chuyen_quy_rong": "Chuyển quỹ ròng (+ về / − gửi)"})
    sim = ctx["sim"]()
    mt = C.monthly_table(sim["events"], sim["daily"], res["opening"])
    mb = C.monthly_table(res["base"]["events"], res["base"]["daily"], res["opening"])
    s1 = C.liquidity_summary(res["base"]["daily"], cfg.nguong)
    overview = pd.DataFrame([
        ("Ngày tham chiếu", f"{as_of:%d/%m/%Y}"), ("Quỹ thanh khoản đầu ngày", res["opening"]),
        ("Đáy thanh khoản (không gửi TK)", s1["min_val"]), ("Ngày chạm đáy", f"{s1['min_date']:%d/%m/%Y}"),
        ("Lãi tiết kiệm mô phỏng tối ưu", sim["tong_lai"]), ("Tồn quỹ + sổ đang gửi cuối kỳ (tối ưu)", float(sim["daily"].iloc[-1]["Tong_thanh_khoan"]))],
        columns=["Chi_tieu", "Gia_tri"])
    pn = C.hui_pnl(ctx["lich"], ctx["ds"])
    daily = sim["daily"].rename(columns={"So_du": "So_du_co_toi_uu"}).merge(
        res["base"]["daily"][["Ngay", "So_du"]].rename(columns={"So_du": "So_du_khong_gui_TK"}), on="Ngay")
    sheets = {"Tong_Quan": overview, "Bao_Cao": rep, "Dong_Tien_Thang_KhongGui": mb, "Dong_Tien_Thang_ToiUu": mt,
              "Dong_Tien_Theo_Ngay": daily[["Ngay", "So_du_khong_gui_TK", "So_du_co_toi_uu", "Von_TK", "Tong_thanh_khoan"]],
              "Lich_Ky_Hui": ctx["lich"], "Hui_LaiLo": pn, "So_Tiet_Kiem": ctx["so"], "Giao_Dich_Thuc_Te": tx}
    data = R.export_xlsx(sheets, titles={"Bao_Cao": f"BÁO CÁO THEO {gran.upper()} - {src}"})
    st.download_button("⬇️ Xuất file Excel (.xlsx, nhiều sheet)", data, file_name=f"Bao_Cao_{as_of:%Y%m%d}.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", type="primary")


# ----------------------------------------------------------------------------
# 9. CÀI ĐẶT
# ----------------------------------------------------------------------------
def page_settings(ctx):
    cfgdf, plan, cfg = ctx["cfgdf"], ctx["plan"], ctx["cfg"]
    st.header("⚙️ Cài đặt")
    st.subheader("Tham số chung")
    e = st.data_editor(cfgdf, hide_index=True, width="stretch", key="cfg_editor", disabled=["Ma"])
    if st.button("Lưu tham số", type="primary"):
        e = e.copy()
        e["Gia_tri"] = e["Gia_tri"].map(lambda v: float(v) if str(v).replace(".", "", 1).replace("-", "", 1).isdigit() else v)
        save("1_Cau_Hinh", e)
        st.rerun()
    st.subheader("Kế hoạch thu/chi định kỳ")
    p = st.data_editor(plan, hide_index=True, width="stretch", num_rows="dynamic", key="plan_editor",
                       column_config={"Thang": st.column_config.DateColumn("Tháng", format="MM/YYYY"), "Luong": NUM, "Sinh_hoat": NUM, "BH_AIA": NUM, "Tra_gop": NUM})
    c = st.columns(2)
    if c[0].button("Lưu kế hoạch định kỳ"):
        save("6_Ke_Hoach_Dinh_Ky", C.normalize("6_Ke_Hoach_Dinh_Ky", p))
        st.rerun()
    if c[1].button("Tạo lại từ tham số (Trả góp tự ngắt)"):
        months = pd.period_range(cfg.ngay_dau_ky, cfg.ngay_ket_thuc, freq="M")
        rows = [dict(Thang=m.to_timestamp(), Luong=cfg.luong, Sinh_hoat=cfg.sinh_hoat, BH_AIA=cfg.aia,
                     Tra_gop=cfg.tra_gop if m.to_timestamp() <= cfg.tra_gop_den else 0) for m in months]
        save("6_Ke_Hoach_Dinh_Ky", pd.DataFrame(rows))
        st.rerun()
    st.subheader("Sao lưu")
    allsheets = {n: ctx["data"][n] for n in C.SHEETS}
    st.download_button("⬇️ Tải bản sao lưu toàn bộ 6 sheet (.xlsx)", R.export_xlsx({k: C.to_text_frame(k, v) for k, v in allsheets.items()}),
                       file_name=f"Sao_Luu_{today():%Y%m%d}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    st.caption(f"Nơi lưu dữ liệu hiện tại: **{get_store().kind}**")


# ----------------------------------------------------------------------------
# MAIN
# ----------------------------------------------------------------------------
PAGES = {"🏠 Tổng quan": page_dashboard, "💸 Thu – Chi": page_txn, "🎲 Hụi": page_hui, "🏦 Tiết kiệm": page_savings,
         "📈 Dòng tiền": page_cashflow, "💹 Lợi nhuận": page_profit, "🧮 Tối ưu vốn": page_optimize,
         "📑 Báo cáo": page_report, "⚙️ Cài đặt": page_settings}


def main():
    login_gate()
    store = get_store()
    data = load_all(store, store.kind)
    if data["1_Cau_Hinh"].empty:
        bootstrap_page()
    cfg = C.load_cfg(data["1_Cau_Hinh"])
    with st.sidebar:
        st.title("💰 Dòng tiền & Hụi")
        page = st.radio("Phân hệ", list(PAGES), label_visibility="collapsed", key="nav")
        d0 = max(today(), cfg.ngay_dau_ky)
        as_of = pd.Timestamp(st.date_input("Mốc tính dự phóng", value=d0.date(), format="DD/MM/YYYY",
                                           help="Số dư tính đầu ngày này, dự phóng từ ngày này trở đi (mặc định: hôm nay)"))
        if st.button("🔄 Tải lại dữ liệu"):
            st.cache_data.clear()
            st.rerun()
        if secret("app_password") and st.button("Đăng xuất"):
            st.session_state["auth"] = False
            st.rerun()
        st.caption(f"Lưu tại: {store.kind}")
    d = dict(tx=data["2_Giao_Dich_Thuc_Te"], plan=data["6_Ke_Hoach_Dinh_Ky"], lich=data["4_Lich_Ky_Hui"],
             so=data["5_So_Tiet_Kiem"], ds=data["3_Danh_Sach_Hui"])
    if as_of > cfg.ngay_ket_thuc:
        st.warning("Mốc tính vượt quá ngày kết thúc kế hoạch.")
        as_of = cfg.ngay_ket_thuc
    res = C.run_scenarios(d, cfg, as_of)
    cache = {}

    def sim():
        if "s" not in cache:
            cache["s"] = C.simulate_optimal(d, cfg, as_of)
        return cache["s"]

    has_plan = (d["so"]["Trang_thai"] == "Kế hoạch").any()
    ctx = dict(data=data, cfg=cfg, cfgdf=data["1_Cau_Hinh"], as_of=as_of, res=res, sim=sim,
               line=res["plan"] if has_plan else res["base"], **d)
    PAGES[page](ctx)


main()
