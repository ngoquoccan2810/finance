"""
storage.py - Lớp lưu trữ: Google Sheets (chạy thật) hoặc file xlsx cục bộ (chạy thử/offline).
Mỗi lần ghi là ghi đè nguyên sheet (dữ liệu nhỏ) -> đơn giản, ít lỗi, ít lượt gọi API.
"""
from __future__ import annotations

import os

import pandas as pd

import core as C


def _py(v):
    """numpy/pandas -> kiểu Python thuần để gửi lên Google API."""
    if v is None or v is pd.NaT:
        return ""
    if hasattr(v, "item"):
        v = v.item()
    if isinstance(v, float):
        if v != v:
            return ""
        return int(v) if v.is_integer() else v
    return v


class LocalStore:
    kind = "Tệp cục bộ (data_local.xlsx)"

    def __init__(self, path: str = "data_local.xlsx"):
        self.path = path
        if not os.path.exists(path):
            with pd.ExcelWriter(path, engine="openpyxl") as w:
                for n, cols in C.SHEETS.items():
                    pd.DataFrame(columns=cols).to_excel(w, sheet_name=n, index=False)

    def read(self, name: str) -> pd.DataFrame:
        try:
            return pd.read_excel(self.path, sheet_name=name, dtype=object)
        except ValueError:
            return pd.DataFrame(columns=C.SHEETS[name])

    def write(self, name: str, df: pd.DataFrame) -> None:
        sheets = {n: self.read(n) for n in C.SHEETS if n != name}
        with pd.ExcelWriter(self.path, engine="openpyxl") as w:
            for n in C.SHEETS:
                (df if n == name else sheets[n]).to_excel(w, sheet_name=n, index=False)


class GSheetStore:
    kind = "Google Sheets"

    def __init__(self, creds: dict, spreadsheet: str):
        import gspread
        gc = gspread.service_account_from_dict(dict(creds))
        self.sh = gc.open_by_url(spreadsheet) if spreadsheet.startswith("http") else gc.open_by_key(spreadsheet)
        self._ws = {w.title: w for w in self.sh.worksheets()}
        for n, cols in C.SHEETS.items():  # tự tạo sheet còn thiếu
            if n not in self._ws:
                ws = self.sh.add_worksheet(title=n, rows=200, cols=max(len(cols), 8))
                ws.update(values=[cols], range_name="A1")
                self._ws[n] = ws

    def read(self, name: str) -> pd.DataFrame:
        try:
            from gspread.utils import ValueRenderOption
            opt = ValueRenderOption.unformatted
        except Exception:  # pragma: no cover
            opt = "UNFORMATTED_VALUE"
        vals = self._ws[name].get_all_values(value_render_option=opt)
        if not vals:
            return pd.DataFrame(columns=C.SHEETS[name])
        head, rows = vals[0], vals[1:]
        return pd.DataFrame([r + [""] * (len(head) - len(r)) for r in rows], columns=head)

    def write(self, name: str, df: pd.DataFrame) -> None:
        ws = self._ws[name]
        t = C.to_text_frame(name, df)
        rows = [list(t.columns)] + [[_py(v) for v in r] for r in t.itertuples(index=False, name=None)]
        ws.clear()
        if ws.row_count < len(rows) + 20:
            ws.resize(rows=len(rows) + 50)
        ws.update(values=rows, range_name="A1")


def get_store_from_toml(path: str = ".streamlit/secrets.toml"):
    """Dùng cho script seed chạy ngoài Streamlit."""
    import tomllib
    with open(path, "rb") as f:
        s = tomllib.load(f)
    return GSheetStore(s["gcp_service_account"], s["spreadsheet"])
