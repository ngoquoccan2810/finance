"""report.py - Xuất báo cáo .xlsx nhiều sheet, giữ định dạng gọn gàng như file kế hoạch."""
from __future__ import annotations

import io

import pandas as pd
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HEAD_FILL = PatternFill("solid", fgColor="1F4E78")
THIN = Side(style="thin", color="BFBFBF")


def export_xlsx(sheets: dict[str, pd.DataFrame], titles: dict[str, str] | None = None) -> bytes:
    """sheets: {tên sheet: DataFrame}. Cột ngày -> dd/mm/yyyy, cột số -> #,##0; có dòng tiêu đề, freeze header."""
    titles = titles or {}
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl", datetime_format="DD/MM/YYYY") as w:
        for name, df in sheets.items():
            safe = name[:31]
            start = 2 if name in titles else 0
            df.to_excel(w, sheet_name=safe, index=False, startrow=start)
            ws = w.sheets[safe]
            if name in titles:
                ws["A1"] = titles[name]
                ws["A1"].font = Font(name="Arial", bold=True, size=12)
            hr = start + 1
            for c in range(1, len(df.columns) + 1):
                cell = ws.cell(hr, c)
                cell.font = Font(name="Arial", bold=True, color="FFFFFF", size=10)
                cell.fill = HEAD_FILL
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                letter = get_column_letter(c)
                col = df.iloc[:, c - 1]
                width = max([len(str(df.columns[c - 1]))] + [len(str(v)) for v in col.head(200)]) + 3
                ws.column_dimensions[letter].width = min(max(width, 11), 48)
                is_num = pd.api.types.is_numeric_dtype(col) and not pd.api.types.is_bool_dtype(col)
                for r in range(hr + 1, hr + 1 + len(df)):
                    cc = ws.cell(r, c)
                    cc.font = Font(name="Arial", size=10)
                    cc.border = Border(bottom=THIN)
                    if is_num:
                        cc.number_format = "0.0%" if "suat" in str(df.columns[c - 1]).lower() else "#,##0;[Red]-#,##0;-"
            ws.freeze_panes = ws.cell(hr + 1, 1)
    return buf.getvalue()
