# Dòng tiền & Hụi (Streamlit + Google Sheets)

## Cấu trúc
| File | Vai trò |
|---|---|
| `app.py` | Giao diện: đăng nhập PIN + 8 phân hệ + Cài đặt |
| `core.py` | Logic nghiệp vụ (dòng tiền theo ngày, đáy thanh khoản, tối ưu sổ 1T/3T/6T, lãi/lỗ hụi) |
| `storage.py` | Đọc/ghi Google Sheets (hoặc `data_local.xlsx` khi chạy thử) |
| `report.py` | Xuất Excel nhiều sheet |
| `seed_data.py` | Chuyển file Excel kế hoạch v6 thành 6 sheet dữ liệu |

## Thiết lập (một lần)
1. **Google Cloud Console** → tạo project → bật **Google Sheets API** và **Google Drive API** → tạo **Service Account** → tạo khóa JSON.
2. Tạo một **Google Sheet trống**, chia sẻ quyền **Editor** cho email của Service Account (`...@...iam.gserviceaccount.com`).
3. Đưa code lên **GitHub (repo PRIVATE)**. Không đưa file khóa JSON, `secrets.toml` hay file Excel dữ liệu lên GitHub.
4. **Streamlit Community Cloud** → New app → chọn repo, file `app.py` → Settings → **Secrets**: dán nội dung theo `.streamlit/secrets.toml.example`.
5. Mở app, đăng nhập bằng PIN. Lần đầu app hiện màn hình **Khởi tạo dữ liệu**: tải lên `du_lieu_khoi_tao.xlsx` (hoặc chính file Excel kế hoạch v6) → app tự tạo/ghi 6 sheet vào Google Sheet.

Thay vì bước 5 có thể chạy: `python seed_data.py Ke_Hoach.xlsx --push` (đọc `.streamlit/secrets.toml`).

## Chạy thử trên máy (không cần Google)
```
pip install -r requirements.txt
streamlit run app.py        # dữ liệu lưu ở data_local.xlsx
```

## Giả định cần bạn kiểm tra (sheet `1_Cau_Hinh`)
- Ngày đóng AIA và trả góp xe: đặt ngày **05** (file Excel không ghi ngày).
- Sinh hoạt 2tr: phân bổ **đều theo ngày** trong tháng.
- Hụi 10 ngày: mức đóng 1,75tr/kỳ (suy từ 5,25tr/tháng), khui **ngày 20/03/2027** (tiền về 22/03).
- Ngưỡng an toàn quỹ: **1.000.000đ** (đổi trong Cài đặt).
