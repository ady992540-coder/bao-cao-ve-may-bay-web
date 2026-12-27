# Báo cáo vé máy bay — Web 24/7 (NEON EQVN)

Chuyển từ Google Sheet **“机票费用： 大宝-12-26”** (tab `报表`, gid 1458827228) và bộ mã Apps Script
(`Triggers.gs`, `SummaryReport.gs`, `SingleReport.gs`, `Utils.gs`, `doiMau.gs`) sang web Flask
để dùng các chức năng đó trên trình duyệt. **Mở tự do — không cần đăng nhập.**

## Chức năng

| Chức năng web | Tương ứng Apps Script |
|---|---|
| Xem/lọc bảng chi phí 718 dòng (lọc chữ, trạng thái, **theo tháng**) | — |
| **➕ Thêm dòng**: nhập dòng mới vào tab `报表` (cột A–I, L); cột J tự tính USDT | — |
| **📅 Báo cáo theo tháng**: số dòng, số đơn, khách, tổng USDT, tỷ trọng, đã/chưa thanh toán | — |
| Tích chọn nhiều dòng → hóa đơn → **In / Lưu PDF** (logo, tiêu đề, bảng 10 cột, tổng USDT, quảng cáo) | `generateSelectedRowsSummary()` + `insertBaoQuanLogos()` |
| **Tách in**: Phần 1 (bỏ 2 đơn cuối) / Phần 2 (2 đơn cuối) | — |
| **📄 Báo cáo 1 đơn** đa ngôn ngữ (7 bộ nhãn) | `exportBilingualReport(row)` |
| Đổi **付款情况** (cột L) ngay trên web → ghi Google Sheet, dòng đổi màu xanh/đỏ | `doiMau.gs` → `onEdit(e)` |
| Giao diện **NEON EQVN** (đỏ `#8c0007`/`#a80810`/`#c20811` + neon `#ff2d55`) với 2 logo công ty | — |
| `/health` cho UptimeRobot | — |

## Biến môi trường (đặt trên Render)

| Biến | Ý nghĩa |
|---|---|
| `SPREADSHEET_ID` | ID Google Sheet (mặc định bảng báo cáo vé máy bay) |
| `SHEET_TAB` | Tên tab (mặc định `报表`) |
| `GOOGLE_CREDENTIALS_FILE` | File Service Account: `/etc/secrets/fb_sheet_sa.json` (Render Secret File) |
| `BAOCAO_CACHE_SECONDS` | Thời gian cache dữ liệu Sheet (mặc định 45 giây) |
| `BAOCAO_ALLOW_EDIT=0` | Tắt chức năng ghi dữ liệu về Sheet |

## Endpoint

| Đường dẫn | Việc |
|---|---|
| `/` | Danh sách + lọc (chữ / tháng / trạng thái) |
| `/them-dong` | Form thêm dòng mới (GET/POST) |
| `/bao-cao-thang` | Báo cáo tổng hợp theo tháng |
| `/hoa-don?rows=4,5,...` | Hóa đơn in PDF (`&phan=1` / `&phan=2` để tách 2 đơn cuối) |
| `/bao-cao-don?row=N` | Báo cáo 1 đơn 7 ngôn ngữ |
| `POST /api/trang-thai` | Cập nhật 付款情况 cột L |
| `/health` | JSON trạng thái cho UptimeRobot |

## Chạy thử trên máy

```bash
pip install -r requirements.txt
set GOOGLE_CREDENTIALS_FILE=..\fb_sheet_sa.json
python app.py
# mở http://127.0.0.1:8080/
```

## Ghi chú in PDF

- Nút **🖨️ In / Lưu PDF** mở hộp thoại in của trình duyệt — chọn *Save as PDF / Lưu dưới dạng PDF*.
- Khổ in khai báo bằng CSS `@page { size: 841pt 708pt }` (khổ gốc của báo cáo).
- Khi chọn ≥ 3 đơn, trang hóa đơn có thêm liên kết **Phần 1 / Phần 2** để tách 2 đơn cuối.

## Bảo mật

- Trang mở tự do cho mọi người có link; ai có link cũng xem hóa đơn và thêm/sửa được dữ liệu.
- Không có bí mật trong mã nguồn: Service Account nằm ở Render Secret File.
