# Báo cáo vé máy bay — Web 24/7

Chuyển từ Google Sheet **“机票费用： 大宝-12-26”** (tab `报表`, gid 1458827228) và bộ mã Apps Script
(`Triggers.gs`, `SummaryReport.gs`, `SingleReport.gs`, `Utils.gs`, `doiMau.gs`) sang web Flask
để dùng các chức năng đó trên trình duyệt.

## Chức năng

| Chức năng web | Tương ứng Apps Script |
|---|---|
| Xem/lọc bảng chi phí 718 dòng (tab `报表`) | — |
| Tích chọn nhiều dòng → xem hóa đơn → **In / Lưu PDF** (logo, tiêu đề, bảng 10 cột, tổng USDT, quảng cáo) | `generateSelectedRowsSummary()` + `insertBaoQuanLogos()` |
| **Tách in**: Phần 1 (bỏ 2 đơn cuối) / Phần 2 (2 đơn cuối) | Yêu cầu ngày 27/12/2026 |
| **Báo cáo 1 đơn** đa ngôn ngữ (7 bộ nhãn: 默认, 越南, 泰国, 缅甸, 柬埔寨, 菲律宾, 马来西亚) | `exportBilingualReport(row)` |
| Đổi **付款情况** (cột L) ngay trên web → ghi Google Sheet, dòng đổi màu xanh/đỏ | `doiMau.gs` → `onEdit(e)` |
| `/health` cho UptimeRobot | — |

## Biến môi trường (đặt trên Render)

| Biến | Ý nghĩa |
|---|---|
| `SPREADSHEET_ID` | ID Google Sheet (mặc định bảng báo cáo vé máy bay) |
| `SHEET_TAB` | Tên tab (mặc định `报表`) |
| `BAOCAO_USER`, `BAOCAO_PASSWORD` | Đăng nhập Basic Auth |
| `GOOGLE_CREDENTIALS_FILE` | File Service Account: `/etc/secrets/fb_sheet_sa.json` (Render Secret File) |
| `BAOCAO_CACHE_SECONDS` | Thời gian cache dữ liệu Sheet (mặc định 45 giây) |
| `BAOCAO_ALLOW_EDIT=0` | Tắt chức năng ghi trạng thái về Sheet |

## Chạy thử trên máy

```bash
pip install -r requirements.txt
set GOOGLE_CREDENTIALS_FILE=..\fb_sheet_sa.json
set BAOCAO_USER=admin
set BAOCAO_PASSWORD=...
python app.py
# mở http://127.0.0.1:8080/
```

## Ghi chú in PDF

- Nút **🖨️ In / Lưu PDF** mở hộp thoại in của trình duyệt — chọn *Save as PDF / Lưu dưới dạng PDF*.
- Khổ in khai báo bằng CSS `@page { size: 841pt 708pt }` (khổ gốc của báo cáo).
- Khi chọn ≥ 3 đơn, trang hóa đơn có thêm liên kết **Phần 1 / Phần 2** để tách 2 đơn cuối.

## Bảo mật

- Không có bí mật trong mã nguồn: Service Account nằm ở Render Secret File, mật khẩu Basic Auth ở biến môi trường.
- `/health` công khai cho UptimeRobot; mọi trang khác cần đăng nhập.
