"""
================================================================
  BÁO CÁO VÉ MÁY BAY — WEB 24/7 (NEON EQVN)
================================================================
Chuyển từ Google Sheet “机票费用： 大宝-12-26” (tab 报表) + bộ mã
Apps Script (khiSuaBangTinh / generateSelectedRowsSummary /
exportBilingualReport / doiMau.onEdit / insertBaoQuanLogos) sang web.

CHỨC NĂNG (MỞ TỰ DO — KHÔNG CẦN ĐĂNG NHẬP):
    GET  /                     Bảng chi phí: lọc theo chữ, trạng thái, tháng
    GET  /them-dong            Form thêm 1 dòng mới vào tab 报表
    POST /them-dong            Ghi dòng mới (cột A–I, L); cột J tự tính USDT
    GET  /bao-cao-thang        Báo cáo tổng hợp theo từng tháng
    GET  /hoa-don?rows=...     Hóa đơn nhiều dòng (giống bản gốc) — in/lưu PDF
         &phan=1|2             Tách riêng 2 đơn cuối thành bản in riêng
    GET  /bao-cao-don?row=N    Báo cáo 1 dòng đa ngôn ngữ (7 bộ nhãn)
    POST /api/trang-thai       Ghi 付款情况 (cột L) lên Google Sheet
    GET  /health               JSON trạng thái cho UptimeRobot

BIẾN MÔI TRƯỜNG:
    SPREADSHEET_ID            ID Google Sheet (mặc định bảng báo cáo vé máy bay)
    SHEET_TAB                 Tên tab (mặc định “报表”)
    GOOGLE_CREDENTIALS_FILE   Đường dẫn Service Account JSON
                              (Render: /etc/secrets/fb_sheet_sa.json)
    BAOCAO_CACHE_SECONDS      Thời gian cache dữ liệu Sheet (mặc định 45 giây)
    BAOCAO_ALLOW_EDIT=0       Tắt ghi dữ liệu về Google Sheet
    PORT                      Render tự cấp
"""

from __future__ import annotations

import os
import re
import threading
import time
from datetime import date as date_cls
from datetime import datetime, timedelta

from flask import Flask, Response, jsonify, redirect, render_template, request, url_for
from google.oauth2.service_account import Credentials
from googleapiclient.discovery import build

BASE_DIR = os.path.dirname(os.path.abspath(__file__))

SPREADSHEET_ID = os.getenv(
    "SPREADSHEET_ID", "1ZG1HndN8xwmgocL6aaxl0YH9RPSuxElGA3dS9WyfwdA").strip()
SHEET_TAB = os.getenv("SHEET_TAB", "报表").strip()
CACHE_SECONDS = max(10, int(os.getenv("BAOCAO_CACHE_SECONDS", "45")))
ALLOW_EDIT = os.getenv("BAOCAO_ALLOW_EDIT", "1").strip().lower() not in ("0", "false", "no", "off")

MAX_ROW = 1000
FIRST_DATA_ROW = 4          # dòng tiêu đề ở hàng 3 (tab “报表”)
COL_STATUS = "L"            # cột 付款情况
VALID_STATUS = ("", "已付款", "未付款")
CURRENCIES = ["RMB", "THB", "MYR", "VND", "USD", "MMK", "KHR", "PHP"]

INVOICE_HEADERS = [
    "日期 (Ngày)", "订单代码 (Mã đơn)", "付款人 (Người trả)", "收款人 (Người nhận)",
    "人数 (Pax)", "类别 (Loại)", "用途 (Chi tiết)", "单位 (Đơn vị)",
    "金额 (Số tiền)", "金额USDT (Thành tiền)",
]

# Từ điển nhãn báo cáo 1 dòng (chuyển từ SingleReport.gs, sửa lỗi tiếng Thái “tiền” → “เงิน”)
LABELS = {
    "默认": ["日期 (Ngày đặt)", "订单代码 (Mã đơn)", "付款人 (Người thanh toán)",
             "收款人 (Người nhận)", "人数 (Số người)", "类别 (Loại)",
             "用途/详情 (Chi tiết)", "单位 (Đơn vị)", "金额 (Số tiền)",
             "金额USDT (Thành tiền)"],
    "越南": ["日期 (Ngày đặt)", "订单代码 (Mã đơn hàng)", "付款人 (Người thanh toán)",
             "收款人 (Người nhận)", "人数 (Số người)", "类别 (Loại dịch vụ)",
             "用途/详情 (Chi tiết công việc)", "单位 (Đơn vị tính)",
             "金额 (Số tiền gốc)", "金额USDT (Thành tiền USDT)"],
    "泰国": ["日期 (วันที่)", "订单代码 (รหัสการสั่งซื้อ)", "付款人 (ผู้ชำระเงิน)",
             "收款人 (ผู้รับเงิน)", "人数 (จำนวนคน)", "类别 (ประเภทบริการ)",
             "用途/详情 (รายละเอียด)", "单位 (สกุลเงิน)", "金额 (จำนวนเงิน)",
             "金额USDT (ยอดรวม USDT)"],
    "缅甸": ["日期 (ရက်စွဲ)", "订单代码 (အော်ဒါနံပါတ်)", "付款人 (ငွေပေးချေသူ)",
             "收款人 (ငွေလက်ခံသူ)", "人数 (လူဦးရေ)", "类别 (ဝန်ဆောင်မှုအမျိုးအစား)",
             "用途/详情 (အသေးစိတ်)", "单位 (ငွေကြေး)", "金额 (မူရင်းပမာဏ)",
             "金额USDT (USDT စုစုပေါင်း)"],
    "柬埔寨": ["日期 (កាលបរិច្ឆេទ)", "订单代码 (លេខកូដបញ្ជាទិញ)", "付款人 (អ្នកបង់ប្រាក់)",
               "收款人 (អ្នកទទួល)", "人数 (ចំនួនមនុស្ស)", "类别 (ប្រភេទសេវាកម្ម)",
               "用途/详情 (ព័ត៌មានលម្អិត)", "单位 (រូបិយប័ណ្ណ)", "金额 (ចំនួនទឹកប្រាក់)",
               "金额USDT (សរុប USDT)"],
    "菲律宾": ["日期 (Date)", "订单代码 (Order ID)", "付款人 (Payer)", "收款人 (Payee)",
               "人数 (Pax)", "类别 (Service Type)", "用途/详情 (Details)",
               "单位 (Currency)", "金额 (Amount)", "金额USDT (Total USDT)"],
    "马来西亚": ["日期 (Tarikh)", "订单代码 (Kod Pesanan)", "付款人 (Pembayar)",
                 "收款人 (Penerima)", "人数 (Bilangan Orang)", "类别 (Jenis Perkhidmatan)",
                 "用途/详情 (Butiran)", "单位 (Mata Wang)", "金额 (Jumlah Asal)",
                 "金额USDT (Jumlah USDT)"],
}

LANG_ORDER = ["默认", "越南", "泰国", "缅甸", "柬埔寨", "菲律宾", "马来西亚"]

# ---------------------------------------------------------------------------
#  Kết nối Google Sheets + cache
# ---------------------------------------------------------------------------
_client = None
_client_lock = threading.Lock()
_sheet_id = None
_sheet_id_lock = threading.Lock()
_cache = {"rows": None, "built_at": 0.0, "error": ""}
_cache_lock = threading.Lock()


def _cred_path() -> str:
    p = os.getenv("GOOGLE_CREDENTIALS_FILE", "").strip()
    if p and os.path.isfile(p):
        return p
    for cand in (
        "/etc/secrets/fb_sheet_sa.json",
        os.path.join(BASE_DIR, "fb_sheet_sa.json"),
        os.path.abspath(os.path.join(BASE_DIR, "..", "fb_sheet_sa.json")),
    ):
        if os.path.isfile(cand):
            return cand
    raw = (os.getenv("GOOGLE_CREDENTIALS", "") or "").strip()
    if raw:
        tmp = "/tmp/fb_sheet_sa.json"
        if not os.path.isfile(tmp):
            with open(tmp, "w", encoding="utf-8") as f:
                f.write(raw)
        return tmp
    raise RuntimeError(
        "Thiếu Service Account: đặt GOOGLE_CREDENTIALS_FILE (Render: "
        "/etc/secrets/fb_sheet_sa.json) hoặc biến GOOGLE_CREDENTIALS.")


def _sheets():
    global _client
    if _client is None:
        with _client_lock:
            if _client is None:
                creds = Credentials.from_service_account_file(
                    _cred_path(),
                    scopes=["https://www.googleapis.com/auth/spreadsheets"])
                _client = build("sheets", "v4", credentials=creds,
                                cache_discovery=False)
    return _client


def _tab_sheet_id():
    global _sheet_id
    if _sheet_id is None:
        with _sheet_id_lock:
            if _sheet_id is None:
                meta = _sheets().spreadsheets().get(
                    spreadsheetId=SPREADSHEET_ID,
                    fields="sheets.properties(sheetId,title)").execute()
                for sh in meta.get("sheets", []):
                    p = sh.get("properties", {})
                    if p.get("title") == SHEET_TAB:
                        _sheet_id = p.get("sheetId")
                        break
    return _sheet_id


def _num(s):
    s = str(s).strip().replace(" ", "")
    if not s:
        return None
    if "," in s:
        s = s.replace(".", "").replace(",", ".")
    try:
        return float(s)
    except Exception:
        return None


def _vn(n, dec: int = 2) -> str:
    """141663.65 → '141.663,65' (định dạng Việt Nam)."""
    s = f"{float(n):,.{dec}f}"
    return s.replace(",", "X").replace(".", ",").replace("X", ".")


def _date_fields(raw_a, display: str):
    """Trả về (date_text dd/mm/yyyy, month_key yyyy-mm, month_label, month_short)."""
    dt = None
    try:
        if isinstance(raw_a, (int, float)):
            dt = datetime(1899, 12, 30) + timedelta(days=float(raw_a))
        else:
            m = re.match(r"^\s*(\d{1,2})\s*/\s*(\d{1,2})\s*(?:/\s*(\d{2,4}))?", str(raw_a or display))
            if m:
                day, month = int(m.group(1)), int(m.group(2))
                year = int(m.group(3)) if m.group(3) else datetime.now().year
                if year < 100:
                    year += 2000
                dt = datetime(year, month, day)
    except Exception:
        dt = None
    if dt is None:
        return str(display or "").strip(), "", "Không rõ tháng", ""
    return (dt.strftime("%d/%m/%Y"), dt.strftime("%Y-%m"),
            f"Tháng {dt.month:02d}/{dt.year}", dt.strftime("%m/%Y"))


def _fetch_rows() -> list[dict]:
    svc = _sheets()
    tab = f"'{SHEET_TAB}'"
    vals = svc.spreadsheets().values().get(
        spreadsheetId=SPREADSHEET_ID,
        range=f"{tab}!A{FIRST_DATA_ROW}:{COL_STATUS}{MAX_ROW}").execute().get("values", [])
    raw_a = svc.spreadsheets().values().get(
        spreadsheetId=SPREADSHEET_ID,
        range=f"{tab}!A{FIRST_DATA_ROW}:A{MAX_ROW}",
        valueRenderOption="UNFORMATTED_VALUE",
        dateTimeRenderOption="SERIAL_NUMBER").execute().get("values", [])
    rows: list[dict] = []
    for i, v in enumerate(vals):
        v = list(v) + [""] * (12 - len(v))
        if not str(v[0]).strip():
            continue
        row_num = FIRST_DATA_ROW + i
        ra = raw_a[i][0] if i < len(raw_a) and raw_a[i] else v[0]
        date_text, month_key, month_label, month_short = _date_fields(ra, str(v[0]))
        usdt = _num(v[9])
        rows.append({
            "row": row_num,
            "date": date_text,
            "month_key": month_key,
            "month_label": month_label,
            "month_short": month_short,
            "order": str(v[1]).strip(),
            "payer": str(v[2]).strip(),
            "payee": str(v[3]).strip(),
            "pax": str(v[4]).strip(),
            "cat": str(v[5]).strip(),
            "detail": str(v[6]).strip(),
            "cur": str(v[7]).strip(),
            "amount": str(v[8]).strip(),
            "usdt_raw": str(v[9]).strip(),
            "usdt": usdt if usdt is not None else 0.0,
            "status": str(v[11]).strip(),
        })
    return rows


def get_rows(force: bool = False) -> tuple[list[dict], str]:
    now = time.time()
    with _cache_lock:
        if not force and _cache["rows"] is not None and now - _cache["built_at"] < CACHE_SECONDS:
            return _cache["rows"], _cache["error"]
    try:
        rows = _fetch_rows()
        with _cache_lock:
            _cache["rows"] = rows
            _cache["built_at"] = time.time()
            _cache["error"] = ""
    except Exception as exc:  # noqa: BLE001
        with _cache_lock:
            if _cache["rows"] is None:
                _cache["rows"] = []
            _cache["error"] = f"{type(exc).__name__}: {str(exc)[:300]}"
    with _cache_lock:
        return _cache["rows"], _cache["error"]


def _invalidate_cache():
    with _cache_lock:
        _cache["built_at"] = 0.0


def _months_list(rows: list[dict]) -> list[dict]:
    dem = {}
    for r in rows:
        k = r["month_key"] or "?"
        if k not in dem:
            dem[k] = {"key": k,
                      "label": r["month_label"] if k != "?" else "Không rõ tháng",
                      "count": 0}
        dem[k]["count"] += 1
    return sorted(dem.values(), key=lambda x: (x["key"] == "?", x["key"]))


# ---------------------------------------------------------------------------
#  Flask
# ---------------------------------------------------------------------------
app = Flask(__name__)
app.json.ensure_ascii = False


@app.route("/robots.txt")
def robots():
    return Response("User-agent: *\nDisallow: /\n", mimetype="text/plain")


@app.route("/favicon.ico")
def favicon():
    return ("", 204)


@app.route("/health")
def health():
    rows, err = get_rows()
    return jsonify(ok=True, service="bao-cao-ve-may-bay", data_ready=bool(rows),
                   rows=len(rows), error=err,
                   time=datetime.now().strftime("%d/%m/%Y %H:%M:%S"))


def _detect_lang(r: dict) -> str:
    text = f"{r.get('cat','')} {r.get('detail','')} {r.get('cur','')}".lower()
    rules = [
        ("越南", ("越南", "vnd", "岘港", "芽庄", "富国", "phú quốc")),
        ("泰国", ("泰国", "thb", "曼谷", "bangkok", "普吉", "清迈")),
        ("缅甸", ("缅甸", "mmk", "仰光", "yangon", "曼德勒")),
        ("柬埔寨", ("柬埔寨", "khr", "金边", "phnom", "暹粒")),
        ("菲律宾", ("菲律宾", "php", "manila", "宿务", "cebu")),
        ("马来西亚", ("马来西亚", "myr", "吉隆坡", "kuala", "槟城")),
    ]
    for key, words in rules:
        if any(w in text for w in words):
            return key
    return "默认"


@app.route("/")
def index():
    force = request.args.get("fresh") == "1"
    rows, err = get_rows(force=force)
    q = (request.args.get("q") or "").strip()
    status = (request.args.get("status") or "").strip()
    month = (request.args.get("month") or "").strip()
    try:
        added = int(request.args.get("added", ""))
    except ValueError:
        added = None

    months = _months_list(rows)
    filtered = rows
    if month:
        filtered = [r for r in filtered if r["month_key"] == month]
    if q:
        needle = q.lower()
        filtered = [r for r in filtered if needle in " ".join((
            r["date"], r["order"], r["payer"], r["payee"], r["cat"],
            r["detail"], r["cur"])).lower()]
    if status == "__blank":
        filtered = [r for r in filtered if not r["status"]]
    elif status:
        filtered = [r for r in filtered if r["status"] == status]

    total = sum(r["usdt"] for r in filtered)
    paid = sum(r["usdt"] for r in filtered if r["status"] == "已付款")
    stats = {
        "rows": len(filtered),
        "total": _vn(total),
        "paid": _vn(paid),
        "unpaid": _vn(total - paid),
        "all_rows": len(rows),
        "all_total": _vn(sum(r["usdt"] for r in rows)),
    }
    return render_template("index.html", rows=filtered, stats=stats, q=q,
                           status=status, month=month, months=months, added=added,
                           err=err, allow_edit=ALLOW_EDIT, headers=INVOICE_HEADERS,
                           sid=SPREADSHEET_ID, active="home")


@app.route("/bao-cao-thang")
def bao_cao_thang():
    rows, err = get_rows(force=request.args.get("fresh") == "1")
    g: dict = {}
    for r in rows:
        k = r["month_key"] or "?"
        d = g.setdefault(k, {
            "key": k, "label": r["month_label"] if k != "?" else "Không rõ tháng",
            "rows": 0, "orders": set(), "pax": 0.0, "total": 0.0, "paid": 0.0,
            "paid_rows": 0, "unpaid_rows": 0,
        })
        d["rows"] += 1
        if r["order"]:
            d["orders"].add(r["order"])
        d["pax"] += _num(r["pax"]) or 0
        d["total"] += r["usdt"]
        if r["status"] == "已付款":
            d["paid"] += r["usdt"]
            d["paid_rows"] += 1
        else:
            d["unpaid_rows"] += 1

    g_total = sum(d["total"] for d in g.values())
    g_paid = sum(d["paid"] for d in g.values())
    g_pax = sum(d["pax"] for d in g.values())

    month_rows = []
    for k in sorted(g, key=lambda x: (x == "?", x), reverse=True):
        d = g[k]
        pax = int(d["pax"]) if float(d["pax"]).is_integer() else round(d["pax"], 1)
        pct = round(d["total"] / g_total * 100, 1) if g_total else 0
        month_rows.append({
            "key": k, "label": d["label"], "rows": d["rows"],
            "orders": len(d["orders"]), "pax": pax,
            "total": _vn(d["total"]), "total_raw": d["total"],
            "pct": pct,
            "paid": _vn(d["paid"]), "unpaid": _vn(d["total"] - d["paid"]),
            "paid_rows": d["paid_rows"], "unpaid_rows": d["unpaid_rows"],
        })

    grand = {
        "months": len(g), "rows": len(rows),
        "orders": len({r["order"] for r in rows if r["order"]}),
        "pax": int(g_pax) if float(g_pax).is_integer() else round(g_pax, 1),
        "total": _vn(g_total), "paid": _vn(g_paid), "unpaid": _vn(g_total - g_paid),
    }
    return render_template("bao_cao_thang.html", months=month_rows, grand=grand,
                           err=err, sid=SPREADSHEET_ID, active="thang")


@app.route("/them-dong", methods=["GET", "POST"])
def them_dong():
    form = {
        "ngay": datetime.now().strftime("%Y-%m-%d"),
        "ma_don": "", "nguoi_tra": "", "nguoi_nhan": "", "so_nguoi": "1",
        "loai": "", "chi_tiet": "", "don_vi": "RMB", "so_tien": "",
        "trang_thai": "",
    }
    errors: list[str] = []

    if request.method == "POST":
        if not ALLOW_EDIT:
            errors.append("Đang tắt chỉnh sửa (BAOCAO_ALLOW_EDIT=0)")
        for k in form:
            form[k] = (request.form.get(k) or "").strip()
        if not form["so_nguoi"]:
            form["so_nguoi"] = "1"

        dt = None
        if not errors:
            try:
                dt = datetime.strptime(form["ngay"], "%Y-%m-%d").date()
            except ValueError:
                errors.append("Ngày không hợp lệ (chọn lại ngày).")
        so_tien = _num(form["so_tien"])
        if so_tien is None or so_tien <= 0:
            errors.append("Số tiền phải là số dương.")
        form["don_vi"] = form["don_vi"].upper()
        if form["don_vi"] not in CURRENCIES:
            errors.append("Đơn vị tiền tệ không hợp lệ.")
        try:
            so_nguoi = int(float(form["so_nguoi"]))
            if so_nguoi < 1:
                raise ValueError
        except ValueError:
            errors.append("Số người phải là số nguyên ≥ 1.")
            so_nguoi = 1
        if form["trang_thai"] not in VALID_STATUS:
            errors.append("Trạng thái thanh toán không hợp lệ.")

        if not errors:
            rows, _err = get_rows(force=True)
            next_row = (max(r["row"] for r in rows) + 1) if rows else FIRST_DATA_ROW
            if next_row > MAX_ROW:
                errors.append(f"Bảng đã chạm dòng {MAX_ROW} — cần thêm dòng trống trên Google Sheet.")
            else:
                serial = (dt - date_cls(1899, 12, 30)).days
                values = [serial, form["ma_don"], form["nguoi_tra"], form["nguoi_nhan"],
                          so_nguoi, form["loai"], form["chi_tiet"], form["don_vi"],
                          so_tien]
                svc = _sheets()
                tab = f"'{SHEET_TAB}'"
                try:
                    svc.spreadsheets().values().update(
                        spreadsheetId=SPREADSHEET_ID,
                        range=f"{tab}!A{next_row}:I{next_row}",
                        valueInputOption="USER_ENTERED",
                        body={"values": [values]}).execute()
                    svc.spreadsheets().values().update(
                        spreadsheetId=SPREADSHEET_ID,
                        range=f"{tab}!{COL_STATUS}{next_row}",
                        valueInputOption="USER_ENTERED",
                        body={"values": [[form["trang_thai"]]]}).execute()
                    sid_grid = _tab_sheet_id()
                    if sid_grid is not None and next_row > FIRST_DATA_ROW:
                        svc.spreadsheets().batchUpdate(
                            spreadsheetId=SPREADSHEET_ID,
                            body={"requests": [
                                {"copyPaste": {
                                    "source": {"sheetId": sid_grid,
                                               "startRowIndex": next_row - 2,
                                               "endRowIndex": next_row - 1,
                                               "startColumnIndex": 0,
                                               "endColumnIndex": 1},
                                    "destination": {"sheetId": sid_grid,
                                                    "startRowIndex": next_row - 1,
                                                    "endRowIndex": next_row,
                                                    "startColumnIndex": 0,
                                                    "endColumnIndex": 1},
                                    "pasteType": "PASTE_FORMAT"}},
                                {"copyPaste": {
                                    "source": {"sheetId": sid_grid,
                                               "startRowIndex": next_row - 2,
                                               "endRowIndex": next_row - 1,
                                               "startColumnIndex": 9,
                                               "endColumnIndex": 10},
                                    "destination": {"sheetId": sid_grid,
                                                    "startRowIndex": next_row - 1,
                                                    "endRowIndex": next_row,
                                                    "startColumnIndex": 9,
                                                    "endColumnIndex": 10},
                                    "pasteType": "PASTE_FORMULA"}},
                            ]}).execute()
                except Exception as exc:  # noqa: BLE001
                    errors.append(f"Không ghi được Google Sheet: {str(exc)[:200]}")
                else:
                    _invalidate_cache()
                    return redirect(url_for("index", added=next_row))

    return render_template("them_dong.html", form=form, errors=errors,
                           currencies=CURRENCIES, statuses=VALID_STATUS,
                           active="them", sid=SPREADSHEET_ID), (400 if errors else 200)


@app.route("/hoa-don")
def hoa_don():
    ids = [int(x) for x in re.findall(r"\d+", request.args.get("rows", ""))]
    rows_all, err = get_rows()
    by_row = {r["row"]: r for r in rows_all}
    rows = [by_row[i] for i in sorted(set(ids)) if i in by_row]
    if not rows:
        return redirect(url_for("index"))

    rows_param = ",".join(str(r["row"]) for r in rows)
    orders_order: list[str] = []
    for r in rows:
        if r["order"] not in orders_order:
            orders_order.append(r["order"])
    can_split = len(orders_order) >= 3
    last2 = set(orders_order[-2:]) if can_split else set()
    part1 = [r for r in rows if r["order"] not in last2]
    part2 = [r for r in rows if r["order"] in last2]

    phan = (request.args.get("phan") or "").strip()
    active_phan = ""
    view_rows = rows
    if phan in ("1", "2") and can_split:
        active_phan = phan
        view_rows = part1 if phan == "1" else part2

    total = sum(r["usdt"] for r in view_rows)
    return render_template(
        "hoa_don.html", headers=INVOICE_HEADERS, rows=view_rows,
        total=f"{total:.2f}", rows_param=rows_param, can_split=can_split,
        active_phan=active_phan, all_count=len(rows), count1=len(part1),
        count2=len(part2), total1=f"{sum(r['usdt'] for r in part1):.2f}",
        total2=f"{sum(r['usdt'] for r in part2):.2f}", err=err)


@app.route("/bao-cao-don")
def bao_cao_don():
    try:
        row_no = int(request.args.get("row", "0"))
    except ValueError:
        row_no = 0
    rows, err = get_rows()
    row = next((r for r in rows if r["row"] == row_no), None)
    if row is None:
        return redirect(url_for("index"))

    lang = (request.args.get("lang") or "").strip()
    if lang not in LABELS:
        lang = _detect_lang(row)
    labels = LABELS[lang]
    values = [row["date"], row["order"], row["payer"], row["payee"], row["pax"],
              row["cat"], row["detail"], row["cur"], row["amount"], row["usdt_raw"]]
    return render_template("bao_cao_don.html", row=row, lang=lang,
                           lang_order=LANG_ORDER, labels=labels, values=values,
                           err=err)


@app.route("/api/trang-thai", methods=["POST"])
def api_trang_thai():
    if not ALLOW_EDIT:
        return jsonify(ok=False, error="Đang tắt chỉnh sửa (BAOCAO_ALLOW_EDIT=0)"), 403
    data = request.get_json(silent=True) or {}
    try:
        row_no = int(data.get("row"))
    except Exception:
        return jsonify(ok=False, error="Thiếu số dòng"), 400
    status = (data.get("status") or "").strip()
    if status not in VALID_STATUS:
        return jsonify(ok=False, error="Trạng thái không hợp lệ"), 400

    rows, _ = get_rows()
    if not any(r["row"] == row_no for r in rows):
        return jsonify(ok=False, error="Không tìm thấy dòng trong bảng"), 404

    try:
        _sheets().spreadsheets().values().update(
            spreadsheetId=SPREADSHEET_ID,
            range=f"'{SHEET_TAB}'!{COL_STATUS}{row_no}",
            valueInputOption="USER_ENTERED",
            body={"values": [[status]]}).execute()
    except Exception as exc:  # noqa: BLE001
        return jsonify(ok=False, error=f"Không ghi được Google Sheet: {str(exc)[:200]}"), 500

    with _cache_lock:
        if _cache["rows"]:
            for r in _cache["rows"]:
                if r["row"] == row_no:
                    r["status"] = status
                    break
    return jsonify(ok=True, row=row_no, status=status)


@app.errorhandler(500)
def _err_500(_exc):
    return render_template("loi.html", message="Lỗi máy chủ — thử tải lại trang."), 500


if __name__ == "__main__":
    port = int(os.getenv("PORT", "8080"))
    app.run(host="0.0.0.0", port=port, threaded=True)
