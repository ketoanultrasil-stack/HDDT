#!/usr/bin/env python3
"""
Lấy hóa đơn từ cổng hoadondientu.gdt.gov.vn về Excel (và tải XML nếu cần).

Cài thư viện:   pip install requests openpyxl
Ví dụ chạy:
  # Hóa đơn bán ra tháng 11/2026
  python lay_hoa_don_gdt.py --mst 0123456789 --loai ban-ra --tu 01/11/2026 --den 30/11/2026

  # Hóa đơn mua vào, kèm chi tiết hàng hóa + tải file XML
  python lay_hoa_don_gdt.py --mst 0123456789 --loai mua-vao --tu 01/10/2026 --den 30/11/2026 --chi-tiet --xml

LƯU Ý
- Cổng KHÔNG có API công khai chính thức. Các endpoint dưới đây là loại mà chính
  giao diện web đang gọi; có thể thay đổi bất cứ lúc nào. Nếu lỗi, kiểm tra lại
  bằng DevTools (F12 > Network) trên trình duyệt rồi sửa phần ENDPOINT.
- Mỗi lần đăng nhập phải nhập captcha bằng tay (script mở ảnh captcha cho bạn).
- Chỉ dùng cho tài khoản của chính doanh nghiệp bạn. Mật khẩu nhập lúc chạy,
  không lưu vào file.
"""
import argparse
import getpass
import io
import os
import sys
import tempfile
import time
import webbrowser
import zipfile
from datetime import datetime, timedelta

import requests
from openpyxl import Workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

# ---------------------------------------------------------------- ENDPOINT
BASE = "https://hoadondientu.gdt.gov.vn:30000"
URL_CAPTCHA = f"{BASE}/captcha"
URL_LOGIN = f"{BASE}/security-taxpayer/authenticate"
URL_SOLD = f"{BASE}/query/invoices/sold"
URL_PURCHASE = f"{BASE}/query/invoices/purchase"
URL_DETAIL = f"{BASE}/query/invoices/detail"
URL_XML = f"{BASE}/query/invoices/export-xml"

PAGE_SIZE = 50
SLEEP = 1.2          # giây nghỉ giữa các lần gọi, tránh bị chặn tốc độ
MAX_RETRY = 4
SORT = "tdlap:desc,khmshdon:asc,shdon:desc"

# ttxly: 5 = đã cấp mã, 6 = không mã đã gửi CQT, 8 = nhận từ máy tính tiền
# Hóa đơn mua vào cổng yêu cầu lọc theo ttxly; bạn có thể sửa danh sách này.
PURCHASE_TTXLY = [5, 6, 8]

TTHAI = {1: "Hóa đơn mới", 2: "Hóa đơn thay thế", 3: "Hóa đơn điều chỉnh",
         4: "Hóa đơn đã bị thay thế", 5: "Hóa đơn đã bị điều chỉnh", 6: "Hóa đơn đã bị hủy"}


def log(msg):
    print(msg, flush=True)


# ---------------------------------------------------------------- HTTP
def request(session, method, url, **kw):
    """Gọi HTTP có thử lại khi bị giới hạn tốc độ / lỗi tạm thời."""
    for attempt in range(1, MAX_RETRY + 1):
        try:
            r = session.request(method, url, timeout=60, **kw)
        except requests.RequestException as e:
            if attempt == MAX_RETRY:
                raise
            log(f"  lỗi mạng ({e}), thử lại lần {attempt}...")
            time.sleep(3 * attempt)
            continue
        if r.status_code in (429, 500, 502, 503, 504):
            wait = 5 * attempt
            log(f"  HTTP {r.status_code}, chờ {wait}s rồi thử lại...")
            time.sleep(wait)
            continue
        return r
    r.raise_for_status()
    return r


# ---------------------------------------------------------------- ĐĂNG NHẬP
def login(session, username, password):
    r = request(session, "GET", URL_CAPTCHA)
    r.raise_for_status()
    cap = r.json()
    ckey = cap.get("key")
    svg = cap.get("content", "")

    path = os.path.join(tempfile.gettempdir(), "captcha_gdt.svg")
    with open(path, "w", encoding="utf-8") as f:
        f.write(svg)
    webbrowser.open("file://" + path)
    cvalue = input("Nhập captcha trong ảnh vừa mở: ").strip()

    payload = {"username": username, "password": password,
               "cvalue": cvalue, "ckey": ckey}
    r = request(session, "POST", URL_LOGIN, json=payload)
    if r.status_code != 200:
        sys.exit(f"Đăng nhập thất bại (HTTP {r.status_code}): {r.text[:300]}")
    token = r.json().get("token")
    if not token:
        sys.exit(f"Không nhận được token: {r.text[:300]}")
    session.headers["Authorization"] = f"Bearer {token}"
    log("Đăng nhập thành công.")


# ---------------------------------------------------------------- TRUY VẤN
def split_ranges(d_from, d_to, max_days=30):
    """Cổng giới hạn khoảng ngày mỗi lần tra cứu, nên chia nhỏ."""
    cur = d_from
    while cur <= d_to:
        end = min(cur + timedelta(days=max_days - 1), d_to)
        yield cur, end
        cur = end + timedelta(days=1)


def fetch_range(session, loai, d1, d2):
    base_url = URL_SOLD if loai == "ban-ra" else URL_PURCHASE
    search = (f"tdlap=ge={d1:%d/%m/%Y}T00:00:00;"
              f"tdlap=le={d2:%d/%m/%Y}T23:59:59")
    ttxly_list = [None] if loai == "ban-ra" else PURCHASE_TTXLY

    out = []
    for ttxly in ttxly_list:
        s = search + (f";ttxly=={ttxly}" if ttxly else "")
        state = None
        while True:
            params = {"sort": SORT, "size": PAGE_SIZE, "search": s}
            if state:
                params["state"] = state
            r = request(session, "GET", base_url, params=params)
            if r.status_code == 401:
                sys.exit("Token hết hạn / chưa đăng nhập. Chạy lại script.")
            r.raise_for_status()
            data = r.json()
            rows = data.get("datas") or []
            out.extend(rows)
            state = data.get("state")
            time.sleep(SLEEP)
            if not state or not rows:
                break
    return out


def fetch_all(session, loai, d_from, d_to):
    seen, result = set(), []
    for a, b in split_ranges(d_from, d_to):
        log(f"Đang lấy {a:%d/%m/%Y} → {b:%d/%m/%Y} ...")
        rows = fetch_range(session, loai, a, b)
        for h in rows:
            key = h.get("id") or (h.get("nbmst"), h.get("khhdon"),
                                  h.get("shdon"), h.get("khmshdon"))
            if key not in seen:
                seen.add(key)
                result.append(h)
        log(f"  → {len(rows)} hóa đơn")
    log(f"Tổng cộng: {len(result)} hóa đơn.")
    return result


def inv_params(h):
    return {"nbmst": h.get("nbmst"), "khhdon": h.get("khhdon"),
            "shdon": h.get("shdon"), "khmshdon": h.get("khmshdon")}


def fetch_detail(session, h):
    r = request(session, "GET", URL_DETAIL, params=inv_params(h))
    time.sleep(SLEEP)
    if r.status_code != 200:
        return []
    try:
        return r.json().get("hdhhdvu") or []
    except ValueError:
        return []


def download_xml(session, h, folder):
    r = request(session, "GET", URL_XML, params=inv_params(h))
    time.sleep(SLEEP)
    if r.status_code != 200 or not r.content:
        log(f"  không tải được XML hóa đơn {h.get('khhdon')}-{h.get('shdon')}")
        return
    name = f"{h.get('nbmst')}_{h.get('khhdon')}_{h.get('shdon')}"
    target = os.path.join(folder, name)
    os.makedirs(target, exist_ok=True)
    try:
        with zipfile.ZipFile(io.BytesIO(r.content)) as z:
            z.extractall(target)
    except zipfile.BadZipFile:
        with open(os.path.join(target, name + ".xml"), "wb") as f:
            f.write(r.content)


# ---------------------------------------------------------------- EXCEL
def fmt_date(v):
    if not v:
        return ""
    try:
        return datetime.fromisoformat(v.replace("Z", "+00:00")[:19]).strftime("%d/%m/%Y")
    except ValueError:
        return v


def write_excel(path, invoices, details):
    wb = Workbook()
    ws = wb.active
    ws.title = "Hoa don"
    head = ["Ký hiệu mẫu số", "Ký hiệu hóa đơn", "Số hóa đơn", "Ngày lập",
            "MST người bán", "Tên người bán", "MST người mua", "Tên người mua",
            "Tiền chưa thuế", "Tiền thuế", "Tổng thanh toán", "Đơn vị tiền",
            "Trạng thái hóa đơn", "Mã tra cứu (id)"]
    ws.append(head)
    for h in invoices:
        ws.append([
            h.get("khmshdon"), h.get("khhdon"), h.get("shdon"),
            fmt_date(h.get("tdlap")),
            h.get("nbmst"), h.get("nbten"), h.get("nmmst"), h.get("nmten"),
            h.get("tgtcthue"), h.get("tgtthue"), h.get("tgtttbso"),
            h.get("dvtte"), TTHAI.get(h.get("tthai"), h.get("tthai")), h.get("id"),
        ])
    for c in ws[1]:
        c.font = Font(bold=True)
    ws.freeze_panes = "A2"
    for i, col in enumerate(head, 1):
        ws.column_dimensions[get_column_letter(i)].width = max(14, len(col) + 2)
    for row in ws.iter_rows(min_row=2, min_col=9, max_col=11):
        for c in row:
            c.number_format = "#,##0"

    if details:
        ws2 = wb.create_sheet("Chi tiet hang hoa")
        h2 = ["Ký hiệu hóa đơn", "Số hóa đơn", "Ngày lập", "Tên người bán",
              "Tên người mua", "STT", "Tên hàng hóa, dịch vụ", "ĐVT",
              "Số lượng", "Đơn giá", "Thành tiền", "Thuế suất", "Tiền thuế"]
        ws2.append(h2)
        for h in invoices:
            for it in details.get(h.get("id"), []):
                ws2.append([
                    h.get("khhdon"), h.get("shdon"), fmt_date(h.get("tdlap")),
                    h.get("nbten"), h.get("nmten"),
                    it.get("stt"), it.get("ten"), it.get("dvtinh"),
                    it.get("sluong"), it.get("dgia"), it.get("thtien"),
                    it.get("tsuat"), it.get("tthue"),
                ])
        for c in ws2[1]:
            c.font = Font(bold=True)
        ws2.freeze_panes = "A2"
        for i, col in enumerate(h2, 1):
            ws2.column_dimensions[get_column_letter(i)].width = max(14, len(col) + 2)
        ws2.column_dimensions["G"].width = 45

    wb.save(path)
    log(f"Đã lưu Excel: {path}")


# ---------------------------------------------------------------- MAIN
def parse_date(s):
    return datetime.strptime(s, "%d/%m/%Y").date()


def main():
    ap = argparse.ArgumentParser(description="Lấy hóa đơn từ hoadondientu.gdt.gov.vn")
    ap.add_argument("--mst", required=True, help="Mã số thuế đăng nhập")
    ap.add_argument("--loai", choices=["ban-ra", "mua-vao"], required=True)
    ap.add_argument("--tu", required=True, type=parse_date, help="Từ ngày dd/mm/yyyy")
    ap.add_argument("--den", required=True, type=parse_date, help="Đến ngày dd/mm/yyyy")
    ap.add_argument("--chi-tiet", action="store_true", help="Lấy thêm dòng hàng hóa (chậm hơn)")
    ap.add_argument("--xml", action="store_true", help="Tải file XML từng hóa đơn")
    ap.add_argument("--out", default=None, help="Tên file Excel đầu ra")
    ap.add_argument("--insecure", action="store_true",
                    help="Bỏ kiểm tra chứng chỉ SSL (chỉ dùng nếu bị lỗi SSL)")
    args = ap.parse_args()

    if args.tu > args.den:
        sys.exit("--tu phải nhỏ hơn hoặc bằng --den")

    session = requests.Session()
    session.headers.update({"User-Agent": "Mozilla/5.0", "Accept": "application/json"})
    if args.insecure:
        session.verify = False
        requests.packages.urllib3.disable_warnings()

    password = getpass.getpass("Mật khẩu cổng hóa đơn điện tử: ")
    login(session, args.mst, password)

    invoices = fetch_all(session, args.loai, args.tu, args.den)
    if not invoices:
        log("Không có hóa đơn nào trong khoảng này.")
        return

    details = {}
    if args.chi_tiet:
        for i, h in enumerate(invoices, 1):
            log(f"Chi tiết {i}/{len(invoices)}: {h.get('khhdon')}-{h.get('shdon')}")
            details[h.get("id")] = fetch_detail(session, h)

    stem = args.out or f"hoadon_{args.loai}_{args.tu:%Y%m%d}_{args.den:%Y%m%d}.xlsx"
    write_excel(stem, invoices, details)

    if args.xml:
        folder = stem.rsplit(".", 1)[0] + "_xml"
        os.makedirs(folder, exist_ok=True)
        for i, h in enumerate(invoices, 1):
            log(f"XML {i}/{len(invoices)}")
            download_xml(session, h, folder)
        log(f"Đã lưu XML vào thư mục: {folder}")


if __name__ == "__main__":
    main()
