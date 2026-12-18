#!/usr/bin/env python3
"""
Lấy danh sách SĐT cửa hàng / đại lý vật tư nông nghiệp từ Google Maps
(qua Google Places API chính thức) và LỌC TRÙNG với danh sách số đã treo.

Cách dùng nhanh:
    set GOOGLE_API_KEY=AIza...            (PowerShell: $env:GOOGLE_API_KEY="AIza...")
    python lay_sdt.py                                  # quét 63 tỉnh, xuất ra ket_qua.csv
    python lay_sdt.py --tinh "Cần Thơ,An Giang"        # chỉ quét vài tỉnh
    python lay_sdt.py --loai-tru so_da_treo.xlsx       # bỏ các số đã có trong file này
    python lay_sdt.py --dia-diem dia_diem.txt          # quét theo danh sách huyện/xã tự chọn (mỗi dòng 1 nơi)

File --loai-tru có thể là .csv .txt .xlsx (cần openpyxl) .xls(x) - tool tự quét mọi chuỗi giống SĐT trong file.
"""
import argparse
import csv
import json
import os
import re
import sys
import time
from pathlib import Path

try:
    import requests
except ImportError:
    sys.exit("Thiếu thư viện. Chạy:  pip install requests openpyxl")

API_URL = "https://places.googleapis.com/v1/places:searchText"
FIELD_MASK = ",".join([
    "places.id", "places.displayName", "places.formattedAddress",
    "places.nationalPhoneNumber", "places.internationalPhoneNumber",
    "places.websiteUri", "places.googleMapsUri", "places.businessStatus",
    "nextPageToken",
])

TU_KHOA = [
    "cửa hàng vật tư nông nghiệp",
    "đại lý vật tư nông nghiệp",
    "đại lý thuốc bảo vệ thực vật",
    "đại lý phân bón",
    "cửa hàng thuốc thú y",
    "đại lý thức ăn chăn nuôi",
]

TINH = [
    "An Giang", "Bà Rịa - Vũng Tàu", "Bạc Liêu", "Bắc Giang", "Bắc Kạn", "Bắc Ninh", "Bến Tre",
    "Bình Dương", "Bình Định", "Bình Phước", "Bình Thuận", "Cà Mau", "Cao Bằng", "Cần Thơ",
    "Đà Nẵng", "Đắk Lắk", "Đắk Nông", "Điện Biên", "Đồng Nai", "Đồng Tháp", "Gia Lai", "Hà Giang",
    "Hà Nam", "Hà Nội", "Hà Tĩnh", "Hải Dương", "Hải Phòng", "Hậu Giang", "Hòa Bình", "Hưng Yên",
    "Khánh Hòa", "Kiên Giang", "Kon Tum", "Lai Châu", "Lạng Sơn", "Lào Cai", "Lâm Đồng", "Long An",
    "Nam Định", "Nghệ An", "Ninh Bình", "Ninh Thuận", "Phú Thọ", "Phú Yên", "Quảng Bình",
    "Quảng Nam", "Quảng Ngãi", "Quảng Ninh", "Quảng Trị", "Sóc Trăng", "Sơn La", "Tây Ninh",
    "Thái Bình", "Thái Nguyên", "Thanh Hóa", "Thừa Thiên Huế", "Tiền Giang", "TP. Hồ Chí Minh",
    "Trà Vinh", "Tuyên Quang", "Vĩnh Long", "Vĩnh Phúc", "Yên Bái",
]

PHONE_RE = re.compile(r"(?:\+?84|0)[\s.\-()]*\d(?:[\s.\-()]*\d){7,9}")


def chuan_hoa_sdt(raw: str):
    """Đưa SĐT về dạng 0xxxxxxxxx. Trả None nếu không giống SĐT VN."""
    d = re.sub(r"\D", "", raw or "")
    if d.startswith("84") and len(d) >= 11:
        d = "0" + d[2:]
    if not d.startswith("0") and len(d) in (9, 10):
        d = "0" + d
    return d if d.startswith("0") and 9 <= len(d) <= 11 else None


def doc_so_da_treo(paths):
    seen = set()
    for p in paths:
        p = Path(p)
        if not p.exists():
            print(f"[!] Không thấy file loại trừ: {p}")
            continue
        text = ""
        if p.suffix.lower() in (".xlsx", ".xlsm"):
            try:
                import openpyxl
            except ImportError:
                sys.exit("Đọc .xlsx cần:  pip install openpyxl")
            wb = openpyxl.load_workbook(p, read_only=True, data_only=True)
            parts = []
            for ws in wb.worksheets:
                for row in ws.iter_rows(values_only=True):
                    for c in row:
                        if c is not None:
                            # ô số thuần mất số 0 đầu -> vẫn xử lý được ở chuan_hoa_sdt
                            parts.append(str(int(c)) if isinstance(c, float) and c.is_integer() else str(c))
            text = "\n".join(parts)
        else:
            for enc in ("utf-8-sig", "utf-16", "cp1258", "latin-1"):
                try:
                    text = p.read_text(encoding=enc)
                    break
                except Exception:
                    continue
        # chuỗi giống SĐT + ô chỉ gồm 9-10 chữ số (thiếu số 0)
        for m in PHONE_RE.findall(text):
            n = chuan_hoa_sdt(m)
            if n:
                seen.add(n)
        for tok in re.findall(r"(?<!\d)\d{9,10}(?!\d)", text):
            n = chuan_hoa_sdt(tok)
            if n:
                seen.add(n)
        print(f"[+] Đã nạp {len(seen)} số loại trừ (sau khi đọc {p.name})")
    return seen


def tim_kiem(api_key, query, session, max_pages=3):
    """Một truy vấn -> tối đa 60 kết quả (3 trang x 20)."""
    headers = {"Content-Type": "application/json", "X-Goog-Api-Key": api_key,
               "X-Goog-FieldMask": FIELD_MASK}
    body = {"textQuery": query, "languageCode": "vi", "regionCode": "VN", "pageSize": 20}
    for _ in range(max_pages):
        for attempt in range(4):
            r = session.post(API_URL, headers=headers, json=body, timeout=30)
            if r.status_code == 200:
                break
            if r.status_code in (429, 500, 503):
                time.sleep(2 ** attempt)
                continue
            raise RuntimeError(f"API lỗi {r.status_code}: {r.text[:300]}")
        else:
            raise RuntimeError("API lỗi liên tục, thử lại sau")
        data = r.json()
        yield from data.get("places", [])
        tok = data.get("nextPageToken")
        if not tok:
            return
        body["pageToken"] = tok
        time.sleep(0.3)


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--key", default=os.environ.get("GOOGLE_API_KEY"), help="API key (hoặc biến GOOGLE_API_KEY)")
    ap.add_argument("--tinh", help='Chỉ quét các tỉnh này, ví dụ "Cần Thơ,An Giang"')
    ap.add_argument("--dia-diem", help="File txt: mỗi dòng 1 địa điểm (huyện/thị xã...) để quét chi tiết hơn")
    ap.add_argument("--tu-khoa", help="File txt: mỗi dòng 1 từ khóa (thay danh sách mặc định)")
    ap.add_argument("--loai-tru", nargs="*", default=[], help="File chứa các số đã treo (csv/txt/xlsx)")
    ap.add_argument("--out", default="ket_qua.csv", help="File kết quả (mặc định ket_qua.csv)")
    ap.add_argument("--chi-lay-co-sdt", action="store_true", default=True)
    a = ap.parse_args()

    if not a.key:
        sys.exit("Chưa có API key. Đặt biến GOOGLE_API_KEY hoặc dùng --key (xem HUONG_DAN.md)")

    tu_khoa = [l.strip() for l in Path(a.tu_khoa).read_text(encoding="utf-8").splitlines() if l.strip()] \
        if a.tu_khoa else TU_KHOA
    if a.dia_diem:
        noi = [l.strip() for l in Path(a.dia_diem).read_text(encoding="utf-8").splitlines() if l.strip()]
    elif a.tinh:
        noi = [t.strip() for t in a.tinh.split(",") if t.strip()]
    else:
        noi = TINH

    da_treo = doc_so_da_treo(a.loai_tru)
    # cache để chạy lại không mất công / không trùng
    cache_path = Path(a.out).with_suffix(".seen.json")
    seen_phone = set(json.loads(cache_path.read_text(encoding="utf-8"))) if cache_path.exists() else set()
    seen_phone |= da_treo
    seen_id = set()

    out_exists = Path(a.out).exists()
    f = open(a.out, "a", newline="", encoding="utf-8-sig")
    w = csv.writer(f)
    if not out_exists:
        w.writerow(["Tên", "SĐT", "Địa chỉ", "Website", "Google Maps", "Tìm bằng"])

    s = requests.Session()
    tong_moi = tong_trung = tong_khong_sdt = 0
    total = len(noi) * len(tu_khoa)
    i = 0
    try:
        for n in noi:
            for kw in tu_khoa:
                i += 1
                q = f"{kw} tại {n}"
                moi = 0
                try:
                    for p in tim_kiem(a.key, q, s):
                        if p["id"] in seen_id:
                            continue
                        seen_id.add(p["id"])
                        if p.get("businessStatus") in ("CLOSED_PERMANENTLY",):
                            continue
                        sdt = chuan_hoa_sdt(p.get("nationalPhoneNumber") or p.get("internationalPhoneNumber"))
                        if not sdt:
                            tong_khong_sdt += 1
                            continue
                        if sdt in seen_phone:
                            tong_trung += 1
                            continue
                        seen_phone.add(sdt)
                        w.writerow([p.get("displayName", {}).get("text", ""), sdt,
                                    p.get("formattedAddress", ""), p.get("websiteUri", ""),
                                    p.get("googleMapsUri", ""), q])
                        moi += 1
                        tong_moi += 1
                except RuntimeError as e:
                    print(f"\n[!] {e}")
                    if "403" in str(e) or "400" in str(e):
                        raise SystemExit(1)
                f.flush()
                print(f"[{i}/{total}] {q}: +{moi} mới (tổng mới {tong_moi}, trùng {tong_trung})", flush=True)
    except KeyboardInterrupt:
        print("\nDừng giữa chừng - kết quả đã lưu, chạy lại sẽ tiếp tục không trùng.")
    finally:
        f.close()
        cache_path.write_text(json.dumps(sorted(seen_phone)), encoding="utf-8")

    print(f"\nXong. Số mới: {tong_moi} | Trùng/đã treo bị loại: {tong_trung} | Không có SĐT: {tong_khong_sdt}")
    print(f"Kết quả: {Path(a.out).resolve()}")


if __name__ == "__main__":
    main()
