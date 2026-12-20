#!/usr/bin/env python3
"""
Bản MIỄN PHÍ: mở Google Maps bằng trình duyệt tự động (Playwright), cuộn hết danh sách,
đọc SĐT từng cửa hàng, lọc trùng với danh sách đã treo. Không cần API key.

    pip install playwright openpyxl
    playwright install chromium

    python lay_sdt_free.py --tinh "Cần Thơ" --out thu.xlsx --hien      # thử, thấy trình duyệt chạy
    python lay_sdt_free.py --loai-tru so_da_treo.xlsx --out ket_qua.xlsx

Lưu ý: chạy chậm và nhẹ nhàng (có nghỉ giữa các lần) để ít bị Google chặn. Nếu gặp
CAPTCHA, tool sẽ dừng - đợi một lúc/đổi mạng rồi chạy lại, nó tiếp tục không trùng.
"""
import argparse
import random
import sys
import time
from pathlib import Path
import math
import re
from urllib.parse import quote

from playwright.sync_api import sync_playwright, TimeoutError as PWTimeout

from lay_sdt import TINH, TU_KHOA, chuan_hoa_sdt, doc_so_da_treo


MIEN_NAM = [
    "TP. Hồ Chí Minh", "Bình Dương", "Đồng Nai", "Bà Rịa - Vũng Tàu", "Tây Ninh", "Bình Phước",
    "Long An", "Tiền Giang", "Bến Tre", "Vĩnh Long", "Trà Vinh", "Đồng Tháp", "An Giang",
    "Kiên Giang", "Cần Thơ", "Hậu Giang", "Sóc Trăng", "Bạc Liêu", "Cà Mau",
]
COORD_RE = re.compile(r"!3d(-?\d+\.\d+)!4d(-?\d+\.\d+)")


def km(lat1, lng1, lat2, lng2):
    p = math.pi / 180
    a = math.sin((lat2 - lat1) * p / 2) ** 2 + math.cos(lat1 * p) * math.cos(lat2 * p) * math.sin((lng2 - lng1) * p / 2) ** 2
    return 12742 * math.asin(math.sqrt(a))


def lay_toa_do(page, vi_tri):
    """vi_tri: 'lat,lng' hoặc tên địa điểm (xã/huyện/địa chỉ) -> (lat, lng)."""
    m = re.fullmatch(r"\s*(-?\d+(?:\.\d+)?)\s*,\s*(-?\d+(?:\.\d+)?)\s*", vi_tri)
    if m:
        return float(m.group(1)), float(m.group(2))
    pats = (r"!3d(-?\d+\.\d+)!4d(-?\d+\.\d+)", r"@(-?\d+\.\d+),(-?\d+\.\d+)",
            r"[?&](?:q|ll|query|center)=(-?\d+\.\d+)(?:,|%2C)(-?\d+\.\d+)")

    def tim(url):
        for pt in pats:
            m = re.search(pt, url)
            if m:
                return float(m.group(1)), float(m.group(2))
        return None

    if vi_tri.strip().lower().startswith("http"):      # link chia sẻ vị trí (kể cả link rút gọn)
        t = tim(vi_tri)
        if t:
            return t
        page.goto(vi_tri.strip(), timeout=45000)       # tự đi theo chuyển hướng
        for _ in range(30):
            t = tim(page.url)
            if t:
                return t
            page.wait_for_timeout(500)
        raise RuntimeError("Không đọc được toạ độ từ link này. Hãy dán toạ độ dạng 10.02, 105.66")
    page.goto("https://www.google.com/maps/search/" + quote(vi_tri) + "?hl=vi", timeout=45000)
    page.wait_for_url(re.compile(r"@-?\d+\.\d+,-?\d+\.\d+"), timeout=20000)
    return tim(page.url)


def luoi_diem(lat0, lng0, r_km, buoc=4.0):
    """Các điểm cách nhau ~buoc km phủ kín hình tròn bán kính r_km."""
    dlat = 1 / 111.0
    dlng = 1 / (111.0 * math.cos(lat0 * math.pi / 180))
    n = int(r_km // buoc) + 1
    pts = []
    for i in range(-n, n + 1):
        for j in range(-n, n + 1):
            la, ln = lat0 + i * buoc * dlat, lng0 + j * buoc * dlng
            if km(lat0, lng0, la, ln) <= r_km + buoc * 0.5:
                pts.append((la, ln))
    return pts or [(lat0, lng0)]


def doc_xlsx_cu(xlsx_path):
    """Đọc file Excel kết quả cũ (nếu có) để chạy tiếp mà không trùng."""
    rows = []
    if not Path(xlsx_path).exists():
        return rows
    import openpyxl
    ws = openpyxl.load_workbook(xlsx_path).active
    for r in ws.iter_rows(min_row=2):
        sdt = chuan_hoa_sdt(str(r[0].value or ""))
        if sdt:
            rows.append((sdt, r[1].value or "", r[2].value or "", r[3].value or "",
                         r[4].hyperlink.target if r[4].hyperlink else ""))
    return rows


def xuat_xlsx(rows, xlsx_path):
    """Ghi Excel gọn: SĐT đứng đầu (dạng chữ, giữ số 0), có lọc, link Maps bấm được."""
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "SĐT"
    ws.append(["SĐT", "Tên cửa hàng", "Địa chỉ", "Website", "Google Maps"])
    for sdt, ten, dc, web, maps in rows:
        ws.append([sdt, ten, dc, web, "Mở Maps"])
        row = ws.max_row
        ws.cell(row, 1).number_format = "@"
        ws.cell(row, 1).value = sdt
        ws.cell(row, 1).font = Font(bold=True)
        ws.cell(row, 5).hyperlink = maps
        ws.cell(row, 5).font = Font(color="0563C1", underline="single")
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="2E7D32")
        c.alignment = Alignment(horizontal="center")
    for col, wd in zip("ABCDE", (16, 45, 60, 35, 13)):
        ws.column_dimensions[col].width = wd
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    wb.save(xlsx_path)


def luu(rows, xlsx_path):
    """Lưu Excel; nếu file đang mở trong Excel thì lưu sang tên khác để không mất dữ liệu."""
    try:
        xuat_xlsx(rows, xlsx_path)
        return xlsx_path
    except PermissionError:
        alt = xlsx_path.with_name(xlsx_path.stem + "_luu_tam.xlsx")
        xuat_xlsx(rows, alt)
        print(f"[!] {xlsx_path.name} đang mở trong Excel nên em lưu tạm sang {alt.name}. Đóng Excel rồi chạy lại để gộp.")
        return alt


def cuon_het_danh_sach(page, toi_da=60):
    feed = page.locator('div[role="feed"]')
    feed.wait_for(timeout=15000)
    last, stable = -1, 0
    for _ in range(toi_da):
        n = page.locator('div[role="feed"] a.hfpxzc').count()
        if page.locator("text=Bạn đã xem hết danh sách này").count() or \
           page.locator("text=You've reached the end of the list").count():
            break
        stable = stable + 1 if n == last else 0
        if stable >= 4:
            break
        last = n
        feed.evaluate("el => el.scrollBy(0, el.scrollHeight)")
        page.wait_for_timeout(random.randint(900, 1500))


def doc_chi_tiet(page):
    """Đang mở panel chi tiết một địa điểm -> (tên, sđt_raw, địa chỉ, web)."""
    page.wait_for_selector("h1", timeout=10000)
    ten = page.locator("h1").last.inner_text().strip()
    def attr(sel, key):
        l = page.locator(sel)
        return l.first.get_attribute(key) if l.count() else ""
    tel = attr('button[data-item-id^="phone:tel:"]', "data-item-id") or ""
    tel = tel.replace("phone:tel:", "")
    dia_chi = (attr('button[data-item-id="address"]', "aria-label") or "").replace("Địa chỉ:", "").strip()
    web = attr('a[data-item-id="authority"]', "href") or ""
    return ten, tel, dia_chi, web


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--tinh"); ap.add_argument("--dia-diem"); ap.add_argument("--tu-khoa")
    ap.add_argument("--tim", help='Từ khoá tìm, gõ gì cũng được; nhiều từ khoá cách nhau dấu phẩy hoặc chấm phẩy')
    ap.add_argument("--mien-nam", action="store_true", help="Chỉ quét 19 tỉnh từ TP.HCM đến Cà Mau")
    ap.add_argument("--vi-tri", help='Tâm quét: "10.03,105.78" hoặc tên nơi, vd "Phong Điền, Cần Thơ"')
    ap.add_argument("--ban-kinh", type=float, default=10, help="Bán kính km quanh --vi-tri (mặc định 10)")
    ap.add_argument("--chi-giu-dia-chi", help='Chỉ giữ kết quả có địa chỉ chứa chữ này, vd "Phong Điền"')
    ap.add_argument("--loai-tru", nargs="*", default=[])
    ap.add_argument("--out", default="ket_qua.xlsx", help="File Excel kết quả (.xlsx)")
    ap.add_argument("--hien", action="store_true", help="hiện cửa sổ trình duyệt")
    a = ap.parse_args()

    if a.tim and a.tim.strip():
        tu_khoa = [t.strip() for t in re.split(r"[;,\n]", a.tim) if t.strip()]
    elif a.tu_khoa:
        tu_khoa = [l.strip() for l in Path(a.tu_khoa).read_text(encoding="utf-8").splitlines() if l.strip()]
    else:
        tu_khoa = TU_KHOA
    if a.dia_diem:
        noi = [l.strip() for l in Path(a.dia_diem).read_text(encoding="utf-8").splitlines() if l.strip()]
    elif a.mien_nam and not a.tinh:
        noi = MIEN_NAM
    elif a.tinh:
        noi = [t.strip() for t in a.tinh.split(",") if t.strip()]
    else:
        noi = TINH

    xlsx_path = Path(a.out).with_suffix(".xlsx")
    rows = doc_xlsx_cu(xlsx_path)
    if rows:
        print(f"[+] Chạy tiếp: file Excel đã có {len(rows)} số")
    seen = {r[0] for r in rows}
    seen |= doc_so_da_treo(a.loai_tru)
    seen_url = set()

    moi_tong = trung = 0
    with sync_playwright() as pw:
        br = None
        for kenh in ("msedge", "chrome", None):   # ưu tiên Edge/Chrome có sẵn trên máy
            try:
                br = pw.chromium.launch(channel=kenh, headless=not a.hien) if kenh else pw.chromium.launch(headless=not a.hien)
                break
            except Exception:
                continue
        if br is None:
            sys.exit("Không tìm thấy trình duyệt Edge/Chrome trên máy.")
        ctx = br.new_context(locale="vi-VN", viewport={"width": 1300, "height": 900})
        page = ctx.new_page()
        tam = None
        if a.vi_tri:
            tam = lay_toa_do(page, a.vi_tri)
            print(f"[+] Tâm quét {tam[0]:.5f},{tam[1]:.5f}, bán kính {a.ban_kinh} km")
            muc_tieu = [(f"{a.vi_tri} ({a.ban_kinh}km)", la, ln) for la, ln in luoi_diem(*tam, a.ban_kinh)]
        else:
            muc_tieu = [(n, None, None) for n in noi]
        i, total = 0, len(muc_tieu) * len(tu_khoa)
        try:
            for n, glat, glng in muc_tieu:
                for kw in tu_khoa:
                    i += 1
                    q = f"{kw} tại {n}" if glat is None else f"{kw} @{glat:.4f},{glng:.4f}"
                    if glat is None:
                        url = "https://www.google.com/maps/search/" + quote(q) + "?hl=vi"
                    else:
                        url = f"https://www.google.com/maps/search/{quote(kw)}/@{glat},{glng},14z?hl=vi"
                    page.goto(url, timeout=45000)
                    if "/sorry/" in page.url or page.locator("text=unusual traffic").count():
                        print("\n[!] Google yêu cầu CAPTCHA - dừng. Đợi một lúc rồi chạy lại.")
                        raise KeyboardInterrupt
                    try:
                        cuon_het_danh_sach(page)
                    except PWTimeout:
                        print(f"[{i}/{total}] {q}: không có kết quả")
                        continue
                    links = page.locator('div[role="feed"] a.hfpxzc')
                    hrefs = [links.nth(k).get_attribute("href") for k in range(links.count())]
                    moi = 0
                    for h in hrefs:
                        if not h or h in seen_url:
                            continue
                        seen_url.add(h)
                        if tam:
                            m = COORD_RE.search(h)
                            if m and km(tam[0], tam[1], float(m.group(1)), float(m.group(2))) > a.ban_kinh:
                                continue
                        try:
                            page.goto(h + ("&hl=vi" if "?" in h else "?hl=vi"), timeout=30000)
                            ten, tel, dc, web = doc_chi_tiet(page)
                        except Exception:
                            continue
                        sdt = chuan_hoa_sdt(tel)
                        if not sdt:
                            continue
                        if a.chi_giu_dia_chi and a.chi_giu_dia_chi.lower() not in dc.lower():
                            continue
                        if sdt in seen:
                            trung += 1
                            continue
                        seen.add(sdt)
                        rows.append((sdt, ten, dc, web, h))
                        moi += 1; moi_tong += 1
                        if moi_tong % 15 == 0:
                            try:
                                xuat_xlsx(rows, xlsx_path)
                            except PermissionError:
                                pass
                        page.wait_for_timeout(random.randint(400, 900))
                    print(f"[{i}/{total}] {q}: {len(hrefs)} nơi, +{moi} mới (tổng {moi_tong}, trùng {trung})", flush=True)
                    time.sleep(random.uniform(2, 5))
        except KeyboardInterrupt:
            print("Đã dừng - kết quả đã lưu, chạy lại sẽ tiếp tục không trùng.")
        finally:
            if rows:
                xlsx_path = luu(rows, xlsx_path)
            br.close()
    print(f"\nXong. Số mới: {moi_tong} | trùng/đã treo: {trung}\nKết quả (Excel): {xlsx_path.resolve()}")


if __name__ == "__main__":
    main()
