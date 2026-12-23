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
import os
import random
import sys
import threading
import time
from pathlib import Path
import math
import re
from urllib.parse import quote

from playwright.sync_api import sync_playwright, Error as PWError, TimeoutError as PWTimeout

from lay_sdt import TINH, TU_KHOA, chuan_hoa_sdt, doc_so_da_treo


MIEN_NAM = [
    "TP. Hồ Chí Minh", "Bình Dương", "Đồng Nai", "Bà Rịa - Vũng Tàu", "Tây Ninh", "Bình Phước",
    "Long An", "Tiền Giang", "Bến Tre", "Vĩnh Long", "Trà Vinh", "Đồng Tháp", "An Giang",
    "Kiên Giang", "Cần Thơ", "Hậu Giang", "Sóc Trăng", "Bạc Liêu", "Cà Mau",
]
VUNG = {
    "Miền Nam": MIEN_NAM,
    "Miền Trung & Tây Nguyên": [
        "Thanh Hóa", "Nghệ An", "Hà Tĩnh", "Quảng Bình", "Quảng Trị", "Thừa Thiên Huế", "Đà Nẵng",
        "Quảng Nam", "Quảng Ngãi", "Bình Định", "Phú Yên", "Khánh Hòa", "Ninh Thuận", "Bình Thuận",
        "Kon Tum", "Gia Lai", "Đắk Lắk", "Đắk Nông", "Lâm Đồng"],
    "Miền Bắc": [
        "Hà Nội", "Hải Phòng", "Hải Dương", "Hưng Yên", "Bắc Ninh", "Vĩnh Phúc", "Hà Nam", "Nam Định",
        "Thái Bình", "Ninh Bình", "Quảng Ninh", "Bắc Giang", "Bắc Kạn", "Cao Bằng", "Hà Giang",
        "Lạng Sơn", "Lào Cai", "Phú Thọ", "Thái Nguyên", "Tuyên Quang", "Yên Bái", "Điện Biên",
        "Hòa Bình", "Lai Châu", "Sơn La"],
}
NGANH = {
    "Vật tư nông nghiệp": TU_KHOA,
    "Cà phê, trà sữa": ["quán cà phê", "quán trà sữa"],
    "Nhà hàng, quán ăn": ["nhà hàng", "quán ăn", "quán nhậu"],
    "Spa, tóc, nail": ["spa", "thẩm mỹ viện", "salon tóc", "tiệm nail"],
    "Nhà thuốc, phòng khám": ["nhà thuốc", "phòng khám", "nha khoa"],
    "Tạp hoá, siêu thị": ["tạp hóa", "siêu thị mini", "cửa hàng tiện lợi"],
    "Vật liệu xây dựng": ["cửa hàng vật liệu xây dựng", "cửa hàng sơn", "cửa hàng điện nước"],
    "Nội thất": ["cửa hàng nội thất", "xưởng mộc"],
    "Ô tô, xe máy": ["gara ô tô", "sửa xe máy", "cửa hàng phụ tùng xe"],
    "Khách sạn, homestay": ["khách sạn", "homestay", "nhà nghỉ"],
    "Giáo dục": ["trung tâm ngoại ngữ", "trung tâm gia sư", "trường mầm non"],
    "Thời trang": ["shop quần áo", "cửa hàng giày dép"],
}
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


COT = [("SĐT", 15), ("Tên cửa hàng", 42), ("Trạng thái gọi", 16), ("Ghi chú", 28), ("Địa chỉ", 52),
       ("Tỉnh/TP", 18), ("Ngành", 26), ("Loại số", 11), ("Zalo", 12), ("Điểm sao", 10),
       ("Lượt đánh giá", 14), ("Website", 32), ("Google Maps", 13)]
TRANG_THAI = ["Chưa gọi", "Đã gọi", "Quan tâm", "Hẹn gọi lại", "Từ chối", "Sai số"]
SHEET_TK = "Thống kê"


class Dung(Exception):
    """Người dùng bấm Dừng."""


def la_di_dong(sdt):
    return len(sdt) == 10 and sdt[1] in "35789"


def tinh_tu_dia_chi(dc):
    p = [x.strip() for x in (dc or "").split(",")]
    p = [x for x in p if x and x.lower() not in ("việt nam", "vietnam")]
    return re.sub(r"\s*\d{5,6}$", "", p[-1]).strip() if len(p) > 1 else ""


def _sheet(wb):
    for ws in wb.worksheets:
        if str(ws.cell(1, 1).value or "").strip() == "SĐT":
            return ws
    raise RuntimeError("File kết quả đã chọn là một file Excel khác (cột đầu không phải SĐT). Hãy đặt tên file khác để không ghi đè.")


def _cot(ws):
    return {str(c.value).strip(): c.column for c in ws[1] if c.value is not None}


def doc_so_trong_file(path):
    """Các SĐT đã có trong file kết quả."""
    import openpyxl
    if not Path(path).exists():
        return set()
    ws = _sheet(openpyxl.load_workbook(path))
    return {n for n in (chuan_hoa_sdt(str(r[0] or "")) for r in ws.iter_rows(min_row=2, max_col=1, values_only=True)) if n}


def _tao_moi():
    import openpyxl
    from openpyxl.formatting.rule import CellIsRule
    from openpyxl.styles import PatternFill
    from openpyxl.worksheet.datavalidation import DataValidation
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "SĐT"
    dv = DataValidation(type="list", formula1='"' + ",".join(TRANG_THAI) + '"', allow_blank=True)
    ws.add_data_validation(dv)
    dv.add("C2:C50000")
    for chu, mau in (("Quan tâm", "C6EFCE"), ("Hẹn gọi lại", "FFEB9C"), ("Từ chối", "F8CBAD"), ("Sai số", "D9D9D9")):
        ws.conditional_formatting.add("C2:C50000", CellIsRule(operator="equal", formula=[f'"{chu}"'],
                                                              fill=PatternFill("solid", bgColor=mau)))
    ws.freeze_panes = "B2"
    return wb, ws


def _thong_ke(wb, ws):
    from collections import Counter
    from openpyxl.styles import Font
    cot = _cot(ws)
    lay = lambda r, ten: (r[cot[ten] - 1] if ten in cot and cot[ten] <= len(r) else None)
    tinh, nganh, tt, dd, tong, web = Counter(), Counter(), Counter(), 0, 0, 0
    for r in ws.iter_rows(min_row=2, values_only=True):
        sdt = chuan_hoa_sdt(str(r[0] or ""))
        if not sdt:
            continue
        tong += 1
        dd += la_di_dong(sdt)
        web += bool(lay(r, "Website"))
        tinh[lay(r, "Tỉnh/TP") or tinh_tu_dia_chi(lay(r, "Địa chỉ")) or "(không rõ)"] += 1
        nganh[lay(r, "Ngành") or "(không rõ)"] += 1
        tt[lay(r, "Trạng thái gọi") or "Chưa gọi"] += 1
    if SHEET_TK in wb.sheetnames:
        del wb[SHEET_TK]
    tk = wb.create_sheet(SHEET_TK)
    bang = [("Tổng quan", [("Tổng số", tong), ("Di động", dd), ("Cố định", tong - dd),
                          ("Có website", web), ("Chưa có website", tong - web)]),
            ("Theo trạng thái gọi", tt.most_common()), ("Theo tỉnh/TP", tinh.most_common()),
            ("Theo ngành (30 ngành nhiều nhất)", nganh.most_common(30))]
    n = 1
    for ten, ds in bang:
        for x in [(ten, "Số lượng"), *ds]:
            for k, v in enumerate(x, 1):
                tk.cell(n, k, v).font = Font(bold=x[1] == "Số lượng")
            n += 1
        n += 1
    tk.column_dimensions["A"].width = 40
    tk.column_dimensions["B"].width = 12


def _ghi(path_doc, rows, path_ghi):
    """Mở file cũ (nếu có), thêm các dòng chưa có, ghi ra path_ghi."""
    import openpyxl
    from openpyxl.styles import Alignment, Font, PatternFill
    if path_doc and Path(path_doc).exists():
        wb = openpyxl.load_workbook(path_doc)
        ws = _sheet(wb)
    else:
        wb, ws = _tao_moi()
    cot = _cot(ws)
    for ten, rong in COT:
        if ten not in cot:
            k = len(cot) + 1 if not cot else max(cot.values()) + 1
            cot[ten] = k
            c = ws.cell(1, k, ten)
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor="0B6B4F")
            c.alignment = Alignment(horizontal="center")
            ws.column_dimensions[c.column_letter].width = rong
    co = {chuan_hoa_sdt(str(r[0] or "")) for r in ws.iter_rows(min_row=2, max_col=1, values_only=True)}
    link = Font(color="0563C1", underline="single")
    n = ws.max_row
    for r in rows:
        if r["SĐT"] in co:
            continue
        co.add(r["SĐT"])
        n += 1
        for ten, _ in COT:
            v = r.get(ten)
            if v in (None, ""):
                continue
            c = ws.cell(n, cot[ten])
            if ten in ("Google Maps", "Zalo"):
                c.value = "Mở Maps" if ten == "Google Maps" else "Nhắn Zalo"
                c.hyperlink = v
                c.font = link
            else:
                c.value = v
                if isinstance(v, str):
                    c.data_type = "s"            # tên bắt đầu bằng "=" không bị hiểu là công thức
            if ten == "SĐT":
                c.number_format = "@"
                c.font = Font(bold=True, size=12)
    ws.auto_filter.ref = ws.dimensions
    _thong_ke(wb, ws)
    tam = Path(path_ghi).with_name("~" + Path(path_ghi).stem + ".tmp")
    try:
        wb.save(tam)
        os.replace(tam, path_ghi)                # ghi xong mới thay, mất điện giữa chừng không hỏng file cũ
    finally:
        if tam.exists():
            tam.unlink()


def file_tam(path):
    return Path(path).with_name(Path(path).stem + "_luu_tam.xlsx")


def luu(rows, path):
    """Lưu vào file kết quả. Nếu file đang mở trong Excel thì để tạm ở file bên cạnh, lần sau tự gộp."""
    try:
        _ghi(path, rows, path)
        return Path(path)
    except PermissionError:
        _ghi(file_tam(path), rows, file_tam(path))
        return file_tam(path)


def gop_file_tam(path):
    """Gộp file _luu_tam còn lại từ lần trước vào file chính rồi xoá file tạm."""
    import openpyxl
    alt = file_tam(path)
    if not alt.exists():
        return 0
    ws = _sheet(openpyxl.load_workbook(alt))
    cot, rows = _cot(ws), []
    for r in ws.iter_rows(min_row=2):
        d = {}
        for ten, _ in COT:
            c = r[cot[ten] - 1] if ten in cot else None
            if c is not None:
                d[ten] = c.hyperlink.target if c.hyperlink and ten in ("Google Maps", "Zalo") else c.value
        d["SĐT"] = chuan_hoa_sdt(str(d.get("SĐT") or ""))
        if d["SĐT"]:
            rows.append(d)
    _ghi(path, rows, path)
    alt.unlink()
    return len(rows)


DOC_THE_JS = """() => [...document.querySelectorAll('div[role="feed"] a.hfpxzc')].map(a => ({
  h: a.href, ten: a.getAttribute('aria-label') || '', t: a.parentElement.innerText || ''}))"""


def doc_the(the):
    """Đọc một thẻ trong danh sách bên trái Maps -> dict."""
    r = {"SĐT": None, "Ngành": "", "Điểm sao": None, "Lượt đánh giá": None, "Địa chỉ": "",
         "Tên cửa hàng": the["ten"].strip(), "dong_cua": "đóng cửa vĩnh viễn" in the["t"].lower()}
    dong = [x.strip() for x in the["t"].split("\n") if x.strip()]
    for k, x in enumerate(dong):
        m = re.match(r"^(\d[.,]\d)\s*\(([\d.,]+)\)", x)
        if m and r["Điểm sao"] is None:
            r["Điểm sao"] = float(m.group(1).replace(",", "."))
            r["Lượt đánh giá"] = int(re.sub(r"\D", "", m.group(2)))
            if k + 1 < len(dong):
                phan = [y.strip() for y in dong[k + 1].split("·") if y.strip()]
                if phan and not re.search(r"mở cửa|đóng cửa|mở cả ngày|^\+?\d", phan[0], re.I):
                    r["Ngành"] = phan[0]
                    r["Địa chỉ"] = phan[-1] if len(phan) > 1 else ""
        for y in x.split("·"):
            y = y.strip()
            if r["SĐT"] is None and re.fullmatch(r"\+?[\d\s().\-]{9,18}", y):
                r["SĐT"] = chuan_hoa_sdt(y)
    return r


def ma_dia_diem(href):
    m = re.search(r"!1s(0x[0-9a-f]+:0x[0-9a-f]+)", href)
    return m.group(1) if m else href.split("?")[0]


def cuon_het_danh_sach(page, toi_da=60, nghi=None):
    nghi = nghi or page.wait_for_timeout
    feed = page.locator('div[role="feed"]')
    feed.wait_for(timeout=12000)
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
        nghi(random.randint(900, 1500))


def doc_chi_tiet(page):
    """Trang chi tiết một địa điểm -> (tên, sđt_raw, địa chỉ, web, ngành)."""
    page.wait_for_selector("h1", timeout=10000)
    try:
        page.wait_for_selector("button[data-item-id]", timeout=4000)   # chờ khối địa chỉ/SĐT hiện ra
    except PWTimeout:
        pass
    ten = page.locator("h1").last.inner_text().strip()

    def attr(sel, key):
        l = page.locator(sel)
        return (l.first.get_attribute(key) or "") if l.count() else ""
    tel = attr('button[data-item-id^="phone:tel:"]', "data-item-id").replace("phone:tel:", "")
    dia_chi = attr('button[data-item-id="address"]', "aria-label").replace("Địa chỉ:", "").strip()
    web = attr('a[data-item-id="authority"]', "href")
    ng = page.locator('button[jsaction*="category"]')
    return ten, tel, dia_chi, web, (ng.first.inner_text().strip() if ng.count() else "")


def quet(cfg, bao, dung):
    """
    Quét Google Maps. cfg: tu_khoa[], noi[] hoặc vi_tri + ban_kinh, loai_tru[], out, và các bộ lọc
    chi_di_dong, chua_web, sao_min, chi_giu_dia_chi, hien.
    bao(loai, du_lieu): 'log' | 'tien_do' | 'so' | 'dem'.   dung: threading.Event.
    """
    out = Path(cfg["out"]).with_suffix(".xlsx")
    out.parent.mkdir(parents=True, exist_ok=True)
    try:
        gop = gop_file_tam(out)
        da_co = doc_so_trong_file(out)
    except PermissionError:
        raise RuntimeError(f"File {out.name} đang mở trong Excel. Đóng Excel rồi bấm lại.")
    if gop:
        bao("log", "Đã gộp số lưu tạm lần trước vào file chính.")
    if da_co:
        bao("log", f"Chạy tiếp: file Excel đã có {len(da_co)} số.")
    seen = da_co | doc_so_da_treo(cfg.get("loai_tru") or [])
    da_xem, cho_luu = set(), []
    dem = {"moi": 0, "trung": 0, "khong_so": 0, "loc": 0}
    luu_luc = time.time()

    with sync_playwright() as pw:
        br = None
        for kenh in ("msedge", "chrome", None):   # ưu tiên Edge/Chrome có sẵn trên máy
            try:
                br = pw.chromium.launch(channel=kenh, headless=not cfg.get("hien"))
                break
            except PWError:
                continue
        if br is None:
            raise RuntimeError("Không tìm thấy trình duyệt Edge hoặc Chrome trên máy.")
        page = br.new_context(locale="vi-VN", viewport={"width": 1300, "height": 900}).new_page()

        def nghi(ms):
            het = time.time() + ms / 1000
            while True:
                if dung.is_set():
                    raise Dung
                con = het - time.time()
                if con <= 0:
                    return
                page.wait_for_timeout(min(200, con * 1000))

        def mo(url):
            for lan in range(3):
                if dung.is_set():
                    raise Dung
                try:
                    page.goto(url, timeout=30000, wait_until="domcontentloaded")
                    break
                except PWError as e:
                    if br.is_connected() and not page.is_closed() and lan < 2:
                        nghi(3000)
                        continue
                    if not br.is_connected() or page.is_closed():
                        raise RuntimeError("Cửa sổ trình duyệt đã bị đóng.")
                    raise e
            if "/sorry/" in page.url:
                raise RuntimeError("Google yêu cầu xác minh CAPTCHA nên tool dừng lại. Đợi khoảng 30 phút hoặc đổi mạng rồi chạy lại.")

        try:
            tam = None
            if cfg.get("vi_tri"):
                bk = float(cfg.get("ban_kinh") or 10)
                try:
                    tam = lay_toa_do(page, cfg["vi_tri"])
                except PWError:
                    raise RuntimeError("Không tìm được vị trí này trên Google Maps. Hãy ghi rõ hơn hoặc dán toạ độ.")
                bao("log", f"Tâm quét {tam[0]:.5f}, {tam[1]:.5f}, bán kính {bk:g} km")
                muc_tieu = [("", la, ln) for la, ln in luoi_diem(*tam, bk, 6.0)]
            else:
                muc_tieu = [(n, None, None) for n in cfg["noi"]]
            viec = [(m, kw) for m in muc_tieu for kw in cfg["tu_khoa"]]
            for i, ((noi, la, ln), kw) in enumerate(viec):
                q = f"{kw} tại {noi}" if noi else f"{kw} (điểm {i // len(cfg['tu_khoa']) + 1}/{len(muc_tieu)})"
                bao("tien_do", {"i": i, "tong": len(viec), "q": q})
                if noi:
                    url = "https://www.google.com/maps/search/" + quote(q, safe="") + "?hl=vi"
                else:
                    url = f"https://www.google.com/maps/search/{quote(kw, safe='')}/@{la},{ln},14z?hl=vi"
                truoc = dem["moi"]
                try:
                    mo(url)
                    try:
                        cuon_het_danh_sach(page, nghi=nghi)
                        cac_the = page.evaluate(DOC_THE_JS)
                    except PWTimeout:
                        # chỉ có đúng 1 kết quả: Maps mở thẳng trang chi tiết
                        cac_the = [{"h": page.url, "ten": "", "t": ""}] if "/maps/place/" in page.url else []
                except PWError:
                    bao("log", f"Bỏ qua (mạng chậm hoặc lỗi trang): {q}")
                    continue
                for k, the in enumerate(cac_the):
                    bao("tien_do", {"i": i + 0.15 + 0.85 * k / len(cac_the), "tong": len(viec), "q": q})
                    if dung.is_set():
                        raise Dung
                    ma = ma_dia_diem(the["h"])
                    if ma in da_xem:
                        continue
                    da_xem.add(ma)
                    if tam:
                        m = COORD_RE.search(the["h"])
                        if m and km(tam[0], tam[1], float(m.group(1)), float(m.group(2))) > bk:
                            continue
                    r = doc_the(the)
                    if r.pop("dong_cua"):
                        continue
                    # Thẻ của nhiều ngành (spa, cà phê...) không hiện số dù trang chi tiết có, nên vẫn phải mở ra đọc
                    if r["SĐT"] in seen:
                        dem["trung"] += 1
                        continue
                    if r["SĐT"] and cfg.get("chi_di_dong") and not la_di_dong(r["SĐT"]):
                        dem["loc"] += 1
                        continue
                    if the["t"] and cfg.get("sao_min") and (r["Điểm sao"] or 0) < float(cfg["sao_min"]):
                        dem["loc"] += 1
                        continue
                    web = ""
                    try:
                        mo(the["h"] + ("&" if "?" in the["h"] else "?") + "hl=vi")
                        ten, tel, dc, web, ng = doc_chi_tiet(page)
                        r["Tên cửa hàng"] = ten or r["Tên cửa hàng"]
                        r["SĐT"] = chuan_hoa_sdt(tel) or r["SĐT"]
                        r["Địa chỉ"] = dc or r["Địa chỉ"]
                        r["Ngành"] = ng or r["Ngành"]
                    except PWError:
                        if cfg.get("chua_web"):
                            continue              # không đọc được website thì không dám kết luận là chưa có
                    if not r["SĐT"]:
                        dem["khong_so"] += 1
                        continue
                    if r["SĐT"] in seen:
                        dem["trung"] += 1
                        continue
                    loc_dc = cfg.get("chi_giu_dia_chi")
                    if (cfg.get("chua_web") and web) or (cfg.get("chi_di_dong") and not la_di_dong(r["SĐT"])) \
                            or (loc_dc and loc_dc.lower() not in r["Địa chỉ"].lower()):
                        dem["loc"] += 1
                        continue
                    seen.add(r["SĐT"])
                    dd = la_di_dong(r["SĐT"])
                    r.update({"Website": web, "Google Maps": the["h"], "Trạng thái gọi": "Chưa gọi",
                              "Loại số": "Di động" if dd else "Cố định",
                              "Zalo": "https://zalo.me/" + r["SĐT"] if dd else "",
                              "Tỉnh/TP": tinh_tu_dia_chi(r["Địa chỉ"]) or noi})
                    cho_luu.append(r)
                    dem["moi"] += 1
                    bao("so", r)
                    bao("dem", dict(dem))
                    if time.time() - luu_luc > 60:
                        if luu(cho_luu, out) == out:
                            cho_luu.clear()
                        luu_luc = time.time()
                    nghi(random.randint(300, 700))
                bao("dem", dict(dem))
                bao("log", f"[{i + 1}/{len(viec)}] {q}: {len(cac_the)} nơi, +{dem['moi'] - truoc} số mới")
                bao("tien_do", {"i": i + 1, "tong": len(viec), "q": q})
                if i + 1 < len(viec):
                    nghi(random.randint(2000, 4500))
        except Dung:
            bao("log", "Đã dừng theo yêu cầu.")
        finally:
            noi_luu = out
            if cho_luu:
                noi_luu = luu(cho_luu, out)
                if noi_luu != out:
                    bao("log", f"{out.name} đang mở trong Excel nên số mới nằm tạm ở {noi_luu.name}. Đóng Excel, lần chạy sau tool tự gộp lại.")
                elif file_tam(out).exists():
                    gop_file_tam(out)             # lưu tạm giữa chừng, giờ đã vào file chính
            try:
                br.close()
            except PWError:
                pass
    return {"out": str(noi_luu), **dem}


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--tinh"); ap.add_argument("--dia-diem"); ap.add_argument("--tu-khoa")
    ap.add_argument("--tim", help="Từ khoá tìm, gõ gì cũng được; nhiều từ khoá cách nhau dấu phẩy hoặc chấm phẩy")
    ap.add_argument("--mien-nam", action="store_true", help="Chỉ quét 19 tỉnh từ TP.HCM đến Cà Mau")
    ap.add_argument("--vi-tri", help='Tâm quét: "10.03,105.78" hoặc tên nơi, vd "Phong Điền, Cần Thơ"')
    ap.add_argument("--ban-kinh", type=float, default=10, help="Bán kính km quanh --vi-tri (mặc định 10)")
    ap.add_argument("--chi-giu-dia-chi", help='Chỉ giữ kết quả có địa chỉ chứa chữ này, vd "Phong Điền"')
    ap.add_argument("--chi-di-dong", action="store_true", help="Chỉ lấy số di động")
    ap.add_argument("--chua-web", action="store_true", help="Chỉ lấy nơi chưa có website")
    ap.add_argument("--sao-min", type=float, default=0, help="Điểm sao tối thiểu")
    ap.add_argument("--loai-tru", nargs="*", default=[])
    ap.add_argument("--out", default="ket_qua.xlsx", help="File Excel kết quả (.xlsx)")
    ap.add_argument("--hien", action="store_true", help="hiện cửa sổ trình duyệt")
    a = ap.parse_args()

    dong = lambda f: [l.strip() for l in Path(f).read_text(encoding="utf-8").splitlines() if l.strip()]
    cfg = vars(a)
    cfg["tu_khoa"] = tach(a.tim) if a.tim else dong(a.tu_khoa) if a.tu_khoa else TU_KHOA
    cfg["noi"] = dong(a.dia_diem) if a.dia_diem else tach(a.tinh) if a.tinh else MIEN_NAM if a.mien_nam else TINH

    def bao(loai, d):
        if loai == "log":
            print(d, flush=True)
    try:
        kq = quet(cfg, bao, threading.Event())
    except RuntimeError as e:
        sys.exit(f"[!] {e}")
    print(f"\nXong. Số mới: {kq['moi']} | trùng/đã treo: {kq['trung']}\nKết quả (Excel): {kq['out']}")


def tach(s):
    ds = [t.strip() for t in re.split(r"[;,\n]", s or "") if t.strip()]
    return list(dict.fromkeys(ds))


if __name__ == "__main__":
    main()
