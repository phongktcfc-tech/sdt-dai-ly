"""Giao diện của SDT Đại Lý: trang HTML chạy trong cửa sổ Edge/Chrome riêng, nói chuyện với tool qua máy chủ nội bộ 127.0.0.1."""
import json
import os
import queue
import re
import secrets
import subprocess
import threading
import time
import tkinter as tk
import webbrowser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from tkinter import filedialog

import lay_sdt_free as core

DATA = os.path.join(os.environ.get("LOCALAPPDATA", os.path.expanduser("~")), "SDT_Dai_Ly")
CAI_DAT = os.path.join(DATA, "caidat.json")
NHIP = 200          # ms


class App:
    def __init__(self, mo_cua_so=True):
        self.khoa = threading.Lock()
        self.thread = None
        self.dung = threading.Event()
        self.st = self._moi()
        self.viec_ui = queue.Queue()        # hộp thoại chọn file phải chạy ở luồng chính
        self.nhip_cuoi = 0                  # số nhịp từ lần trang hỏi gần nhất
        self.tam_biet = False
        self.key = secrets.token_urlsafe(24)
        self.root = tk.Tk()
        self.root.withdraw()
        app = self

        class H(BaseHTTPRequestHandler):
            def log_message(self, *a):
                pass

            def _gui(self, data, kieu="application/json", ma=200):
                b = data if isinstance(data, bytes) else json.dumps(data, ensure_ascii=False).encode()
                self.send_response(ma)
                self.send_header("Content-Type", kieu + "; charset=utf-8")
                self.send_header("Content-Length", str(len(b)))
                self.send_header("Cache-Control", "no-store")
                self.send_header("Referrer-Policy", "no-referrer")
                self.end_headers()
                self.wfile.write(b)

            def _ok(self):
                # chỉ trang của chính app (có khoá) mới gọi được, web khác thì không
                from urllib.parse import parse_qs, urlsplit
                u = urlsplit(self.path)
                self.q = {k: v[0] for k, v in parse_qs(u.query).items()}
                self.duong = u.path
                if self.headers.get("Host") == f"127.0.0.1:{app.port}" and \
                        secrets.compare_digest(self.q.get("k", "").encode(), app.key.encode()):
                    return True
                self._gui({"loi": "Không có quyền"}, ma=403)
                return False

            def do_GET(self):
                if not self._ok():
                    return
                if self.duong == "/":
                    return self._gui(HTML.encode(), "text/html")
                if self.duong == "/init":
                    return self._gui({"nganh": core.NGANH, "vung": core.VUNG, "cai_dat": app.doc_cai_dat(),
                                      "thu_muc": os.path.join(os.path.expanduser("~"), "Documents")})
                if self.duong == "/state":
                    return self._gui(app.trang_thai(self.q))
                self._gui({}, ma=404)

            def do_POST(self):
                if not self._ok():
                    return
                n = int(self.headers.get("Content-Length") or 0)
                try:
                    d = json.loads(self.rfile.read(n) or b"{}")
                    f = {"/start": app.bat_dau, "/stop": app.ngung, "/pick": app.chon_file,
                         "/open": app.mo, "/bye": app.bye}[self.duong]
                    self._gui(f(d) or {})
                except Exception as e:
                    self._gui({"loi": str(e)}, ma=400)

        self.srv = ThreadingHTTPServer(("127.0.0.1", 0), H)
        self.srv.daemon_threads = True
        self.port = self.srv.server_address[1]
        self.url = f"http://127.0.0.1:{self.port}/?k={self.key}"
        threading.Thread(target=self.srv.serve_forever, daemon=True).start()
        if mo_cua_so:
            self.mo_cua_so()

    # ---------- cửa sổ
    def mo_cua_so(self):
        goc = [os.environ.get(k, "") for k in ("ProgramFiles(x86)", "ProgramFiles", "LOCALAPPDATA")]
        for duoi in (r"Microsoft\Edge\Application\msedge.exe", r"Google\Chrome\Application\chrome.exe"):
            for g in goc:
                exe = os.path.join(g, duoi)
                if g and os.path.exists(exe):
                    subprocess.Popen([exe, "--app=" + self.url, "--window-size=1240,860", "--no-first-run",
                                      "--no-default-browser-check", "--user-data-dir=" + os.path.join(DATA, "cua_so")])
                    return
        webbrowser.open(self.url)

    def mainloop(self):
        self.root.after(NHIP, self._nhip)
        self.root.mainloop()
        self.dung.set()
        if self.thread:
            self.thread.join(60)            # chờ lưu Excel xong rồi mới thoát
        self.srv.shutdown()

    def _nhip(self):
        try:
            while True:
                f, hop, xong = self.viec_ui.get_nowait()
                try:
                    hop.append(f())
                finally:
                    xong.set()
                self.nhip_cuoi = 0
        except queue.Empty:
            pass
        self.nhip_cuoi += 1
        giay = self.nhip_cuoi * NHIP / 1000
        # đóng cửa sổ -> thoát; tải lại trang thì trang hỏi lại ngay nên không thoát nhầm
        if (self.tam_biet and giay > 4) or giay > 300:
            return self.root.quit()
        self.root.after(NHIP, self._nhip)

    def bye(self, d):
        self.tam_biet = True
        self.nhip_cuoi = 0

    # ---------- trạng thái
    def _moi(self):
        return {"id": secrets.token_hex(4), "chay": False, "i": 0, "tong": 0, "q": "", "so": [], "log": [],
                "dem": {"moi": 0, "trung": 0, "khong_so": 0, "loc": 0}, "out": "", "loi": "", "xong": False,
                "t0": time.time(), "t1": None}

    def trang_thai(self, q):
        self.nhip_cuoi = 0
        self.tam_biet = False
        with self.khoa:
            s = self.st
            tu = int(q.get("n", 0)) if q.get("id") == s["id"] else 0
            qua = (s["t1"] or time.time()) - s["t0"]
            con = qua / s["i"] * (s["tong"] - s["i"]) if s["chay"] and s["i"] >= 1 else None
            return {**{k: s[k] for k in ("id", "chay", "i", "tong", "q", "dem", "out", "loi", "xong")},
                    "so": s["so"][tu:tu + 500], "tu": tu, "log": s["log"][-60:], "qua": qua, "con": con,
                    "dang_dung": s["chay"] and self.dung.is_set()}

    def _bao(self, loai, d):
        with self.khoa:
            if loai == "log":
                self.st["log"].append(d)
            elif loai == "tien_do":
                self.st.update(d)
            elif loai == "dem":
                self.st["dem"] = d
            elif loai == "so":
                self.st["so"].append({k: d.get(k) for k in ("SĐT", "Tên cửa hàng", "Địa chỉ", "Ngành", "Loại số",
                                                            "Điểm sao", "Lượt đánh giá", "Google Maps", "Zalo")})

    # ---------- lệnh từ trang
    def bat_dau(self, d):
        tu_khoa = core.tach(d.get("tim"))
        if not tu_khoa:
            raise ValueError("Hãy nhập từ khoá hoặc chọn một ngành.")
        cfg = {"tu_khoa": tu_khoa, "hien": bool(d.get("hien")), "chi_di_dong": bool(d.get("chi_di_dong")),
               "chua_web": bool(d.get("chua_web")), "sao_min": float(d.get("sao_min") or 0)}
        if d.get("kieu") == "vitri":
            if not (d.get("vi_tri") or "").strip():
                raise ValueError("Hãy nhập vị trí trung tâm.")
            cfg.update(vi_tri=d["vi_tri"].strip(), ban_kinh=max(1.0, min(50.0, float(d.get("ban_kinh") or 5))))
        elif d.get("kieu") == "huyen":
            cfg["noi"] = [x.strip() for x in (d.get("huyen") or "").splitlines() if x.strip()]
            if not cfg["noi"]:
                raise ValueError("Hãy nhập ít nhất một huyện hoặc xã.")
        else:
            cfg["noi"] = [t for t in core.TINH if t in (d.get("tinh") or [])]
            if not cfg["noi"]:
                raise ValueError("Hãy chọn ít nhất một tỉnh.")
        treo = (d.get("da_treo") or "").strip()
        if treo:
            if not os.path.isfile(treo):
                raise ValueError("Không tìm thấy file số đã có: " + treo)
            cfg["loai_tru"] = [treo]
        out = (d.get("out") or "").strip()
        if not os.path.isabs(out) or not re.sub(r"\.xlsx$", "", os.path.basename(out), flags=re.I).strip():
            raise ValueError("Hãy chọn nơi lưu file Excel.")
        cfg["out"] = out if out.lower().endswith(".xlsx") else out + ".xlsx"
        with self.khoa:
            if self.thread and self.thread.is_alive():
                raise ValueError("Tool đang chạy rồi.")
            self.dung.clear()
            self.st = self._moi()
            self.st.update(chay=True, out=cfg["out"])
            self.thread = threading.Thread(target=self._chay, args=(cfg,), daemon=True)
            self.thread.start()
        try:
            os.makedirs(DATA, exist_ok=True)
            with open(CAI_DAT, "w", encoding="utf-8") as f:
                json.dump(d, f, ensure_ascii=False)
        except OSError:
            pass

    def _chay(self, cfg):
        loi, kq = "", {}
        try:
            kq = core.quet(cfg, self._bao, self.dung)
        except SystemExit as e:
            loi = str(e.code)
        except RuntimeError as e:
            loi = str(e)
        except Exception as e:
            loi = f"Lỗi ngoài dự kiến: {type(e).__name__}: {e}"
        with self.khoa:
            self.st.update(chay=False, xong=True, loi=loi, t1=time.time())
            if kq:
                self.st["out"] = kq["out"]

    def ngung(self, d):
        self.dung.set()

    def doc_cai_dat(self):
        try:
            with open(CAI_DAT, encoding="utf-8") as f:
                return json.load(f)
        except (OSError, ValueError):
            return None

    def chon_file(self, d):
        def hoi():
            self.root.attributes("-topmost", True)
            if d.get("loai") == "treo":
                return filedialog.askopenfilename(parent=self.root, title="Chọn file số đã có",
                                                  filetypes=[("Danh sách số", "*.xlsx *.csv *.txt"), ("Tất cả", "*.*")])
            cu = d.get("cu") or ""
            return filedialog.asksaveasfilename(parent=self.root, title="Lưu kết quả vào", confirmoverwrite=False,
                                                defaultextension=".xlsx", filetypes=[("Excel", "*.xlsx")],
                                                initialdir=os.path.dirname(cu) or None, initialfile=os.path.basename(cu))
        hop, xong = [], threading.Event()
        self.viec_ui.put((hoi, hop, xong))
        xong.wait()
        return {"file": os.path.normpath(hop[0]) if hop and hop[0] else ""}

    def mo(self, d):
        out = self.st["out"]
        if not out:
            raise ValueError("Chưa có file kết quả.")
        if d.get("loai") == "file":
            if not os.path.exists(out):
                raise ValueError("Chưa có file Excel. File được lưu sau khoảng 1 phút, hoặc khi bấm Dừng.")
            os.startfile(out)
        else:
            os.startfile(os.path.dirname(out))


HTML = r"""<!doctype html>
<html lang="vi">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>SDT Đại Lý</title>
<link rel="icon" href="data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 32 32'%3E%3Crect width='32' height='32' rx='7' fill='%230b6b4f'/%3E%3Cpath d='M11 7l3 5-2 2c1 3 3 5 6 6l2-2 5 3c0 3-2 5-4 5C13 25 7 19 7 11c0-2 1-4 4-4z' fill='%23fff'/%3E%3C/svg%3E">
<style>
:root{color-scheme:light dark;
 --nen:#eef2f0;--the:#fff;--chu:#13231d;--mo:#586a62;--vien:#d5deda;--chinh:#0b6b4f;--chinh-dam:#08523c;--tren-chinh:#fff;
 --nhat:#e1f0ea;--do:#b3261e;--do-nen:#fbe9e7;--vang:#8a5a00;--truong:#fff}
@media(prefers-color-scheme:dark){:root{
 --nen:#101714;--the:#18211d;--chu:#e6eeea;--mo:#9bb0a7;--vien:#2d3a34;--chinh:#5fcba3;--chinh-dam:#7fdcb9;--tren-chinh:#06281c;
 --nhat:#1c3a2e;--do:#ff9d94;--do-nen:#3a1d1b;--vang:#f0c264;--truong:#111a16}}
*{box-sizing:border-box}
[hidden]{display:none!important}
body{margin:0;height:100vh;background:var(--nen);color:var(--chu);font:15px/1.5 "Segoe UI Variable Text","Segoe UI",system-ui,sans-serif;accent-color:var(--chinh)}
button,input,textarea,select{font:inherit;color:inherit}
:focus-visible{outline:2px solid var(--chinh);outline-offset:2px}
.khung{display:grid;grid-template-columns:432px minmax(0,1fr);height:100vh}
/* cột trái */
.trai{display:flex;flex-direction:column;min-height:0;background:var(--the);border-right:1px solid var(--vien)}
.cuon{flex:1;overflow-y:auto;padding:20px 22px 24px}
h1{font-size:20px;line-height:1.3;margin:0 0 20px;font-weight:650}
fieldset{border:0;padding:0;margin:0 0 26px;min-width:0}
legend,.nhan-lon{padding:0;margin:0 0 10px;font-weight:650;font-size:16px}
.goi-y{color:var(--mo);font-size:13px;margin:6px 0 0}
.chips{display:flex;flex-wrap:wrap;gap:6px}
.chip{border:1px solid var(--vien);background:transparent;border-radius:8px;padding:5px 11px;font-size:14px;cursor:pointer}
.chip:hover{border-color:var(--chinh)}
.chip[aria-pressed=true]{background:var(--nhat);border-color:var(--chinh);color:var(--chinh-dam);font-weight:600}
textarea,input[type=text],input[type=number],input[type=search],select{width:100%;background:var(--truong);border:1px solid var(--vien);border-radius:8px;padding:8px 11px}
textarea{resize:vertical;display:block}
.nhan{display:block;font-size:14px;margin:12px 0 5px}
.tabs{display:grid;grid-template-columns:repeat(3,1fr);background:var(--nen);border-radius:9px;padding:3px;margin-bottom:12px}
.tabs label{position:relative;text-align:center;padding:6px 4px;border-radius:7px;cursor:pointer;font-size:14px}
.tabs input{position:absolute;opacity:0;inset:0;cursor:pointer}
.tabs label:has(:checked){background:var(--the);font-weight:600;box-shadow:0 1px 2px #0003}
.tabs label:has(:focus-visible){outline:2px solid var(--chinh)}
.hang{display:flex;gap:8px;align-items:center}
.tinh{max-height:208px;overflow-y:auto;border:1px solid var(--vien);border-radius:8px;margin-top:8px;padding:4px 0}
.tinh .vung{display:flex;justify-content:space-between;align-items:center;padding:6px 12px 2px;font-weight:600;font-size:14px}
.tinh .luoi{display:grid;grid-template-columns:1fr 1fr;padding:0 6px 6px}
.tinh label{display:flex;gap:7px;align-items:center;padding:3px 6px;border-radius:6px;font-size:14px;cursor:pointer}
.tinh label:hover{background:var(--nhat)}
.chu{background:none;border:0;color:var(--chinh-dam);cursor:pointer;padding:2px 4px;font-size:14px;text-decoration:underline;text-underline-offset:3px}
.tich{display:flex;gap:9px;align-items:flex-start;padding:5px 0;cursor:pointer}
.tich input{margin-top:5px}
.tich small{display:block;color:var(--mo);font-size:13px}
input[type=range]{width:100%}
.nut{border:1px solid var(--vien);background:var(--the);border-radius:8px;padding:8px 14px;cursor:pointer;white-space:nowrap}
.nut:hover:not(:disabled){border-color:var(--chinh)}
.nut:disabled{opacity:.5;cursor:default}
.day{padding:14px 22px 18px;border-top:1px solid var(--vien)}
.day p{margin:0 0 10px;font-size:14px;color:var(--mo)}
.to{width:100%;border:0;border-radius:10px;padding:12px;font-size:17px;font-weight:650;background:var(--chinh);color:var(--tren-chinh);cursor:pointer}
.to:hover{background:var(--chinh-dam)}
.to.dung{background:var(--do-nen);color:var(--do)}
.to:disabled{opacity:.6;cursor:default}
/* cột phải */
.phai{display:flex;flex-direction:column;min-width:0;min-height:0;padding:20px 24px 14px}
.dau{display:flex;align-items:flex-end;gap:28px;flex-wrap:wrap}
.lon{font-size:46px;line-height:1;font-weight:700;font-variant-numeric:tabular-nums}
.lon+span{display:block;margin-top:5px;color:var(--mo)}
.phu{display:flex;gap:24px;flex:1;margin:0}
.phu dt{color:var(--mo);font-size:13px}.phu dd{margin:0;font-size:19px;font-weight:600;font-variant-numeric:tabular-nums}
.tien{margin:18px 0 0}
progress{appearance:none;border:0 solid;overflow:clip;display:block;width:100%;height:8px;border-radius:9px;background:var(--vien)}
progress::-webkit-progress-bar{background:transparent}
progress::-webkit-progress-value{background:var(--chinh);border-radius:9px;transition:inline-size .3s}
.tien div{display:flex;justify-content:space-between;gap:16px;font-size:14px;color:var(--mo);margin-top:6px}
.tien div span:first-child{overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.tb{margin:14px 0 0;padding:10px 14px;border-radius:8px;background:var(--nhat)}
.tb.loi{background:var(--do-nen);color:var(--do)}
.cong{display:flex;gap:8px;flex-wrap:wrap;margin:16px 0 10px}
.bang{flex:1;overflow:auto;background:var(--the);border:1px solid var(--vien);border-radius:10px;min-height:120px}
table{width:100%;border-collapse:collapse}
th{position:sticky;top:0;background:var(--the);text-align:left;font-size:13px;color:var(--mo);font-weight:600;white-space:nowrap;padding:10px 14px;box-shadow:inset 0 -1px var(--vien);z-index:1}
td{padding:9px 14px;border-top:1px solid var(--vien);vertical-align:top}
tr:first-child td{border-top:0}
.sdt{font-size:18px;font-weight:650;font-variant-numeric:tabular-nums;white-space:nowrap;background:none;border:0;padding:0;cursor:pointer;letter-spacing:.01em}
.sdt:hover{color:var(--chinh-dam);text-decoration:underline;text-underline-offset:3px}
td small{display:block;color:var(--mo);font-size:13px}
td a{color:var(--chinh-dam);margin-right:10px;white-space:nowrap}
.sao{white-space:nowrap;font-variant-numeric:tabular-nums}
.trong{max-width:440px;margin:12vh auto 0;padding:0 24px;text-align:center;color:var(--mo)}
.trong b{display:block;color:var(--chu);font-size:19px;margin-bottom:6px}
details{margin-top:10px;font-size:13px;color:var(--mo)}
summary{cursor:pointer}
pre{margin:6px 0 0;max-height:130px;overflow:auto;white-space:pre-wrap;font:12.5px/1.5 Consolas,monospace}
@media(max-width:900px){body{height:auto}.khung{grid-template-columns:1fr;height:auto}.cuon{overflow:visible}.day{position:sticky;bottom:0;background:var(--the);z-index:2}.phai{min-height:90vh}.trai{border-right:0}}
@media(prefers-reduced-motion:reduce){progress::-webkit-progress-value{transition:none}}
</style>
</head>
<body>
<div class="khung">
<form class="trai" id="form">
 <div class="cuon">
  <h1>Tìm SĐT cửa hàng trên Google Maps</h1>
  <fieldset>
   <legend>Bạn cần tìm ai?</legend>
   <div class="chips" id="nganh"></div>
   <label class="nhan" for="tim">Từ khoá, gõ gì cũng được, cách nhau bằng dấu phẩy</label>
   <textarea id="tim" rows="3" placeholder="ví dụ: cửa hàng hạt giống, đại lý sơn"></textarea>
  </fieldset>
  <fieldset>
   <legend>Ở đâu?</legend>
   <div class="tabs">
    <label><input type="radio" name="kieu" value="tinh" checked>Theo tỉnh</label>
    <label><input type="radio" name="kieu" value="vitri">Quanh vị trí</label>
    <label><input type="radio" name="kieu" value="huyen">Theo huyện</label>
   </div>
   <div data-kieu="tinh">
    <div class="chips" id="vung"></div>
    <input type="search" id="loc-tinh" placeholder="Tìm tên tỉnh" aria-label="Tìm tên tỉnh" style="margin-top:10px">
    <div class="tinh" id="tinh"></div>
   </div>
   <div data-kieu="vitri" hidden>
    <label class="nhan" for="vi_tri" style="margin-top:0">Vị trí trung tâm</label>
    <input type="text" id="vi_tri" placeholder="Địa chỉ, toạ độ hoặc link Google Maps">
    <p class="goi-y">Lấy toạ độ: mở Google Maps, bấm chuột phải vào chỗ của bạn rồi bấm vào dòng số để copy.</p>
    <label class="nhan" for="ban_kinh">Bán kính <b id="bk-chu"></b></label>
    <input type="range" id="ban_kinh" min="1" max="50" value="5">
   </div>
   <div data-kieu="huyen" hidden>
    <label class="nhan" for="huyen" style="margin-top:0">Mỗi dòng một huyện hoặc xã, kèm tên tỉnh</label>
    <textarea id="huyen" rows="5" placeholder="Huyện Cờ Đỏ, Cần Thơ&#10;Huyện Châu Thành, Đồng Tháp"></textarea>
   </div>
  </fieldset>
  <fieldset>
   <legend>Lọc bớt</legend>
   <label class="tich"><input type="checkbox" id="chi_di_dong"><span>Chỉ lấy số di động<small>Để nhắn Zalo, bỏ số bàn</small></span></label>
   <label class="tich"><input type="checkbox" id="chua_web"><span>Chỉ lấy nơi chưa có website<small>Hợp với người bán web, quảng cáo, phần mềm</small></span></label>
   <label class="nhan" for="sao_min">Điểm đánh giá trên Google</label>
   <select id="sao_min"><option value="0">Tất cả</option><option value="3">Từ 3 sao</option><option value="4">Từ 4 sao</option><option value="4.5">Từ 4,5 sao</option></select>
   <label class="nhan" for="da_treo">Bỏ các số đã có trong file này (số đã treo, khách cũ)</label>
   <div class="hang"><input type="text" id="da_treo" placeholder="Không bắt buộc"><button type="button" class="nut" data-chon="treo">Chọn</button></div>
  </fieldset>
  <fieldset style="margin-bottom:0">
   <legend>Lưu vào file Excel</legend>
   <div class="hang"><input type="text" id="out" aria-label="File Excel kết quả"><button type="button" class="nut" data-chon="out">Chọn</button></div>
   <p class="goi-y">Trùng tên file cũ thì tool ghi thêm số mới, giữ nguyên ghi chú của bạn.</p>
   <label class="tich"><input type="checkbox" id="hien"><span>Hiện trình duyệt khi quét</span></label>
  </fieldset>
 </div>
 <div class="day"><p id="uoc"></p><button class="to" id="chay">Bắt đầu quét</button></div>
</form>
<main class="phai">
 <div class="dau">
  <div><div class="lon" id="moi">0</div><span>số mới</span></div>
  <dl class="phu"><div><dt>Trùng, đã bỏ</dt><dd id="trung">0</dd></div><div><dt>Bộ lọc loại</dt><dd id="loc">0</dd></div><div><dt>Không có số</dt><dd id="khong">0</dd></div></dl>
 </div>
 <div class="tien" id="tien" hidden><progress id="thanh" max="1" value="0" aria-label="Tiến độ quét"></progress><div><span id="dang"></span><span id="con" style="white-space:nowrap"></span></div></div>
 <div class="tb" id="tb" role="status" hidden></div>
 <div class="cong">
  <button class="nut" id="copy" disabled>Copy tất cả số</button>
  <button class="nut" id="copydd" disabled>Copy số di động</button>
  <button class="nut" id="moexcel" disabled>Mở file Excel</button>
  <button class="nut" id="mothumuc" disabled>Mở thư mục</button>
 </div>
 <div class="bang" tabindex="0" aria-label="Danh sách số">
  <div class="trong" id="trong"><b>Chưa có số nào</b>Chọn ngành và khu vực ở bên trái rồi bấm Bắt đầu quét. Số tìm được sẽ hiện ngay tại đây.</div>
  <table id="bang" hidden><thead><tr><th>SĐT</th><th>Cửa hàng</th><th>Đánh giá</th><th>Mở</th></tr></thead><tbody id="than"></tbody></table>
 </div>
 <details><summary>Nhật ký chạy</summary><pre id="log"></pre></details>
 <p class="goi-y">Số lấy từ thông tin công khai trên Google Maps. Khi gọi hoặc nhắn quảng cáo, hãy tuân thủ quy định chống tin nhắn, cuộc gọi rác và bảo vệ dữ liệu cá nhân.</p>
</main>
</div>
<script>
const $=id=>document.getElementById(id), K=new URLSearchParams(location.search).get('k');
const HIEN=300; let ds=[], id='', baoXong='', chay=false, tuDatTen=false, thuMuc='', nganh={}, vung={}, mat=0;
const goi=async(p,d)=>{const r=await fetch(p+(p.includes('?')?'&':'?')+'k='+encodeURIComponent(K),d?{method:'POST',body:JSON.stringify(d)}:{});const j=await r.json();if(!r.ok)throw Error(j.loi||'Có lỗi xảy ra');return j};
const el=(t,o={},...c)=>{const e=Object.assign(document.createElement(t),o);e.append(...c);return e};
const so=n=>n.toLocaleString('vi-VN');
const tach=s=>[...new Set(s.split(/[;,\n]/).map(x=>x.trim()).filter(Boolean))];
const kieu=()=>document.querySelector('[name=kieu]:checked').value;
const tinhChon=()=>[...document.querySelectorAll('#tinh input:checked')].map(x=>x.value);
const khongDau=s=>s.normalize('NFD').replace(/[\u0300-\u036f]/g,'').replace(/đ/g,'d').replace(/Đ/g,'D').toLowerCase();
function bao(t,loi){$('tb').hidden=!t;$('tb').textContent=t||'';$('tb').classList.toggle('loi',!!loi)}
function gio(s){s=Math.round(s);if(s<60)return 'dưới 1 phút';const m=Math.round(s/60);return m<60?m+' phút':Math.floor(m/60)+' giờ '+(m%60?m%60+' phút':'')}

function veNganh(){const cur=tach($('tim').value).join();let ten='';
 for(const b of $('nganh').children){const on=nganh[b.textContent].join()===cur;b.setAttribute('aria-pressed',on);if(on)ten=b.textContent}
 return ten}
function capNhat(){
 const ten=veNganh(), tk=tach($('tim').value), k=kieu(), t=tinhChon();
 document.querySelectorAll('[data-kieu]').forEach(x=>x.hidden=x.dataset.kieu!==k);
 for(const b of $('vung').children){const v=b.dataset.v==='*'?Object.values(vung).flat():vung[b.dataset.v]||[];
  b.setAttribute('aria-pressed',v.length>0&&v.length===t.length&&v.every(x=>t.includes(x)))}
 $('bk-chu').textContent=$('ban_kinh').value+' km';
 if(!tuDatTen){const n=(ten||tk[0]||'ket qua').replace(/[\\/:*?"<>|]/g,' ').trim().slice(0,60);$('out').value=thuMuc+'\\SDT - '+n+'.xlsx'}
 const h=$('huyen').value.split('\n').filter(x=>x.trim()).length;
 const noi=k==='tinh'?t.length+' tỉnh':k==='huyen'?h+' nơi':'';
 const n=tk.length*(k==='tinh'?t.length:h);
 $('uoc').textContent=!tk.length?'Chưa có từ khoá.':k==='vitri'?`${tk.length} từ khoá, bán kính ${$('ban_kinh').value} km. Bán kính càng lớn quét càng lâu.`:
  !n?(k==='tinh'?'Chưa chọn tỉnh nào.':'Chưa nhập huyện nào.'):`${noi} × ${tk.length} từ khoá = ${so(n)} lượt quét.`+(n>60?' Khá lâu, nên thử 1 tỉnh trước.':'');
}
function layForm(){return{tim:$('tim').value,kieu:kieu(),tinh:tinhChon(),vi_tri:$('vi_tri').value,ban_kinh:+$('ban_kinh').value,huyen:$('huyen').value,
 chi_di_dong:$('chi_di_dong').checked,chua_web:$('chua_web').checked,sao_min:+$('sao_min').value,da_treo:$('da_treo').value,out:$('out').value,hien:$('hien').checked,tuDatTen}}
function dong(r){
 const b=el('button',{className:'sdt',type:'button',textContent:r['SĐT'],title:'Bấm để copy'});
 b.onclick=async()=>{await navigator.clipboard.writeText(r['SĐT']);b.textContent='Đã copy';setTimeout(()=>b.textContent=r['SĐT'],900)};
 const mo=el('td');for(const[t,u]of[['Zalo',r['Zalo']],['Maps',r['Google Maps']]])if(/^https:/.test(u||''))mo.append(el('a',{href:u,target:'_blank',rel:'noreferrer',textContent:t}));
 const s=r['Điểm sao'];
 return el('tr',{},el('td',{},b,el('small',{textContent:r['Loại số']})),
  el('td',{},r['Tên cửa hàng']||'',el('small',{textContent:[r['Ngành'],r['Địa chỉ']].filter(Boolean).join(', ')})),
  el('td',{className:'sao'},s?String(s).replace('.',',')+' ★':'Chưa có',el('small',{textContent:s?so(r['Lượt đánh giá']||0)+' lượt':''})),mo)}
function ve(s){
 if(s.id!==id){id=s.id;ds=[];$('than').replaceChildren()}
 if(s.tu===ds.length&&s.so.length){ds.push(...s.so);$('than').prepend(...s.so.slice(-HIEN).reverse().map(dong));while($('than').children.length>HIEN)$('than').lastChild.remove()}
 $('bang').hidden=!ds.length;$('trong').hidden=!!ds.length;
 $('moi').textContent=so(s.dem.moi);$('trung').textContent=so(s.dem.trung);$('loc').textContent=so(s.dem.loc);$('khong').textContent=so(s.dem.khong_so);
 const dd=ds.filter(r=>r['Loại số']==='Di động').length;
 $('copy').disabled=!ds.length;$('copydd').disabled=!dd;$('moexcel').disabled=$('mothumuc').disabled=!s.out;
 $('tien').hidden=!s.chay;$('thanh').value=s.tong?s.i/s.tong:0;
 $('dang').textContent=s.q?'Đang quét: '+s.q:'Đang mở trình duyệt';
 $('con').textContent=s.dang_dung?'Đang dừng và lưu file':(s.tong?`Lượt ${Math.min(Math.floor(s.i)+1,s.tong)}/${s.tong}, `:'')+(s.con!=null?'còn khoảng '+gio(s.con):'đang ước lượng thời gian');
 $('log').textContent=s.log.join('\n');
 chay=s.chay;
 $('chay').textContent=s.dang_dung?'Đang dừng':chay?'Dừng và lưu':'Bắt đầu quét';$('chay').classList.toggle('dung',chay);$('chay').disabled=s.dang_dung;
 document.title=chay?`${s.dem.moi} số, đang quét`:'SDT Đại Lý';
 if(s.xong&&!chay&&baoXong!==s.id){baoXong=s.id;
  bao(s.loi?s.loi+(s.dem.moi?` ${so(s.dem.moi)} số đã tìm được vẫn lưu trong Excel.`:''):s.dem.moi?`Xong, có ${so(s.dem.moi)} số mới. Đã lưu vào ${s.out}`:s.dem.trung?`Xong, không có số mới: ${so(s.dem.trung)} số tìm được đều đã có trong file. Thử từ khoá hoặc khu vực khác.`:'Xong, không có số mới. Thử từ khoá khác hoặc bớt bộ lọc.',!!s.loi)}
}
async function hoi(){try{const s=await goi(`/state?id=${id}&n=${ds.length}`);if(mat>2)bao('');mat=0;ve(s)}catch(e){if(++mat===3){chay=false;bao('Mất kết nối với tool. Hãy đóng cửa sổ này và mở lại app.',true)}}setTimeout(hoi,1000)}
$('form').onsubmit=async e=>{e.preventDefault();try{if(chay){$('chay').disabled=true;await goi('/stop',{})}else{bao('');await goi('/start',layForm())}}catch(x){bao(x.message,true)}};
document.querySelectorAll('[data-chon]').forEach(b=>b.onclick=async()=>{const l=b.dataset.chon;b.disabled=true;
 try{const r=await goi('/pick',{loai:l,cu:$('out').value});if(r.file){if(l==='treo')$('da_treo').value=r.file;else{$('out').value=r.file;tuDatTen=true}}}catch(x){bao(x.message,true)}b.disabled=false});
$('out').oninput=()=>tuDatTen=$('out').value.trim()!=='';
const copy=async(b,l)=>{await navigator.clipboard.writeText(l.map(r=>r['SĐT']).join('\n'));const t=b.textContent;b.textContent=`Đã copy ${so(l.length)} số`;setTimeout(()=>b.textContent=t,1500)};
$('copy').onclick=e=>copy(e.currentTarget,ds);
$('copydd').onclick=e=>copy(e.currentTarget,ds.filter(r=>r['Loại số']==='Di động'));
$('moexcel').onclick=()=>goi('/open',{loai:'file'}).catch(x=>bao(x.message,true));
$('mothumuc').onclick=()=>goi('/open',{loai:'thumuc'}).catch(x=>bao(x.message,true));
$('loc-tinh').oninput=()=>{const q=khongDau($('loc-tinh').value.trim());document.querySelectorAll('#tinh .nhom').forEach(n=>{let c=0;n.querySelectorAll('label').forEach(l=>{l.hidden=!khongDau(l.textContent).includes(q);c+=!l.hidden});n.hidden=!c})};
$('loc-tinh').onkeydown=e=>{if(e.key==='Enter')e.preventDefault()};
addEventListener('beforeunload',e=>{if(chay)e.preventDefault()});
addEventListener('pagehide',()=>navigator.sendBeacon('/bye?k='+encodeURIComponent(K),'{}'));
function chonTinh(l){document.querySelectorAll('#tinh input').forEach(x=>x.checked=l.includes(x.value))}
(async()=>{
 const d=await goi('/init');nganh=d.nganh;vung=d.vung;thuMuc=d.thu_muc;
 for(const n in nganh)$('nganh').append(el('button',{type:'button',className:'chip',textContent:n,onclick(){$('tim').value=nganh[n].join(', ');capNhat()}}));
 for(const[v,t]of[...Object.keys(vung).map(x=>[x,x]),['*','Cả nước'],['','Bỏ chọn']]){const b=el('button',{type:'button',className:'chip',textContent:t,onclick(){chonTinh(v==='*'?Object.values(vung).flat():vung[v]||[]);capNhat()}});b.dataset.v=v;$('vung').append(b)}
 for(const v in vung)$('tinh').append(el('div',{className:'nhom'},el('div',{className:'vung',textContent:v}),el('div',{className:'luoi'},...[...vung[v]].sort((a,b)=>a.localeCompare(b,'vi')).map(t=>el('label',{},el('input',{type:'checkbox',value:t}),t)))));
 const c=d.cai_dat;
 if(c&&c.kieu){for(const k of['tim','vi_tri','ban_kinh','huyen','sao_min','da_treo'])if(c[k]!=null)$(k).value=c[k];for(const k of['chi_di_dong','chua_web','hien'])$(k).checked=!!c[k];
  chonTinh(c.tinh||[]);document.querySelector(`[name=kieu][value=${c.kieu}]`).checked=true;if(c.tuDatTen){tuDatTen=true;$('out').value=c.out}}
 else{$('tim').value=nganh['Vật tư nông nghiệp'].join(', ');chonTinh(vung['Miền Nam'])}
 $('form').addEventListener('input',capNhat);capNhat();hoi();
})().catch(e=>bao(e.message,true));
</script>
</body>
</html>
"""


if __name__ == "__main__":
    App().mainloop()
