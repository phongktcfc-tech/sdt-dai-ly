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
NHO = os.path.join(DATA, "tien_do.json")
TRANG_LOI = "https://github.com/phongktcfc-tech/sdt-dai-ly/issues"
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
                    return self._gui({"nganh": core.NGANH, "vung": core.VUNG, "moi": core.TINH_MOI, "ban": core.PHIEN_BAN, "cai_dat": app.doc_cai_dat(),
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
                         "/open": app.mo, "/bye": app.bye, "/nho": app.nho_cai_dat, "/uoc": app.uoc,
                         "/link": app.mo_link, "/chia": app.chia, "/gop": app.gop}[self.duong]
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
                "dem": {"moi": 0, "trung": 0, "khong_so": 0, "loc": 0}, "out": "", "loi": "", "xong": False, "bo_qua": 0,
                "t0": time.time(), "t1": None}

    def trang_thai(self, q):
        self.nhip_cuoi = 0
        self.tam_biet = False
        with self.khoa:
            s = self.st
            tu = int(q.get("n", 0)) if q.get("id") == s["id"] else 0
            qua = (s["t1"] or time.time()) - s["t0"]
            con = qua / s["i"] * (s["tong"] - s["i"]) if s["chay"] and s["i"] >= 1 else None
            return {**{k: s[k] for k in ("id", "chay", "i", "tong", "q", "dem", "out", "loi", "xong", "bo_qua")},
                    "so": s["so"][tu:tu + 500], "tu": tu, "log": s["log"][-60:], "qua": qua, "con": con,
                    "dang_dung": s["chay"] and self.dung.is_set()}

    def _bao(self, loai, d):
        with self.khoa:
            if loai == "log":
                self.st["log"].append(d)
            elif loai == "tien_do":
                self.st.update(d)
            elif loai == "bo_qua":
                self.st["bo_qua"] = d
            elif loai == "dem":
                self.st["dem"] = d
            elif loai == "so":
                self.st["so"].append({k: d.get(k) for k in ("SĐT", "Tên cửa hàng", "Địa chỉ", "Ngành", "Loại số",
                                                            "Điểm sao", "Lượt đánh giá", "Google Maps", "Zalo", "Tỉnh/TP")})

    # ---------- lệnh từ trang
    def _cfg(self, d):
        """Đổi dữ liệu form thành cấu hình quét, thiếu gì thì báo."""
        tu_khoa = core.tach(d.get("tim"))
        if not tu_khoa:
            raise ValueError("Hãy nhập từ khoá hoặc chọn một ngành.")
        cfg = {"tu_khoa": tu_khoa, "hien": bool(d.get("hien")), "chi_di_dong": bool(d.get("chi_di_dong")),
               "chua_web": bool(d.get("chua_web")), "sao_min": float(d.get("sao_min") or 0),
               "quet_lai": bool(d.get("quet_lai")), "nho": NHO}
        if d.get("kieu") == "vitri":
            if not (d.get("vi_tri") or "").strip():
                raise ValueError("Hãy nhập vị trí trung tâm.")
            cfg.update(vi_tri=d["vi_tri"].strip(), ban_kinh=max(1.0, min(50.0, float(d.get("ban_kinh") or 5))))
        elif d.get("kieu") == "huyen":
            cfg["noi"] = list(dict.fromkeys(x.strip() for x in (d.get("huyen") or "").splitlines() if x.strip()))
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
        cfg["out"] = self._duong_dan(d.get("out"))
        return cfg

    @staticmethod
    def _duong_dan(out):
        out = (out or "").strip()
        if not os.path.isabs(out) or not re.sub(r"\.xlsx$", "", os.path.basename(out), flags=re.I).strip():
            raise ValueError("Hãy chọn nơi lưu file Excel.")
        return out if out.lower().endswith(".xlsx") else out + ".xlsx"

    def uoc(self, d):
        """Còn bao nhiêu lượt chưa quét (theo tỉnh/huyện; theo vị trí thì phải mở Maps mới biết)."""
        try:
            cfg = self._cfg(d)
        except ValueError:
            return {}
        if "noi" not in cfg:
            return {}
        nho = core.NhoLuot(NHO, cfg["out"], cfg)
        tat = [nho.ten(n, None, None, k) for n in cfg["noi"] for k in cfg["tu_khoa"]]
        return {"tong": len(tat), "xong": sum(t in nho.xong for t in tat)}

    def bat_dau(self, d):
        cfg = self._cfg(d)
        with self.khoa:
            if self.thread and self.thread.is_alive():
                raise ValueError("Tool đang chạy rồi.")
            self.dung.clear()
            self.st = self._moi()
            self.st.update(chay=True, out=cfg["out"])
            self.thread = threading.Thread(target=self._chay, args=(cfg,), daemon=True)
            self.thread.start()
        d.pop("quet_lai", None)
        self.nho_cai_dat(d)

    def nho_cai_dat(self, d):
        try:
            os.makedirs(DATA, exist_ok=True)
            moi = {**(self.doc_cai_dat() or {}), **d}
            with open(CAI_DAT, "w", encoding="utf-8") as f:
                json.dump(moi, f, ensure_ascii=False)
        except OSError:
            pass

    def _ranh(self):
        if self.thread and self.thread.is_alive():
            raise ValueError("Tool đang quét. Đợi xong hoặc bấm Dừng rồi hãy làm việc này.")

    def chia(self, d):
        self._ranh()
        kq = core.chia_sale(self._duong_dan(d.get("file")), (d.get("ten") or "").splitlines(), bool(d.get("chua_goi")))
        os.startfile(kq["thu_muc"])
        return kq

    def gop(self, d):
        self._ranh()
        return core.gop_file(d.get("files") or [], self._duong_dan(d.get("out")))

    def mo_link(self, d):
        """Mở bằng trình duyệt chính của người dùng (đã đăng nhập sẵn), chỉ cho phép vài địa chỉ."""
        u = d.get("url") or ""
        if not (re.fullmatch(r"https://zalo\.me/0\d{9}", u) or u.startswith("https://www.google.com/maps/") or u == TRANG_LOI):
            raise ValueError("Liên kết không hợp lệ.")
        webbrowser.open(u)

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
            if d.get("loai") in ("excel", "nhieu"):
                ham = filedialog.askopenfilenames if d["loai"] == "nhieu" else filedialog.askopenfilename
                return ham(parent=self.root, title="Chọn file Excel của tool", filetypes=[("Excel", "*.xlsx")])
            cu = d.get("cu") or ""
            return filedialog.asksaveasfilename(parent=self.root, title="Lưu kết quả vào", confirmoverwrite=False,
                                                defaultextension=".xlsx", filetypes=[("Excel", "*.xlsx")],
                                                initialdir=os.path.dirname(cu) or None, initialfile=os.path.basename(cu))
        hop, xong = [], threading.Event()
        self.viec_ui.put((hoi, hop, xong))
        xong.wait()
        kq = hop[0] if hop else ""
        if d.get("loai") == "nhieu":
            return {"files": [os.path.normpath(x) for x in kq or ()]}
        return {"file": os.path.normpath(kq) if kq else ""}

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
td:last-child{white-space:nowrap}
.sdt{font-size:18px;font-weight:650;font-variant-numeric:tabular-nums;white-space:nowrap;background:none;border:0;padding:0;cursor:pointer;letter-spacing:.01em}
.sdt:hover{color:var(--chinh-dam);text-decoration:underline;text-underline-offset:3px}
td small{display:block;color:var(--mo);font-size:13px}
td a{color:var(--chinh-dam);margin-right:10px;white-space:nowrap}
.sao{white-space:nowrap;font-variant-numeric:tabular-nums}
.trong{max-width:440px;margin:12vh auto 0;padding:0 24px;text-align:center;color:var(--mo)}
.trong b{display:block;color:var(--chu);font-size:19px;margin-bottom:6px}
dialog{width:min(560px,calc(100vw - 32px));max-height:88vh;border:1px solid var(--vien);border-radius:14px;padding:22px 24px;background:var(--the);color:var(--chu)}
dialog::backdrop{background:#0008}
dialog h2{font-size:18px;margin:0 0 6px;font-weight:650}
dialog section+section{border-top:1px solid var(--vien);margin-top:22px;padding-top:20px}
dialog p{margin:0 0 8px}
.xem{background:var(--nhat);border-radius:8px;padding:10px 13px;white-space:pre-wrap;margin-top:6px;overflow-wrap:anywhere}
.cuoi{display:flex;gap:8px;margin-top:16px;align-items:center;flex-wrap:wrap}
.nut.chinh{background:var(--chinh);border-color:var(--chinh);color:var(--tren-chinh);font-weight:600}
.nut.chinh:hover:not(:disabled){background:var(--chinh-dam)}
.lien{background:none;border:0;padding:0;margin-right:10px;color:var(--chinh-dam);cursor:pointer;text-decoration:underline;text-underline-offset:3px;white-space:nowrap}
.gat{display:flex;align-items:center;gap:7px;margin-left:auto;cursor:pointer;white-space:nowrap}
.tb2{padding:9px 13px;border-radius:8px;background:var(--nhat);margin-top:12px;overflow-wrap:anywhere}.tb2.loi{background:var(--do-nen);color:var(--do)}
.nen{display:flex;justify-content:space-between;gap:16px;align-items:baseline}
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
    <div class="hang" style="margin-bottom:10px"><label class="hang" style="cursor:pointer"><input type="checkbox" id="ten_moi"> Dùng tên 34 tỉnh mới sau sáp nhập</label></div>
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
   <label class="tich"><input type="checkbox" id="quet_lai"><span>Quét lại từ đầu để tìm cửa hàng mới<small>Bình thường tool bỏ qua những lượt đã quét xong</small></span></label>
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
  <button class="nut" id="soan">Soạn tin Zalo</button>
  <button class="nut" id="congcu">Chia, gộp file</button>
  <label class="gat"><input type="checkbox" id="che"> Che 3 số cuối</label>
 </div>
 <div class="bang" tabindex="0" aria-label="Danh sách số">
  <div class="trong" id="trong"><b>Chưa có số nào</b>Chọn ngành và khu vực ở bên trái rồi bấm Bắt đầu quét. Số tìm được sẽ hiện ngay tại đây.</div>
  <table id="bang" hidden><thead><tr><th>SĐT</th><th>Cửa hàng</th><th>Đánh giá</th><th>Mở</th></tr></thead><tbody id="than"></tbody></table>
 </div>
 <details><summary>Nhật ký chạy</summary><pre id="log"></pre></details>
 <div class="nen"><p class="goi-y">Số lấy từ thông tin công khai trên Google Maps. Khi gọi hoặc nhắn quảng cáo, hãy tuân thủ quy định chống tin nhắn, cuộc gọi rác và bảo vệ dữ liệu cá nhân.</p><p class="goi-y" style="white-space:nowrap"><span id="ban"></span> <button type="button" class="lien" id="baoloi" style="margin:0">Báo lỗi</button></p></div>
</main>
</div>
<dialog id="d-tin" aria-labelledby="t-tin">
 <h2 id="t-tin">Tin nhắn Zalo mẫu</h2>
 <p class="goi-y">Bấm Zalo ở một cửa hàng: tin được copy sẵn và Zalo mở ra, bạn chỉ cần dán và gửi.</p>
 <label class="nhan" for="mau">Nội dung, chèn thêm bằng nút bên dưới</label>
 <textarea id="mau" rows="5"></textarea>
 <div class="chips" id="chen" style="margin-top:8px"></div>
 <div class="nhan">Xem trước</div><div class="xem" id="xemtin"></div>
 <div class="cuoi"><button type="button" class="nut chinh" id="luutin">Lưu mẫu tin</button><button type="button" class="nut" data-dong>Đóng</button></div>
</dialog>
<dialog id="d-cc" aria-labelledby="t-cc">
 <section>
  <h2 id="t-cc">Chia số cho nhân viên</h2>
  <p class="goi-y">Chia đều các số chưa có người phụ trách. Mỗi người một file riêng, tên được ghi vào file chính.</p>
  <label class="nhan" for="c-file">File cần chia</label><div class="hang"><input type="text" id="c-file"><button type="button" class="nut" id="c-chon">Chọn</button></div>
  <label class="nhan" for="c-ten">Tên nhân viên, mỗi dòng một người</label><textarea id="c-ten" rows="3" placeholder="An&#10;Bình"></textarea>
  <label class="tich"><input type="checkbox" id="c-chua" checked><span>Chỉ chia số chưa gọi</span></label>
  <div class="cuoi"><button type="button" class="nut chinh" id="c-lam">Chia số</button></div>
  <div class="tb2" id="c-tb" role="status" hidden></div>
 </section>
 <section>
  <h2>Gộp nhiều file làm một</h2>
  <p class="goi-y">Bỏ số trùng, cập nhật trạng thái và ghi chú từ file của từng nhân viên. File gốc giữ nguyên.</p>
  <label class="nhan" for="g-out">Gộp vào file</label><div class="hang"><input type="text" id="g-out"><button type="button" class="nut" id="g-chon">Chọn</button></div>
  <div class="cuoi"><button type="button" class="nut" id="g-files">Chọn các file cần gộp</button><span id="g-ds" class="goi-y" style="margin:0"></span></div>
  <div class="cuoi"><button type="button" class="nut chinh" id="g-lam" disabled>Gộp file</button></div>
  <div class="tb2" id="g-tb" role="status" hidden></div>
 </section>
 <div class="cuoi" style="justify-content:flex-end"><button type="button" class="nut" data-dong>Đóng</button></div>
</dialog>
<script>
const $=id=>document.getElementById(id), K=new URLSearchParams(location.search).get('k');
const HIEN=300; let ds=[], id='', baoXong='', chay=false, tuDatTen=false, thuMuc='', nganh={}, vung={}, moi={}, mat=0, mau='', logCu='', daXong=0, henUoc=0, files=[];
const MAU='Chào {tên cửa hàng}, em bên ... Bên em đang có ... Anh/chị cho em xin vài phút trao đổi nhé ạ.';
const goi=async(p,d)=>{const r=await fetch(p+(p.includes('?')?'&':'?')+'k='+encodeURIComponent(K),d?{method:'POST',body:JSON.stringify(d)}:{});const j=await r.json();if(!r.ok)throw Error(j.loi||'Có lỗi xảy ra');return j};
const el=(t,o={},...c)=>{const e=Object.assign(document.createElement(t),o);e.append(...c);return e};
const so=n=>n.toLocaleString('vi-VN');
const tach=s=>[...new Set(s.split(/[;,\n]/).map(x=>x.trim()).filter(Boolean))];
const kieu=()=>document.querySelector('[name=kieu]:checked').value;
const tinhChon=()=>[...document.querySelectorAll('#tinh input')].filter(x=>x.checked||x.indeterminate).flatMap(x=>x.checked?x.gom:x.gom.filter(t=>x.phan.includes(t)));
const khongDau=s=>s.normalize('NFD').replace(/[\u0300-\u036f]/g,'').replace(/đ/g,'d').replace(/Đ/g,'D').toLowerCase();
function bao(t,loi){$('tb').hidden=!t;$('tb').textContent=t||'';$('tb').classList.toggle('loi',!!loi)}
function gio(s){s=Math.round(s);if(s<60)return 'dưới 1 phút';const m=Math.round(s/60);return m<60?m+' phút':Math.floor(m/60)+' giờ '+(m%60?m%60+' phút':'')}

function veNganh(){const cur=tach($('tim').value).join();let ten='';
 for(const b of $('nganh').children){const on=nganh[b.textContent].join()===cur;b.setAttribute('aria-pressed',on);if(on)ten=b.textContent}
 return ten}
function capNhat(){
 const ten=veNganh(), tk=tach($('tim').value), k=kieu(), t=tinhChon();
 tinhDangChon=t;
 document.querySelectorAll('[data-kieu]').forEach(x=>x.hidden=x.dataset.kieu!==k);
 for(const b of $('vung').children){const v=b.dataset.v==='*'?Object.values(vung).flat():vung[b.dataset.v]||[];
  b.setAttribute('aria-pressed',v.length>0&&v.length===t.length&&v.every(x=>t.includes(x)))}
 $('bk-chu').textContent=$('ban_kinh').value+' km';
 if(!tuDatTen){const n=(ten||tk[0]||'ket qua').replace(/[\\/:*?"<>|]/g,' ').trim().slice(0,60);$('out').value=thuMuc+'\\SDT - '+n+'.xlsx'}
 const h=$('huyen').value.split('\n').filter(x=>x.trim()).length;
 const noi=k==='tinh'?t.length+' tỉnh'+($('ten_moi').checked?' cũ':''):k==='huyen'?h+' nơi':'';
 const n=tk.length*(k==='tinh'?t.length:h);
 $('uoc').textContent=!tk.length?'Chưa có từ khoá.':k==='vitri'?`${tk.length} từ khoá, bán kính ${$('ban_kinh').value} km. Bán kính càng lớn quét càng lâu.`:
  !n?(k==='tinh'?'Chưa chọn tỉnh nào.':'Chưa nhập huyện nào.'):`${noi} × ${tk.length} từ khoá = ${so(n)} lượt quét.`+(daXong&&!$('quet_lai').checked?(daXong>=n?' Đã quét xong hết, tích "Quét lại từ đầu" để tìm cửa hàng mới.':` Đã xong ${so(daXong)}, còn ${so(n-daXong)}.`):n>60?' Khá lâu, nên thử 1 tỉnh trước.':'');
}
function doi(){capNhat();clearTimeout(henUoc);henUoc=setTimeout(async()=>{try{daXong=(await goi('/uoc',layForm())).xong||0;capNhat()}catch{}},250)}
function layForm(){return{tim:$('tim').value,kieu:kieu(),tinh:tinhChon(),vi_tri:$('vi_tri').value,ban_kinh:+$('ban_kinh').value,huyen:$('huyen').value,
 chi_di_dong:$('chi_di_dong').checked,chua_web:$('chua_web').checked,sao_min:+$('sao_min').value,da_treo:$('da_treo').value,out:$('out').value,hien:$('hien').checked,quet_lai:$('quet_lai').checked,ten_moi:$('ten_moi').checked,tuDatTen}}
const che=s=>$('che').checked?s.slice(0,-3)+'•••':s;
const dien=(m,r)=>m.replaceAll('{tên cửa hàng}',r['Tên cửa hàng']||'').replaceAll('{địa chỉ}',(r['Địa chỉ']||'').replace(/, Việt Nam$/,'')).replaceAll('{tỉnh}',r['Tỉnh/TP']||'').replaceAll('{ngành}',(r['Ngành']||'').toLowerCase());
function dong(r){
 const b=el('button',{className:'sdt',type:'button',textContent:che(r['SĐT']),title:'Bấm để copy'});
 b.onclick=async()=>{await navigator.clipboard.writeText(r['SĐT']);b.textContent='Đã copy';setTimeout(()=>b.textContent=che(r['SĐT']),900)};
 const mo=el('td');
 if(r['Zalo']){const z=el('button',{className:'lien',type:'button',textContent:'Zalo',title:'Copy tin mẫu và mở Zalo'});
  z.onclick=async()=>{try{if(mau){await navigator.clipboard.writeText(dien(mau,r));z.textContent='Đã copy tin';setTimeout(()=>z.textContent='Zalo',1800)}await goi('/link',{url:r['Zalo']})}catch(x){bao(x.message,true)}};mo.append(z)}
 if(r['Google Maps'])mo.append(el('button',{className:'lien',type:'button',textContent:'Maps',onclick(){goi('/link',{url:r['Google Maps']}).catch(x=>bao(x.message,true))}}));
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
 logCu=s.log.join('\n');$('log').textContent=logCu;
 chay=s.chay;
 $('chay').textContent=s.dang_dung?'Đang dừng':chay?'Dừng và lưu':'Bắt đầu quét';$('chay').classList.toggle('dung',chay);$('chay').disabled=s.dang_dung;
 document.title=chay?`${s.dem.moi} số, đang quét`:'SDT Đại Lý';
 if(s.xong&&!chay&&baoXong!==s.id){baoXong=s.id;
  $('quet_lai').checked=false;doi();
  const m=s.dem.moi;
  bao(s.loi?s.loi+(m?` ${so(m)} số đã tìm được vẫn lưu trong Excel.`:''):
   m?`Xong, có ${so(m)} số mới chưa có trong file. Đã lưu vào ${s.out}`:
   s.bo_qua&&!s.tong?'Các lượt này đã quét xong từ trước. Tích "Quét lại từ đầu" nếu muốn tìm cửa hàng mới mở.':
   s.dem.trung?`Xong, không có số mới: ${so(s.dem.trung)} số tìm được đều đã có trong file. Thử từ khoá hoặc khu vực khác.`:'Xong, không có số mới. Thử từ khoá khác hoặc bớt bộ lọc.',!!s.loi)}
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
function chonTinh(l){document.querySelectorAll('#tinh input').forEach(x=>{x.phan=x.gom.filter(t=>l.includes(t));x.checked=x.phan.length===x.gom.length;x.indeterminate=!x.checked&&x.phan.length>0})}
function veTinh(chon){const m=$('ten_moi').checked;$('tinh').replaceChildren();
 for(const v in vung){const ds=m?Object.keys(moi).filter(t=>vung[v].includes(moi[t][0])):vung[v];
  $('tinh').append(el('div',{className:'nhom'},el('div',{className:'vung',textContent:v}),el('div',{className:'luoi'},...[...ds].sort((a,b)=>a.localeCompare(b,'vi')).map(t=>{
   const i=el('input',{type:'checkbox',value:t});i.gom=m?moi[t]:[t];i.phan=[];i.onchange=()=>i.phan=i.checked?i.gom:[];
   return el('label',{title:i.gom.length>1?'Gồm: '+i.gom.join(', '):''},i,t)}))))}
 chonTinh(chon);$('loc-tinh').value=''}
$('ten_moi').onchange=()=>{const c=tinhDangChon;veTinh(c)};
let tinhDangChon=[];
document.querySelectorAll('[data-dong]').forEach(b=>b.onclick=()=>b.closest('dialog').close());
function bao2(o,t,loi){o.hidden=!t;o.textContent=t;o.classList.toggle('loi',!!loi)}
// soạn tin
const MAUXEM={'Tên cửa hàng':'Cửa hàng Minh Phát','Địa chỉ':'12 Nguyễn Trãi, Cần Thơ, Việt Nam','Tỉnh/TP':'Cần Thơ','Ngành':'Cửa hàng'};
const xemTin=()=>$('xemtin').textContent=dien($('mau').value,ds.at(-1)||MAUXEM)||'(chưa có nội dung)';
$('soan').onclick=()=>{$('mau').value=mau||MAU;xemTin();$('d-tin').showModal()};
$('mau').oninput=xemTin;
for(const t of['{tên cửa hàng}','{địa chỉ}','{tỉnh}','{ngành}'])$('chen').append(el('button',{type:'button',className:'chip',textContent:t.slice(1,-1),onclick(){const m=$('mau');m.setRangeText(t,m.selectionStart,m.selectionEnd,'end');m.focus();xemTin()}}));
$('luutin').onclick=()=>{mau=$('mau').value.trim();goi('/nho',{mau});$('d-tin').close()};
// chia, gộp
$('congcu').onclick=()=>{for(const i of['c-file','g-out'])$(i).value=$('out').value;bao2($('c-tb'),'');bao2($('g-tb'),'');$('d-cc').showModal()};
$('c-chon').onclick=async()=>{const r=await goi('/pick',{loai:'excel'});if(r.file)$('c-file').value=r.file};
$('g-chon').onclick=async()=>{const r=await goi('/pick',{loai:'out',cu:$('g-out').value});if(r.file)$('g-out').value=r.file};
$('g-files').onclick=async()=>{const r=await goi('/pick',{loai:'nhieu'});if(r.files.length){files=r.files;$('g-ds').textContent=files.map(f=>f.split('\\').pop()).join(', ');$('g-lam').disabled=false}};
async function lam(b,tb,f){b.disabled=true;try{bao2(tb,await f())}catch(x){bao2(tb,x.message,true)}b.disabled=false}
$('c-lam').onclick=e=>lam(e.currentTarget,$('c-tb'),async()=>{const k=await goi('/chia',{file:$('c-file').value,ten:$('c-ten').value,chua_goi:$('c-chua').checked});goi('/nho',{ten_sale:$('c-ten').value});return 'Đã chia: '+Object.entries(k.chia).map(([t,n])=>`${t} ${so(n)} số`).join(', ')+'. Lưu trong '+k.thu_muc});
$('g-lam').onclick=e=>lam(e.currentTarget,$('g-tb'),async()=>{const k=await goi('/gop',{files,out:$('g-out').value});return `Đã đọc ${so(k.doc)} dòng, thêm ${so(k.them)} số mới. File gộp có ${so(k.tong)} số: ${k.out}`});
$('che').onchange=()=>{$('than').replaceChildren(...ds.slice(-HIEN).reverse().map(dong));goi('/nho',{che:$('che').checked})};
$('baoloi').onclick=async()=>{await navigator.clipboard.writeText(`SDT Đại Lý ${$('ban').textContent}\n${$('tb').textContent}\n${logCu}`);bao('Đã copy nội dung lỗi. Dán vào trang vừa mở (cần tài khoản GitHub), hoặc gửi cho người đưa app cho bạn.');goi('/link',{url:'https://github.com/phongktcfc-tech/sdt-dai-ly/issues'})};
(async()=>{
 const d=await goi('/init');nganh=d.nganh;vung=d.vung;moi=d.moi;thuMuc=d.thu_muc;$('ban').textContent='Phiên bản '+d.ban+'.';
 for(const n in nganh)$('nganh').append(el('button',{type:'button',className:'chip',textContent:n,onclick(){$('tim').value=nganh[n].join(', ');doi()}}));
 for(const[v,t]of[...Object.keys(vung).map(x=>[x,x]),['*','Cả nước'],['','Bỏ chọn']]){const b=el('button',{type:'button',className:'chip',textContent:t,onclick(){chonTinh(v==='*'?Object.values(vung).flat():vung[v]||[]);doi()}});b.dataset.v=v;$('vung').append(b)}
 const c=d.cai_dat;
 if(c){mau=c.mau||'';$('che').checked=!!c.che;$('c-ten').value=c.ten_sale||'';$('ten_moi').checked=!!c.ten_moi}
 if(c&&c.kieu){for(const k of['tim','vi_tri','ban_kinh','huyen','sao_min','da_treo'])if(c[k]!=null)$(k).value=c[k];for(const k of['chi_di_dong','chua_web','hien'])$(k).checked=!!c[k];
  veTinh(c.tinh||[]);document.querySelector(`[name=kieu][value=${c.kieu}]`).checked=true;if(c.tuDatTen){tuDatTen=true;$('out').value=c.out}}
 else{$('tim').value=nganh['Vật tư nông nghiệp'].join(', ');veTinh(['TP. Hồ Chí Minh'])}
 $('form').addEventListener('input',e=>{if(e.target.id!=='loc-tinh')doi()});doi();hoi();
})().catch(e=>bao(e.message,true));
</script>
</body>
</html>
"""


if __name__ == "__main__":
    App().mainloop()
