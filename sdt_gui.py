"""Giao diện đơn giản cho tool lấy SĐT đại lý vật tư nông nghiệp (bấm đúp là chạy)."""
import ctypes
import os
import queue
import sys
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext, ttk

import lay_sdt_free as core


class QueueWriter:
    def __init__(self, q):
        self.q = q

    def write(self, s):
        if s:
            self.q.put(s)

    def flush(self):
        pass


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Lấy SĐT đại lý vật tư nông nghiệp")
        self.geometry("780x780")
        self.q = queue.Queue()
        self.thread = None
        pad = {"padx": 8, "pady": 4}

        k = ttk.LabelFrame(self, text="1. Tìm gì?")
        k.pack(fill="x", **pad)
        ttk.Label(k, text="Từ khoá (gõ gì cũng được, nhiều từ khoá cách nhau dấu phẩy). Để trống = dùng sẵn các từ khoá vật tư nông nghiệp:").pack(anchor="w", **pad)
        self.tim = ttk.Entry(k); self.tim.pack(fill="x", **pad)

        f = ttk.LabelFrame(self, text="2. Quét ở đâu?")
        f.pack(fill="x", **pad)
        self.mode = tk.StringVar(value="tinh")
        r0 = ttk.Frame(f); r0.grid(row=0, column=0, columnspan=3, sticky="w")
        ttk.Radiobutton(r0, text="Theo tỉnh:", variable=self.mode, value="tinh").pack(side="left", **pad)
        ttk.Button(r0, text="Chọn tất cả tỉnh", command=lambda: self.chon(core.TINH)).pack(side="left", padx=2)
        ttk.Button(r0, text="Chỉ miền Nam (TP.HCM → Cà Mau)", command=lambda: self.chon(core.MIEN_NAM)).pack(side="left", padx=2)
        ttk.Button(r0, text="Bỏ chọn", command=lambda: self.chon([])).pack(side="left", padx=2)
        r1 = ttk.Frame(f); r1.grid(row=1, column=0, columnspan=3, sticky="w", **pad)
        self.lb = tk.Listbox(r1, selectmode="multiple", height=6, width=40, exportselection=False)
        sb = ttk.Scrollbar(r1, command=self.lb.yview); self.lb.configure(yscrollcommand=sb.set)
        self.lb.pack(side="left"); sb.pack(side="left", fill="y")
        for t in core.TINH:
            self.lb.insert("end", t)
        ttk.Label(r1, text="  ← tích chọn các tỉnh muốn quét\n     (bấm từng tỉnh để chọn/bỏ)").pack(side="left")
        self.chon(core.MIEN_NAM)
        ttk.Radiobutton(f, text="Quanh vị trí (toạ độ/địa chỉ/link Maps):", variable=self.mode, value="bk").grid(row=2, column=0, sticky="w", **pad)
        self.vitri = ttk.Entry(f, width=30); self.vitri.insert(0, "Phong Điền, Cần Thơ")
        self.vitri.grid(row=2, column=1, sticky="w", **pad)
        sub = ttk.Frame(f); sub.grid(row=2, column=2, sticky="w")
        ttk.Label(sub, text="bán kính").pack(side="left")
        self.bk = ttk.Spinbox(sub, from_=1, to=100, width=5); self.bk.set(10); self.bk.pack(side="left", padx=4)
        ttk.Label(sub, text="km").pack(side="left")
        ttk.Radiobutton(f, text="Theo huyện (mỗi dòng 1 huyện, ví dụ: Huyện Cờ Đỏ, Cần Thơ):", variable=self.mode, value="huyen").grid(row=3, column=0, columnspan=3, sticky="w", **pad)
        self.huyen = tk.Text(f, height=3, width=70)
        self.huyen.grid(row=4, column=0, columnspan=3, sticky="w", **pad)

        g = ttk.LabelFrame(self, text="3. File")
        g.pack(fill="x", **pad)
        ttk.Label(g, text="Danh sách số ĐÃ TREO (Excel/CSV/TXT, bỏ trống nếu chưa có):").grid(row=0, column=0, columnspan=2, sticky="w", **pad)
        self.excl = ttk.Entry(g, width=70); self.excl.grid(row=1, column=0, sticky="w", **pad)
        ttk.Button(g, text="Chọn...", command=self.pick_excl).grid(row=1, column=1, **pad)
        ttk.Label(g, text="Lưu kết quả vào:").grid(row=2, column=0, sticky="w", **pad)
        self.out = ttk.Entry(g, width=70)
        self.out.insert(0, os.path.join(os.path.expanduser("~"), "Documents", "ket_qua_sdt.xlsx"))
        self.out.grid(row=3, column=0, sticky="w", **pad)
        ttk.Button(g, text="Chọn...", command=self.pick_out).grid(row=3, column=1, **pad)

        b = ttk.Frame(self); b.pack(fill="x", **pad)
        self.btn = ttk.Button(b, text="▶ Bắt đầu", command=self.start); self.btn.pack(side="left")
        self.stopb = ttk.Button(b, text="■ Dừng", command=self.stop, state="disabled"); self.stopb.pack(side="left", padx=8)
        self.show = tk.BooleanVar(value=False)
        ttk.Checkbutton(b, text="Hiện trình duyệt khi chạy", variable=self.show).pack(side="left", padx=8)
        ttk.Button(b, text="Mở thư mục kết quả", command=self.open_dir).pack(side="right")

        self.log = scrolledtext.ScrolledText(self, height=14, state="disabled")
        self.log.pack(fill="both", expand=True, **pad)
        self.after(200, self.pump)

    def chon(self, names):
        self.mode.set("tinh")
        self.lb.selection_clear(0, "end")
        for i, t in enumerate(core.TINH):
            if t in names:
                self.lb.selection_set(i)

    def pick_excl(self):
        p = filedialog.askopenfilename(filetypes=[("Danh sách số", "*.xlsx *.csv *.txt"), ("Tất cả", "*.*")])
        if p:
            self.excl.delete(0, "end"); self.excl.insert(0, p)

    def pick_out(self):
        p = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel", "*.xlsx")])
        if p:
            self.out.delete(0, "end"); self.out.insert(0, p)

    def open_dir(self):
        d = os.path.dirname(self.out.get())
        if os.path.isdir(d):
            os.startfile(d)

    def write(self, s):
        self.log.configure(state="normal"); self.log.insert("end", s)
        self.log.see("end"); self.log.configure(state="disabled")

    def pump(self):
        try:
            while True:
                self.write(self.q.get_nowait())
        except queue.Empty:
            pass
        if self.thread and not self.thread.is_alive():
            self.thread = None
            self.btn.configure(state="normal"); self.stopb.configure(state="disabled")
        self.after(200, self.pump)

    def start(self):
        m = self.mode.get()
        args = ["--out", self.out.get().strip()]
        if self.excl.get().strip():
            args += ["--loai-tru", self.excl.get().strip()]
        if self.tim.get().strip():
            args += ["--tim", self.tim.get().strip()]
        if m == "tinh":
            ds = [core.TINH[i] for i in self.lb.curselection()]
            if not ds:
                return messagebox.showwarning("Thiếu", "Hãy chọn ít nhất một tỉnh.")
            args += ["--tinh", ",".join(ds)]
        elif m == "bk":
            args += ["--vi-tri", self.vitri.get().strip(), "--ban-kinh", str(self.bk.get())]
        else:
            txt = self.huyen.get("1.0", "end").strip()
            if not txt:
                return messagebox.showwarning("Thiếu", "Hãy nhập ít nhất một huyện.")
            tmp = os.path.join(os.path.dirname(self.out.get()) or ".", "dia_diem_tam.txt")
            open(tmp, "w", encoding="utf-8").write(txt)
            args += ["--dia-diem", tmp]
        if self.show.get():
            args += ["--hien"]
        os.makedirs(os.path.dirname(self.out.get()) or ".", exist_ok=True)

        def run():
            sys.stdout = sys.stderr = QueueWriter(self.q)
            sys.argv = ["sdt"] + args
            try:
                core.main()
            except KeyboardInterrupt:
                print("Đã dừng.")
            except SystemExit as e:
                if e.code:
                    print(e.code)
            except Exception as e:
                print(f"[!] Lỗi: {e}")

        self.log.configure(state="normal"); self.log.delete("1.0", "end"); self.log.configure(state="disabled")
        self.thread = threading.Thread(target=run, daemon=True)
        self.thread.start()
        self.btn.configure(state="disabled"); self.stopb.configure(state="normal")

    def stop(self):
        if self.thread:
            ctypes.pythonapi.PyThreadState_SetAsyncExc(ctypes.c_ulong(self.thread.ident), ctypes.py_object(KeyboardInterrupt))


if __name__ == "__main__":
    App().mainloop()
