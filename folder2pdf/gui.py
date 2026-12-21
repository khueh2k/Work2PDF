"""Giao diện đồ hoạ (tkinter - có sẵn trong Python trên Windows/macOS)."""
from __future__ import annotations

import os
import queue
import subprocess
import sys
import threading
from pathlib import Path

from .core import Converter, Options, find_drawio, find_soffice, msoffice_available


def run_gui(initial_input: str | None = None, initial_output: str | None = None) -> int:
    try:
        import tkinter as tk
        from tkinter import filedialog, messagebox, ttk
    except ImportError:
        print("Không có tkinter. Hãy dùng dòng lệnh: python -m folder2pdf <thư_mục>", file=sys.stderr)
        return 2

    root = tk.Tk()
    root.title("Folder2PDF - Xuất thư mục sang PDF")
    root.geometry("820x620")
    root.minsize(680, 520)

    v_in = tk.StringVar(value=initial_input or "")
    v_out = tk.StringVar(value=initial_output or "")
    v_rec = tk.BooleanVar(value=True)
    v_office = tk.BooleanVar(value=True)
    v_drawio = tk.BooleanVar(value=True)
    v_img = tk.BooleanVar(value=False)
    v_pdf = tk.BooleanVar(value=False)
    v_skip = tk.BooleanVar(value=True)
    v_crop = tk.BooleanVar(value=False)
    v_merge = tk.BooleanVar(value=False)
    v_open = tk.BooleanVar(value=True)
    v_engine = tk.StringVar(value="auto")
    v_workers = tk.IntVar(value=max(1, min(4, (os.cpu_count() or 2) // 2)))
    v_soffice = tk.StringVar(value=find_soffice() or "")
    v_drawio_p = tk.StringVar(value=find_drawio() or "")
    v_status = tk.StringVar(value="Sẵn sàng")

    msgs: queue.Queue = queue.Queue()
    state = {"conv": None, "thread": None}

    frm = ttk.Frame(root, padding=10)
    frm.pack(fill="both", expand=True)
    frm.columnconfigure(1, weight=1)

    def pick_in():
        d = filedialog.askdirectory(title="Chọn thư mục nguồn")
        if d:
            v_in.set(d)
            if not v_out.get():
                v_out.set(str(Path(d).with_name(Path(d).name + "_pdf")))

    def pick_out():
        d = filedialog.askdirectory(title="Chọn thư mục lưu PDF")
        if d:
            v_out.set(d)

    def pick_exe(var, title):
        f = filedialog.askopenfilename(title=title)
        if f:
            var.set(f)

    r = 0
    ttk.Label(frm, text="Thư mục nguồn:").grid(row=r, column=0, sticky="w")
    ttk.Entry(frm, textvariable=v_in).grid(row=r, column=1, sticky="ew", padx=5)
    ttk.Button(frm, text="Chọn...", command=pick_in).grid(row=r, column=2)
    r += 1
    ttk.Label(frm, text="Thư mục PDF:").grid(row=r, column=0, sticky="w", pady=(4, 0))
    ttk.Entry(frm, textvariable=v_out).grid(row=r, column=1, sticky="ew", padx=5, pady=(4, 0))
    ttk.Button(frm, text="Chọn...", command=pick_out).grid(row=r, column=2, pady=(4, 0))

    r += 1
    box = ttk.LabelFrame(frm, text="Loại file", padding=6)
    box.grid(row=r, column=0, columnspan=3, sticky="ew", pady=8)
    ttk.Checkbutton(box, text="Word / Excel / PowerPoint", variable=v_office).grid(row=0, column=0, sticky="w")
    ttk.Checkbutton(box, text="draw.io", variable=v_drawio).grid(row=0, column=1, sticky="w", padx=10)
    ttk.Checkbutton(box, text="Ảnh (png, jpg...)", variable=v_img).grid(row=0, column=2, sticky="w", padx=10)
    ttk.Checkbutton(box, text="Sao chép PDF có sẵn", variable=v_pdf).grid(row=0, column=3, sticky="w", padx=10)

    r += 1
    box2 = ttk.LabelFrame(frm, text="Tuỳ chọn", padding=6)
    box2.grid(row=r, column=0, columnspan=3, sticky="ew")
    ttk.Checkbutton(box2, text="Quét thư mục con", variable=v_rec).grid(row=0, column=0, sticky="w")
    ttk.Checkbutton(box2, text="Bỏ qua file đã có PDF mới hơn", variable=v_skip).grid(row=0, column=1, sticky="w", padx=10)
    ttk.Checkbutton(box2, text="Gộp thành 1 file PDF", variable=v_merge).grid(row=0, column=2, sticky="w", padx=10)
    ttk.Checkbutton(box2, text="Cắt sát draw.io", variable=v_crop).grid(row=1, column=0, sticky="w")
    ttk.Checkbutton(box2, text="Mở thư mục khi xong", variable=v_open).grid(row=1, column=1, sticky="w", padx=10)
    eng = ttk.Frame(box2)
    eng.grid(row=1, column=2, sticky="w", padx=10)
    ttk.Label(eng, text="Engine Office:").pack(side="left")
    engines = ["auto", "libreoffice"] + (["msoffice"] if msoffice_available() else [])
    ttk.Combobox(eng, textvariable=v_engine, values=engines, width=11, state="readonly").pack(side="left", padx=4)
    ttk.Label(eng, text="Luồng:").pack(side="left", padx=(8, 0))
    ttk.Spinbox(eng, from_=1, to=16, textvariable=v_workers, width=4).pack(side="left", padx=4)

    r += 1
    box3 = ttk.LabelFrame(frm, text="Chương trình (tự dò, có thể chỉ thủ công)", padding=6)
    box3.grid(row=r, column=0, columnspan=3, sticky="ew", pady=8)
    box3.columnconfigure(1, weight=1)
    ttk.Label(box3, text="LibreOffice:").grid(row=0, column=0, sticky="w")
    ttk.Entry(box3, textvariable=v_soffice).grid(row=0, column=1, sticky="ew", padx=5)
    ttk.Button(box3, text="...", width=3, command=lambda: pick_exe(v_soffice, "Chọn soffice")).grid(row=0, column=2)
    ttk.Label(box3, text="draw.io:").grid(row=1, column=0, sticky="w", pady=(4, 0))
    ttk.Entry(box3, textvariable=v_drawio_p).grid(row=1, column=1, sticky="ew", padx=5, pady=(4, 0))
    ttk.Button(box3, text="...", width=3, command=lambda: pick_exe(v_drawio_p, "Chọn draw.io")).grid(row=1, column=2, pady=(4, 0))

    r += 1
    btns = ttk.Frame(frm)
    btns.grid(row=r, column=0, columnspan=3, sticky="ew")
    btn_start = ttk.Button(btns, text="▶  Bắt đầu chuyển đổi")
    btn_start.pack(side="left")
    btn_stop = ttk.Button(btns, text="■  Dừng", state="disabled")
    btn_stop.pack(side="left", padx=6)
    pbar = ttk.Progressbar(btns, mode="determinate")
    pbar.pack(side="left", fill="x", expand=True, padx=6)

    r += 1
    logf = ttk.Frame(frm)
    logf.grid(row=r, column=0, columnspan=3, sticky="nsew", pady=(8, 0))
    frm.rowconfigure(r, weight=1)
    txt = tk.Text(logf, height=12, wrap="none", font=("Consolas", 9))
    sb = ttk.Scrollbar(logf, command=txt.yview)
    txt.configure(yscrollcommand=sb.set)
    txt.pack(side="left", fill="both", expand=True)
    sb.pack(side="right", fill="y")
    txt.tag_configure("err", foreground="#c62828")
    txt.tag_configure("ok", foreground="#2e7d32")
    txt.tag_configure("warn", foreground="#ef6c00")

    r += 1
    ttk.Label(frm, textvariable=v_status).grid(row=r, column=0, columnspan=3, sticky="w", pady=(4, 0))

    def open_folder(p: Path):
        try:
            if sys.platform.startswith("win"):
                os.startfile(p)  # type: ignore[attr-defined]
            elif sys.platform == "darwin":
                subprocess.Popen(["open", str(p)])
            else:
                subprocess.Popen(["xdg-open", str(p)])
        except Exception:
            pass

    def start():
        if not v_in.get() or not Path(v_in.get()).is_dir():
            messagebox.showerror("Lỗi", "Hãy chọn thư mục nguồn hợp lệ.")
            return
        inp = Path(v_in.get())
        out = Path(v_out.get()) if v_out.get() else inp.with_name(inp.name + "_pdf")
        v_out.set(str(out))
        opt = Options(
            input_dir=inp, output_dir=out, recursive=v_rec.get(),
            include_office=v_office.get(), include_drawio=v_drawio.get(),
            include_images=v_img.get(), copy_pdfs=v_pdf.get(), skip_existing=v_skip.get(),
            workers=max(1, int(v_workers.get() or 1)), engine=v_engine.get(),
            soffice_path=v_soffice.get() or None, drawio_path=v_drawio_p.get() or None,
            drawio_crop=v_crop.get(),
            merge_to=(out / f"{inp.name}_TONG_HOP.pdf") if v_merge.get() else None,
        )
        txt.delete("1.0", "end")
        pbar["value"] = 0
        conv = Converter(opt, log=lambda m: msgs.put(("log", m)),
                         progress=lambda d, t, res: msgs.put(("prog", (d, t))))
        state["conv"] = conv

        def worker():
            try:
                conv.run()
            except Exception as e:  # noqa: BLE001
                msgs.put(("log", f"[LỖI] {e}"))
            msgs.put(("done", out))

        btn_start.configure(state="disabled")
        btn_stop.configure(state="normal")
        v_status.set("Đang chuyển đổi...")
        t = threading.Thread(target=worker, daemon=True)
        state["thread"] = t
        t.start()

    def stop():
        if state["conv"]:
            state["conv"].cancel()
            v_status.set("Đang dừng (chờ các file đang chạy xong)...")

    btn_start.configure(command=start)
    btn_stop.configure(command=stop)

    def poll():
        try:
            while True:
                kind, data = msgs.get_nowait()
                if kind == "log":
                    tag = "err" if ("LỖI" in data) else "warn" if ("CẢNH BÁO" in data) else \
                        "ok" if " OK:" in data else ""
                    txt.insert("end", data + "\n", tag)
                    txt.see("end")
                elif kind == "prog":
                    d, t = data
                    pbar["maximum"] = t
                    pbar["value"] = d
                    v_status.set(f"Đang chuyển đổi... {d}/{t}")
                elif kind == "done":
                    btn_start.configure(state="normal")
                    btn_stop.configure(state="disabled")
                    v_status.set("Xong.")
                    if v_open.get() and Path(data).is_dir():
                        open_folder(Path(data))
        except queue.Empty:
            pass
        root.after(100, poll)

    poll()
    root.mainloop()
    return 0
