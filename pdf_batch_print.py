# -*- coding: utf-8 -*-
"""
PDF 批量打印工具
================
窗口程序：导入多个 PDF（或整个文件夹），可选打印机，一键批量打印。
每页自动识别尺寸，落到标准 A4 / A3 上，连续同纸型合并成一个任务，
打印顺序与文件列表顺序一致。不修改任何原文件。

启动窗口：
    双击 PDF批量打印.exe 或运行  python PDF批量打印.py
命令行（可脚本化）：
    python PDF批量打印.py 文件1.pdf 文件2.pdf -p "打印机名" --dpi 300
    python PDF批量打印.py 某个文件夹 -p "打印机名"
"""
import os
import re
import sys
import time
import ctypes
import threading
from ctypes import wintypes

import numpy as np
import pymupdf

# ======================================================================= 打印核心
gdi32 = ctypes.WinDLL("gdi32", use_last_error=True)

PAPER = {"A4": {"code": 9, "mm": (210.0, 297.0)}, "A3": {"code": 8, "mm": (297.0, 420.0)}}
DM_ORIENTATION = 0x00000001
DM_PAPERSIZE = 0x00000002
DM_DEFAULTSOURCE = 0x00000200
DM_PRINTQUALITY = 0x00000400
DM_COLOR = 0x00000800
DM_DUPLEX = 0x00001000
DMBIN_AUTO = 7
DMORIENT_PORTRAIT, DMORIENT_LANDSCAPE = 1, 2
SRCCOPY = 0x00CC0020


class BITMAPINFOHEADER(ctypes.Structure):
    _fields_ = [
        ("biSize", wintypes.DWORD), ("biWidth", ctypes.c_long), ("biHeight", ctypes.c_long),
        ("biPlanes", wintypes.WORD), ("biBitCount", wintypes.WORD), ("biCompression", wintypes.DWORD),
        ("biSizeImage", wintypes.DWORD), ("biXPelsPerMeter", ctypes.c_long),
        ("biYPelsPerMeter", ctypes.c_long), ("biClrUsed", wintypes.DWORD),
        ("biClrImportant", wintypes.DWORD),
    ]


class BITMAPINFO(ctypes.Structure):
    _fields_ = [("bmiHeader", BITMAPINFOHEADER), ("bmiColors", wintypes.DWORD * 256)]


class DOCINFOW(ctypes.Structure):
    _fields_ = [("cbSize", ctypes.c_int), ("lpszDocName", wintypes.LPCWSTR),
                ("lpszOutput", wintypes.LPCWSTR), ("lpszDatatype", wintypes.LPCWSTR),
                ("fwType", wintypes.DWORD)]


gdi32.StartDocW.argtypes = [wintypes.HDC, ctypes.POINTER(DOCINFOW)]
gdi32.StartDocW.restype = ctypes.c_int
for _f in ("StartPage", "EndPage", "EndDoc", "AbortDoc"):
    getattr(gdi32, _f).argtypes = [wintypes.HDC]
gdi32.StretchDIBits.argtypes = [
    wintypes.HDC, ctypes.c_int, ctypes.c_int, ctypes.c_int, ctypes.c_int,
    ctypes.c_int, ctypes.c_int, ctypes.c_int, ctypes.c_int,
    ctypes.c_void_p, ctypes.POINTER(BITMAPINFO), wintypes.UINT, wintypes.DWORD,
]


BIG_MM = 520.0   # 长边超过这个值，A3 也装不下，需要缩小打印


def classify(w_pt, h_pt):
    """页面尺寸 -> (纸张名, 是否横向, 是否要缩小)。任何页都会落到 A4 或 A3。"""
    w_mm, h_mm = w_pt * 25.4 / 72.0, h_pt * 25.4 / 72.0
    long_mm = max(w_mm, h_mm)
    paper = "A3" if long_mm > 350 else "A4"
    return paper, (w_mm > h_mm), (long_mm > BIG_MM)


def analyze(path):
    doc = pymupdf.open(path)
    rows = []
    for i, p in enumerate(doc, 1):
        # 必须用 rect：它已经把页面自带的 /Rotate 折算进去了，是实际出图的宽高。
        # 用 mediabox 会漏掉旋转，导致横页被送进纵向纸。
        r = p.rect
        paper, landscape, big = classify(r.width, r.height)
        rows.append({"page": i, "mm": (r.width * 25.4 / 72.0, r.height * 25.4 / 72.0),
                     "paper": paper, "landscape": landscape, "big": big,
                     "rot": p.rotation})
    doc.close()
    return rows


def make_groups(rows):
    """连续同纸型同方向合成一组，减少换纸盒次数，同时保持原顺序。"""
    groups = []
    for r in rows:
        key = (r["paper"], r["landscape"])
        if groups and groups[-1]["key"] == key:
            groups[-1]["pages"].append(r)
        else:
            groups.append({"key": key, "pages": [r], "paper": r["paper"], "landscape": r["landscape"]})
    return groups


def _devmode(printer, paper, landscape, color, duplex, simple=False):
    import win32print
    h = win32print.OpenPrinter(printer)
    try:
        dm = win32print.GetPrinter(h, 2)["pDevMode"]
        dm.PaperSize = PAPER[paper]["code"]
        dm.Orientation = DMORIENT_LANDSCAPE if landscape else DMORIENT_PORTRAIT
        dm.DefaultSource = DMBIN_AUTO
        fields = DM_PAPERSIZE | DM_ORIENTATION | DM_DEFAULTSOURCE
        if not simple:
            dm.Color = 2 if color else 1
            dm.Duplex = 2 if duplex else 1
            fields |= DM_COLOR | DM_DUPLEX
        dm.Fields = dm.Fields | fields
        return dm
    finally:
        win32print.ClosePrinter(h)


def _render_dpi(page, paper, dpi):
    """落到 A3/A4 上的页，按目标纸张反算渲染分辨率。
    A0 图纸缩到 A3 时只需要约 1/3 的 dpi，成品一样清晰，内存和时间省一个数量级。"""
    r = page.rect
    long_mm = max(r.width, r.height) * 25.4 / 72.0
    target_mm = PAPER[paper]["mm"][1]
    if long_mm <= target_mm:
        return dpi
    return max(72, int(round(dpi * target_mm / long_mm)))


def _dib_rotate_cw(buf, w, h, bits):
    """把 top-down DIB 顺时针转 90°，返回新的 (buf, w, h)。"""
    if bits == 24:
        img = np.ascontiguousarray(buf[:, :w * 3].reshape(h, w, 3))
        rot = np.ascontiguousarray(np.rot90(img, k=-1))
    else:
        img = np.ascontiguousarray(buf[:, :w].reshape(h, w, 1))
        rot = np.ascontiguousarray(np.rot90(img, k=-1))
    nh, nw = rot.shape[0], rot.shape[1]
    row = ((nw * bits + 31) // 32) * 4
    out = np.zeros((nh, row), dtype=np.uint8)
    if bits == 24:
        out[:, :nw * 3] = rot.reshape(nh, nw * 3)
    else:
        out[:, :nw] = rot.reshape(nh, nw)
    return out, nw, nh


def _page_dib(page, dpi, color):
    pix = page.get_pixmap(dpi=dpi, colorspace=(pymupdf.csRGB if color else pymupdf.csGRAY), alpha=False)
    n, w, h = pix.n, pix.width, pix.height
    raw = np.frombuffer(pix.samples, dtype=np.uint8)
    arr = raw.reshape(h, w, n) if pix.stride == w * n else raw.reshape(h, pix.stride)[:, :w * n].reshape(h, w, n)
    bits = 24 if color else 8
    row = ((w * bits + 31) // 32) * 4
    buf = np.zeros((h, row), dtype=np.uint8)
    if color:
        buf[:, :w * 3] = arr[:, :, ::-1].reshape(h, w * 3)
    else:
        buf[:, :w] = arr[:, :, 0]
    return buf, w, h, bits


def _print_group(printer, spec, doc_name, paper, landscape, dpi, color, duplex,
                 on_page=None, cancel=None, simple=False, output_file=None):
    import win32gui
    import win32print
    dm = _devmode(printer, paper, landscape, color, duplex, simple)
    hdc = win32gui.CreateDC("WINSPOOL", printer, dm)
    hdc_h = int(hdc)
    ok = 0
    doc_open = False
    try:
        di = DOCINFOW()
        di.cbSize = ctypes.sizeof(DOCINFOW)
        di.lpszDocName = doc_name
        di.lpszOutput = output_file
        if gdi32.StartDocW(hdc_h, ctypes.byref(di)) <= 0:
            err = ctypes.get_last_error()
            raise OSError(f"StartDoc 失败(错误码 {err})")
        doc_open = True
        dest_w = win32print.GetDeviceCaps(hdc, 8)
        dest_h = win32print.GetDeviceCaps(hdc, 10)
        off_x = max(0, win32print.GetDeviceCaps(hdc, 112))
        off_y = max(0, win32print.GetDeviceCaps(hdc, 113))
        for pno, page in spec:
            if cancel is not None and cancel():
                break
            buf, w, h, bits = _page_dib(page, _render_dpi(page, paper, dpi), color)
            # 兜底：万一驱动没按 DEVMODE 的 Orientation 走，图纸方向会和纸不匹配，
            # 这时自己把位图转 90°，宁可旋转也不要缩成一小块。
            if (w > h) != (dest_w > dest_h):
                buf, w, h = _dib_rotate_cw(buf, w, h, bits)
            bi = BITMAPINFO()
            bi.bmiHeader.biSize = ctypes.sizeof(BITMAPINFOHEADER)
            bi.bmiHeader.biWidth = w
            bi.bmiHeader.biHeight = -h
            bi.bmiHeader.biPlanes = 1
            bi.bmiHeader.biBitCount = bits
            if bits == 8:
                for i in range(256):
                    bi.bmiColors[i] = (i << 16) | (i << 8) | i
            gdi32.StartPage(hdc_h)
            s = min(dest_w / w, dest_h / h)
            dw, dh = int(w * s), int(h * s)
            dx = int(off_x + (dest_w - dw) / 2)
            dy = int(off_y + (dest_h - dh) / 2)
            r = gdi32.StretchDIBits(hdc_h, dx, dy, dw, dh, 0, 0, w, h,
                                    buf.ctypes.data_as(ctypes.c_void_p), ctypes.byref(bi), 0, SRCCOPY)
            gdi32.EndPage(hdc_h)
            if r <= 0:
                raise OSError(f"第 {pno} 页绘制失败")
            ok += 1
            if on_page:
                on_page(pno, ok)
        gdi32.EndDoc(hdc_h)
    finally:
        try:
            if doc_open and ok == 0:
                gdi32.AbortDoc(hdc_h)
        except Exception:
            pass
        try:
            win32gui.DeleteDC(hdc)
        except Exception:
            pass
    return ok


def print_document(path, printer, dpi=300, color=False, duplex=False,
                   on_group=None, on_page=None, cancel=None, output_file=None):
    """打印一个 PDF，返回统计信息。output_file 仅调试用（走虚拟打印机时落文件）。"""
    doc = pymupdf.open(path)
    rows = analyze(path)
    groups = make_groups(rows)
    done, skipped = 0, []
    gi = 0
    for g in groups:
        if cancel is not None and cancel():
            break
        gi += 1
        of = output_file
        if output_file:
            base, ext = os.path.splitext(output_file)
            of = f"{base}_{gi}_{g['paper']}{'L' if g['landscape'] else 'P'}{ext}"
        spec = [(r["page"], doc[r["page"] - 1]) for r in g["pages"]]
        if on_group:
            on_group(g["paper"], g["landscape"], [r["page"] for r in g["pages"]])
        base = done
        try:
            n = _print_group(printer, spec, os.path.basename(path), g["paper"], g["landscape"],
                             dpi, color, duplex,
                             on_page=(lambda p, i: on_page(p, base + i)) if on_page else None,
                             cancel=cancel, output_file=of)
        except OSError:
            # 驱动不认某些设置时退一步：只设纸张和方向，不动颜色与双面
            n = _print_group(printer, spec, os.path.basename(path), g["paper"], g["landscape"],
                             dpi, color, duplex,
                             on_page=(lambda p, i: on_page(p, base + i)) if on_page else None,
                             cancel=cancel, output_file=of, simple=True)
        done += n
    doc.close()
    return {"total": len(rows), "printed": done, "skipped": skipped,
            "shrunk": sum(1 for r in rows if r.get("big"))}


def list_printers():
    import win32print
    names = [p[2] for p in win32print.EnumPrinters(
        win32print.PRINTER_ENUM_LOCAL | win32print.PRINTER_ENUM_CONNECTIONS)]
    try:
        default = win32print.GetDefaultPrinter()
    except Exception:
        default = ""
    return names, default


def natkey(s):
    """自然排序：图2 排在 图10 前面，而不是按字符比较。"""
    return [int(t) if t.isdigit() else t.lower() for t in re.split(r"(\d+)", s)]


# ======================================================================= 窗口
BG, CARD, MUTED = "#f4f5f7", "#ffffff", "#7a7f87"


def run_gui(initial_paths=None):
    import tkinter as tk
    from tkinter import ttk, filedialog, messagebox

    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        pass

    class App(tk.Tk):
        def __init__(self):
            super().__init__()
            self.title("PDF 批量打印 · 自动识别 A4/A3")
            self.geometry("960x700")
            self.minsize(880, 620)
            self.configure(bg=BG)
            self.printer_var = tk.StringVar()
            self.dpi_var = tk.StringVar(value="300")
            self.color_var = tk.BooleanVar(value=False)
            self.duplex_var = tk.BooleanVar(value=False)
            self.status_var = tk.StringVar(value="添加 PDF 文件或文件夹后开始")
            self.items = []          # [{path, rows, status, ok}]
            self._printing = False
            self._stop = False
            self._build()
            self.load_printers()
            if initial_paths:
                self.add_paths(initial_paths)

        # ---------------- 布局
        def _build(self):
            st = ttk.Style(self)
            try:
                st.theme_use("clam")
            except Exception:
                pass
            f10 = ("Microsoft YaHei UI", 10)
            st.configure(".", font=f10)
            st.configure("TFrame", background=BG)
            st.configure("TLabel", background=BG, font=f10)
            st.configure("Muted.TLabel", background=BG, foreground=MUTED, font=("Microsoft YaHei UI", 9))
            st.configure("Title.TLabel", background=BG, font=("Microsoft YaHei UI", 14, "bold"))
            st.configure("TButton", font=f10, padding=5)
            st.configure("Accent.TButton", font=("Microsoft YaHei UI", 11, "bold"), padding=7)
            st.configure("Treeview", font=("Microsoft YaHei UI", 9), rowheight=26)
            st.configure("Treeview.Heading", font=("Microsoft YaHei UI", 9, "bold"))

            head = ttk.Frame(self, padding=(14, 12, 14, 4))
            head.pack(fill="x")
            ttk.Label(head, text="PDF 批量打印", style="Title.TLabel").pack(side="left")
            ttk.Label(head, text="  A4/A3 自动换纸盒 · 顺序保持 · 不改原文件",
                      style="Muted.TLabel").pack(side="left", pady=(6, 0))

            bar = ttk.Frame(self, padding=(14, 6))
            bar.pack(fill="x")
            ttk.Button(bar, text="添加文件…", command=self.pick_files).pack(side="left")
            ttk.Button(bar, text="添加文件夹…", command=self.pick_folder).pack(side="left", padx=6)
            ttk.Button(bar, text="移除选中", command=self.remove_sel).pack(side="left")
            ttk.Button(bar, text="清空", command=self.clear_all).pack(side="left", padx=6)
            ttk.Separator(bar, orient="vertical").pack(side="left", fill="y", padx=8)
            ttk.Button(bar, text="上移", width=6, command=lambda: self.move(-1)).pack(side="left")
            ttk.Button(bar, text="下移", width=6, command=lambda: self.move(1)).pack(side="left", padx=4)
            ttk.Button(bar, text="按名称排序", command=self.sort_by_name).pack(side="left", padx=(10, 0))

            wrap = ttk.Frame(self, padding=(14, 0))
            wrap.pack(fill="both", expand=True)
            cols = ("idx", "name", "pages", "a4", "a3", "skip", "status")
            self.tree = ttk.Treeview(wrap, columns=cols, show="headings")
            for c, t, w, a in (("idx", "#", 42, "center"), ("name", "文件名", 330, "w"),
                               ("pages", "页数", 60, "center"), ("a4", "A4", 55, "center"),
                               ("a3", "A3", 55, "center"), ("skip", "缩小", 55, "center"),
                               ("status", "状态", 150, "w")):
                self.tree.heading(c, text=t)
                self.tree.column(c, width=w, anchor=a)
            vs = ttk.Scrollbar(wrap, orient="vertical", command=self.tree.yview)
            self.tree.configure(yscrollcommand=vs.set)
            self.tree.pack(side="left", fill="both", expand=True)
            vs.pack(side="right", fill="y")
            self.tree.bind("<Double-1>", self.show_detail)
            self.tree.tag_configure("err", foreground="#c0392b")
            self.tree.tag_configure("done", foreground="#1e8449")
            self.tree.tag_configure("run", foreground="#1a5276")

            # 打印机与选项
            opt = ttk.Frame(self, padding=(14, 8, 14, 2))
            opt.pack(fill="x")
            ttk.Label(opt, text="打印机").pack(side="left")
            self.pbox = ttk.Combobox(opt, textvariable=self.printer_var, width=36,
                                     font=("Microsoft YaHei UI", 10), state="readonly")
            self.pbox.pack(side="left", padx=6)
            ttk.Button(opt, text="刷新", width=6, command=self.load_printers).pack(side="left")
            ttk.Separator(opt, orient="vertical").pack(side="left", fill="y", padx=10)
            ttk.Label(opt, text="质量").pack(side="left")
            ttk.Combobox(opt, textvariable=self.dpi_var, values=["200", "300", "400", "600"],
                         width=6, state="readonly").pack(side="left", padx=6)
            ttk.Checkbutton(opt, text="彩色", variable=self.color_var).pack(side="left", padx=(10, 0))
            ttk.Checkbutton(opt, text="双面", variable=self.duplex_var).pack(side="left", padx=8)

            # 进度与操作
            foot = ttk.Frame(self, padding=(14, 6, 14, 12))
            foot.pack(fill="x")
            ttk.Label(foot, text="总进度", style="Muted.TLabel").pack(anchor="w")
            self.pb_all = ttk.Progressbar(foot, mode="determinate")
            self.pb_all.pack(fill="x", pady=(2, 6))
            ttk.Label(foot, text="当前文件", style="Muted.TLabel").pack(anchor="w")
            self.pb_cur = ttk.Progressbar(foot, mode="determinate")
            self.pb_cur.pack(fill="x", pady=(2, 6))
            ttk.Label(foot, textvariable=self.status_var, foreground="#40454d").pack(anchor="w", pady=(2, 8))
            row = ttk.Frame(foot)
            row.pack(fill="x")
            self.btn_stop = ttk.Button(row, text="停止", command=self.stop, state="disabled")
            self.btn_stop.pack(side="right")
            self.btn_go = ttk.Button(row, text="开始批量打印", style="Accent.TButton", command=self.start)
            self.btn_go.pack(side="right", padx=8)
            self.btn_sum = ttk.Button(row, text="统计", command=self.summarize)
            self.btn_sum.pack(side="left")

        # ---------------- 打印机
        def load_printers(self):
            try:
                names, default = list_printers()
            except Exception as e:
                names, default = [], ""
                self.status_var.set(f"读取打印机失败：{e}")
            self.pbox["values"] = names
            if default in names:
                self.printer_var.set(default)
            elif names and not self.printer_var.get():
                self.printer_var.set(names[0])

        # ---------------- 列表操作
        def pick_files(self):
            ps = filedialog.askopenfilenames(title="选择 PDF（可多选）",
                                             filetypes=[("PDF 文件", "*.pdf"), ("所有文件", "*.*")])
            if ps:
                self.add_paths(list(ps))

        def pick_folder(self):
            d = filedialog.askdirectory(title="选择文件夹（含子文件夹里的 PDF）")
            if d:
                self.add_paths([d])

        def add_paths(self, paths):
            found = []
            for p in paths:
                if os.path.isdir(p):
                    for root, _, files in os.walk(p):
                        for f in files:
                            if f.lower().endswith(".pdf"):
                                found.append(os.path.join(root, f))
                elif p.lower().endswith(".pdf"):
                    found.append(p)
            # 文件夹里的文件按名称自然顺序排好，不依赖 walk 的返回次序
            found.sort(key=natkey)
            exist = {os.path.normcase(i["path"]) for i in self.items}
            add = [f for f in found if os.path.normcase(f) not in exist]
            if not add:
                if found:
                    self.status_var.set("这些文件已经在列表里了")
                return
            for f in add:
                self.items.append({"path": f, "rows": None, "status": "分析中…", "ok": True})
            self.refresh()
            self.status_var.set(f"已添加 {len(add)} 个文件，正在分析尺寸…")
            threading.Thread(target=self._analyze_all, args=(add,), daemon=True).start()

        def _analyze_all(self, paths):
            for p in paths:
                item = next((i for i in self.items if i["path"] == p), None)
                if item is None:
                    continue
                try:
                    item["rows"] = analyze(p)
                    n = len(item["rows"])
                    item["status"] = "待打印"
                    self.after(0, self.status_var.set, f"分析完成：{os.path.basename(p)}（{n} 页）")
                except Exception as e:
                    item["rows"] = []
                    item["ok"] = False
                    item["status"] = f"无法读取：{e}"
                self.after(0, self.refresh)

        def refresh(self):
            sel = set(self.tree.selection())
            self.tree.delete(*self.tree.get_children())
            for n, it in enumerate(self.items, 1):
                rows = it["rows"] or []
                a4 = sum(1 for r in rows if r["paper"] == "A4")
                a3 = sum(1 for r in rows if r["paper"] == "A3")
                sk = sum(1 for r in rows if r.get("big"))
                tag = ()
                if not it["ok"]:
                    tag = ("err",)
                elif it["status"].startswith("完成"):
                    tag = ("done",)
                elif it["status"].startswith("打印"):
                    tag = ("run",)
                self.tree.insert("", "end", iid=it["path"], values=(
                    n, os.path.basename(it["path"]),
                    "-" if not rows else len(rows),
                    "-" if not rows else a4,
                    "-" if not rows else a3,
                    sk if rows else "-",
                    it["status"],
                ), tags=tag)

        def remove_sel(self):
            for iid in self.tree.selection():
                self.items = [i for i in self.items if i["path"] != iid]
            self.refresh()

        def clear_all(self):
            if self._printing:
                return
            self.items.clear()
            self.refresh()
            self.status_var.set("已清空")
            self.pb_all["value"] = 0
            self.pb_cur["value"] = 0

        def sort_by_name(self):
            if self._printing:
                return
            self.items.sort(key=lambda i: natkey(i["path"]))
            self.refresh()
            self.status_var.set("已按文件名排序")

        def move(self, step):
            sel = self.tree.selection()
            if not sel:
                return
            iid = sel[0]
            idx = next((i for i, x in enumerate(self.items) if x["path"] == iid), None)
            if idx is None:
                return
            j = idx + step
            if 0 <= j < len(self.items):
                self.items[idx], self.items[j] = self.items[j], self.items[idx]
                self.refresh()
                self.tree.selection_set(iid)

        def show_detail(self, _evt=None):
            sel = self.tree.selection()
            if not sel:
                return
            it = next((i for i in self.items if i["path"] == sel[0]), None)
            if not it or not it["rows"]:
                return
            win = tk.Toplevel(self)
            win.title(f"逐页明细 · {os.path.basename(it['path'])}")
            win.geometry("520x560")
            cols = ("p", "size", "paper")
            tv = ttk.Treeview(win, columns=cols, show="headings")
            for c, t, w in (("p", "页码", 70), ("size", "实际尺寸 mm", 220), ("paper", "使用纸张", 150)):
                tv.heading(c, text=t)
                tv.column(c, width=w, anchor="center")
            vs = ttk.Scrollbar(win, orient="vertical", command=tv.yview)
            tv.configure(yscrollcommand=vs.set)
            tv.pack(side="left", fill="both", expand=True)
            vs.pack(side="right", fill="y")
            for r in it["rows"]:
                tag = f"{r['paper']}{'横向' if r['landscape'] else '纵向'}"
                if r.get("big"):
                    tag += "  缩小"
                if r.get("rot"):
                    tag += f"  页内旋转{r['rot']}°"
                tv.insert("", "end", values=(r["page"], f"{r['mm'][0]:.1f} × {r['mm'][1]:.1f}", tag))

        def summarize(self):
            printable = [i for i in self.items if i["ok"] and i["rows"]]
            if not printable:
                messagebox.showinfo("统计", "列表里还没有可打印的文件")
                return
            pages = sum(len(i["rows"]) for i in printable)
            a4 = sum(1 for i in printable for r in i["rows"] if r["paper"] == "A4")
            a3 = sum(1 for i in printable for r in i["rows"] if r["paper"] == "A3")
            big = sum(1 for i in printable for r in i["rows"] if r.get("big"))
            tasks = sum(len(make_groups(i["rows"])) for i in printable)
            messagebox.showinfo("统计", f"文件 {len(printable)} 个\n"
                                     f"合计 {pages} 页\nA4 {a4} 页 / A3 {a3} 页\n"
                                     f"其中原幅面超 A3、需缩小 {big} 页\n"
                                     f"打印任务数（换纸盒次数）{tasks} 次")

        # ---------------- 打印
        def start(self):
            if self._printing:
                return
            todo = [i for i in self.items if i["ok"] and i["rows"]]
            if not todo:
                messagebox.showwarning("提示", "请先添加 PDF 文件并等待分析完成")
                return
            printer = self.printer_var.get()
            if not printer:
                messagebox.showwarning("提示", "请选择打印机")
                return
            pages = sum(len(i["rows"]) for i in todo)
            a4 = sum(1 for i in todo for r in i["rows"] if r["paper"] == "A4")
            a3 = sum(1 for i in todo for r in i["rows"] if r["paper"] == "A3")
            big = sum(1 for i in todo for r in i["rows"] if r.get("big"))
            tips = (f"打印机：{printer}\n"
                    f"文件：{len(todo)} 个，共 {pages} 页（A4 {a4}，A3 {a3}）\n"
                    f"质量：{self.dpi_var.get()} dpi · {'彩色' if self.color_var.get() else '黑白'}"
                    f"{' · 双面' if self.duplex_var.get() else ''}")
            if big:
                tips += f"\n其中 {big} 页原幅面超过 A3，会等比缩小到 A3 打印"
            tips += "\n\n出纸顺序：按上面列表从上到下，每个文件从第 1 页到最后一页。"
            if not messagebox.askokcancel("确认批量打印", tips + "\n\n现在开始发送？"):
                return
            self._stop = False
            self._printing = True
            self.btn_go["state"] = "disabled"
            self.btn_stop["state"] = "normal"
            self.pb_all["maximum"] = len(todo)
            self.pb_all["value"] = 0
            for i in todo:
                i["status"] = "排队中"
            self.refresh()
            threading.Thread(target=self._worker, args=(todo, printer), daemon=True).start()

        def _worker(self, todo, printer):
            ok_cnt = fail = 0
            for n, it in enumerate(todo, 1):
                if self._stop:
                    break
                name = os.path.basename(it["path"])
                it["status"] = "打印中…"
                self.after(0, self.refresh)
                self.after(0, self.pb_cur.configure, {"maximum": max(1, len(it["rows"])), "value": 0})
                self.after(0, self.status_var.set, f"[{n}/{len(todo)}] 正在打印 {name}")
                try:
                    res = print_document(
                        it["path"], printer, dpi=int(self.dpi_var.get()),
                        color=self.color_var.get(), duplex=self.duplex_var.get(),
                        cancel=lambda: self._stop,
                        on_group=lambda paper, land, pgs: self.after(
                            0, self.status_var.set,
                            f"[{n}/{len(todo)}] {name} · {paper}{'横向' if land else '纵向'} 第 {pgs[0]}–{pgs[-1]} 页"),
                        on_page=lambda p, i: self.after(0, self.pb_cur.configure, {"value": i}),
                    )
                    extra = f"，其中 {res['shrunk']} 页缩小打印" if res.get("shrunk") else ""
                    it["status"] = f"完成 {res['printed']} 页{extra}"
                    ok_cnt += 1
                except Exception as e:
                    it["status"] = f"失败：{e}"
                    it["ok"] = False
                    fail += 1
                self.after(0, self.refresh)
                self.after(0, self.pb_all.configure, {"value": n})
            msg = f"批量打印结束：成功 {ok_cnt} 个文件"
            if fail:
                msg += f"，失败 {fail} 个（原因见列表）"
            if self._stop:
                msg = "已停止。" + msg
            self.after(0, self._done, msg)

        def _done(self, msg):
            self._printing = False
            self.btn_go["state"] = "normal"
            self.btn_stop["state"] = "disabled"
            self.status_var.set(msg)
            self.refresh()

        def stop(self):
            self._stop = True
            self.status_var.set("正在停止（当前页打完后中断）…")

    App().mainloop()


# ======================================================================= 命令行
def run_cli(argv):
    import argparse
    ap = argparse.ArgumentParser(description="PDF 批量打印（命令行）")
    ap.add_argument("paths", nargs="+", help="PDF 文件或文件夹，可多个")
    ap.add_argument("-p", "--printer", default=None)
    ap.add_argument("--dpi", type=int, default=300, choices=[200, 300, 400, 600])
    ap.add_argument("--color", action="store_true")
    ap.add_argument("--duplex", action="store_true")
    ap.add_argument("--dry", action="store_true", help="只分析，不打印")
    ap.add_argument("--out", default=None, help="输出到文件（调试用，配合虚拟打印机）")
    a = ap.parse_args(argv)

    files = []
    for p in a.paths:
        if os.path.isdir(p):
            got = []
            for root, _, fs in os.walk(p):
                got += [os.path.join(root, f) for f in fs if f.lower().endswith(".pdf")]
            got.sort(key=natkey)
            files += got
        elif p.lower().endswith(".pdf"):
            files.append(p)
    if not files:
        print("没有找到 PDF 文件")
        return 1

    printer = a.printer
    if not a.dry:
        if not printer:
            names, default = list_printers()
            printer = default or (names[0] if names else "")
        print(f"打印机: {printer}")
    print(f"文件数: {len(files)}")

    total = 0
    for n, f in enumerate(files, 1):
        try:
            rows = analyze(f)
        except Exception as e:
            print(f"[{n}/{len(files)}] {os.path.basename(f)} 读取失败: {e}")
            continue
        a4 = sum(1 for r in rows if r["paper"] == "A4")
        a3 = sum(1 for r in rows if r["paper"] == "A3")
        big = sum(1 for r in rows if r.get("big"))
        print(f"[{n}/{len(files)}] {os.path.basename(f)}  {len(rows)} 页  A4×{a4} A3×{a3} 缩小{big}")
        total += len(rows)
        if a.dry:
            continue
        res = print_document(f, printer, dpi=a.dpi, color=a.color, duplex=a.duplex, output_file=a.out)
        print(f"      已发送 {res['printed']} 页")
    print(f"完成，合计 {total} 页")
    return 0


if __name__ == "__main__":
    _args = sys.argv[1:]
    _flags = {"-p", "--printer", "--dpi", "--color", "--duplex", "--dry", "--out"}
    # 带了命令行选项才走 CLI；只给路径（或什么都不给）就开窗口，并把路径预加载进列表
    if any(a in _flags for a in _args):
        sys.exit(run_cli(_args))
    run_gui([a for a in _args if not a.startswith("-")])
