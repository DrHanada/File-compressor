# -*- coding: utf-8 -*-
"""
ファイル圧縮ツール（NXPowerLite 相当）GUI版

対応形式: PPTX / DOCX / XLSX / PDF / JPEG / PNG / TIFF / ZIP
"""

import io
import os
import re
import sys
import zipfile
import tempfile
import threading
import queue
from datetime import datetime
from pathlib import Path

from PIL import Image

try:
    import pikepdf
except ImportError:
    pikepdf = None


__version__ = "0.1.0"

IMAGE_EXTS = {".jpg", ".jpeg", ".png", ".tif", ".tiff"}
OFFICE_EXTS = {".pptx", ".docx", ".xlsx"}
SUPPORTED_EXTS = IMAGE_EXTS | OFFICE_EXTS | {".pdf", ".zip"}
PROFILES = {
    "高品質": (3000, 88),
    "標準": (1920, 75),
    "強力圧縮": (1280, 60),
    "モバイル": (1024, 50),
}
CUSTOM_LABEL = "カスタム"
BACKUP_PREFIX = "[original]_"

_MEDIA_RE = re.compile(r"^(word|ppt|xl)/media/", re.IGNORECASE)
_ILLEGAL_CHARS_RE = re.compile(r'[\\/:*?"<>|\r\n\t]')


def _resize_max_edge(img: Image.Image, max_edge: int) -> Image.Image:
    w, h = img.size
    if max(w, h) > max_edge > 0:
        ratio = max_edge / float(max(w, h))
        new_size = (max(1, round(w * ratio)), max(1, round(h * ratio)))
        img = img.resize(new_size, Image.Resampling.LANCZOS)
    return img


def compress_image_bytes(data: bytes, ext: str, max_edge: int, quality: int):
    try:
        img = Image.open(io.BytesIO(data))
        img.load()
    except Exception:
        return None

    img = _resize_max_edge(img, max_edge)
    buf = io.BytesIO()
    try:
        if ext in (".jpg", ".jpeg"):
            if img.mode not in ("RGB", "L", "CMYK"):
                img = img.convert("RGB")
            img.save(buf, "JPEG", quality=quality, optimize=True, progressive=True)
        elif ext == ".png":
            img.save(buf, "PNG", optimize=True, compress_level=9)
        elif ext in (".tif", ".tiff"):
            img.save(buf, "TIFF", compression="tiff_lzw")
        else:
            return None
    except Exception:
        return None

    new_data = buf.getvalue()
    return new_data if len(new_data) < len(data) else None


def compress_office(src: str, dst: str, max_edge: int, quality: int) -> int:
    changed = 0
    entries = []
    with zipfile.ZipFile(src, "r") as zin:
        for info in zin.infolist():
            data = zin.read(info.filename)
            ext = os.path.splitext(info.filename)[1].lower()
            if _MEDIA_RE.match(info.filename) and ext in IMAGE_EXTS:
                new_data = compress_image_bytes(data, ext, max_edge, quality)
                if new_data is not None:
                    data = new_data
                    changed += 1
            entries.append((info.filename, data))
    with zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED, compresslevel=9) as zout:
        for name, data in entries:
            zout.writestr(name, data)
    return changed


def _resize_pdf_image_object(obj, max_edge: int, quality: int) -> bool:
    if obj.get("/Subtype") != pikepdf.Name.Image:
        return False
    if obj.get("/ImageMask", False):
        return False

    pil = pikepdf.PdfImage(obj).as_pil_image()
    if pil.mode not in ("RGB", "L"):
        return False

    old_len = len(obj.read_raw_bytes())
    new_img = _resize_max_edge(pil, max_edge)
    buf = io.BytesIO()
    new_img.save(buf, "JPEG", quality=quality, optimize=True)
    jpeg_data = buf.getvalue()
    if len(jpeg_data) >= old_len:
        return False

    smask = obj.get("/SMask", None)
    if smask is not None:
        try:
            sm = pikepdf.PdfImage(smask).as_pil_image().convert("L")
            if sm.size != new_img.size:
                sm = sm.resize(new_img.size, Image.Resampling.LANCZOS)
            smask.write(sm.tobytes(), filter=pikepdf.Name.FlateDecode)
            smask.Width, smask.Height = new_img.size
            smask.ColorSpace = pikepdf.Name.DeviceGray
            smask.BitsPerComponent = 8
            if "/DecodeParms" in smask:
                del smask.DecodeParms
        except Exception:
            return False

    obj.write(jpeg_data, filter=pikepdf.Name.DCTDecode)
    obj.Width, obj.Height = new_img.size
    obj.ColorSpace = (
        pikepdf.Name.DeviceRGB if new_img.mode == "RGB" else pikepdf.Name.DeviceGray
    )
    obj.BitsPerComponent = 8
    if "/DecodeParms" in obj:
        del obj.DecodeParms
    if "/Decode" in obj:
        del obj.Decode
    return True


def compress_pdf(src: str, dst: str, max_edge: int, quality: int) -> int:
    if pikepdf is None:
        raise RuntimeError("PDF圧縮にはpikepdfが必要です")
    changed = 0
    with pikepdf.open(src) as pdf:
        for obj in pdf.objects:
            if not isinstance(obj, pikepdf.Stream):
                continue
            try:
                if _resize_pdf_image_object(obj, max_edge, quality):
                    changed += 1
            except Exception:
                continue
        try:
            pdf.remove_unreferenced_resources()
        except Exception:
            pass
        pdf.save(dst, recompress_flate=True)
    return changed


def compress_zip(src: str, dst: str, max_edge: int, quality: int) -> int:
    changed = 0
    entries = []
    with tempfile.TemporaryDirectory(prefix="zipcomp_") as td:
        with zipfile.ZipFile(src, "r") as zin:
            for info in zin.infolist():
                data = zin.read(info.filename)
                ext = os.path.splitext(info.filename)[1].lower()
                if not info.is_dir() and ext in (IMAGE_EXTS | OFFICE_EXTS | {".pdf"}):
                    t_src = os.path.join(td, "in" + ext)
                    t_dst = os.path.join(td, "out" + ext)
                    try:
                        with open(t_src, "wb") as f:
                            f.write(data)
                        compress_file(t_src, t_dst, max_edge, quality)
                        if os.path.exists(t_dst):
                            with open(t_dst, "rb") as f:
                                new_data = f.read()
                            if len(new_data) < len(data):
                                data = new_data
                                changed += 1
                            os.remove(t_dst)
                        os.remove(t_src)
                    except Exception:
                        pass
                entries.append((info, data))
    with zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED, compresslevel=9) as zout:
        for info, data in entries:
            zout.writestr(info, data)
    return changed


def compress_file(src: str, dst: str, max_edge: int, quality: int) -> int:
    ext = Path(src).suffix.lower()
    if ext in OFFICE_EXTS:
        return compress_office(src, dst, max_edge, quality)
    if ext == ".pdf":
        return compress_pdf(src, dst, max_edge, quality)
    if ext == ".zip":
        return compress_zip(src, dst, max_edge, quality)
    if ext in IMAGE_EXTS:
        with open(src, "rb") as f:
            data = f.read()
        new_data = compress_image_bytes(data, ext, max_edge, quality)
        if new_data is None:
            return -1
        with open(dst, "wb") as f:
            f.write(new_data)
        return 1
    raise ValueError(f"未対応の形式です: {ext}")


def build_output_name(src: str, pattern: str, index: int,
                      profile_label: str, quality: int) -> str:
    p = Path(src)
    tokens = {
        "name": p.stem,
        "index": f"{index:03d}",
        "date": datetime.now().strftime("%Y%m%d"),
        "profile": profile_label,
        "quality": str(quality),
    }
    try:
        base = (pattern or "{name}_compressed").format(**tokens)
    except (KeyError, ValueError, IndexError):
        base = p.stem + "_compressed"
    base = _ILLEGAL_CHARS_RE.sub("_", base).strip()
    if not base:
        base = p.stem + "_compressed"
    return base + p.suffix


def unique_path(path: str, src: str) -> str:
    p = Path(path)
    if str(p.resolve()) != str(Path(src).resolve()) and not p.exists():
        return str(p)
    i = 1
    while True:
        cand = p.with_name(f"{p.stem}_{i}{p.suffix}")
        if str(cand.resolve()) != str(Path(src).resolve()) and not cand.exists():
            return str(cand)
        i += 1


def fmt_size(n: int) -> str:
    if n >= 1024 * 1024:
        return f"{n / 1024 / 1024:.2f}MB"
    if n >= 1024:
        return f"{n / 1024:.1f}KB"
    return f"{n}B"


def collect_files(paths) -> list:
    result, seen = [], set()
    for raw in paths:
        p = Path(raw)
        if p.is_dir():
            candidates = sorted(p.rglob("*"))
        elif p.is_file():
            candidates = [p]
        else:
            continue
        for c in candidates:
            if not c.is_file() or c.suffix.lower() not in SUPPORTED_EXTS:
                continue
            if c.name.startswith(BACKUP_PREFIX):
                continue
            key = str(c.resolve())
            if key not in seen:
                seen.add(key)
                result.append(str(c))
    return result


def run_batch(files, profile_label, max_edge, quality, progress_cb=None):
    results = []
    total = len(files)
    for i, src in enumerate(files, start=1):
        old_size = os.path.getsize(src)
        p = Path(src)
        tmp = unique_path(str(p.with_name(p.name + ".compress_tmp")), src)
        status, new_size, backup = "", None, None
        try:
            changed = compress_file(src, tmp, max_edge, quality)
            if changed == -1 or not os.path.exists(tmp) or os.path.getsize(tmp) >= old_size:
                if os.path.exists(tmp):
                    os.remove(tmp)
                status = "効果なし（変更なし）"
            else:
                new_size = os.path.getsize(tmp)
                backup = unique_path(str(p.with_name(BACKUP_PREFIX + p.name)), src)
                os.replace(src, backup)
                try:
                    os.replace(tmp, src)
                except Exception:
                    os.replace(backup, src)
                    raise
                ratio = 100.0 * (old_size - new_size) / old_size
                status = (
                    f"{fmt_size(old_size)} → {fmt_size(new_size)} (-{ratio:.1f}%) "
                    f"/ 原本は {Path(backup).name} へ退避"
                )
        except Exception as e:
            if os.path.exists(tmp):
                try:
                    os.remove(tmp)
                except OSError:
                    pass
            status = f"エラー: {e}"
        results.append({
            "src": src,
            "dst": src if new_size else None,
            "backup": backup,
            "status": status,
            "old": old_size,
            "new": new_size,
        })
        if progress_cb:
            progress_cb(i, total, src, status, old_size, new_size)
    return results


def launch_gui():
    import tkinter as tk
    import tkinter.font as tkfont
    from tkinter import ttk, filedialog, messagebox

    dnd_available = False
    try:
        from tkinterdnd2 import TkinterDnD, DND_FILES
        root = TkinterDnD.Tk()
        dnd_available = True
    except Exception:
        root = tk.Tk()

    root.title("ファイル圧縮ツール")
    root.geometry("900x680")

    default_font = tkfont.nametofont("TkDefaultFont")
    default_font.configure(size=11)
    heading_font = tkfont.nametofont("TkHeadingFont")
    heading_font.configure(size=11)
    style = ttk.Style(root)
    row_height = default_font.metrics("linespace") + 14
    style.configure("Treeview", rowheight=row_height, font=default_font)
    style.configure("Treeview.Heading", font=heading_font)

    files = []
    msg_queue = queue.Queue()
    running = False

    list_frame = ttk.LabelFrame(root, text="対象ファイル")
    cols = ("file", "size", "result")
    tree = ttk.Treeview(list_frame, columns=cols, show="headings", height=8)
    tree.heading("file", text="ファイル")
    tree.heading("size", text="元サイズ")
    tree.heading("result", text="結果")
    tree.column("file", width=420)
    tree.column("size", width=90, anchor="e")
    tree.column("result", width=300)
    vsb = ttk.Scrollbar(list_frame, orient="vertical", command=tree.yview)
    hsb = ttk.Scrollbar(list_frame, orient="horizontal", command=tree.xview)
    tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
    hsb.pack(side="bottom", fill="x")
    tree.pack(side="left", fill="both", expand=True)
    vsb.pack(side="right", fill="y")

    btn_frame = ttk.Frame(root)

    def add_paths(paths, notify=True):
        added = 0
        for f in collect_files(paths):
            if f in files:
                continue
            files.append(f)
            tree.insert("", "end", iid=f,
                        values=(f, fmt_size(os.path.getsize(f)), ""))
            added += 1
        if added == 0 and paths and notify:
            messagebox.showinfo("情報", "対応形式のファイルが見つかりませんでした。")

    def add_files():
        paths = filedialog.askopenfilenames(
            title="ファイルを追加",
            filetypes=[
                ("対応形式", "*.pptx *.docx *.xlsx *.pdf *.jpg *.jpeg *.png *.tif *.tiff *.zip"),
                ("すべて", "*.*"),
            ],
        )
        if paths:
            add_paths(list(paths))

    def add_folder():
        d = filedialog.askdirectory(title="フォルダを追加（サブフォルダ含む）")
        if d:
            add_paths([d])

    def remove_selected():
        for iid in tree.selection():
            tree.delete(iid)
            if iid in files:
                files.remove(iid)

    def clear_all():
        tree.delete(*tree.get_children())
        files.clear()

    ttk.Button(btn_frame, text="ファイル追加", command=add_files).pack(side="left", padx=2)
    ttk.Button(btn_frame, text="フォルダ追加", command=add_folder).pack(side="left", padx=2)
    ttk.Button(btn_frame, text="選択除去", command=remove_selected).pack(side="left", padx=2)
    ttk.Button(btn_frame, text="全消去", command=clear_all).pack(side="left", padx=2)

    if dnd_available:
        def on_drop(event):
            try:
                paths = list(root.tk.splitlist(event.data))
            except Exception:
                paths = [event.data]
            add_paths(paths, notify=False)

        root.drop_target_register(DND_FILES)
        root.dnd_bind("<<Drop>>", on_drop)
        hint = "ヒント: ファイル／フォルダをウィンドウへドラッグ＆ドロップでも追加できます。"
    else:
        hint = "ドラッグ＆ドロップを有効にするには: pip install tkinterdnd2"
    hint_label = ttk.Label(root, text=hint)

    opt_frame = ttk.LabelFrame(root, text="圧縮設定")
    ttk.Label(opt_frame, text="プリセット:").grid(row=0, column=0, sticky="w", padx=4, pady=3)
    profile_var = tk.StringVar(value="標準")
    profile_cb = ttk.Combobox(
        opt_frame,
        textvariable=profile_var,
        state="readonly",
        values=list(PROFILES.keys()) + [CUSTOM_LABEL],
        width=12,
    )
    profile_cb.grid(row=0, column=1, sticky="w", padx=4)

    ttk.Label(opt_frame, text="JPEG品質 (1〜100):").grid(row=0, column=2, sticky="w", padx=4)
    quality_var = tk.IntVar(value=75)
    quality_sp = ttk.Spinbox(opt_frame, from_=1, to=100, textvariable=quality_var, width=6)
    quality_sp.grid(row=0, column=3, sticky="w", padx=4)

    ttk.Label(opt_frame, text="最大長辺 (px):").grid(row=0, column=4, sticky="w", padx=4)
    edge_var = tk.IntVar(value=1920)
    edge_sp = ttk.Spinbox(opt_frame, from_=64, to=20000, textvariable=edge_var, width=8)
    edge_sp.grid(row=0, column=5, sticky="w", padx=4)

    def on_profile_change(_=None):
        label = profile_var.get()
        if label in PROFILES:
            edge, q = PROFILES[label]
            edge_var.set(edge)
            quality_var.set(q)
            quality_sp.configure(state="disabled")
            edge_sp.configure(state="disabled")
        else:
            quality_sp.configure(state="normal")
            edge_sp.configure(state="normal")

    profile_cb.bind("<<ComboboxSelected>>", on_profile_change)
    on_profile_change()
    ttk.Label(
        opt_frame,
        text="※カスタムを選ぶと品質と長辺を直接入力できます。",
    ).grid(row=1, column=0, columnspan=6, sticky="w", padx=4, pady=(0, 3))

    out_frame = ttk.LabelFrame(root, text="出力方法")
    ttk.Label(out_frame, text="圧縮版: 元の名前・元の場所に保存（上書き）").grid(
        row=0, column=0, sticky="w", padx=4, pady=2
    )
    ttk.Label(out_frame, text="原本: 「[original]_元の名前」にリネームして同じ場所へ保持").grid(
        row=1, column=0, sticky="w", padx=4, pady=2
    )
    ttk.Label(out_frame, text="※圧縮効果が無いファイルは変更しません。").grid(
        row=2, column=0, sticky="w", padx=4, pady=(0, 3)
    )

    run_frame = ttk.Frame(root)
    progress = ttk.Progressbar(run_frame, mode="determinate")
    progress.pack(side="left", fill="x", expand=True, padx=(0, 8))
    run_btn = ttk.Button(run_frame, text="圧縮実行")
    run_btn.pack(side="right")

    log = tk.Text(root, height=5, state="disabled")
    log.pack(side="bottom", fill="x", padx=8, pady=(0, 8))
    run_frame.pack(side="bottom", fill="x", padx=8, pady=4, after=log)
    out_frame.pack(side="bottom", fill="x", padx=8, pady=6, after=run_frame)
    opt_frame.pack(side="bottom", fill="x", padx=8, pady=6, after=out_frame)
    hint_label.pack(side="bottom", fill="x", padx=10, pady=(2, 0), after=opt_frame)
    btn_frame.pack(side="bottom", fill="x", padx=8, pady=(0, 2), after=hint_label)
    list_frame.pack(side="top", fill="both", expand=True, padx=8, pady=6)

    root.update_idletasks()
    req_w = root.winfo_reqwidth() + 8
    req_h = root.winfo_reqheight() + 8
    scr_w = root.winfo_screenwidth()
    scr_h = root.winfo_screenheight()
    win_w = min(req_w, scr_w)
    win_h = min(req_h, max(420, scr_h - 60))
    root.geometry(f"{win_w}x{win_h}")
    root.minsize(min(720, scr_w), min(480, scr_h))

    def log_line(text):
        log.configure(state="normal")
        log.insert("end", text + "\n")
        log.see("end")
        log.configure(state="disabled")

    def worker(job_files, label, edge, q):
        def cb(done, total, src, status, old, new):
            msg_queue.put(("progress", done, total, src, status))
        try:
            results = run_batch(job_files, label, edge, q, cb)
            msg_queue.put(("done", results))
        except Exception as e:
            msg_queue.put(("fatal", str(e)))

    def poll_queue():
        nonlocal running
        try:
            while True:
                msg = msg_queue.get_nowait()
                if msg[0] == "progress":
                    _, done, total, src, status = msg
                    progress.configure(maximum=total, value=done)
                    if src in files:
                        tree.set(src, "result", status)
                    log_line(f"[{done}/{total}] {Path(src).name}: {status}")
                elif msg[0] == "done":
                    results = msg[1]
                    ok = [r for r in results if r["new"] is not None]
                    saved = sum(r["old"] - r["new"] for r in ok)
                    log_line(f"完了: {len(ok)}/{len(results)} 件圧縮、合計 {fmt_size(saved)} 削減")
                    running = False
                    run_btn.configure(state="normal")
                elif msg[0] == "fatal":
                    log_line("エラー: " + msg[1])
                    running = False
                    run_btn.configure(state="normal")
        except queue.Empty:
            pass
        root.after(100, poll_queue)

    def start():
        nonlocal running
        if running:
            return
        if not files:
            messagebox.showwarning("注意", "ファイルを追加してください。")
            return
        try:
            q = int(quality_var.get())
            edge = int(edge_var.get())
            if not (1 <= q <= 100) or edge < 64:
                raise ValueError
        except (ValueError, tk.TclError):
            messagebox.showwarning("注意", "品質は1〜100、長辺は64以上の数値で入力してください。")
            return
        label = profile_var.get()
        running = True
        run_btn.configure(state="disabled")
        progress.configure(value=0)
        log_line(f"開始: {len(files)} 件 / プリセット={label} / 品質={q} / 長辺={edge}px")
        threading.Thread(
            target=worker,
            args=(list(files), label, edge, q),
            daemon=True,
        ).start()

    run_btn.configure(command=start)
    root.after(100, poll_queue)
    root.mainloop()


def main():
    missing = []
    try:
        import tkinter  # noqa: F401
    except ImportError:
        missing.append("tkinter")
    if pikepdf is None:
        missing.append("pikepdf")
    if missing:
        print("必要なコンポーネントが不足しています:")
        for component in missing:
            print("  - " + component)
        sys.exit(1)
    launch_gui()


if __name__ == "__main__":
    main()
