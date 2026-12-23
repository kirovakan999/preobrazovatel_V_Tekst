# -*- coding: utf-8 -*-
import os

# --- Настройки сети/зеркала ДО импорта библиотек ---
os.environ.setdefault("HF_ENDPOINT", "https://hf-mirror.com")
os.environ.setdefault("HF_HUB_DISABLE_XET", "1")

import sys
import re
import json
import csv
import html
import shutil
import queue
import tempfile
import threading
import subprocess
import customtkinter as ctk
from tkinter import filedialog, messagebox

# --- Опциональные библиотеки ---
try:
    from PIL import Image
except ImportError:
    Image = None

try:
    import imageio_ffmpeg
    try:
        _ffmpeg_dir = os.path.dirname(imageio_ffmpeg.get_ffmpeg_exe())
        if _ffmpeg_dir not in os.environ.get("PATH", ""):
            os.environ["PATH"] = _ffmpeg_dir + os.pathsep + os.environ.get("PATH", "")
    except Exception:
        pass
except ImportError:
    imageio_ffmpeg = None

try:
    from docx import Document
except ImportError:
    Document = None

try:
    import openpyxl
except ImportError:
    openpyxl = None

try:
    from reportlab.pdfgen import canvas as pdf_canvas
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import getSampleStyleSheet
    from reportlab.platypus import SimpleDocTemplate, Paragraph
    from reportlab.lib.units import cm
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    HAS_REPORTLAB = True
except ImportError:
    HAS_REPORTLAB = False

try:
    from pypdf import PdfReader
except ImportError:
    PdfReader = None

try:
    from tkinterdnd2 import TkinterDnD, DND_FILES
    HAS_DND = True
except ImportError:
    HAS_DND = False
    DND_FILES = None


VIDEO_EXT = {".mp4", ".mkv", ".avi", ".mov", ".webm", ".flv", ".wmv", ".m4v"}
AUDIO_EXT = {".mp3", ".wav", ".ogg", ".flac", ".m4a", ".aac", ".wma"}
IMAGE_EXT = {".png", ".jpg", ".jpeg", ".webp", ".bmp", ".gif", ".tiff", ".tif", ".ico"}
TEXT_EXT = {".txt", ".md", ".csv", ".json", ".html", ".htm", ".docx", ".xlsx", ".pdf"}

TARGETS = {
    "video": ["mp4", "mkv", "avi", "webm", "mov", "mp3", "wav", "ogg", "gif",
              "txt (распознать речь)", "srt (субтитры)"],
    "audio": ["mp3", "wav", "ogg", "flac", "m4a", "aac",
              "txt (распознать речь)", "srt (субтитры)"],
    "image": ["png", "jpg", "webp", "bmp", "gif", "tiff", "ico", "pdf"],
    "text":  ["txt", "md", "html", "json", "csv", "docx", "xlsx", "pdf"],
}


def get_category(ext):
    ext = ext.lower()
    if ext in VIDEO_EXT: return "video"
    if ext in AUDIO_EXT: return "audio"
    if ext in IMAGE_EXT: return "image"
    if ext in TEXT_EXT:  return "text"
    return "unknown"


def get_ffmpeg():
    if not imageio_ffmpeg:
        raise RuntimeError("Установите: pip install imageio-ffmpeg")
    return imageio_ffmpeg.get_ffmpeg_exe()


_PDF_FONT = None
def get_pdf_font():
    global _PDF_FONT
    if _PDF_FONT: return _PDF_FONT
    for p in [
        r"C:\Windows\Fonts\arial.ttf",
        r"C:\Windows\Fonts\DejaVuSans.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
        "/Library/Fonts/Arial.ttf",
    ]:
        if os.path.exists(p):
            try:
                pdfmetrics.registerFont(TTFont("UniFont", p))
                _PDF_FONT = "UniFont"
                return _PDF_FONT
            except Exception:
                pass
    _PDF_FONT = "Helvetica"
    return _PDF_FONT


def convert_image(src, target_ext, dst):
    if not Image:
        raise RuntimeError("Установите: pip install pillow")
    img = Image.open(src)
    ext = target_ext.lower()
    if ext == "pdf":
        if img.mode in ("RGBA", "P"): img = img.convert("RGB")
        img.save(dst, "PDF")
        return
    if ext in ("jpg", "jpeg", "bmp"):
        if img.mode in ("RGBA", "P"): img = img.convert("RGB")
        img.save(dst)
        return
    if ext == "ico":
        img.save(dst, format="ICO", sizes=[(256, 256)])
        return
    img.save(dst)


def convert_media(src, target_ext, dst):
    ffmpeg = get_ffmpeg()
    ext = target_ext.lower()
    if ext == "gif":
        cmd = [ffmpeg, "-y", "-i", src, "-vf", "fps=10,scale=480:-1:flags=lanczos", dst]
    elif ext in ("mp3", "wav", "ogg", "flac", "m4a", "aac"):
        cmd = [ffmpeg, "-y", "-i", src, "-vn", dst]
    else:
        cmd = [ffmpeg, "-y", "-i", src, dst]
    r = subprocess.run(cmd, capture_output=True, text=True)
    if r.returncode != 0:
        raise RuntimeError(f"FFmpeg: {r.stderr[-500:]}")


def _srt_time(t):
    h = int(t // 3600)
    m = int((t % 3600) // 60)
    s = int(t % 60)
    ms = int((t - int(t)) * 1000)
    return f"{h:02d}:{m:02d}:{s:02d},{ms:03d}"


def media_to_text(src, target, dst, progress_cb=None):
    # 1. Извлекаем чистый WAV через FFmpeg
    if progress_cb: progress_cb("Извлечение аудио...", 0.05)
    ffmpeg = get_ffmpeg()
    tmp_wav = os.path.join(tempfile.gettempdir(), f"whisper_tmp_{os.getpid()}.wav")
    try:
        cmd = [ffmpeg, "-y", "-i", src, "-vn", "-acodec", "pcm_s16le",
               "-ar", "16000", "-ac", "1", tmp_wav]
        r = subprocess.run(cmd, capture_output=True, text=True)
        if r.returncode != 0 or not os.path.exists(tmp_wav):
            raise RuntimeError(f"Не удалось извлечь аудио:\n{r.stderr[-400:]}")

        # 2. Загружаем модель
        if progress_cb: progress_cb("Загрузка модели распознавания...", 0.15)
        from faster_whisper import WhisperModel
        model = WhisperModel("base", device="cpu", compute_type="int8")

        # 3. Распознаём по сегментам с обновлением прогресса
        if progress_cb: progress_cb("Распознавание речи...", 0.2)
        segments, info = model.transcribe(tmp_wav, beam_size=5)
        total_dur = info.duration or 1.0

        is_srt = target.startswith("srt")
        with open(dst, "w", encoding="utf-8") as f:
            for i, s in enumerate(segments, 1):
                if is_srt:
                    f.write(f"{i}\n{_srt_time(s.start)} --> {_srt_time(s.end)}\n"
                            f"{s.text.strip()}\n\n")
                else:
                    f.write(s.text.strip() + "\n")
                if progress_cb:
                    frac = min(0.98, 0.2 + 0.78 * (s.end / total_dur))
                    progress_cb(f"Распознано {int(s.end)} / {int(total_dur)} сек...", frac)
    finally:
        if os.path.exists(tmp_wav):
            try: os.remove(tmp_wav)
            except Exception: pass


def read_text_file(path, ext):
    ext = ext.lower()
    if ext in (".txt", ".md", ".csv", ".json"):
        with open(path, "r", encoding="utf-8", errors="ignore") as f:
            return f.read()
    if ext in (".html", ".htm"):
        with open(path, "r", encoding="utf-8", errors="ignore") as f:
            raw = f.read()
        text = re.sub(r"<script.*?</script>|<style.*?</style>", "", raw, flags=re.S | re.I)
        text = re.sub(r"<[^>]+>", "\n", text)
        return html.unescape(text)
    if ext == ".docx":
        if not Document: raise RuntimeError("pip install python-docx")
        return "\n".join(p.text for p in Document(path).paragraphs)
    if ext == ".xlsx":
        if not openpyxl: raise RuntimeError("pip install openpyxl")
        wb = openpyxl.load_workbook(path, data_only=True)
        lines = []
        for ws in wb.worksheets:
            for row in ws.iter_rows(values_only=True):
                lines.append("\t".join("" if c is None else str(c) for c in row))
        return "\n".join(lines)
    if ext == ".pdf":
        if not PdfReader: raise RuntimeError("pip install pypdf")
        return "\n".join((p.extract_text() or "") for p in PdfReader(path).pages)
    raise RuntimeError("Неподдерживаемый формат")


def text_to_pdf(text, dst):
    if not HAS_REPORTLAB: raise RuntimeError("pip install reportlab")
    font = get_pdf_font()
    doc = SimpleDocTemplate(dst, pagesize=A4,
                            leftMargin=2 * cm, rightMargin=2 * cm,
                            topMargin=2 * cm, bottomMargin=2 * cm)
    style = getSampleStyleSheet()["Normal"]
    style.fontName = font
    style.fontSize = 11
    style.leading = 14
    story = []
    for line in text.splitlines() or [""]:
        esc = line.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
        story.append(Paragraph(esc or "&nbsp;", style))
    doc.build(story)


def save_text_result(text, target_ext, dst):
    ext = target_ext.lower()
    if ext in ("txt", "md"):
        with open(dst, "w", encoding="utf-8") as f: f.write(text)
    elif ext == "html":
        esc = html.escape(text).replace("\n", "<br>\n")
        with open(dst, "w", encoding="utf-8") as f:
            f.write(f"<!DOCTYPE html><html><head><meta charset='utf-8'></head>"
                    f"<body>{esc}</body></html>")
    elif ext == "json":
        with open(dst, "w", encoding="utf-8") as f:
            json.dump({"text": text}, f, ensure_ascii=False, indent=2)
    elif ext == "csv":
        with open(dst, "w", encoding="utf-8-sig", newline="") as f:
            w = csv.writer(f); w.writerow(["Строка"])
            for line in text.splitlines(): w.writerow([line])
    elif ext == "docx":
        if not Document: raise RuntimeError("pip install python-docx")
        d = Document()
        for line in text.splitlines(): d.add_paragraph(line)
        d.save(dst)
    elif ext == "xlsx":
        if not openpyxl: raise RuntimeError("pip install openpyxl")
        wb = openpyxl.Workbook(); ws = wb.active; ws.append(["Строка"])
        for line in text.splitlines(): ws.append([line])
        wb.save(dst)
    elif ext == "pdf":
        text_to_pdf(text, dst)
    else:
        raise RuntimeError(f"Неизвестный формат: {ext}")


def _find_soffice():
    for name in ("soffice", "libreoffice"):
        p = shutil.which(name)
        if p: return p
    for path in (
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
    ):
        if os.path.exists(path): return path
    return None


def docx_to_pdf(src, dst):
    soffice = _find_soffice()
    if soffice:
        try:
            outdir = os.path.dirname(dst) or "."
            subprocess.run([soffice, "--headless", "--convert-to", "pdf",
                            "--outdir", outdir, src],
                           capture_output=True, text=True, timeout=180)
            produced = os.path.join(outdir, os.path.splitext(os.path.basename(src))[0] + ".pdf")
            if os.path.exists(produced):
                if os.path.abspath(produced) != os.path.abspath(dst):
                    if os.path.exists(dst): os.remove(dst)
                    os.replace(produced, dst)
                return
        except Exception: pass
    try:
        from docx2pdf import convert as d2p
        d2p(src, dst); return
    except ImportError: pass
    except Exception: pass
    if Document:
        text = "\n".join(p.text for p in Document(src).paragraphs)
        text_to_pdf(text, dst); return
    raise RuntimeError("Нужен LibreOffice или MS Word + docx2pdf")


def pdf_to_docx(src, dst):
    try: from pdf2docx import Converter
    except ImportError: raise RuntimeError("pip install pdf2docx")
    cv = Converter(src)
    try: cv.convert(dst)
    finally: cv.close()


def open_in_explorer(path):
    try:
        if os.name == "nt":
            subprocess.Popen(["explorer", "/select,", os.path.normpath(path)])
        elif sys.platform == "darwin":
            subprocess.Popen(["open", "-R", path])
        else:
            subprocess.Popen(["xdg-open", os.path.dirname(path)])
    except Exception:
        pass


# ---------- КРАСИВОЕ ОКНО С ФОНОВЫМ ПОТОКОМ ----------
class ConverterApp:
    def __init__(self, root):
        self.root = root
        self.file_path = None
        self.category = None
        self.ui_queue = queue.Queue()
        self.is_busy = False

        header = ctk.CTkFrame(root, fg_color="transparent")
        header.pack(fill="x", padx=28, pady=(22, 6))
        ctk.CTkLabel(header, text="Универсальный преобразователь",
                     font=ctk.CTkFont(size=22, weight="bold")).pack()
        ctk.CTkLabel(header, text="Видео • Аудио • Документы • Изображения",
                     font=ctk.CTkFont(size=12), text_color="#9AA3AF").pack(pady=(2, 0))

        self.drop = ctk.CTkFrame(root, height=190, corner_radius=18,
                                  border_width=2, border_color="#3B8ED0",
                                  fg_color=("#E8F2FC", "#1B2A3A"))
        self.drop.pack(fill="x", padx=28, pady=(14, 10))
        self.drop.pack_propagate(False)

        self.drop_icon = ctk.CTkLabel(self.drop, text="📁", font=ctk.CTkFont(size=58))
        self.drop_icon.pack(pady=(26, 4))
        self.drop_title = ctk.CTkLabel(self.drop, text="Перетащите файл сюда",
                                        font=ctk.CTkFont(size=15, weight="bold"))
        self.drop_title.pack()
        self.drop_hint = ctk.CTkLabel(self.drop,
                                       text="или кликните — откроется выбор файла",
                                       font=ctk.CTkFont(size=11), text_color="#9AA3AF")
        self.drop_hint.pack(pady=(2, 0))

        for w in (self.drop, self.drop_icon, self.drop_title, self.drop_hint):
            w.bind("<Button-1>", lambda e: self.choose_file())
            try: w.configure(cursor="hand2")
            except Exception: pass

        if HAS_DND:
            try:
                self.drop.drop_target_register(DND_FILES)
                self.drop.dnd_bind("<<Drop>>", self.on_drop)
            except Exception as e:
                print("DnD:", e)

        self.file_card = ctk.CTkFrame(root, corner_radius=14,
                                       fg_color=("#E6F4EA", "#1E3A2F"))
        self.file_name = ctk.CTkLabel(self.file_card, text="",
                                       font=ctk.CTkFont(size=14, weight="bold"), anchor="w")
        self.file_info = ctk.CTkLabel(self.file_card, text="",
                                       font=ctk.CTkFont(size=12),
                                       text_color="#9AA3AF", anchor="w")
        self.file_name.pack(fill="x", padx=16, pady=(12, 2))
        self.file_info.pack(fill="x", padx=16, pady=(0, 12))

        self.format_container = ctk.CTkFrame(root, fg_color="transparent")
        self.format_container.pack(fill="x", padx=28, pady=(8, 0))
        ctk.CTkLabel(self.format_container, text="Во что преобразовать?",
                     font=ctk.CTkFont(size=13, weight="bold"), anchor="w").pack(fill="x", pady=(0, 6))
        self.format_var = ctk.StringVar(value="—")
        self.format_combo = ctk.CTkComboBox(
            self.format_container, values=["—"],
            variable=self.format_var, state="readonly",
            height=44, corner_radius=10, font=ctk.CTkFont(size=13))
        self.format_combo.pack(fill="x")

        self.convert_btn = ctk.CTkButton(
            root, text="ПРЕОБРАЗОВАТЬ", height=54, corner_radius=12,
            font=ctk.CTkFont(size=15, weight="bold"),
            command=self.convert, state="disabled",
            fg_color="#3B8ED0", hover_color="#2E77B5")
        self.convert_btn.pack(fill="x", padx=28, pady=(18, 10))

        self.progress = ctk.CTkProgressBar(root, height=6, corner_radius=3)
        self.progress.pack(fill="x", padx=28, pady=(0, 6))
        self.progress.set(0)

        self.status = ctk.CTkLabel(root, text="Файл не выбран",
                                    font=ctk.CTkFont(size=12), text_color="#9AA3AF")
        self.status.pack(pady=(0, 16))

        self.root.bind("<Control-v>", self.paste_path)
        self.root.after(100, self._poll_queue)

    def _poll_queue(self):
        try:
            while True:
                fn, args = self.ui_queue.get_nowait()
                fn(*args)
        except queue.Empty:
            pass
        self.root.after(100, self._poll_queue)

    def _ui_call(self, fn, *args):
        self.ui_queue.put((fn, args))

    def _set_progress_ui(self, text, frac):
        self.status.configure(text=text, text_color="#FFA726")
        self.progress.set(frac)

    def paste_path(self, event=None):
        if self.is_busy: return
        try:
            text = self.root.clipboard_get().strip().strip('"')
            if os.path.isfile(text): self.set_file(text)
        except Exception: pass

    def on_drop(self, event):
        if self.is_busy: return
        raw = event.data.strip()
        if raw.startswith("{"): raw = raw[1:-1]
        path = raw.split("} {")[0].strip("{}")
        if os.path.isfile(path): self.set_file(path)

    def choose_file(self):
        if self.is_busy: return
        p = filedialog.askopenfilename(title="Выберите файл")
        if p: self.set_file(p)

    def set_file(self, path):
        ext = os.path.splitext(path)[1].lower()
        cat = get_category(ext)
        if cat == "unknown":
            messagebox.showwarning("Не поддерживается", f"Формат {ext or '?'} не поддерживается")
            return
        self.file_path = path
        self.category = cat

        size = os.path.getsize(path)
        size_str = (f"{size/1024:.1f} КБ" if size < 1024*1024 else f"{size/1024/1024:.1f} МБ")
        names = {"video": "🎬 Видео", "audio": "🎵 Аудио",
                 "image": "🖼 Изображение", "text": "📄 Документ"}
        self.file_name.configure(text=os.path.basename(path))
        self.file_info.configure(text=f"{names[cat]} • {ext[1:].upper()} • {size_str}")

        if not self.file_card.winfo_ismapped():
            self.file_card.pack(fill="x", padx=28, pady=(0, 4), before=self.format_container)

        src_no_dot = ext.lstrip(".")
        targets = [t for t in TARGETS[cat]
                   if not (t == src_no_dot or t.startswith(src_no_dot + " "))]
        if not targets: targets = ["—"]
        self.format_combo.configure(values=targets)
        self.format_var.set(targets[0])

        self.convert_btn.configure(state="normal")
        self.progress.set(0)
        self.status.configure(text="✓ Файл готов. Нажмите «ПРЕОБРАЗОВАТЬ»", text_color="#4CAF50")

    def convert(self):
        if self.is_busy or not self.file_path: return
        target = self.format_var.get()
        if target in ("—", ""):
            messagebox.showwarning("Внимание", "Выберите формат!")
            return

        src_ext = os.path.splitext(self.file_path)[1].lower()
        cat = self.category

        if target.startswith("txt"):
            te = ".txt"
        elif target.startswith("srt"):
            te = ".srt"
        else:
            te = "." + target

        # --- АВТОСОХРАНЕНИЕ РЯДОМ С ИСХОДНЫМ ФАЙЛОМ ---
        base = os.path.splitext(self.file_path)[0]
        dst = base + te
        if os.path.exists(dst):
            i = 1
            while os.path.exists(f"{base}_{i}{te}"):
                i += 1
            dst = f"{base}_{i}{te}"

        self.is_busy = True
        self.convert_btn.configure(state="disabled")
        self.progress.set(0.02)
        self.status.configure(text="Подготовка...", text_color="#FFA726")

        def worker():
            def prog(text, frac):
                self._ui_call(self._set_progress_ui, text, frac)
            try:
                if src_ext == ".docx" and target == "pdf":
                    docx_to_pdf(self.file_path, dst)
                elif src_ext == ".pdf" and target == "docx":
                    pdf_to_docx(self.file_path, dst)
                elif cat in ("video", "audio") and (target.startswith("txt") or target.startswith("srt")):
                    media_to_text(self.file_path, target, dst, progress_cb=prog)
                elif cat in ("video", "audio"):
                    convert_media(self.file_path, target, dst)
                elif cat == "image":
                    convert_image(self.file_path, target, dst)
                elif cat == "text":
                    text = read_text_file(self.file_path, src_ext)
                    save_text_result(text, target, dst)
                else:
                    raise RuntimeError("Не поддерживается")
                self._ui_call(self._on_success, dst)
            except Exception as e:
                self._ui_call(self._on_error, str(e))

        threading.Thread(target=worker, daemon=True).start()

    def _on_success(self, dst):
        self.is_busy = False
        self.progress.set(1)
        self.status.configure(text=f"✓ Готово! Сохранено: {os.path.basename(dst)}",
                              text_color="#4CAF50")
        self.convert_btn.configure(state="normal")
        open_in_explorer(dst)
        messagebox.showinfo("Успех", f"Файл сохранён автоматически:\n{dst}\n\nПапка открыта.")

    def _on_error(self, err):
        self.is_busy = False
        self.progress.set(0)
        self.status.configure(text=f"✗ Ошибка: {err[:70]}", text_color="#E53935")
        self.convert_btn.configure(state="normal")
        messagebox.showerror("Ошибка", err)


# ---------- Запуск ----------
if HAS_DND:
    class DnDCTk(ctk.CTk, TkinterDnD.DnDWrapper):
        def __init__(self, *args, **kwargs):
            super().__init__(*args, **kwargs)
            try:
                self.TkdndVersion = TkinterDnD._require(self)
            except Exception:
                pass
    AppRoot = DnDCTk
else:
    AppRoot = ctk.CTk

if __name__ == "__main__":
    ctk.set_appearance_mode("dark")
    ctk.set_default_color_theme("blue")
    root = AppRoot()
    root.title("Универсальный преобразователь")
    root.geometry("620x740")
    root.resizable(False, False)
    ConverterApp(root)
    root.mainloop()