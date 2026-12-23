# -*- coding: utf-8 -*- тут ничего не трогай
import os

# --- Зеркало HuggingFace (актуально для РФ) и настройки офлайн-кэша ---
os.environ.setdefault("HF_ENDPOINT", "https://hf-mirror.com")
os.environ.setdefault("HF_HUB_DISABLE_XET", "1")
os.environ.setdefault("HF_HUB_DISABLE_SYMLINKS_WARNING", "1")

import re, json, csv, html, shutil, subprocess, threading, logging, sys, queue
import tempfile
import customtkinter as ctk
from tkinter import filedialog, messagebox

# --- Опциональные библиотеки ---
try:
    from PIL import Image, ImageDraw, ImageTk, ImageFont
    HAS_PIL = True
except ImportError:
    HAS_PIL = False
try:
    import imageio_ffmpeg
    try:
        _ffmpeg_dir = os.path.dirname(imageio_ffmpeg.get_ffmpeg_exe())
        if _ffmpeg_dir not in os.environ.get("PATH", ""):
            os.environ["PATH"] = (_ffmpeg_dir + os.pathsep +
                                  os.environ.get("PATH", ""))
    except Exception:
        pass
except ImportError:
    imageio_ffmpeg = None
try: from docx import Document
except ImportError: Document = None
try: import openpyxl
except ImportError: openpyxl = None
try:
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import getSampleStyleSheet
    from reportlab.platypus import SimpleDocTemplate, Paragraph
    from reportlab.lib.units import cm
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    HAS_REPORTLAB = True
except ImportError: HAS_REPORTLAB = False
try: from pypdf import PdfReader
except ImportError: PdfReader = None

try:
    from tkinterdnd2 import TkinterDnD, DND_FILES
    HAS_DND = True
except ImportError:
    HAS_DND = False
    DND_FILES = None


# ---------- Настройки и логи ----------
APP_DIR = os.path.join(
    os.environ.get("APPDATA") or os.path.expanduser("~"),
    "UniversalConverter")
os.makedirs(APP_DIR, exist_ok=True)
SETTINGS_PATH = os.path.join(APP_DIR, "settings.json")
LOG_PATH = os.path.join(APP_DIR, "converter.log")
THEME_PATH = os.path.join(APP_DIR, "violet_theme.json")

DEFAULT_SETTINGS = {
    "theme": "dark",                 # dark | light | system
    "whisper_model": "base",         # tiny | base | small | medium
    "output_dir": "",
    "open_folder_after": True,
    "recent_files": [],
    "last_target": {},
}

THEME_LABELS = {
    "dark": "🌙 Тёмная",
    "light": "☀️ Светлая",
    "system": "💻 Как в системе",
}
THEME_REVERSE = {v: k for k, v in THEME_LABELS.items()}

MODEL_LABELS = {
    "tiny": "Крошечная (tiny) — очень быстро",
    "base": "Базовая (base) — оптимально",
    "small": "Средняя (small) — точнее",
    "medium": "Большая (medium) — максимум качества",
}
MODEL_REVERSE = {v: k for k, v in MODEL_LABELS.items()}

MODEL_DESCRIPTIONS = {
    "tiny": "~75 МБ • Самая быстрая, подходит для черновиков и коротких заметок.",
    "base": "~140 МБ • Лучший баланс скорости и точности. Рекомендуется по умолчанию.",
    "small": "~460 МБ • Заметно точнее на русском языке, но обрабатывает в 2–3 раза дольше.",
    "medium": "~1.5 ГБ • Максимальная точность, требует много времени и оперативной памяти.",
}

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s %(levelname)s %(message)s",
    handlers=[logging.FileHandler(LOG_PATH, encoding="utf-8"),
              logging.StreamHandler(sys.stdout)])
log = logging.getLogger("converter")


def ensure_custom_theme():
    """Создаёт фиолетово-сливовую тему на основе встроенной dark-blue (со всеми ключами)."""
    try:
        base_path = os.path.join(
            os.path.dirname(ctk.__file__), "assets", "themes", "dark-blue.json"
        )
        with open(base_path, "r", encoding="utf-8") as f:
            theme = json.load(f)
    except Exception as e:
        log.warning("Не удалось загрузить базовую тему: %s", e)
        try:
            ctk.set_default_color_theme("dark-blue")
        except Exception:
            pass
        return

    def upd(key, data):
        theme.setdefault(key, {}).update(data)

    upd("CTk", {"fg_color": ["#F6F4FA", "#14121D"]})
    upd("CTkToplevel", {"fg_color": ["#F6F4FA", "#14121D"]})

    upd("CTkFrame", {
        "corner_radius": 8,
        "border_width": 0,
        "fg_color": ["#F6F4FA", "#14121D"],
        "top_fg_color": ["#ECE8F5", "#211D30"],
        "border_color": ["#DDD6FE", "#2E2845"],
    })
    upd("CTkButton", {
        "corner_radius": 10,
        "border_width": 0,
        "fg_color": ["#8B5CF6", "#7C3AED"],
        "hover_color": ["#7C3AED", "#6D28D9"],
        "border_color": ["#8B5CF6", "#7C3AED"],
        "text_color": ["#FFFFFF", "#FFFFFF"],
        "text_color_disabled": ["#A1A1AA", "#6B6880"],
    })
    upd("CTkLabel", {
        "corner_radius": 0,
        "fg_color": "transparent",
        "text_color": ["#1E1B2E", "#F5F3FF"],
    })
    upd("CTkEntry", {
        "corner_radius": 10,
        "border_width": 1,
        "fg_color": ["#FFFFFF", "#1D192B"],
        "border_color": ["#D8CFF5", "#3B3259"],
        "text_color": ["#1E1B2E", "#F5F3FF"],
        "placeholder_text_color": ["#8E87A8", "#8B82A8"],
    })
    upd("CTkProgressBar", {
        "corner_radius": 4,
        "border_width": 0,
        "fg_color": ["#E5DFF7", "#262138"],
        "progress_color": ["#8B5CF6", "#A855F7"],
        "border_color": ["#E5DFF7", "#262138"],
    })
    upd("CTkOptionMenu", {
        "corner_radius": 10,
        "fg_color": ["#8B5CF6", "#7C3AED"],
        "button_color": ["#7C3AED", "#6D28D9"],
        "button_hover_color": ["#6D28D9", "#5B21B6"],
        "text_color": ["#FFFFFF", "#FFFFFF"],
        "text_color_disabled": ["#A1A1AA", "#6B6880"],
    })
    upd("CTkComboBox", {
        "corner_radius": 10,
        "border_width": 1,
        "fg_color": ["#FFFFFF", "#1D192B"],
        "border_color": ["#D8CFF5", "#3B3259"],
        "button_color": ["#8B5CF6", "#7C3AED"],
        "button_hover_color": ["#7C3AED", "#6D28D9"],
        "text_color": ["#1E1B2E", "#F5F3FF"],
        "text_color_disabled": ["#8E87A8", "#6B6880"],
    })
    upd("CTkSegmentedButton", {
        "corner_radius": 10,
        "border_width": 2,
        "fg_color": ["#E5DFF7", "#262138"],
        "selected_color": ["#8B5CF6", "#7C3AED"],
        "selected_hover_color": ["#7C3AED", "#6D28D9"],
        "unselected_color": ["#E5DFF7", "#262138"],
        "unselected_hover_color": ["#D8CFF5", "#342D4D"],
        "text_color": ["#1E1B2E", "#F5F3FF"],
        "text_color_disabled": ["#8E87A8", "#6B6880"],
    })
    upd("CTkSwitch", {
        "corner_radius": 1000,
        "border_width": 3,
        "button_length": 0,
        "fg_color": ["#D8CFF5", "#2E2845"],
        "progress_color": ["#8B5CF6", "#A855F7"],
        "button_color": ["#FFFFFF", "#F5F3FF"],
        "button_hover_color": ["#F5F3FF", "#FFFFFF"],
        "text_color": ["#1E1B2E", "#F5F3FF"],
        "text_color_disabled": ["#8E87A8", "#6B6880"],
    })
    upd("CTkScrollbar", {
        "corner_radius": 6,
        "border_width": 0,
        "fg_color": "transparent",
        "button_color": ["#C4B5FD", "#4C3D6E"],
        "button_hover_color": ["#8B5CF6", "#7C3AED"],
    })

    try:
        with open(THEME_PATH, "w", encoding="utf-8") as f:
            json.dump(theme, f, ensure_ascii=False, indent=2)
        ctk.set_default_color_theme(THEME_PATH)
    except Exception as e:
        log.warning("Не удалось применить тему: %s", e)
        try:
            ctk.set_default_color_theme("dark-blue")
        except Exception:
            pass


def load_settings():
    s = dict(DEFAULT_SETTINGS)
    try:
        with open(SETTINGS_PATH, "r", encoding="utf-8") as f:
            s.update(json.load(f))
    except Exception:
        pass
    if s.get("theme") in THEME_REVERSE:
        s["theme"] = THEME_REVERSE[s["theme"]]
    if s.get("whisper_model") in MODEL_REVERSE:
        s["whisper_model"] = MODEL_REVERSE[s["whisper_model"]]
    return s


def save_settings(s):
    try:
        with open(SETTINGS_PATH, "w", encoding="utf-8") as f:
            json.dump(s, f, ensure_ascii=False, indent=2)
    except Exception as e:
        log.warning("Не удалось сохранить настройки: %s", e)


VIDEO_EXT = {".mp4", ".mkv", ".avi", ".mov", ".webm", ".flv", ".wmv", ".m4v"}
AUDIO_EXT = {".mp3", ".wav", ".ogg", ".flac", ".m4a", ".aac", ".wma"}
IMAGE_EXT = {".png", ".jpg", ".jpeg", ".webp", ".bmp", ".gif", ".tiff", ".tif", ".ico"}
TEXT_EXT = {".txt", ".md", ".csv", ".json", ".html", ".htm", ".docx", ".xlsx", ".pdf"}

COMPRESS_TARGET = "сжать → MP4 (480p, CRF 28)"

TARGETS = {
    "video": [COMPRESS_TARGET, "mp4", "mkv", "avi", "webm", "mov",
              "mp3", "wav", "ogg", "gif",
              "txt (распознать речь)", "txt (с таймкодами)", "srt (субтитры)"],
    "audio": ["mp3", "wav", "ogg", "flac", "m4a", "aac",
              "txt (распознать речь)", "txt (с таймкодами)", "srt (субтитры)"],
    "image": ["png", "jpg", "webp", "bmp", "gif", "tiff", "ico", "pdf"],
    "text":  ["txt", "md", "html", "json", "csv", "docx", "xlsx", "pdf"],
}

QUICK_TARGETS = {
    "video": [COMPRESS_TARGET, "mp4", "mp3", "txt (распознать речь)", "srt (субтитры)"],
    "audio": ["txt (распознать речь)", "txt (с таймкодами)", "srt (субтитры)", "mp3", "wav"],
    "image": ["pdf", "jpg", "png", "webp", "ico"],
    "text":  ["pdf", "docx", "xlsx", "html", "txt"],
}

QUICK_LABELS = {
    COMPRESS_TARGET: "📉 Сжать MP4",
    "txt (распознать речь)": "📝 Текст",
    "txt (с таймкодами)": "⏱ С таймкодами",
    "srt (субтитры)": "💬 Субтитры",
    "mp4": "🎬 MP4",
    "mkv": "🎬 MKV",
    "mp3": "🎵 MP3",
    "wav": "🎵 WAV",
    "ogg": "🎵 OGG",
    "pdf": "📄 PDF",
    "docx": "📝 Word",
    "xlsx": "📊 Excel",
    "html": "🌐 HTML",
    "txt": "📄 TXT",
    "jpg": "🖼 JPG",
    "png": "🖼 PNG",
    "webp": "🎨 WEBP",
    "ico": "⭐ ICO",
}


class ConversionCancelled(Exception):
    pass


def get_category(ext):
    ext = ext.lower()
    if ext in VIDEO_EXT: return "video"
    if ext in AUDIO_EXT: return "audio"
    if ext in IMAGE_EXT: return "image"
    if ext in TEXT_EXT:  return "text"
    return "unknown"


def get_ffmpeg():
    if not imageio_ffmpeg: raise RuntimeError("Установите: pip install imageio-ffmpeg")
    return imageio_ffmpeg.get_ffmpeg_exe()


def get_media_duration(path):
    try:
        r = subprocess.run([get_ffmpeg(), "-i", path],
                           capture_output=True, text=True, timeout=60)
        m = re.search(r"Duration: (\d+):(\d+):(\d+(?:\.\d+)?)", r.stderr)
        if m:
            return int(m.group(1)) * 3600 + int(m.group(2)) * 60 + float(m.group(3))
    except Exception:
        pass
    return None


_PDF_FONT = None
def get_pdf_font():
    global _PDF_FONT
    if _PDF_FONT: return _PDF_FONT
    for p in [r"C:\Windows\Fonts\arial.ttf", r"C:\Windows\Fonts\DejaVuSans.ttf",
              "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
              "/Library/Fonts/Arial.ttf"]:
        if os.path.exists(p):
            try:
                pdfmetrics.registerFont(TTFont("UniFont", p))
                _PDF_FONT = "UniFont"; return _PDF_FONT
            except Exception: pass
    _PDF_FONT = "Helvetica"; return _PDF_FONT


def convert_image(src, target_ext, dst):
    if not Image: raise RuntimeError("Установите: pip install pillow")
    img = Image.open(src); ext = target_ext.lower()
    if ext == "pdf":
        if img.mode in ("RGBA", "P"): img = img.convert("RGB")
        img.save(dst, "PDF"); return
    if ext in ("jpg", "jpeg", "bmp"):
        if img.mode in ("RGBA", "P"): img = img.convert("RGB")
        img.save(dst); return
    if ext == "ico":
        img.save(dst, format="ICO", sizes=[(256, 256)]); return
    img.save(dst)


def convert_media(src, target_ext, dst, on_progress=None, cancel_event=None):
    ffmpeg = get_ffmpeg(); ext = target_ext.lower()
    if target_ext == COMPRESS_TARGET:
        tail = ["-i", src, "-vf", "scale=-2:480",
                "-c:v", "libx264", "-crf", "28", "-preset", "fast",
                "-c:a", "aac", "-b:a", "128k", dst]
    elif ext == "gif":
        tail = ["-i", src, "-vf", "fps=10,scale=480:-1:flags=lanczos", dst]
    elif ext in ("mp3", "wav", "ogg", "flac", "m4a", "aac"):
        tail = ["-i", src, "-vn", dst]
    else:
        tail = ["-i", src, dst]

    cmd = [ffmpeg, "-y", "-progress", "pipe:1", "-nostats", "-v", "error"] + tail
    proc = subprocess.Popen(cmd, stdout=subprocess.PIPE,
                            stderr=subprocess.PIPE, text=True)
    duration = get_media_duration(src)
    try:
        while True:
            line = proc.stdout.readline()
            if not line:
                break
            if cancel_event and cancel_event.is_set():
                proc.kill()
                raise ConversionCancelled("Конвертация отменена")
            m = re.match(r"out_time_(?:us|ms)=(\d+)", line)
            if m and on_progress and duration:
                t = int(m.group(1)) / 1_000_000
                on_progress(min(t / duration, 0.99))
        try:
            proc.wait(timeout=7200)
        except subprocess.TimeoutExpired:
            proc.kill()
            raise RuntimeError("FFmpeg: превышено время ожидания (2 часа)")
    finally:
        if proc.poll() is None:
            proc.kill()
    err = proc.stderr.read() if proc.stderr else ""
    if proc.returncode != 0:
        raise RuntimeError(f"FFmpeg: {(err or 'неизвестная ошибка')[-500:]}")


def _srt_time(t):
    h = int(t // 3600); m = int((t % 3600) // 60); s = int(t % 60)
    ms = int((t - int(t)) * 1000)
    return f"{h:02d}:{m:02d}:{s:02d},{ms:03d}"


def _clock_time(t):
    h = int(t // 3600); m = int((t % 3600) // 60); s = int(t % 60)
    return f"{h:02d}:{m:02d}:{s:02d}"


_WHISPER_MODELS = {}


def _model_is_cached(size):
    candidates = [
        os.path.join(os.path.expanduser("~"), ".cache", "huggingface", "hub",
                     f"models--Systran--faster-whisper-{size}"),
    ]
    if os.environ.get("HF_HOME"):
        candidates.append(os.path.join(os.environ["HF_HOME"], "hub",
                                       f"models--Systran--faster-whisper-{size}"))
    if os.environ.get("LOCALAPPDATA"):
        candidates.append(os.path.join(os.environ["LOCALAPPDATA"], "huggingface", "hub",
                                       f"models--Systran--faster-whisper-{size}"))
    for c in candidates:
        if os.path.isdir(c):
            for _, _, files in os.walk(c):
                if any(f.endswith(".bin") for f in files):
                    return True
    return False


def get_whisper_model(size=None):
    if size is None:
        size = load_settings().get("whisper_model", "base")
    if size not in _WHISPER_MODELS:
        from faster_whisper import WhisperModel
        if _model_is_cached(size):
            log.info("Загрузка модели Whisper '%s' из локального кэша (офлайн)", size)
            try:
                _WHISPER_MODELS[size] = WhisperModel(
                    size, device="cpu", compute_type="int8",
                    local_files_only=True
                )
                return _WHISPER_MODELS[size]
            except Exception as e:
                log.warning("Офлайн-загрузка не удалась (%s), пробуем через сеть...", e)
        log.info("Загрузка модели Whisper '%s' через сеть/зеркало...", size)
        _WHISPER_MODELS[size] = WhisperModel(size, device="cpu",
                                             compute_type="int8")
    return _WHISPER_MODELS[size]


def media_to_text(src, target, dst, on_progress=None, cancel_event=None):
    ffmpeg = get_ffmpeg()
    tmp_wav = os.path.join(tempfile.gettempdir(),
                           f"whisper_tmp_{os.getpid()}_{threading.get_ident()}.wav")
    try:
        if on_progress:
            on_progress(0.02, "Извлечение аудио...")
        r = subprocess.run(
            [ffmpeg, "-y", "-i", src, "-vn", "-acodec", "pcm_s16le",
             "-ar", "16000", "-ac", "1", tmp_wav],
            capture_output=True, text=True, timeout=3600)
        if r.returncode != 0 or not os.path.exists(tmp_wav):
            raise RuntimeError(f"Не удалось извлечь аудио:\n{r.stderr[-400:]}")
        if cancel_event and cancel_event.is_set():
            raise ConversionCancelled("Транскрибация отменена")

        if on_progress:
            on_progress(0.08, "Загрузка модели распознавания...")
        model = get_whisper_model()

        if on_progress:
            on_progress(0.15, "Распознавание речи...")
        segments, info = model.transcribe(tmp_wav, beam_size=5)
        total = info.duration or 1.0
        rows = []
        for s in segments:
            if cancel_event and cancel_event.is_set():
                raise ConversionCancelled("Транскрибация отменена")
            rows.append(s)
            if on_progress:
                frac = min(0.97, 0.15 + 0.82 * (s.end / total))
                on_progress(frac, f"Распознано {int(s.end)} / "
                                  f"{int(total)} сек...")

        is_srt = target.startswith("srt")
        with_timestamps = "таймкод" in target
        with open(dst, "w", encoding="utf-8") as f:
            if is_srt:
                for i, s in enumerate(rows, 1):
                    f.write(f"{i}\n{_srt_time(s.start)} --> "
                            f"{_srt_time(s.end)}\n{s.text.strip()}\n\n")
            elif with_timestamps:
                for s in rows:
                    f.write(f"[{_clock_time(s.start)}] {s.text.strip()}\n")
            else:
                for s in rows:
                    f.write(s.text.strip() + "\n")
    finally:
        try:
            if os.path.exists(tmp_wav):
                os.remove(tmp_wav)
        except Exception:
            pass


def read_text_auto(path):
    raw = open(path, "rb").read()
    for enc in ("utf-8-sig", "cp1251"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    return raw.decode("utf-8", errors="ignore")


def read_text_file(path, ext):
    ext = ext.lower()
    if ext in (".txt", ".md", ".csv", ".json"):
        return read_text_auto(path)
    if ext in (".html", ".htm"):
        raw = read_text_auto(path)
        text = re.sub(r"<script.*?</script>|<style.*?</style>", "", raw,
                      flags=re.S | re.I)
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
        text = "\n".join((p.extract_text() or "") for p in PdfReader(path).pages)
        if not text.strip():
            raise RuntimeError("В PDF нет текстового слоя (вероятно, это скан). "
                               "OCR не поддерживается")
        return text
    raise RuntimeError("Неподдерживаемый формат")


def text_to_pdf(text, dst):
    if not HAS_REPORTLAB: raise RuntimeError("pip install reportlab")
    font = get_pdf_font()
    doc = SimpleDocTemplate(dst, pagesize=A4,
                            leftMargin=2*cm, rightMargin=2*cm,
                            topMargin=2*cm, bottomMargin=2*cm)
    style = getSampleStyleSheet()["Normal"]; style.fontName = font
    style.fontSize = 11; style.leading = 14
    story = []
    for line in text.splitlines() or [""]:
        esc = line.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
        story.append(Paragraph(esc or "&nbsp;", style))
    doc.build(story)


def save_text_result(text, target_ext, dst):
    ext = target_ext.lower()
    if ext in ("txt", "md"):
        open(dst, "w", encoding="utf-8").write(text)
    elif ext == "html":
        esc = html.escape(text).replace("\n", "<br>\n")
        open(dst, "w", encoding="utf-8").write(
            f"<!DOCTYPE html><html><head><meta charset='utf-8'></head>"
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
    for path in (r"C:\Program Files\LibreOffice\program\soffice.exe",
                 r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
                 "/Applications/LibreOffice.app/Contents/MacOS/soffice"):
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
            produced = os.path.join(outdir,
                                    os.path.splitext(os.path.basename(src))[0] + ".pdf")
            if os.path.exists(produced):
                if os.path.abspath(produced) != os.path.abspath(dst):
                    if os.path.exists(dst): os.remove(dst)
                    os.replace(produced, dst)
                return
        except Exception as e:
            log.warning("LibreOffice не сработал: %s", e)
    try:
        from docx2pdf import convert as d2p
        d2p(src, dst)
        return
    except ImportError:
        pass
    except Exception as e:
        log.warning("docx2pdf не сработал: %s", e)
    raise RuntimeError("Не удалось сохранить форматирование: установите "
                       "LibreOffice или Microsoft Word")


def pdf_to_docx(src, dst):
    try: from pdf2docx import Converter
    except ImportError: raise RuntimeError("pip install pdf2docx")
    cv = Converter(src)
    try: cv.convert(dst)
    finally: cv.close()


def open_path(path):
    try:
        if sys.platform == "win32":
            os.startfile(path)
        else:
            subprocess.Popen(["xdg-open", path])
    except Exception as e:
        log.warning("Не удалось открыть %s: %s", path, e)


def open_in_explorer(path):
    try:
        if sys.platform == "win32":
            subprocess.Popen(["explorer", "/select,",
                              os.path.abspath(path)])
        else:
            open_path(os.path.dirname(os.path.abspath(path)))
    except Exception as e:
        log.warning("Не удалось открыть проводник: %s", e)


# ---------- НОВЫЙ ЛОГОТИП И ИКОНКА ----------
def _build_brand_image(size=256):
    """Рисует фиолетово-розовую иконку с папкой и искрой (без синего)."""
    if not HAS_PIL:
        return None
    img = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    grad = Image.new("RGBA", (size, size))
    px = grad.load()
    for y in range(size):
        for x in range(size):
            t = (x + y) / (2 * size)
            if t < 0.55:
                k = t / 0.55
                r = int(124 + (236 - 124) * k)
                g = int(58 + (72 - 58) * k)
                b = int(237 + (153 - 237) * k)
            else:
                k = (t - 0.55) / 0.45
                r = int(236 + (245 - 236) * k)
                g = int(72 + (158 - 72) * k)
                b = int(153 + (11 - 153) * k)
            px[x, y] = (r, g, b, 255)

    mask = Image.new("L", (size, size), 0)
    md = ImageDraw.Draw(mask)
    md.rounded_rectangle([8, 8, size - 8, size - 8], radius=56, fill=255)
    img.paste(grad, (0, 0), mask)

    d = ImageDraw.Draw(img)
    d.rounded_rectangle([52, 88, 204, 196], radius=22, fill=(255, 255, 255, 242))
    d.rounded_rectangle([52, 68, 112, 102], radius=14, fill=(255, 255, 255, 242))
    d.rounded_rectangle([72, 112, 184, 176], radius=12, fill=(124, 58, 237, 45))

    cx, cy, R, r = 182, 74, 34, 10
    star = [
        (cx, cy - R), (cx + r, cy - r),
        (cx + R, cy), (cx + r, cy + r),
        (cx, cy + R), (cx - r, cy + r),
        (cx - R, cy), (cx - r, cy - r),
    ]
    d.polygon(star, fill=(255, 245, 200, 255))
    cx2, cy2, R2, r2 = 148, 58, 14, 4
    star2 = [
        (cx2, cy2 - R2), (cx2 + r2, cy2 - r2),
        (cx2 + R2, cy2), (cx2 + r2, cy2 + r2),
        (cx2, cy2 + R2), (cx2 - r2, cy2 + r2),
        (cx2 - R2, cy2), (cx2 - r2, cy2 - r2),
    ]
    d.polygon(star2, fill=(255, 255, 255, 235))
    return img


def _setup_brand(root):
    if not HAS_PIL:
        return None, None
    try:
        icon_path = os.path.join(APP_DIR, "icon_violet.png")
        brand = _build_brand_image(256)
        if brand is None:
            return None, None
        brand.save(icon_path)
        tk_photo = ImageTk.PhotoImage(brand)
        root.iconphoto(True, tk_photo)
        header_img = ctk.CTkImage(light_image=brand, dark_image=brand, size=(44, 44))
        return tk_photo, header_img
    except Exception as e:
        log.warning("Иконка не установлена: %s", e)
        return None, None


# ---------- ГЛАВНОЕ ОКНО ----------
class ConverterApp:
    def __init__(self, root, header_logo_img=None):
        self.root = root
        self.settings = load_settings()
        self.file_paths = []
        self.category = None
        self._cancel = threading.Event()
        self._busy = False
        self._ui_queue = queue.Queue()
        self._pill_buttons = {}
        self._header_logo_img = header_logo_img

        wrapper = ctk.CTkFrame(root, fg_color="transparent")
        wrapper.pack(fill="both", expand=True, padx=28, pady=(20, 18))

        # ================= НИЖНЯЯ ПАНЕЛЬ =================
        bottom = ctk.CTkFrame(wrapper, fg_color="transparent")
        bottom.pack(side="bottom", fill="x", pady=(12, 0))

        self.progress = ctk.CTkProgressBar(bottom, height=8, corner_radius=4,
                                           progress_color=("#8B5CF6", "#A855F7"))
        self.progress.pack(fill="x", pady=(0, 8))
        self.progress.set(0)

        self.status = ctk.CTkLabel(bottom, text="Файлы ещё не выбраны",
                                    font=ctk.CTkFont(size=12),
                                    text_color="#9B93B8")
        self.status.pack(pady=(0, 10))

        btn_row = ctk.CTkFrame(bottom, fg_color="transparent")
        btn_row.pack(fill="x")

        self.convert_btn = ctk.CTkButton(
            btn_row, text="✨  ПРЕОБРАЗОВАТЬ", height=54, corner_radius=14,
            font=ctk.CTkFont(size=16, weight="bold"),
            command=self.convert, state="disabled",
            fg_color=("#8B5CF6", "#7C3AED"),
            hover_color=("#7C3AED", "#6D28D9"),
            text_color_disabled=("#9C96B2", "#6A6380"))
        self.convert_btn.pack(side="left", fill="x", expand=True)

        self.cancel_btn = ctk.CTkButton(
            btn_row, text="✕  ОТМЕНА", height=54, corner_radius=14,
            font=ctk.CTkFont(size=14, weight="bold"),
            command=self.cancel, fg_color="#F43F5E", hover_color="#E11D48")

        # ================= ШАПКА =================
        header = ctk.CTkFrame(wrapper, fg_color="transparent")
        header.pack(fill="x", pady=(0, 14))

        if self._header_logo_img is not None:
            logo = ctk.CTkLabel(header, image=self._header_logo_img, text="")
            logo.pack(side="left", padx=(0, 14))
        else:
            logo = ctk.CTkLabel(header, text="✨", width=54, height=54,
                                corner_radius=16,
                                fg_color=("#8B5CF6", "#7C3AED"),
                                text_color="#FFFFFF",
                                font=ctk.CTkFont(size=28, weight="bold"))
            logo.pack(side="left", padx=(0, 14))

        title_col = ctk.CTkFrame(header, fg_color="transparent")
        title_col.pack(side="left", fill="x", expand=True)
        ctk.CTkLabel(title_col, text="Универсальный преобразователь",
                     font=ctk.CTkFont(size=22, weight="bold")).pack(anchor="w")
        ctk.CTkLabel(title_col, text="Видео • Аудио • Документы • Изображения",
                     font=ctk.CTkFont(size=12),
                     text_color="#9B93B8").pack(anchor="w", pady=(2, 0))

        ctk.CTkButton(header, text="⚙", width=44, height=44,
                      corner_radius=12,
                      fg_color=("#EDE9FE", "#262138"),
                      hover_color=("#DDD6FE", "#332C4A"),
                      text_color=("#6D28D9", "#C4B5FD"),
                      font=ctk.CTkFont(size=20),
                      command=self.open_settings).pack(side="right")

        # Недавние файлы
        recent_row = ctk.CTkFrame(wrapper, fg_color="transparent")
        recent_row.pack(fill="x", pady=(0, 12))

        ctk.CTkLabel(recent_row, text="🕘",
                     font=ctk.CTkFont(size=15)).pack(side="left", padx=(0, 6))
        recent_values = [os.path.basename(p) for p in
                         self.settings.get("recent_files", [])]
        self.recent_var = ctk.StringVar(value="Недавние файлы…")
        self.recent_menu = ctk.CTkOptionMenu(
            recent_row, values=recent_values or ["—"],
            variable=self.recent_var, width=240, height=32,
            corner_radius=10,
            fg_color=("#EDE9FE", "#262138"),
            button_color=("#8B5CF6", "#7C3AED"),
            button_hover_color=("#7C3AED", "#6D28D9"),
            text_color=("#4C1D95", "#E9D5FF"),
            font=ctk.CTkFont(size=12),
            command=self._pick_recent)
        self.recent_menu.pack(side="left")

        self.out_info = ctk.CTkLabel(
            recent_row, text="", font=ctk.CTkFont(size=11),
            text_color="#8F87A8")
        self.out_info.pack(side="right")
        self._update_out_info()

        # ================= ЗОНА ЗАГРУЗКИ =================
        self.drop = ctk.CTkFrame(wrapper, height=205, corner_radius=20,
                                  border_width=2,
                                  border_color=("#C4B5FD", "#6D28D9"),
                                  fg_color=("#F5F3FF", "#1E1830"))
        self.drop.pack(fill="x", pady=(0, 12))
        self.drop.pack_propagate(False)

        icon_circle = ctk.CTkLabel(self.drop, text="📂", width=64, height=64,
                                   corner_radius=32,
                                   fg_color=("#EDE9FE", "#2C2345"),
                                   font=ctk.CTkFont(size=32))
        icon_circle.pack(pady=(16, 6))

        self.drop_title = ctk.CTkLabel(self.drop,
                                        text="Перетащите файлы сюда",
                                        font=ctk.CTkFont(size=17, weight="bold"))
        self.drop_title.pack()
        self.drop_hint = ctk.CTkLabel(self.drop,
                                       text="или нажмите, чтобы выбрать • можно несколько одного типа",
                                       font=ctk.CTkFont(size=11),
                                       text_color="#9188AD")
        self.drop_hint.pack(pady=(2, 8))

        cats_row = ctk.CTkFrame(self.drop, fg_color="transparent")
        cats_row.pack(pady=(0, 10))
        badges = [
            ("🎬 Видео", ("#FCE7F3", "#3A1D31"), ("#BE185D", "#F472B6")),
            ("🎵 Аудио", ("#D1FAE5", "#16332B"), ("#047857", "#34D399")),
            ("🖼 Фото", ("#FEF3C7", "#3A2A12"), ("#B45309", "#FBBF24")),
            ("📄 Документы", ("#EDE9FE", "#2B224A"), ("#6D28D9", "#C4B5FD")),
        ]
        for text, bg, fg in badges:
            ctk.CTkLabel(cats_row, text=text, corner_radius=12,
                         fg_color=bg, text_color=fg,
                         font=ctk.CTkFont(size=11, weight="bold"),
                         padx=10, pady=4).pack(side="left", padx=4)

        for w in (self.drop, icon_circle, self.drop_title, self.drop_hint):
            w.bind("<Button-1>", lambda e: self.choose_file())
            try: w.configure(cursor="hand2")
            except Exception: pass

        if HAS_DND:
            try:
                self.drop.drop_target_register(DND_FILES)
                self.drop.dnd_bind("<<Drop>>", self.on_drop)
            except Exception as e:
                log.warning("DnD: %s", e)

        # ================= КАРТОЧКА ФАЙЛА =================
        self.file_card = ctk.CTkFrame(wrapper, corner_radius=16,
                                       border_width=1,
                                       border_color=("#A7F3D0", "#285443"),
                                       fg_color=("#ECFDF5", "#182B24"))
        f_left = ctk.CTkFrame(self.file_card, fg_color="transparent")
        f_left.pack(side="left", fill="x", expand=True, padx=14, pady=12)

        self.file_badge = ctk.CTkLabel(f_left, text="📄", width=44, height=44,
                                       corner_radius=12,
                                       fg_color=("#D1FAE5", "#224236"),
                                       font=ctk.CTkFont(size=22))
        self.file_badge.pack(side="left", padx=(0, 12))

        f_text = ctk.CTkFrame(f_left, fg_color="transparent")
        f_text.pack(side="left", fill="x", expand=True)
        self.file_name = ctk.CTkLabel(f_text, text="",
                                       font=ctk.CTkFont(size=14, weight="bold"),
                                       anchor="w")
        self.file_name.pack(fill="x")
        self.file_info = ctk.CTkLabel(f_text, text="",
                                       font=ctk.CTkFont(size=12),
                                       text_color="#6BA58E", anchor="w")
        self.file_info.pack(fill="x", pady=(2, 0))

        self.clear_file_btn = ctk.CTkButton(
            self.file_card, text="✕", width=34, height=34, corner_radius=10,
            fg_color="transparent", hover_color=("#D1FAE5", "#254A3C"),
            text_color=("#3E7A64", "#9AD1BE"),
            font=ctk.CTkFont(size=14, weight="bold"),
            command=self.clear_files)
        self.clear_file_btn.pack(side="right", padx=10)

        # ================= КАРТОЧКА ФОРМАТА =================
        self.format_container = ctk.CTkFrame(
            wrapper, corner_radius=16, border_width=1,
            border_color=("#E2DBF7", "#2C2542"),
            fg_color=("#F3F0FA", "#1C1829"))
        self.format_container.pack(fill="x", pady=(0, 10))

        fmt_top = ctk.CTkFrame(self.format_container, fg_color="transparent")
        fmt_top.pack(fill="x", padx=16, pady=(14, 6))
        ctk.CTkLabel(fmt_top, text="🔄  Во что преобразовать?",
                     font=ctk.CTkFont(size=14, weight="bold")).pack(side="left")
        self.target_hint = ctk.CTkLabel(fmt_top, text="",
                                         font=ctk.CTkFont(size=11),
                                         text_color="#9188AD")
        self.target_hint.pack(side="right")

        self.format_var = ctk.StringVar(value="—")
        self.format_combo = ctk.CTkComboBox(
            self.format_container, values=["—"],
            variable=self.format_var, state="readonly",
            height=44, corner_radius=10,
            border_width=1,
            font=ctk.CTkFont(size=13),
            command=self._on_combo_select)
        self.format_combo.pack(fill="x", padx=16, pady=(0, 10))

        self.pills_frame = ctk.CTkFrame(self.format_container, fg_color="transparent")
        self.pills_frame.pack(fill="x", padx=16, pady=(0, 14))
        self.pills_placeholder = ctk.CTkLabel(
            self.pills_frame,
            text="Выберите файл — здесь появятся быстрые форматы",
            font=ctk.CTkFont(size=11), text_color="#9188AD")
        self.pills_placeholder.pack(anchor="w")

        self.root.bind("<Control-v>", self.paste_path)
        self.root.after(100, self._poll_queue)

    # ---------- Потокобезопасное обновление UI ----------
    def _ui_post(self, fn, *args, **kwargs):
        self._ui_queue.put((fn, args, kwargs))

    def _poll_queue(self):
        try:
            while True:
                fn, args, kwargs = self._ui_queue.get_nowait()
                fn(*args, **kwargs)
        except queue.Empty:
            pass
        self.root.after(100, self._poll_queue)

    def _update_out_info(self):
        d = self.settings.get("output_dir", "").strip()
        if d:
            self.out_info.configure(text=f"📂 Сохранение: {os.path.basename(d) or d}")
        else:
            self.out_info.configure(text="📂 Сохранение: рядом с файлом")

    # ---------- Быстрые плашки ----------
    def _rebuild_pills(self, available_targets):
        for w in self.pills_frame.winfo_children():
            w.destroy()
        self._pill_buttons.clear()

        if not available_targets or available_targets == ["—"]:
            self.pills_placeholder = ctk.CTkLabel(
                self.pills_frame,
                text="Выберите файл — здесь появятся быстрые форматы",
                font=ctk.CTkFont(size=11), text_color="#9188AD")
            self.pills_placeholder.pack(anchor="w")
            return

        quick = [t for t in QUICK_TARGETS.get(self.category, [])
                 if t in available_targets]
        if not quick:
            quick = available_targets[:5]

        for t in quick:
            label = QUICK_LABELS.get(t, f"→ {t.upper()}")
            btn = ctk.CTkButton(
                self.pills_frame, text=label, height=32, corner_radius=16,
                font=ctk.CTkFont(size=12, weight="bold"),
                fg_color=("#EDE9FE", "#27203A"),
                hover_color=("#DDD6FE", "#352C4E"),
                text_color=("#6D28D9", "#C4B5FD"),
                border_width=1,
                border_color=("#D8CFF5", "#3B3158"),
                command=lambda target=t: self._select_target(target))
            btn.pack(side="left", padx=(0, 6), pady=2)
            self._pill_buttons[t] = btn
        self._highlight_pill(self.format_var.get())

    def _highlight_pill(self, selected):
        for t, btn in self._pill_buttons.items():
            if t == selected:
                btn.configure(fg_color=("#8B5CF6", "#7C3AED"),
                              text_color="#FFFFFF",
                              hover_color=("#7C3AED", "#6D28D9"),
                              border_color=("#8B5CF6", "#7C3AED"))
            else:
                btn.configure(fg_color=("#EDE9FE", "#27203A"),
                              text_color=("#6D28D9", "#C4B5FD"),
                              hover_color=("#DDD6FE", "#352C4E"),
                              border_color=("#D8CFF5", "#3B3158"))

    def _select_target(self, target):
        if self._busy: return
        vals = list(self.format_combo.cget("values"))
        if target in vals:
            self.format_var.set(target)
            self._highlight_pill(target)

    def _on_combo_select(self, choice):
        self._highlight_pill(choice)

    # ---------- Файлы ----------
    def _refresh_recent(self):
        recents = self.settings.get("recent_files", [])
        vals = [os.path.basename(p) for p in recents] or ["—"]
        self.recent_menu.configure(values=vals)
        self.recent_var.set("Недавние файлы…")

    def _pick_recent(self, name):
        if self._busy or name == "—": return
        recents = self.settings.get("recent_files", [])
        for p in recents:
            if os.path.basename(p) == name and os.path.isfile(p):
                self.set_files([p]); return
        messagebox.showinfo("Недавние", "Файл больше не существует")

    def _add_recent(self, paths):
        recents = [p for p in self.settings.get("recent_files", [])
                   if p not in paths]
        recents = list(paths) + recents
        self.settings["recent_files"] = recents[:10]
        save_settings(self.settings)
        self._refresh_recent()

    def paste_path(self, event=None):
        if self._busy: return
        try:
            first = self.root.clipboard_get().strip().splitlines()[0]
            path = first.strip().strip('"')
            if os.path.isfile(path): self.set_files([path])
        except Exception: pass

    def on_drop(self, event):
        if self._busy: return
        try:
            paths = [p for p in self.root.splitlist(event.data)
                     if os.path.isfile(p)]
        except Exception:
            paths = []
        if paths: self.set_files(paths)

    def choose_file(self):
        if self._busy: return
        paths = filedialog.askopenfilenames(title="Выберите файлы")
        if paths: self.set_files(list(paths))

    def clear_files(self):
        if self._busy: return
        self.file_paths = []
        self.category = None
        self.file_card.pack_forget()
        self.format_combo.configure(values=["—"])
        self.format_var.set("—")
        self.convert_btn.configure(state="disabled")
        self.progress.set(0)
        self.status.configure(text="Файлы ещё не выбраны", text_color="#9B93B8")
        self.target_hint.configure(text="")
        self._rebuild_pills([])

    def set_files(self, paths):
        good, bad = [], []
        for p in paths:
            (good if get_category(os.path.splitext(p)[1]) != "unknown"
             else bad).append(p)
        if bad:
            messagebox.showwarning(
                "Не поддерживается",
                "Пропущены файлы неподдерживаемых форматов:\n" +
                "\n".join(os.path.basename(p) for p in bad[:5]))
        if not good: return

        cats = {get_category(os.path.splitext(p)[1]) for p in good}
        if len(cats) > 1:
            messagebox.showwarning(
                "Разные типы",
                "Все файлы должны быть одного типа "
                "(видео, аудио, изображения или документы).\n"
                "Оставлены только файлы первого типа.")
            first_cat = get_category(os.path.splitext(good[0])[1])
            good = [p for p in good
                    if get_category(os.path.splitext(p)[1]) == first_cat]

        self.file_paths = good
        self.category = get_category(os.path.splitext(good[0])[1])
        self._add_recent(good)

        names = {"video": "🎬 Видео", "audio": "🎵 Аудио",
                 "image": "🖼 Изображение", "text": "📄 Документ"}
        badges = {"video": "🎬", "audio": "🎵", "image": "🖼", "text": "📄"}
        self.file_badge.configure(text=badges[self.category])

        if len(good) == 1:
            p = good[0]
            size = os.path.getsize(p)
            size_str = (f"{size/1024:.1f} КБ" if size < 1024*1024
                        else f"{size/1024/1024:.1f} МБ")
            ext = os.path.splitext(p)[1].lower()
            self.file_name.configure(text=os.path.basename(p))
            self.file_info.configure(
                text=f"{names[self.category]} • {ext[1:].upper()} • {size_str}")
        else:
            total = sum(os.path.getsize(p) for p in good)
            size_str = (f"{total/1024/1024:.1f} МБ" if total >= 1024*1024
                        else f"{total/1024:.1f} КБ")
            self.file_name.configure(text=f"{len(good)} файлов")
            self.file_info.configure(
                text=f"{names[self.category]} • {size_str}")

        if not self.file_card.winfo_ismapped():
            self.file_card.pack(fill="x", pady=(0, 12),
                                before=self.format_container)

        src_exts = {os.path.splitext(p)[1].lstrip(".").lower() for p in good}
        targets = [t for t in TARGETS[self.category]
                   if not any(t == e or t.startswith(e + " ")
                              for e in src_exts)]
        if not targets: targets = ["—"]
        self.format_combo.configure(values=targets)
        last = self.settings.get("last_target", {}).get(self.category)
        chosen = last if last in targets else targets[0]
        self.format_var.set(chosen)

        self.target_hint.configure(text=f"Доступно: {len(targets)}")
        self._rebuild_pills(targets)

        self.convert_btn.configure(state="normal")
        self.status.configure(text="✓ Файлы готовы к преобразованию",
                              text_color="#34D399")

    # ---------- Конвертация ----------
    def _target_info(self, target):
        if target.startswith("txt"):
            return ".txt", target
        if target.startswith("srt"):
            return ".srt", target
        if target == COMPRESS_TARGET:
            return ".mp4", target
        return "." + target, target

    @staticmethod
    def _unique_dst(directory, basename, te):
        dst = os.path.join(directory, basename + te)
        i = 1
        while os.path.exists(dst):
            dst = os.path.join(directory, f"{basename}_{i}{te}")
            i += 1
        return dst

    def convert(self):
        if self._busy or not self.file_paths: return
        target = self.format_var.get()
        if target in ("—", ""):
            messagebox.showwarning("Внимание", "Выберите формат!"); return

        te, work_target = self._target_info(target)
        outdir_default = (self.settings.get("output_dir")
                          or os.path.dirname(self.file_paths[0]))
        jobs = []

        if len(self.file_paths) == 1:
            src = self.file_paths[0]
            base = os.path.splitext(os.path.basename(src))[0]
            directory = self.settings.get("output_dir") or \
                os.path.dirname(src)
            dst = self._unique_dst(directory, base, te)
            jobs = [(src, os.path.splitext(src)[1].lower(), dst)]
        else:
            outdir = filedialog.askdirectory(
                title="Папка для результатов", initialdir=outdir_default)
            if not outdir: return
            for src in self.file_paths:
                base = os.path.splitext(os.path.basename(src))[0]
                dst = self._unique_dst(outdir, base, te)
                jobs.append((src, os.path.splitext(src)[1].lower(), dst))
        if not jobs: return

        self._busy = True
        self._cancel.clear()
        self.convert_btn.configure(state="disabled")
        self.cancel_btn.pack(side="left", fill="x", padx=(10, 0))
        self.progress.set(0)
        self.status.configure(
            text=f"Преобразование 1/{len(jobs)}...", text_color="#FBBF24")

        self.settings.setdefault("last_target", {})[self.category] = target
        save_settings(self.settings)

        threading.Thread(target=self._convert_worker,
                         args=(jobs, work_target), daemon=True).start()

    def cancel(self):
        self._cancel.set()
        self.status.configure(text="Отмена...", text_color="#FBBF24")

    def _convert_worker(self, jobs, target):
        done, errors = [], []
        total = len(jobs)
        for i, (src, src_ext, dst) in enumerate(jobs):
            if self._cancel.is_set():
                errors.append((src, "Отменено пользователем"))
                break
            self._ui_post(
                lambda i=i: self.status.configure(
                    text=f"Преобразование {i+1}/{total}: "
                         f"{os.path.basename(jobs[i][0])}",
                    text_color="#FBBF24"))

            def prog(frac, text=None, i=i):
                self._ui_post(self._set_prog, frac, text, i)

            try:
                self._do_convert(src, src_ext, self.category, target, dst,
                                 prog, self._cancel)
                done.append(dst)
                log.info("OK %s -> %s", src, dst)
            except ConversionCancelled as e:
                errors.append((src, str(e)))
                break
            except Exception as e:
                errors.append((src, str(e)))
                log.error("FAIL %s: %s", src, e)
        self._ui_post(self._convert_done, done, errors)

    def _set_prog(self, frac, text, i):
        total = max(1, len(self.file_paths))
        self.progress.set((i + max(0.0, min(frac, 1.0))) / total)
        if text:
            self.status.configure(text=text, text_color="#FBBF24")

    def _do_convert(self, src, src_ext, cat, target, dst,
                    on_progress=None, cancel_event=None):
        if cancel_event and cancel_event.is_set():
            raise ConversionCancelled("Отменено пользователем")
        if src_ext == ".docx" and target == "pdf":
            docx_to_pdf(src, dst)
        elif src_ext == ".pdf" and target == "docx":
            pdf_to_docx(src, dst)
        elif cat in ("video", "audio") and (
                target.startswith("txt") or target.startswith("srt")):
            media_to_text(src, target, dst, on_progress, cancel_event)
        elif cat in ("video", "audio"):
            convert_media(src, target, dst, on_progress, cancel_event)
        elif cat == "image":
            convert_image(src, target, dst)
        elif cat == "text":
            text = read_text_file(src, src_ext)
            save_text_result(text, target, dst)
        else:
            raise RuntimeError("Не поддерживается")

    def _convert_done(self, done, errors):
        self._busy = False
        self.convert_btn.configure(state="normal")
        self.cancel_btn.pack_forget()
        if done and not errors:
            self.progress.set(1)
            self.status.configure(text=f"✓ Готово: {len(done)} файл(ов)",
                                  text_color="#34D399")
            messagebox.showinfo(
                "Успех",
                f"Сохранено файлов: {len(done)}\n\n"
                f"Первый: {os.path.basename(done[0])}")
            if self.settings.get("open_folder_after") and done:
                open_in_explorer(done[0])
        elif done:
            self.progress.set(1)
            msg = (f"Готово: {len(done)}, ошибок: {len(errors)}\n\n" +
                   "\n".join(f"• {os.path.basename(s)}: {e}"
                             for s, e in errors[:5]))
            self.status.configure(text=f"⚠ {len(errors)} ошибок",
                                  text_color="#FBBF24")
            messagebox.showwarning("Частично завершено", msg)
        else:
            self.progress.set(0)
            err = errors[0][1] if errors else "Неизвестная ошибка"
            self.status.configure(text=f"✗ Ошибка: {err[:60]}",
                                  text_color="#FB7185")
            messagebox.showerror("Ошибка", err)

    # ---------- Настройки ----------
    def open_settings(self):
        win = ctk.CTkToplevel(self.root)
        win.title("⚙ Настройки")
        win.geometry("600x740")
        win.resizable(False, False)
        win.transient(self.root)
        win.grab_set()

        self.root.update_idletasks()
        rx = self.root.winfo_rootx() + (self.root.winfo_width() - 600) // 2
        ry = self.root.winfo_rooty() + max(0, (self.root.winfo_height() - 740) // 2)
        win.geometry(f"+{rx}+{ry}")

        head = ctk.CTkFrame(win, fg_color="transparent")
        head.pack(fill="x", padx=26, pady=(22, 10))
        ctk.CTkLabel(head, text="Настройки приложения",
                     font=ctk.CTkFont(size=22, weight="bold")).pack(anchor="w")
        ctk.CTkLabel(head, text="Оформление, распознавание речи и сохранение файлов",
                     font=ctk.CTkFont(size=12),
                     text_color="#9B93B8").pack(anchor="w", pady=(2, 0))

        card1 = ctk.CTkFrame(win, corner_radius=16,
                             fg_color=("#F3F0FA", "#1D192B"))
        card1.pack(fill="x", padx=26, pady=10)

        ctk.CTkLabel(card1, text="🎨 Оформление интерфейса",
                     font=ctk.CTkFont(size=15, weight="bold")).pack(
            anchor="w", padx=18, pady=(16, 8))

        current_theme_label = THEME_LABELS.get(self.settings["theme"], THEME_LABELS["dark"])
        theme_var = ctk.StringVar(value=current_theme_label)
        theme_seg = ctk.CTkSegmentedButton(
            card1,
            values=list(THEME_LABELS.values()),
            variable=theme_var,
            height=40,
            corner_radius=10,
            font=ctk.CTkFont(size=13))
        theme_seg.pack(fill="x", padx=18, pady=(0, 16))

        card2 = ctk.CTkFrame(win, corner_radius=16,
                             fg_color=("#F3F0FA", "#1D192B"))
        card2.pack(fill="x", padx=26, pady=10)

        ctk.CTkLabel(card2, text="🎙 Распознавание речи (Whisper)",
                     font=ctk.CTkFont(size=15, weight="bold")).pack(
            anchor="w", padx=18, pady=(16, 4))
        ctk.CTkLabel(card2,
                     text="Выберите модель: чем больше, тем точнее и медленнее.",
                     font=ctk.CTkFont(size=12),
                     text_color="#9B93B8").pack(anchor="w", padx=18, pady=(0, 8))

        current_model_key = self.settings.get("whisper_model", "base")
        current_model_label = MODEL_LABELS.get(current_model_key, MODEL_LABELS["base"])
        model_var = ctk.StringVar(value=current_model_label)

        desc_label = ctk.CTkLabel(
            card2,
            text=MODEL_DESCRIPTIONS.get(current_model_key, ""),
            font=ctk.CTkFont(size=12),
            text_color=("#7C3AED", "#C4B5FD"),
            anchor="w",
            justify="left",
            wraplength=500)
        desc_label.pack(fill="x", padx=18, pady=(0, 14))

        def on_model_change(choice):
            key = MODEL_REVERSE.get(choice, "base")
            desc_label.configure(text=MODEL_DESCRIPTIONS.get(key, ""))

        model_menu = ctk.CTkOptionMenu(
            card2,
            values=list(MODEL_LABELS.values()),
            variable=model_var,
            command=on_model_change,
            height=42,
            corner_radius=10,
            font=ctk.CTkFont(size=13))
        model_menu.pack(fill="x", padx=18, pady=(0, 16))

        card3 = ctk.CTkFrame(win, corner_radius=16,
                             fg_color=("#F3F0FA", "#1D192B"))
        card3.pack(fill="x", padx=26, pady=10)

        ctk.CTkLabel(card3, text="📂 Сохранение и вывод",
                     font=ctk.CTkFont(size=15, weight="bold")).pack(
            anchor="w", padx=18, pady=(16, 4))
        ctk.CTkLabel(card3,
                     text="Если папка не указана — файлы сохраняются рядом с исходными.",
                     font=ctk.CTkFont(size=12),
                     text_color="#9B93B8").pack(anchor="w", padx=18, pady=(0, 8))

        dir_var = ctk.StringVar(value=self.settings.get("output_dir", ""))
        dir_row = ctk.CTkFrame(card3, fg_color="transparent")
        dir_row.pack(fill="x", padx=18, pady=(0, 12))
        dir_entry = ctk.CTkEntry(
            dir_row, textvariable=dir_var,
            placeholder_text="По умолчанию (рядом с исходным файлом)",
            height=40, corner_radius=10, font=ctk.CTkFont(size=12))
        dir_entry.pack(side="left", fill="x", expand=True, padx=(0, 8))

        def pick_dir():
            d = filedialog.askdirectory(title="Выберите папку для сохранения")
            if d:
                dir_var.set(d)

        def clear_dir():
            dir_var.set("")

        ctk.CTkButton(dir_row, text="Обзор…", width=90, height=40,
                      corner_radius=10, command=pick_dir).pack(side="left", padx=(0, 6))
        ctk.CTkButton(dir_row, text="✕", width=40, height=40,
                      corner_radius=10, fg_color=("#6B6380", "#4A435C"),
                      hover_color=("#5A536E", "#5D5573"),
                      command=clear_dir).pack(side="left")

        open_var = ctk.BooleanVar(
            value=self.settings.get("open_folder_after", True))
        open_switch = ctk.CTkSwitch(
            card3,
            text="Открывать проводник после завершения",
            variable=open_var,
            font=ctk.CTkFont(size=13))
        open_switch.pack(anchor="w", padx=18, pady=(0, 16))

        footer = ctk.CTkFrame(win, fg_color="transparent")
        footer.pack(fill="x", padx=26, pady=(10, 20))

        def save():
            self.settings["theme"] = THEME_REVERSE.get(theme_var.get(), "dark")
            self.settings["whisper_model"] = MODEL_REVERSE.get(model_var.get(), "base")
            self.settings["output_dir"] = dir_var.get().strip()
            self.settings["open_folder_after"] = bool(open_var.get())
            save_settings(self.settings)
            ctk.set_appearance_mode(self.settings["theme"])
            self._update_out_info()
            win.destroy()

        ctk.CTkButton(footer, text="ОТМЕНА", height=46, width=150,
                      corner_radius=12,
                      font=ctk.CTkFont(size=13, weight="bold"),
                      fg_color="transparent", border_width=1,
                      border_color="#6B6380",
                      hover_color=("#DDD6FE", "#332C4A"),
                      command=win.destroy).pack(side="right", padx=(10, 0))

        ctk.CTkButton(footer, text="💾 СОХРАНИТЬ", height=46,
                      corner_radius=12,
                      font=ctk.CTkFont(size=14, weight="bold"),
                      fg_color=("#8B5CF6", "#7C3AED"),
                      hover_color=("#7C3AED", "#6D28D9"),
                      command=save).pack(side="right", fill="x", expand=True)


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
    settings = load_settings()
    ctk.set_appearance_mode(settings.get("theme", "dark"))
    ensure_custom_theme()
    root = AppRoot()
    root.title("Универсальный преобразователь")
    root.geometry("700x780")
    root.resizable(False, False)
    _tk_icon, _header_logo = _setup_brand(root)
    ConverterApp(root, header_logo_img=_header_logo)
    root.mainloop()