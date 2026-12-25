import os
import sys
import csv
import json
import ctypes
import threading
import webbrowser
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

# --- Чёткие шрифты на Windows (без «пиксельности») ---
try:
    ctypes.windll.shcore.SetProcessDpiAwareness(1)
except Exception:
    try:
        ctypes.windll.user32.SetProcessDPIAware()
    except Exception:
        pass

try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
    DND_OK = True
except ImportError:
    DND_OK = False

try:
    from pdf2docx import Converter as PDF2DOCX
    import docx
    from reportlab.lib.pagesizes import A4
    from reportlab.pdfgen import canvas
    from PIL import Image
    import pdfplumber
    import openpyxl
    import pymupdf as fitz
    from pptx import Presentation
    import markdown as md_lib
except ImportError as e:
    print(f"Ошибка импорта: {e}")
    print("Установите зависимости: pip install -r requirements.txt")
    sys.exit(1)


# =========================================================
#                   НАСТРОЙКИ
# =========================================================

SETTINGS_FILE = os.path.join(os.path.expanduser("~"), ".converter_settings.json")
DONATE_URL = "https://www.donationalerts.com/c/apostol4ik"

DEFAULT_SETTINGS = {
    "theme": "light",
    "lang":  "ru",
}


def load_settings():
    try:
        with open(SETTINGS_FILE, "r", encoding="utf-8") as f:
            data = json.load(f)
        for k, v in DEFAULT_SETTINGS.items():
            data.setdefault(k, v)
        return data
    except Exception:
        return dict(DEFAULT_SETTINGS)


def save_settings(settings):
    try:
        with open(SETTINGS_FILE, "w", encoding="utf-8") as f:
            json.dump(settings, f, ensure_ascii=False, indent=2)
    except Exception:
        pass


# =========================================================
#                   ТЕМЫ
# =========================================================

THEMES = {
    "light": {
        "BG":        "#ffffff",
        "BG_SOFT":   "#f7f8fa",
        "CARD":      "#ffffff",
        "BORDER":    "#e5e7eb",
        "TEXT":      "#111827",
        "MUTED":     "#6b7280",
        "ACCENT":    "#e53935",
        "ACCENT_HI": "#c62828",
        "GREEN":     "#10b981",
        "DANGER":    "#ef4444",
        "CHIP_BG":   "#ffffff",
        "CHIP_SEL":  "#fee2e2",
        "CHIP_HOV":  "#fff5f5",
        "MENU_BG":   "#f3f4f6",
        "MENU_FG":   "#111827",
        "MENU_HOV":  "#e5e7eb",
    },
    "dark": {
        "BG":        "#0b1120",
        "BG_SOFT":   "#111827",
        "CARD":      "#1e293b",
        "BORDER":    "#2d3a4f",
        "TEXT":      "#f1f5f9",
        "MUTED":     "#94a3b8",
        "ACCENT":    "#3b82f6",
        "ACCENT_HI": "#2563eb",
        "GREEN":     "#10b981",
        "DANGER":    "#ef4444",
        "CHIP_BG":   "#1e293b",
        "CHIP_SEL":  "#1d4ed8",
        "CHIP_HOV":  "#2a3a52",
        "MENU_BG":   "#1e293b",
        "MENU_FG":   "#e2e8f0",
        "MENU_HOV":  "#334155",
    },
}

FONT = "Segoe UI"
C = dict(THEMES["light"])


# =========================================================
#                   ЛОКАЛИЗАЦИЯ
# =========================================================

LANG = {
    "ru": {
        "title":          "Конвертер документов — by Apostol4ik",
        "app_title":      "Конвертер файлов",
        "app_subtitle":   "Сконвертируйте ваши файлы в любой формат",
        "saves_to":       "Файлы сохраняются в «Загрузки»:",
        "drop_hint":      "🖱️  Перетащите файл сюда\nили нажмите «Выберите файлы»",
        "btn_pick":       "📂  Выберите файлы",
        "format_from":    "ИЗ ЧЕГО",
        "format_to":      "ВО ЧТО",
        "format_title":   "ВЫБЕРИТЕ ФОРМАТ",
        "btn_convert":    "🚀  Конвертировать",
        "status_ready":   "Готов к работе",
        "status_working": "Конвертация…",
        "status_done":    "✓ Готово! Файл в «Загрузках»",
        "status_error":   "✗ Ошибка",
        "detected":       "Распознан формат:",
        "not_detected":   "Формат не распознан",
        "done_msg":       "Готово!\nФайл сохранён в «Загрузки»:\n",
        "err_no_target":  "Выберите «во что» конвертировать",
        "err_no_file":    "Перетащите файл или выберите его",
        "ok_title":       "Успех",
        "err_title":      "Ошибка конвертации",
        "warn_title":     "Внимание",
        "menu_file":      "Файл",
        "menu_settings":  "Настройки",
        "menu_help":      "Справка",
        "menu_open":      "Открыть файл…",
        "menu_exit":      "Выход",
        "menu_about":     "О программе",
        "menu_donate":    "❤  Поддержать проект",
        "settings_title": "Настройки",
        "theme_label":    "Тема оформления",
        "theme_light":    "Светлая",
        "theme_dark":     "Тёмная",
        "lang_label":     "Язык интерфейса",
        "lang_ru":        "Русский",
        "lang_en":        "English",
        "settings_note":  "Изменения применяются сразу и сохраняются автоматически",
        "btn_save":       "Сохранить",
        "btn_cancel":     "Отмена",
        "btn_ok":         "ОК",
        "about_title":    "О программе",
        "about_text":     "Конвертер документов\n\n"
                          "Версия 1.0\n"
                          "Автор: Apostol4ik\n\n"
                          "Возможности:\n"
                          "• PDF → Word / TXT / Excel / CSV / HTML / PNG / JPG\n"
                          "• Word → PDF / TXT / HTML\n"
                          "• Excel → PDF / CSV / TXT\n"
                          "• CSV → Excel / PDF\n"
                          "• Изображения → PDF / PNG / JPG / WEBP\n"
                          "• PowerPoint → PDF / TXT\n"
                          "• HTML → PDF / TXT\n"
                          "• TXT → PDF / Word\n"
                          "• Markdown → HTML / PDF\n\n"
                          "Спасибо, что пользуетесь! ❤",
        "donate_msg":     "Спасибо за поддержку! Открываю сайт…",
        "author":         "by Apostol4ik",
    },
    "en": {
        "title":          "Document Converter — by Apostol4ik",
        "app_title":      "File Converter",
        "app_subtitle":   "Convert your files to any format",
        "saves_to":       "Files are saved to «Downloads»:",
        "drop_hint":      "🖱️  Drop your file here\nor click «Choose files»",
        "btn_pick":       "📂  Choose files",
        "format_from":    "FROM",
        "format_to":      "TO",
        "format_title":   "CHOOSE FORMAT",
        "btn_convert":    "🚀  Convert",
        "status_ready":   "Ready",
        "status_working": "Converting…",
        "status_done":    "✓ Done! File is in «Downloads»",
        "status_error":   "✗ Error",
        "detected":       "Detected format:",
        "not_detected":   "Format not recognized",
        "done_msg":       "Done!\nFile saved to «Downloads»:\n",
        "err_no_target":  "Choose what to convert to",
        "err_no_file":    "Drop a file or pick one",
        "ok_title":       "Success",
        "err_title":      "Conversion error",
        "warn_title":     "Warning",
        "menu_file":      "File",
        "menu_settings":  "Settings",
        "menu_help":      "Help",
        "menu_open":      "Open file…",
        "menu_exit":      "Exit",
        "menu_about":     "About",
        "menu_donate":    "❤  Support project",
        "settings_title": "Settings",
        "theme_label":    "Theme",
        "theme_light":    "Light",
        "theme_dark":     "Dark",
        "lang_label":     "Interface language",
        "lang_ru":        "Русский",
        "lang_en":        "English",
        "settings_note":  "Changes apply immediately and are saved automatically",
        "btn_save":       "Save",
        "btn_cancel":     "Cancel",
        "btn_ok":         "OK",
        "about_title":    "About",
        "about_text":     "Document Converter\n\n"
                          "Version 1.0\n"
                          "Author: Apostol4ik\n\n"
                          "Features:\n"
                          "• PDF → Word / TXT / Excel / CSV / HTML / PNG / JPG\n"
                          "• Word → PDF / TXT / HTML\n"
                          "• Excel → PDF / CSV / TXT\n"
                          "• CSV → Excel / PDF\n"
                          "• Images → PDF / PNG / JPG / WEBP\n"
                          "• PowerPoint → PDF / TXT\n"
                          "• HTML → PDF / TXT\n"
                          "• TXT → PDF / Word\n"
                          "• Markdown → HTML / PDF\n\n"
                          "Thanks for using! ❤",
        "donate_msg":     "Thanks for support! Opening site…",
        "author":         "by Apostol4ik",
    },
}


# =========================================================
#             ПАПКА ЗАГРУЗОК
# =========================================================

def get_save_folder():
    downloads = os.path.join(os.path.expanduser("~"), "Downloads")
    if not os.path.isdir(downloads):
        downloads = os.path.join(os.path.expanduser("~"), "Загрузки")
        os.makedirs(downloads, exist_ok=True)
    return downloads


def unique_path(folder, original_name, ext):
    base, _ = os.path.splitext(original_name)
    candidate = os.path.join(folder, f"{base}.{ext}")
    i = 1
    while os.path.exists(candidate):
        candidate = os.path.join(folder, f"{base} ({i}).{ext}")
        i += 1
    return candidate


# =========================================================
#             АВТООПРЕДЕЛЕНИЕ ФОРМАТА
# =========================================================

EXT_TO_SOURCE = {
    ".pdf":  "PDF",
    ".docx": "Word",
    ".doc":  "Word",
    ".xlsx": "Excel",
    ".xls":  "Excel",
    ".csv":  "CSV",
    ".pptx": "PowerPoint",
    ".html": "HTML",
    ".htm":  "HTML",
    ".txt":  "TXT",
    ".md":   "Markdown",
    ".markdown": "Markdown",
    ".png":  "Изображение",
    ".jpg":  "Изображение",
    ".jpeg": "Изображение",
    ".bmp":  "Изображение",
    ".tiff": "Изображение",
    ".tif":  "Изображение",
    ".webp": "Изображение",
}

IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".bmp", ".tiff", ".tif", ".webp"}


def detect_source_format(path):
    if os.path.isdir(path):
        has_images = any(f.lower().endswith(tuple(IMAGE_EXTS))
                         for f in os.listdir(path))
        return "Изображения" if has_images else None
    ext = os.path.splitext(path)[1].lower()
    return EXT_TO_SOURCE.get(ext)


# =========================================================
#                   ХЕЛПЕРЫ
# =========================================================

def _write_text_to_pdf(text: str, dst: str):
    c = canvas.Canvas(dst, pagesize=A4)
    width, height = A4
    margin, y, max_chars = 50, height - 50, 95

    for raw in text.split("\n"):
        if not raw.strip():
            y -= 15
            if y < margin:
                c.showPage(); y = height - margin
            continue
        line = ""
        for w in raw.split(" "):
            if len(line) + len(w) + 1 <= max_chars:
                line += w + " "
            else:
                if y < margin:
                    c.showPage(); y = height - margin
                c.setFont("Helvetica", 11)
                c.drawString(margin, y, line.strip())
                y -= 15
                line = w + " "
        if line:
            if y < margin:
                c.showPage(); y = height - margin
            c.setFont("Helvetica", 11)
            c.drawString(margin, y, line.strip())
            y -= 15
    c.save()


# =========================================================
#                   КОНВЕРТЕРЫ
# =========================================================

def pdf_to_word(s, d):
    cv = PDF2DOCX(s); cv.convert(d); cv.close()

def pdf_to_txt(s, d):
    with pdfplumber.open(s) as pdf:
        parts = [p.extract_text() or "" for p in pdf.pages]
    open(d, "w", encoding="utf-8").write("\n\n".join(parts))

def pdf_to_excel(s, d):
    wb = openpyxl.Workbook(); ws = wb.active
    r = 1
    with pdfplumber.open(s) as pdf:
        for p in pdf.pages:
            for line in (p.extract_text() or "").split("\n"):
                ws.cell(row=r, column=1, value=line); r += 1
    wb.save(d)

def pdf_to_csv(s, d):
    with open(d, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        with pdfplumber.open(s) as pdf:
            for p in pdf.pages:
                for line in (p.extract_text() or "").split("\n"):
                    w.writerow([line])

def _pdf_to_images(s, d, fmt):
    doc = fitz.open(s); base, _ = os.path.splitext(d); paths = []
    for i, page in enumerate(doc):
        pix = page.get_pixmap(dpi=200)
        out = f"{base}_page_{i + 1}.{fmt.lower()}"
        pix.save(out); paths.append(out)
    doc.close(); return paths

def pdf_to_png(s, d): return _pdf_to_images(s, d, "PNG")
def pdf_to_jpg(s, d): return _pdf_to_images(s, d, "JPG")

def pdf_to_html(s, d):
    doc = fitz.open(s)
    parts = ["<html><body>"] + [p.get_text("html") for p in doc] + ["</body></html>"]
    doc.close()
    open(d, "w", encoding="utf-8").write("\n".join(parts))

def _docx_text(s):
    return "\n".join(p.text for p in docx.Document(s).paragraphs)

def word_to_pdf(s, d): _write_text_to_pdf(_docx_text(s), d)
def word_to_txt(s, d): open(d, "w", encoding="utf-8").write(_docx_text(s))

def word_to_html(s, d):
    body = "".join(f"<p>{p.text}</p>" for p in docx.Document(s).paragraphs)
    open(d, "w", encoding="utf-8").write(f"<html><body>{body}</body></html>")

def _xlsx_rows(s):
    ws = openpyxl.load_workbook(s, data_only=True).active
    return [["" if v is None else str(v) for v in row]
            for row in ws.iter_rows(values_only=True)]

def excel_to_pdf(s, d):
    _write_text_to_pdf("\n".join(" | ".join(r) for r in _xlsx_rows(s)), d)

def excel_to_csv(s, d):
    with open(d, "w", newline="", encoding="utf-8") as f:
        csv.writer(f).writerows(_xlsx_rows(s))

def excel_to_txt(s, d):
    open(d, "w", encoding="utf-8").write("\n".join(" | ".join(r) for r in _xlsx_rows(s)))

def _csv_rows(s):
    with open(s, newline="", encoding="utf-8-sig") as f:
        return list(csv.reader(f))

def csv_to_excel(s, d):
    wb = openpyxl.Workbook(); ws = wb.active
    for r in _csv_rows(s): ws.append(r)
    wb.save(d)

def csv_to_pdf(s, d):
    _write_text_to_pdf("\n".join(" | ".join(r) for r in _csv_rows(s)), d)

def images_to_pdf(s, d):
    files = ([os.path.join(s, f) for f in sorted(os.listdir(s))
              if f.lower().endswith((".png", ".jpg", ".jpeg", ".bmp", ".tiff", ".webp"))]
             if os.path.isdir(s) else [s])
    imgs = []
    for f in files:
        img = Image.open(f)
        if img.mode != "RGB": img = img.convert("RGB")
        imgs.append(img)
    if not imgs: raise ValueError("No images")
    imgs[0].save(d, "PDF", resolution=100.0, save_all=True, append_images=imgs[1:])
    for im in imgs: im.close()

def image_to_image(s, d):
    fmt = os.path.splitext(d)[1].replace(".", "").upper()
    if fmt == "JPG": fmt = "JPEG"
    img = Image.open(s)
    if fmt == "JPEG" and img.mode != "RGB": img = img.convert("RGB")
    img.save(d, fmt); img.close()

def _pptx_text(s):
    out = []
    for i, slide in enumerate(Presentation(s).slides, 1):
        out.append(f"--- Slide {i} ---")
        for sh in slide.shapes:
            if hasattr(sh, "text") and sh.text.strip(): out.append(sh.text)
    return "\n".join(out)

def pptx_to_pdf(s, d): _write_text_to_pdf(_pptx_text(s), d)
def pptx_to_txt(s, d): open(d, "w", encoding="utf-8").write(_pptx_text(s))

def html_to_pdf(s, d):
    try:
        from xhtml2pdf import pisa
        html = open(s, encoding="utf-8").read()
        with open(d, "wb") as out: pisa.CreatePDF(html, dest=out)
    except Exception:
        import re
        _write_text_to_pdf(re.sub(r"<[^>]+>", "", open(s, encoding="utf-8").read()), d)

def html_to_txt(s, d):
    import re
    open(d, "w", encoding="utf-8").write(
        re.sub(r"<[^>]+>", "", open(s, encoding="utf-8").read()))

def txt_to_pdf(s, d):
    _write_text_to_pdf(open(s, encoding="utf-8", errors="ignore").read(), d)

def txt_to_word(s, d):
    doc = docx.Document()
    for line in open(s, encoding="utf-8", errors="ignore"):
        doc.add_paragraph(line.rstrip("\n"))
    doc.save(d)

def md_to_html(s, d):
    html = md_lib.markdown(open(s, encoding="utf-8").read())
    open(d, "w", encoding="utf-8").write(f"<html><body>{html}</body></html>")

def md_to_pdf(s, d):
    _write_text_to_pdf(open(s, encoding="utf-8").read(), d)


# =========================================================
#                   РЕЖИМЫ
# =========================================================

MODES = {
    "PDF → Word":        ("pdf",  "docx", pdf_to_word,   "📄"),
    "PDF → Текст":       ("pdf",  "txt",  pdf_to_txt,    "📝"),
    "PDF → Excel":       ("pdf",  "xlsx", pdf_to_excel,  "📊"),
    "PDF → CSV":         ("pdf",  "csv",  pdf_to_csv,    "📋"),
    "PDF → HTML":        ("pdf",  "html", pdf_to_html,   "🌐"),
    "PDF → PNG":         ("pdf",  None,   pdf_to_png,    "🖼️"),
    "PDF → JPG":         ("pdf",  None,   pdf_to_jpg,    "🖼️"),
    "Word → PDF":        ("docx", "pdf",  word_to_pdf,   "📄"),
    "Word → TXT":        ("docx", "txt",  word_to_txt,   "📝"),
    "Word → HTML":       ("docx", "html", word_to_html,  "🌐"),
    "Excel → PDF":       ("xlsx", "pdf",  excel_to_pdf,  "📊"),
    "Excel → CSV":       ("xlsx", "csv",  excel_to_csv,  "📋"),
    "Excel → TXT":       ("xlsx", "txt",  excel_to_txt,  "📝"),
    "CSV → Excel":       ("csv",  "xlsx", csv_to_excel,  "📊"),
    "CSV → PDF":         ("csv",  "pdf",  csv_to_pdf,    "📄"),
    "Изображения → PDF": ("imgs", "pdf",  images_to_pdf, "🖼️"),
    "Изображение → PNG": ("image","png",  image_to_image,"🖼️"),
    "Изображение → JPG": ("image","jpg",  image_to_image,"🖼️"),
    "Изображение → WEBP":("image","webp", image_to_image,"🖼️"),
    "PowerPoint → PDF":  ("pptx", "pdf",  pptx_to_pdf,   "📽️"),
    "PowerPoint → TXT":  ("pptx", "txt",  pptx_to_txt,   "📽️"),
    "HTML → PDF":        ("html", "pdf",  html_to_pdf,   "🌐"),
    "HTML → TXT":        ("html", "txt",  html_to_txt,   "🌐"),
    "TXT → PDF":         ("txt",  "pdf",  txt_to_pdf,    "📝"),
    "TXT → Word":        ("txt",  "docx", txt_to_word,   "📝"),
    "Markdown → HTML":   ("md",   "html", md_to_html,    "📘"),
    "Markdown → PDF":    ("md",   "pdf",  md_to_pdf,     "📘"),
}


# =========================================================
#                   UI-ЭЛЕМЕНТЫ
# =========================================================

class FormatChip(tk.Canvas):
    def __init__(self, parent, text, icon, selected, on_click,
                 width=116, height=70):
        super().__init__(parent, width=width, height=height,
                         bg=C["BG_SOFT"], highlightthickness=0, bd=0)
        self.text = text
        self.icon = icon
        self.selected = selected
        self.on_click = on_click
        self.chip_w, self.chip_h = width, height
        self.disabled = False
        self._draw()
        self.bind("<Button-1>", lambda e: self.on_click(text))
        self.bind("<Enter>", self._on_enter)
        self.bind("<Leave>", self._on_leave)
        self.configure(cursor="hand2")

    def _rounded_rect(self, x1, y1, x2, y2, r, **kw):
        self.create_polygon(
            x1 + r, y1, x2 - r, y1, x2, y1 + r, x2, y2 - r,
            x2 - r, y2, x1 + r, y2, x1, y2 - r, x1, y1 + r, **kw)
        self.create_oval(x1, y1, x1 + 2 * r, y1 + 2 * r, **kw)
        self.create_oval(x2 - 2 * r, y1, x2, y1 + 2 * r, **kw)
        self.create_oval(x1, y2 - 2 * r, x1 + 2 * r, y2, **kw)
        self.create_oval(x2 - 2 * r, y2 - 2 * r, x2, y2, **kw)
        self.create_rectangle(x1 + r, y1, x2 - r, y2, **kw)
        self.create_rectangle(x1, y1 + r, x2, y2 - r, **kw)

    def _draw(self, hover=False):
        self.delete("all")
        w, h = self.chip_w, self.chip_h
        if self.selected:
            fill, outline = C["CHIP_SEL"], C["ACCENT"]
            fg = "#ffffff" if C["CHIP_SEL"] == "#1d4ed8" else C["ACCENT"]
        elif self.disabled:
            fill, outline, fg = C["BG_SOFT"], C["BORDER"], C["MUTED"]
        elif hover:
            fill, outline, fg = C["CHIP_HOV"], C["ACCENT"], C["TEXT"]
        else:
            fill, outline, fg = C["CHIP_BG"], C["BORDER"], C["TEXT"]
        self._rounded_rect(2, 2, w - 2, h - 2, 12, fill=fill, outline=outline)
        self.create_text(w // 2, 24, text=self.icon, font=(FONT, 18), fill=fg)
        self.create_text(w // 2, 52, text=self.text,
                         font=(FONT, 9, "bold"), fill=fg)

    def _on_enter(self, _e):
        if not self.selected and not self.disabled: self._draw(hover=True)

    def _on_leave(self, _e):
        if not self.selected and not self.disabled: self._draw(hover=False)

    def set_selected(self, val):
        self.selected = val
        self._draw()

    def set_disabled(self, val):
        self.disabled = val
        self._draw()


class RoundedButton(tk.Canvas):
    def __init__(self, parent, text, command, bg=None, fg="white",
                 hover=None, width=440, height=52, font_size=13,
                 radius=10):
        bg = bg or C["ACCENT"]
        hover = hover or C["ACCENT_HI"]
        super().__init__(parent, width=width, height=height,
                         bg=C["BG"], highlightthickness=0, bd=0)
        self.command = command
        self.bg_color, self.fg_color, self.hover_color = bg, fg, hover
        self.radius = radius
        self.btn_w, self.btn_h = width, height
        self.text, self.font_size = text, font_size
        self.disabled = False
        self._draw(bg)
        self.bind("<Button-1>", self._click)
        self.bind("<Enter>", self._on_enter)
        self.bind("<Leave>", self._on_leave)
        self.configure(cursor="hand2")

    def _rounded_rect(self, x1, y1, x2, y2, r, **kw):
        self.create_polygon(
            x1 + r, y1, x2 - r, y1, x2, y1 + r, x2, y2 - r,
            x2 - r, y2, x1 + r, y2, x1, y2 - r, x1, y1 + r, **kw)
        self.create_oval(x1, y1, x1 + 2 * r, y1 + 2 * r, **kw)
        self.create_oval(x2 - 2 * r, y1, x2, y1 + 2 * r, **kw)
        self.create_oval(x1, y2 - 2 * r, x1 + 2 * r, y2, **kw)
        self.create_oval(x2 - 2 * r, y2 - 2 * r, x2, y2, **kw)
        self.create_rectangle(x1 + r, y1, x2 - r, y2, **kw)
        self.create_rectangle(x1, y1 + r, x2, y2 - r, **kw)

    def _draw(self, color):
        self.delete("all")
        w, h = self.btn_w, self.btn_h
        self._rounded_rect(2, 2, w - 2, h - 2, self.radius,
                           fill=color, outline=color)
        self.create_text(w // 2, h // 2, text=self.text, fill=self.fg_color,
                         font=(FONT, self.font_size, "bold"))

    def _on_enter(self, _e):
        if not self.disabled: self._draw(self.hover_color)

    def _on_leave(self, _e):
        if not self.disabled: self._draw(self.bg_color)

    def _click(self, _e):
        if not self.disabled and self.command: self.command()

    def set_disabled(self, disabled):
        self.disabled = disabled
        if disabled:
            self._draw("#9ca3af"); self.configure(cursor="arrow")
        else:
            self._draw(self.bg_color); self.configure(cursor="hand2")


def card(parent, **kw):
    return tk.Frame(parent, bg=C["CARD"], highlightbackground=C["BORDER"],
                    highlightthickness=1, **kw)


# =========================================================
#                   ОКНО НАСТРОЕК
# =========================================================

class SettingsWindow(tk.Toplevel):
    def __init__(self, parent, app):
        super().__init__(parent)
        self.app = app
        self.lang = app.lang
        self.title(self.lang["settings_title"])
        self.configure(bg=C["BG"])
        self.resizable(False, False)
        self.transient(parent)
        self.grab_set()

        self.theme_var = tk.StringVar(value=app.settings["theme"])
        self.lang_var  = tk.StringVar(value=app.settings["lang"])

        tk.Label(self, text=self.lang["settings_title"], bg=C["BG"],
                 fg=C["TEXT"], font=(FONT, 16, "bold")).pack(
            padx=30, pady=(20, 4), anchor="w")
        tk.Label(self, text=self.lang["settings_note"], bg=C["BG"],
                 fg=C["MUTED"], font=(FONT, 9)).pack(padx=30, anchor="w")

        c_theme = card(self)
        c_theme.pack(fill="x", padx=30, pady=(16, 10))
        tk.Label(c_theme, text=self.lang["theme_label"], bg=C["CARD"],
                 fg=C["MUTED"], font=(FONT, 8, "bold")).pack(
            anchor="w", padx=16, pady=(10, 6))
        row = tk.Frame(c_theme, bg=C["CARD"])
        row.pack(fill="x", padx=16, pady=(0, 12))
        for val, txt in (("light", self.lang["theme_light"]),
                         ("dark",  self.lang["theme_dark"])):
            tk.Radiobutton(
                row, text=txt, variable=self.theme_var, value=val,
                command=self._apply_theme_live,
                bg=C["CARD"], fg=C["TEXT"], selectcolor=C["BG_SOFT"],
                activebackground=C["CARD"], activeforeground=C["TEXT"],
                font=(FONT, 10), highlightthickness=0, bd=0,
                cursor="hand2").pack(side="left", padx=(0, 20))

        c_lang = card(self)
        c_lang.pack(fill="x", padx=30, pady=(0, 10))
        tk.Label(c_lang, text=self.lang["lang_label"], bg=C["CARD"],
                 fg=C["MUTED"], font=(FONT, 8, "bold")).pack(
            anchor="w", padx=16, pady=(10, 6))
        row2 = tk.Frame(c_lang, bg=C["CARD"])
        row2.pack(fill="x", padx=16, pady=(0, 12))
        for val, txt in (("ru", self.lang["lang_ru"]),
                         ("en", self.lang["lang_en"])):
            tk.Radiobutton(
                row2, text=txt, variable=self.lang_var, value=val,
                command=self._apply_lang_live,
                bg=C["CARD"], fg=C["TEXT"], selectcolor=C["BG_SOFT"],
                activebackground=C["CARD"], activeforeground=C["TEXT"],
                font=(FONT, 10), highlightthickness=0, bd=0,
                cursor="hand2").pack(side="left", padx=(0, 20))

        btns = tk.Frame(self, bg=C["BG"])
        btns.pack(fill="x", padx=30, pady=(10, 20))
        tk.Button(btns, text=self.lang["btn_ok"],
                  command=self.destroy,
                  bg=C["ACCENT"], fg="white",
                  activebackground=C["ACCENT_HI"],
                  relief="flat", bd=0, font=(FONT, 10, "bold"),
                  cursor="hand2", padx=16, pady=8).pack(side="right")

    def _apply_theme_live(self):
        self.app.settings["theme"] = self.theme_var.get()
        save_settings(self.app.settings)
        C.update(THEMES[self.app.settings["theme"]])
        self.app._rebuild_ui()

    def _apply_lang_live(self):
        self.app.settings["lang"] = self.lang_var.get()
        save_settings(self.app.settings)
        self.app.lang = LANG[self.app.settings["lang"]]
        self.app._rebuild_ui()


# =========================================================
#                   ОКНО "О ПРОГРАММЕ"
# =========================================================

class AboutWindow(tk.Toplevel):
    def __init__(self, parent, app):
        super().__init__(parent)
        self.app = app
        self.lang = app.lang
        self.title(self.lang["about_title"])
        self.configure(bg=C["BG"])
        self.resizable(False, False)
        self.transient(parent)
        self.grab_set()

        tk.Label(self, text="📄", bg=C["BG"], fg=C["ACCENT"],
                 font=(FONT, 48)).pack(pady=(20, 4))
        tk.Label(self, text=self.lang["app_title"], bg=C["BG"], fg=C["TEXT"],
                 font=(FONT, 16, "bold")).pack()
        tk.Label(self, text=self.lang["author"], bg=C["BG"], fg=C["MUTED"],
                 font=(FONT, 10, "italic")).pack(pady=(2, 16))

        txt_frame = tk.Frame(self, bg=C["BG_SOFT"],
                             highlightbackground=C["BORDER"],
                             highlightthickness=1)
        txt_frame.pack(fill="both", expand=True, padx=24, pady=(0, 12))
        tk.Label(txt_frame, text=self.lang["about_text"], bg=C["BG_SOFT"],
                 fg=C["TEXT"], font=(FONT, 9), justify="left",
                 anchor="nw", padx=14, pady=12).pack(fill="both", expand=True)

        btns = tk.Frame(self, bg=C["BG"])
        btns.pack(fill="x", padx=24, pady=(0, 16))
        tk.Button(btns, text=self.lang["btn_ok"],
                  command=self.destroy,
                  bg=C["ACCENT"], fg="white",
                  activebackground=C["ACCENT_HI"],
                  relief="flat", bd=0, font=(FONT, 10, "bold"),
                  cursor="hand2", padx=18, pady=8).pack(side="right")


# =========================================================
#                   ГЛАВНОЕ ПРИЛОЖЕНИЕ
# =========================================================

class App:
    def __init__(self, root, settings):
        self.root = root
        self.settings = settings
        self.lang = LANG[settings["lang"]]
        C.update(THEMES[settings["theme"]])

        root.title(self.lang["title"])
        root.geometry("1100x820")
        root.minsize(820, 760)
        root.configure(bg=C["BG"])

        self.is_fullscreen = False
        root.bind("<F11>", self._toggle_fullscreen)
        root.bind("<Escape>", self._exit_fullscreen)

        self.save_folder = get_save_folder()

        self._build_menu()

        self.main = tk.Frame(root, bg=C["BG"])
        self.main.pack(fill="both", expand=True)

        self._build_converter_ui(self.main)

        tk.Label(self.main, text=self.lang["author"], bg=C["BG"],
                 fg=C["MUTED"], font=(FONT, 8, "italic")).pack(
            side="bottom", anchor="e", padx=14, pady=(0, 4))

        root.bind("<Configure>", self._on_resize)

    # ---------- Меню сверху (как в PotPlayer) ----------
    def _build_menu(self):
        bar = tk.Frame(self.root, bg=C["MENU_BG"], height=30)
        bar.pack(fill="x")
        bar.pack_propagate(False)

        def item(parent_bar, text, cmd):
            b = tk.Label(parent_bar, text=text, bg=C["MENU_BG"],
                         fg=C["MENU_FG"], font=(FONT, 10),
                         padx=10, pady=4, cursor="hand2")
            b.pack(side="left")
            b.bind("<Button-1>", lambda e: cmd())
            b.bind("<Enter>", lambda e: b.config(bg=C["MENU_HOV"]))
            b.bind("<Leave>", lambda e: b.config(bg=C["MENU_BG"]))
            return b

        # Файл
        item(bar, self.lang["menu_file"], self._menu_file)
        # Настройки
        item(bar, self.lang["menu_settings"], self._open_settings)
        # Справка
        item(bar, self.lang["menu_help"], self._menu_help)

    def _menu_file(self):
        m = tk.Menu(self.root, tearoff=0, bg=C["CARD"], fg=C["TEXT"],
                    activebackground=C["ACCENT"], activeforeground="white",
                    font=(FONT, 10))
        m.add_command(label=self.lang["menu_open"],
                      command=self._pick_source)
        m.add_separator()
        m.add_command(label=self.lang["menu_exit"], command=self.root.destroy)
        try:
            x = self.root.winfo_pointerx()
            y = self.root.winfo_pointery()
            m.tk_popup(x, y)
        finally:
            m.grab_release()

    def _menu_help(self):
        m = tk.Menu(self.root, tearoff=0, bg=C["CARD"], fg=C["TEXT"],
                    activebackground=C["ACCENT"], activeforeground="white",
                    font=(FONT, 10))
        m.add_command(label=self.lang["menu_about"],
                      command=self._open_about)
        m.add_command(label=self.lang["menu_donate"],
                      command=self._open_donate)
        try:
            x = self.root.winfo_pointerx()
            y = self.root.winfo_pointery()
            m.tk_popup(x, y)
        finally:
            m.grab_release()

    def _open_settings(self):
        SettingsWindow(self.root, self)

    def _open_about(self):
        AboutWindow(self.root, self)

    def _open_donate(self):
        messagebox.showinfo(self.lang["about_title"],
                            self.lang["donate_msg"])
        webbrowser.open(DONATE_URL)

    # ---------- Полный экран ----------
    def _toggle_fullscreen(self, _e=None):
        self.is_fullscreen = not self.is_fullscreen
        self.root.attributes("-fullscreen", self.is_fullscreen)

    def _exit_fullscreen(self, _e=None):
        if self.is_fullscreen:
            self.is_fullscreen = False
            self.root.attributes("-fullscreen", False)

    def _on_resize(self, event):
        if event.widget is self.root and hasattr(self, "btn"):
            w = event.width - 80
            if w < 200: w = 200
            self.btn.configure(width=w)
            self.btn.btn_w = w
            self.btn._draw(self.btn.bg_color)

    # ---------- Пересборка UI (после смены темы/языка) ----------
    def _rebuild_ui(self):
        for w in self.root.winfo_children():
            w.destroy()
        self.root.configure(bg=C["BG"])
        self.root.title(self.lang["title"])
        self._build_menu()
        self.main = tk.Frame(self.root, bg=C["BG"])
        self.main.pack(fill="both", expand=True)
        self._build_converter_ui(self.main)
        tk.Label(self.main, text=self.lang["author"], bg=C["BG"],
                 fg=C["MUTED"], font=(FONT, 8, "italic")).pack(
            side="bottom", anchor="e", padx=14, pady=(0, 4))

    # ---------- Вкладка «Конвертер» ----------
    def _build_converter_ui(self, parent):
        top = tk.Frame(parent, bg=C["BG"])
        top.pack(fill="x", padx=40, pady=(10, 6))
        tk.Label(top, text=self.lang["app_title"], bg=C["BG"], fg=C["TEXT"],
                 font=(FONT, 24, "bold")).pack()
        tk.Label(top, text=self.lang["app_subtitle"],
                 bg=C["BG"], fg=C["MUTED"], font=(FONT, 10)).pack(pady=(2, 0))
        tk.Label(top, text=f"{self.lang['saves_to']} {self.save_folder}",
                 bg=C["BG"], fg=C["MUTED"], font=(FONT, 8)).pack(pady=(4, 8))

        drop_card = tk.Frame(parent, bg=C["BG_SOFT"],
                             highlightbackground=C["BORDER"],
                             highlightthickness=1)
        drop_card.pack(fill="x", padx=40, pady=(0, 14))

        self.drop_zone = tk.Frame(drop_card, bg=C["BG_SOFT"],
                                  highlightbackground=C["ACCENT"],
                                  highlightthickness=2)
        self.drop_zone.pack(fill="x", padx=20, pady=20)

        self.drop_label = tk.Label(
            self.drop_zone, text=self.lang["drop_hint"],
            bg=C["BG_SOFT"], fg=C["MUTED"], font=(FONT, 12), justify="center",
            padx=20, pady=24)
        self.drop_label.pack(fill="x")

        self.src_var = tk.StringVar(value="")
        self.src_var_full = ""

        btn_row = tk.Frame(drop_card, bg=C["BG_SOFT"])
        btn_row.pack(fill="x", padx=20, pady=(0, 14))

        tk.Button(btn_row, text=self.lang["btn_pick"],
                  command=self._pick_source,
                  bg=C["ACCENT"], fg="white",
                  activebackground=C["ACCENT_HI"],
                  activeforeground="white", relief="flat", bd=0,
                  font=(FONT, 10, "bold"), cursor="hand2",
                  padx=16, pady=9).pack(side="left")

        self.format_hint = tk.Label(btn_row, text="", bg=C["BG_SOFT"],
                                    fg=C["MUTED"], font=(FONT, 9))
        self.format_hint.pack(side="left", padx=(14, 0))

        self.file_label = tk.Label(drop_card, textvariable=self.src_var,
                                   bg=C["BG_SOFT"], fg=C["TEXT"],
                                   font=(FONT, 10, "bold"), anchor="w")
        self.file_label.pack(fill="x", padx=20, pady=(0, 12))

        if DND_OK:
            for widget in (self.drop_zone, self.drop_label):
                try:
                    widget.drop_target_register(DND_FILES)
                    widget.dnd_bind("<<Drop>>", self._on_drop)
                except Exception:
                    pass

        c1 = card(parent)
        c1.pack(fill="both", expand=True, padx=40, pady=(0, 10))

        tk.Label(c1, text=self.lang["format_title"], bg=C["CARD"],
                 fg=C["MUTED"], font=(FONT, 8, "bold")).pack(
            anchor="w", padx=18, pady=(12, 6))

        panels = tk.Frame(c1, bg=C["CARD"])
        panels.pack(fill="both", expand=True, padx=18, pady=(0, 14))

        self.from_panel = tk.Frame(panels, bg=C["BG_SOFT"],
                                   highlightbackground=C["BORDER"],
                                   highlightthickness=1)
        self.from_panel.pack(side="left", fill="both", expand=True)

        self.to_panel = tk.Frame(panels, bg=C["BG_SOFT"],
                                 highlightbackground=C["BORDER"],
                                 highlightthickness=1)
        self.to_panel.pack(side="left", fill="both", expand=True, padx=(12, 0))

        self.from_chips = {}
        self.to_chips = {}
        self.current_from = None
        self.current_to = None

        self._build_from_panel()
        self._build_to_panel()

        bottom = tk.Frame(parent, bg=C["BG"])
        bottom.pack(side="bottom", fill="x", padx=40, pady=(0, 6))

        self.btn = RoundedButton(bottom, self.lang["btn_convert"],
                                 self._start, width=740, height=54)
        self.btn.pack(fill="x", expand=True, pady=(8, 6))

        self.status = tk.Label(bottom, text=self.lang["status_ready"],
                               bg=C["BG"], fg=C["MUTED"], font=(FONT, 10))
        self.status.pack()

        self.progress = ttk.Progressbar(bottom, mode="indeterminate",
                                        length=740)
        self.progress.pack(fill="x", pady=(6, 0))

    # ---------- Панели форматов ----------
    def _build_from_panel(self):
        tk.Label(self.from_panel, text=self.lang["format_from"],
                 bg=C["BG_SOFT"], fg=C["MUTED"],
                 font=(FONT, 8, "bold")).pack(anchor="w", padx=12, pady=(8, 4))

        grid = tk.Frame(self.from_panel, bg=C["BG_SOFT"])
        grid.pack(padx=10, pady=(0, 8), anchor="nw")

        from_list = [
            ("PDF", "📄"), ("Word", "📝"), ("Excel", "📊"),
            ("CSV", "📋"), ("Изображение", "🖼️"), ("Изображения", "🖼️"),
            ("PowerPoint", "📽️"), ("HTML", "🌐"), ("TXT", "📝"),
            ("Markdown", "📘"),
        ]

        for i, (name, icon) in enumerate(from_list):
            chip = FormatChip(grid, name, icon, False,
                              self._on_from_click, width=112, height=64)
            chip.grid(row=i // 3, column=i % 3, padx=4, pady=4)
            self.from_chips[name] = chip

    def _build_to_panel(self):
        tk.Label(self.to_panel, text=self.lang["format_to"],
                 bg=C["BG_SOFT"], fg=C["MUTED"],
                 font=(FONT, 8, "bold")).pack(anchor="w", padx=12, pady=(8, 4))
        self.to_grid = tk.Frame(self.to_panel, bg=C["BG_SOFT"])
        self.to_grid.pack(padx=10, pady=(0, 8), anchor="nw")

    def _on_from_click(self, name):
        if self.current_from == name:
            return
        if self.current_from and self.current_from in self.from_chips:
            self.from_chips[self.current_from].set_selected(False)
        self.current_from = name
        self.from_chips[name].set_selected(True)
        self._refresh_to_panel()

    def _refresh_to_panel(self):
        for w in self.to_grid.winfo_children():
            w.destroy()
        self.to_chips = {}
        self.current_to = None

        if not self.current_from:
            return

        options = self._get_to_options(self.current_from)
        if not options:
            tk.Label(self.to_grid, text="—", bg=C["BG_SOFT"], fg=C["MUTED"],
                     font=(FONT, 9)).grid(row=0, column=0, padx=10, pady=20)
            return

        for i, (name, icon) in enumerate(options):
            chip = FormatChip(self.to_grid, name, icon, False,
                              self._on_to_click, width=112, height=64)
            chip.grid(row=i // 3, column=i % 3, padx=4, pady=4)
            self.to_chips[name] = chip

    def _get_to_options(self, from_name):
        mapping = {
            "PDF": [
                ("Word", "📄"), ("Текст", "📝"), ("Excel", "📊"),
                ("CSV", "📋"), ("HTML", "🌐"), ("PNG", "🖼️"),
                ("JPG", "🖼️"),
            ],
            "Word": [
                ("PDF", "📄"), ("Текст", "📝"), ("HTML", "🌐"),
            ],
            "Excel": [
                ("PDF", "📄"), ("CSV", "📋"), ("Текст", "📝"),
            ],
            "CSV": [
                ("Excel", "📊"), ("PDF", "📄"),
            ],
            "Изображение": [
                ("PNG", "🖼️"), ("JPG", "🖼️"), ("WEBP", "🖼️"),
            ],
            "Изображения": [
                ("PDF", "📄"),
            ],
            "PowerPoint": [
                ("PDF", "📄"), ("Текст", "📝"),
            ],
            "HTML": [
                ("PDF", "📄"), ("Текст", "📝"),
            ],
            "TXT": [
                ("PDF", "📄"), ("Word", "📄"),
            ],
            "Markdown": [
                ("HTML", "🌐"), ("PDF", "📄"),
            ],
        }
        return mapping.get(from_name, [])

    def _on_to_click(self, name):
        if self.current_to == name:
            return
        if self.current_to and self.current_to in self.to_chips:
            self.to_chips[self.current_to].set_selected(False)
        self.current_to = name
        self.to_chips[name].set_selected(True)

    # ---------- Drag & Drop ----------
    def _on_drop(self, event):
        raw = event.data
        try:
            files = self.root.tk.splitlist(raw)
        except Exception:
            files = [raw.strip("{}")]
        if not files:
            return
        self._set_source(files[0])

    def _set_source(self, path):
        self.src_var_full = path
        name = os.path.basename(path) or path

        detected = detect_source_format(path)
        if detected:
            if self.current_from and self.current_from in self.from_chips:
                self.from_chips[self.current_from].set_selected(False)
            self.current_from = detected
            if detected in self.from_chips:
                self.from_chips[detected].set_selected(True)
            self._refresh_to_panel()
            self.format_hint.config(
                text=f"{self.lang['detected']} {detected}", fg=C["GREEN"])
        else:
            ext = os.path.splitext(path)[1] or "?"
            self.format_hint.config(
                text=f"{self.lang['not_detected']} ({ext})", fg=C["DANGER"])

        size = ""
        try:
            size_kb = os.path.getsize(path) / 1024
            size = (f"  ({size_kb / 1024:.1f} MB)" if size_kb > 1024
                    else f"  ({size_kb:.0f} KB)")
        except Exception:
            pass

        self.src_var.set(f"✓  {name}{size}")
        self.drop_label.config(text=f"📎  {name}", fg=C["GREEN"])

    def _pick_source(self):
        path = filedialog.askopenfilename(
            title="...",
            filetypes=[
                ("All supported",
                 "*.pdf *.docx *.xlsx *.csv *.pptx *.html *.htm *.txt *.md "
                 "*.png *.jpg *.jpeg *.bmp *.tiff *.webp"),
                ("All files", "*.*"),
            ])
        if path:
            self._set_source(path)

    def _get_mode_key(self):
        if not self.current_from or not self.current_to:
            return None
        key = f"{self.current_from} → {self.current_to}"
        if key in MODES:
            return key
        if self.current_to == "Текст":
            alt = f"{self.current_from} → TXT"
            if alt in MODES:
                return alt
        return None

    # ---------- Конвертация ----------
    def _start(self):
        mode = self._get_mode_key()
        if not mode:
            messagebox.showwarning(self.lang["warn_title"],
                                   self.lang["err_no_target"])
            return
        src = self.src_var_full
        if not src or not os.path.exists(src):
            messagebox.showerror(self.lang["err_title"],
                                 self.lang["err_no_file"])
            return

        _, ext, func, _ = MODES[mode]
        original_name = os.path.basename(src)
        dst = unique_path(self.save_folder, original_name, ext or "png")

        self.btn.set_disabled(True)
        self.status.config(text=self.lang["status_working"], fg=C["ACCENT"])
        self.progress.start(12)

        threading.Thread(target=self._worker,
                         args=(func, src, dst), daemon=True).start()

    def _worker(self, func, src, dst):
        try:
            res = func(src, dst)
            self.root.after(0, self._done, True, self._msg(res, dst))
        except Exception as e:
            self.root.after(0, self._done, False, str(e))

    def _msg(self, res, dst):
        if isinstance(res, list):
            return f"{self.lang['done_msg']}{os.path.dirname(dst)} ({len(res)})"
        return f"{self.lang['done_msg']}{dst}"

    def _done(self, ok, msg):
        self.progress.stop()
        self.btn.set_disabled(False)
        if ok:
            self.status.config(text=self.lang["status_done"], fg=C["GREEN"])
            messagebox.showinfo(self.lang["ok_title"], msg)
        else:
            self.status.config(text=self.lang["status_error"], fg=C["DANGER"])
            messagebox.showerror(self.lang["err_title"], msg)


# =========================================================
#                   ЗАПУСК
# =========================================================

if __name__ == "__main__":
    settings = load_settings()
    if DND_OK:
        root = TkinterDnD.Tk()
    else:
        root = tk.Tk()
        print("ВНИМАНИЕ: tkinterdnd2 не установлен — drag & drop недоступен.")
        print("Установи: python -m pip install tkinterdnd2")
    App(root, settings)
    root.mainloop()