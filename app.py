import os
import sys
import base64
import io
import subprocess
import re
import shlex
import threading
import json
import time
import uuid
import tkinter as tk
from tkinter import colorchooser
from pathlib import Path
from typing import List, Optional, Tuple, Dict
from tkinter import filedialog, messagebox, simpledialog, ttk

# Для контекстного меню Windows и печати
try:
    import winreg
except ImportError:
    winreg = None

try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
    DND_AVAILABLE = True
except Exception:
    DND_AVAILABLE = False
    TkinterDnD = tk.Tk
    DND_FILES = None

import requests
from PIL import Image, ImageOps, ImageTk, ImageDraw, ImageFont
import fitz  # PyMuPDF
from psd_tools import PSDImage
from docx import Document


# --- КОНСТАНТЫ ---
DEFAULT_BASE_URL = "https://litellm.tokengate.ru/v1"
OCR_MODEL = "google/gemini-2.0-flash-lite-001"
FONT_MODEL = "google/gemini-2.0-flash-lite-001"

FAL_AI_URL = "https://fal.run/fal-ai/gemini-25-flash-image/edit"
DEFAULT_FAL_KEY = "7cf0d5a5-83fd-4bf3-95ca-6a8764747759:307c63d391c8e82d8d2b7f7c3fbfabd0"

FAL_QUEUE_BASE = "https://queue.fal.run"
FAL_ESRGAN_MODEL_ID = "fal-ai/esrgan"
FAL_CLARITY_MODEL_ID = "fal-ai/clarity-upscaler"

CLARITY_PRICE_PER_MEGAPIXEL = 0.03
ESRGAN_COST_NOTE = "ESRGAN: цена зависит от compute time"

SUPPORTED_IMAGE_SUFFIXES = {".jpg", ".jpeg", ".png", ".bmp", ".webp", ".tif", ".tiff", ".gif", ".jfif", ".psd"}
SUPPORTED_OFFICE_SUFFIXES = {".doc", ".docx", ".xls", ".xlsx", ".ppt", ".pptx", ".odt", ".ods", ".odp"}
SUPPORTED_INPUT_SUFFIXES = SUPPORTED_IMAGE_SUFFIXES | {".pdf"} | SUPPORTED_OFFICE_SUFFIXES

# --- ЛОКАЛИЗАЦИЯ (RU) ---
I18N = {
    "api_key_empty": "API key пустой",
    "fal_key_empty": "Fal.ai key пустой",
    "fal_no_request_id": "Fal не вернул request_id: {data}",
    "fal_timeout": "Fal не вернул результат апскейла вовремя.",
    "ocr_prompt": "Распознай весь текст максимально точно. Сохрани исходный язык и структуру.",
    "font_prompt": "Проанализируй шрифт. Дай 5 вариантов с названиями и категорией.",
    "api_no_image_url": "API ответил успешно, но не вернул ссылку на изображение.",
    "status_ready": "Готово к работе.",
    "status_dnd_off": "ВНИМАНИЕ: Drag & Drop отключен",
    "status_field_copied": "Поле скопировано.",
    "status_field_pasted": "Поле вставлено.",
    "save_preset_title": "Сохранить пресет",
    "save_preset_prompt": "Введите название для нового пресета:",
    "error_title": "Ошибка",
    "warn_file_required": "Нужен файл",
    "all_files": "Все файлы",
    "font_wait": "Ожидайте...",
    "font_nothing": "Ничего не найдено.",
    "select_image": "Выберите изображение.",
    "select_file": "Выберите файл.",
    "no_key_title": "Нет ключа",
    "no_key_msg": "Введите Fal.ai Key в настройках.",
    "upscale_start": "Апскейл: отправка в Fal.ai...",
    "upscale_done": "Апскейл завершен: {name}",
    "upscale_error": "Ошибка апскейла.",
    "docx_not_created_yet": "DOCX ещё не создан.",
    "docx_not_created": "DOCX не создан.",
    "status_done": "Завершено.",
    "status_processing": "В процессе",
    "status_queue": "В очереди",
    "status_queue_count": "В очереди: {count}",
    "converter_title": "Конвертер",
    "fonts_title": "Поиск шрифта",
    "upscale_title": "Апскейл",
    "settings_title": "⚙ Настройки",
    "ocr_tab_title": "Распознавание",
    "preset_saved": "Пресет успешно сохранен!",
}

def tr(key: str, **kwargs) -> str:
    text = I18N.get(key, key)
    return text.format(**kwargs) if kwargs else text

class ApiResultError(Exception):
    pass

# --- КЛАСС ДЛЯ ВСПЛЫВАЮЩИХ ПОДСКАЗОК (TOOLTIP) ---
class Tooltip:
    def __init__(self, widget, text):
        self.widget = widget
        self.text = text
        self.tooltip_window = None
        self.widget.bind("<Enter>", self.show)
        self.widget.bind("<Leave>", self.hide)

    def show(self, event=None):
        try: x, y, cx, cy = self.widget.bbox("insert")
        except Exception: x, y = 0, 0
        x += self.widget.winfo_rootx() + 25
        y += self.widget.winfo_rooty() + 25
        self.tooltip_window = tw = tk.Toplevel(self.widget)
        tw.wm_overrideredirect(True)
        tw.wm_geometry(f"+{x}+{y}")
        label = tk.Label(tw, text=self.text, justify="left", background="#17311A", foreground="white", relief="solid", borderwidth=0, font=("Segoe UI", 9), padx=8, pady=4)
        label.pack()

    def hide(self, event=None):
        if self.tooltip_window:
            self.tooltip_window.destroy()
            self.tooltip_window = None

# --- КЛАСС СКРОЛЛИРУЕМОГО ФРЕЙМА ---
class ScrollableFrame(ttk.Frame):
    def __init__(self, container, *args, **kwargs):
        super().__init__(container, *args, **kwargs)
        canvas = tk.Canvas(self, borderwidth=0, highlightthickness=0, bg="#FFFFFF")
        scrollbar = ttk.Scrollbar(self, orient="vertical", command=canvas.yview)
        self.scrollable_inner = ttk.Frame(canvas, style="Surface.TFrame")
        self.scrollable_inner.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=self.scrollable_inner, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

# --- ВСПОМОГАТЕЛЬНЫЕ ФУНКЦИИ ---
def _safe_stem(path: Path) -> str:
    return re.sub(r"[^a-zA-Z0-9а-яА-Я_-]+", "_", path.stem).strip("_") or "file"

def _ensure_rgb(img: Image.Image, background=(255, 255, 255)) -> Image.Image:
    img = ImageOps.exif_transpose(img)
    if img.mode in ("RGBA", "LA") or (img.mode == "P" and "transparency" in img.info):
        bg = Image.new("RGB", img.size, background)
        alpha = img.convert("RGBA")
        bg.paste(alpha, mask=alpha.split()[-1])
        return bg
    return img.convert("RGB")

def _headers(api_key: str) -> dict:
    if not api_key or not api_key.strip(): raise ValueError(tr("api_key_empty"))
    return {"Authorization": f"Bearer {api_key.strip()}"}

def encode_image_b64(file_path: str) -> str:
    with open(file_path, "rb") as f: return base64.b64encode(f.read()).decode("utf-8")

def _guess_mime(path: str) -> str:
    suffix = Path(path).suffix.lower()
    mapping = {".jpg": "image/jpeg", ".jpeg": "image/jpeg", ".jfif": "image/jpeg", ".png": "image/png", ".webp": "image/webp", ".tif": "image/tiff", ".tiff": "image/tiff", ".bmp": "image/bmp", ".gif": "image/gif"}
    return mapping.get(suffix, "image/jpeg")

def _post_json(base_url: str, endpoint: str, api_key: str, payload: dict) -> dict:
    url = f"{base_url.rstrip('/')}/{endpoint.lstrip('/')}"
    response = requests.post(url, headers={**_headers(api_key), "Content-Type": "application/json"}, json=payload, timeout=240)
    if response.status_code >= 400: raise ApiResultError(f"HTTP {response.status_code}: {response.text[:1200]}")
    return response.json()

def _image_content_for_model(file_path: str):
    return {"type": "image_url", "image_url": {"url": f"data:{_guess_mime(file_path)};base64,{encode_image_b64(file_path)}"}}

def normalize_dropped_paths(raw_data: str) -> List[str]:
    if not raw_data: return []
    if raw_data.startswith('{'): return re.findall(r'\{(.*?)\}', raw_data)
    try: return shlex.split(raw_data)
    except: return raw_data.split()

def expand_paths_for_converter(paths: List[str]) -> List[str]:
    result, seen = [], set()
    for p in paths:
        path = Path(p.strip('"'))
        if path.is_file() and path.suffix.lower() in SUPPORTED_INPUT_SUFFIXES:
            fp = str(path.resolve())
            if fp not in seen:
                seen.add(fp)
                result.append(fp)
        elif path.is_dir():
            for child in path.rglob("*"):
                if child.is_file() and child.suffix.lower() in SUPPORTED_INPUT_SUFFIXES:
                    fp = str(child.resolve())
                    if fp not in seen:
                        seen.add(fp)
                        result.append(fp)
    return result

def convert_any_to_jpeg(file_path: str, output_dir: Optional[str] = None) -> List[str]:
    src = Path(file_path)
    suffix = src.suffix.lower()
    out_dir = Path(output_dir) if output_dir else src.parent
    out_dir.mkdir(parents=True, exist_ok=True)

    if suffix == ".psd":
        psd = PSDImage.open(src)
        out = out_dir / f"{_safe_stem(src)}.jpg"
        psd.composite().convert("RGB").save(out, "JPEG", quality=95)
        return [str(out)]

    if suffix == ".pdf":
        doc = fitz.open(src)
        paths = []
        for i in range(len(doc)):
            pix = doc[i].get_pixmap(dpi=200)
            img = Image.open(io.BytesIO(pix.tobytes("png")))
            p = out_dir / f"{_safe_stem(src)}_p{i+1}.jpg"
            img.convert("RGB").save(p, "JPEG", quality=95)
            paths.append(str(p))
        doc.close()
        return paths

    if suffix in SUPPORTED_OFFICE_SUFFIXES:
        subprocess.run(["soffice", "--headless", "--convert-to", "pdf", "--outdir", str(out_dir), str(src)], check=True)
        pdf_tmp = out_dir / f"{src.stem}.pdf"
        res = convert_any_to_jpeg(str(pdf_tmp), str(out_dir))
        if pdf_tmp.exists(): os.remove(pdf_tmp)
        return res

    img = Image.open(src)
    out = out_dir / f"{_safe_stem(src)}.jpg"
    _ensure_rgb(img).save(out, "JPEG", quality=95)
    return [str(out)]

def get_image_megapixels(file_path: str) -> float:
    with Image.open(file_path) as img:
        img = ImageOps.exif_transpose(img)
        return (img.width * img.height) / 1_000_000

def estimate_clarity_cost(file_path: str) -> float:
    return get_image_megapixels(file_path) * CLARITY_PRICE_PER_MEGAPIXEL

def _fal_headers_queue(fal_key: str) -> dict:
    if not fal_key or not fal_key.strip(): raise ValueError(tr("fal_key_empty"))
    return {"Authorization": f"Key {fal_key.strip()}", "Content-Type": "application/json", "Accept": "application/json"}

def fal_submit_and_wait(model_id: str, payload: dict, fal_key: str, status_callback=None, timeout: int = 300, poll_interval: float = 2.0) -> dict:
    submit_url = f"{FAL_QUEUE_BASE}/{model_id}"
    headers = _fal_headers_queue(fal_key)

    submit_res = requests.post(submit_url, json=payload, headers=headers, timeout=60)
    if submit_res.status_code >= 400: raise Exception(f"Fal submit error {submit_res.status_code}: {submit_res.text[:1200]}")

    submit_data = submit_res.json()
    request_id = submit_data.get("request_id")
    if not request_id: raise Exception(tr("fal_no_request_id", data=submit_data))

    status_url = submit_data.get("status_url") or f"{FAL_QUEUE_BASE}/{model_id}/requests/{request_id}/status"
    result_url = submit_data.get("response_url") or f"{FAL_QUEUE_BASE}/{model_id}/requests/{request_id}"

    started = time.time()
    last_status = None

    while time.time() - started < timeout:
        status_res = requests.get(status_url, headers=headers, timeout=60)
        if status_res.status_code not in (200, 202): raise Exception(f"Fal status error {status_res.status_code}: {status_res.text[:1200]}")
        try: status_data = status_res.json()
        except: status_data = {}

        status = status_data.get("status", "IN_PROGRESS")
        if status != last_status and status_callback:
            status_callback(status)
            last_status = status

        if status == "COMPLETED":
            result_res = requests.get(result_url, headers=headers, timeout=60)
            if result_res.status_code >= 400: raise Exception(f"Fal result error {result_res.status_code}: {result_res.text[:1200]}")
            return result_res.json()

        if "image" in status_data or "images" in status_data: return status_data
        time.sleep(poll_interval)
    raise TimeoutError(tr("fal_timeout"))

def ocr_file(file_path: str, api_key: str, base_url: str, model: str, save_docx: bool) -> Tuple[str, Optional[str]]:
    content = [{"type": "text", "text": tr("ocr_prompt")}]
    suffix = Path(file_path).suffix.lower()
    if suffix in SUPPORTED_OFFICE_SUFFIXES or suffix == ".pdf":
        for img_p in convert_any_to_jpeg(file_path): content.append(_image_content_for_model(img_p))
    else: content.append(_image_content_for_model(file_path))

    res = _post_json(base_url, "/chat/completions", api_key, {"model": model, "messages": [{"role": "user", "content": content}], "temperature": 0})
    text = (((res.get("choices") or [{}])[0].get("message") or {}).get("content") or "").strip()

    docx_path = None
    if save_docx and text:
        docx_path = str(Path(file_path).with_suffix(".docx"))
        doc = Document()
        doc.add_heading("OCR Result", 0)
        doc.add_paragraph(text)
        doc.save(docx_path)
    return text, docx_path

def detect_font_candidates(file_path: str, api_key: str, base_url: str, model: str) -> str:
    payload = {"model": model, "messages": [{"role": "user", "content": [{"type": "text", "text": tr("font_prompt")}, _image_content_for_model(file_path)]}], "temperature": 0.2}
    res = _post_json(base_url, "/chat/completions", api_key, payload)
    return (((res.get("choices") or [{}])[0].get("message") or {}).get("content") or "").strip()

def retouch_image_fal(file_path: str, prompt: str, fal_key: str) -> str:
    src = Path(file_path)
    image_uri = f"data:{_guess_mime(str(src))};base64,{encode_image_b64(str(src))}"
    strict_prompt = prompt + " STRICT INSTRUCTION: DO NOT change the facial identity, geometry, eyes, or bone structure under any circumstances. Only perform skin retouching and blemish removal."
    payload = {"image_urls": [image_uri], "prompt": strict_prompt}
    headers = {"Authorization": f"Key {fal_key.strip()}", "Content-Type": "application/json"}
    res = requests.post(FAL_AI_URL, json=payload, headers=headers, timeout=120)
    if res.status_code != 200: raise Exception(f"API Error {res.status_code}: {res.text}")
    image_url = res.json().get("images", [{}])[0].get("url") or res.json().get("url")
    if not image_url: raise Exception(tr("api_no_image_url"))
    out_path = str(src.parent / f"retouched_{src.stem}.jpg")
    with open(out_path, "wb") as f: f.write(requests.get(image_url).content)
    return out_path

def composite_uniform_fal(person_path: str, uniform_path: str, prompt: str, fal_key: str) -> str:
    p_src, u_src = Path(person_path), Path(uniform_path)
    p_uri = f"data:{_guess_mime(str(p_src))};base64,{encode_image_b64(str(p_src))}"
    u_uri = f"data:{_guess_mime(str(u_src))};base64,{encode_image_b64(str(u_src))}"
    strict_prompt = f"The first image is a person. The second image is a uniform/clothing. Task: Realistically composite the uniform from the second image onto the person in the first image. Adjust lighting and shadows to make it look natural. STRICT RULE: DO NOT change the facial identity, geometry, or facial features of the person in the first image. Additional instructions: {prompt}"
    payload = {"image_urls": [p_uri, u_uri], "prompt": strict_prompt}
    headers = {"Authorization": f"Key {fal_key.strip()}", "Content-Type": "application/json"}
    res = requests.post(FAL_AI_URL, json=payload, headers=headers, timeout=120)
    if res.status_code != 200: raise Exception(f"API Error {res.status_code}: {res.text}")
    image_url = res.json().get("images", [{}])[0].get("url") or res.json().get("url")
    if not image_url: raise Exception(tr("api_no_image_url"))
    out_path = str(p_src.parent / f"uniformed_{p_src.stem}.jpg")
    with open(out_path, "wb") as f: f.write(requests.get(image_url).content)
    return out_path


# --- ПОЛУЧЕНИЕ СИСТЕМНЫХ ШРИФТОВ WINDOWS ---
def get_system_fonts() -> dict:
    fonts = {}
    font_dirs = [Path("C:/Windows/Fonts"), Path(os.environ.get('LOCALAPPDATA', '')) / "Microsoft/Windows/Fonts"]
    for font_dir in font_dirs:
        if font_dir.exists():
            for f in font_dir.glob("*.[tT][tT][fF]"): fonts[f.stem.lower()] = str(f)
            for f in font_dir.glob("*.[oO][tT][fF]"): fonts[f.stem.lower()] = str(f)
    if not fonts: fonts["default"] = "default"
    return fonts


# --- ГРАФИЧЕСКИЙ ИНТЕРФЕЙС ---
class FujifilmStudio:
    def __init__(self, root):
        self.root = root
        self.root.title("FUJIFILM Studio")
        self.root.geometry("1500x980")
        self.root.minsize(1280, 820)

        self.api_key = tk.StringVar(value=os.getenv("FUJIFILM_API_KEY", ""))
        self.base_url = tk.StringVar(value=DEFAULT_BASE_URL)
        self.fal_api_key = tk.StringVar(value=os.getenv("FAL_API_KEY", DEFAULT_FAL_KEY))
        self.status_var = tk.StringVar(value=tr("status_ready") if DND_AVAILABLE else tr("status_dnd_off"))
        self.progress_var = tk.DoubleVar(value=0.0)
        self.is_dark_mode = tk.BooleanVar(value=False)

        self.converter_files = []
        self.converter_out_dir = tk.StringVar(value="")

        self.font_file_path = tk.StringVar(value="")
        self.ocr_file_path = tk.StringVar(value="")
        self.retouch_file_path = tk.StringVar(value="")
        self.upscale_file_path = tk.StringVar(value="")
        self.up_scale_var = tk.StringVar(value="2")
        self.upscale_model_var = tk.StringVar(value="ESRGAN")
        self.upscale_cost_var = tk.StringVar(value=ESRGAN_COST_NOTE)

        self.wardrobe_person_path = tk.StringVar(value="")
        self.wardrobe_bank_dir = tk.StringVar(value="")
        self.wardrobe_selected_uniform_path = tk.StringVar(value="")
        self.wardrobe_categories = {}
        self.wardrobe_current_category = tk.StringVar(value="")
        self.wardrobe_thumbnails = []

        # --- БЛАНКИ (Шаблоны) ---
        self.available_fonts = get_system_fonts() 
        self.forms_db_file = Path("fujifilm_forms.json")
        self.forms_db = self.load_forms_db()
        
        self.editor_bg_path = tk.StringVar(value="")
        self.editor_bg_image = None
        self.editor_bg_preview_base = None 
        
        self.editor_zoom = 1.0
        self.last_zoom = -1.0 
        self.canvas_offset_x = 0
        self.canvas_offset_y = 0
        
        self.editor_fields = []
        self.editor_selected_id = None
        self.drag_data = {"x": 0, "y": 0, "offset_x": 0, "offset_y": 0}
        self.drag_mode = "move" 
        self.clipboard_field = None 
        self.current_bboxes = {} 
        
        self.bg_item = None
        self.sel_rect_item = None
        self.sel_handle_item = None

        self._updating_props = False
        self.prop_name = tk.StringVar()
        self.prop_ph = tk.StringVar()
        self.prop_size = tk.IntVar(value=32)
        
        default_font_name = "arial" if "arial" in self.available_fonts else list(self.available_fonts.keys())[0]
        self.prop_font = tk.StringVar(value=default_font_name)
        self.prop_color = tk.StringVar(value="#000000")
        
        self.prop_name.trace_add("write", self.on_prop_change)
        self.prop_ph.trace_add("write", self.on_prop_change)
        self.prop_size.trace_add("write", self.on_prop_change)
        self.prop_font.trace_add("write", self.on_prop_change)
        self.prop_color.trace_add("write", self.on_prop_change)

        self.filler_selected_template = tk.StringVar()
        self.filler_entries_vars = {}
        self.filler_zoom = 1.0
        self.filler_last_zoom = -1.0
        self.filler_current_image = None
        self.filler_bg_item = None
        
        self.presets_file = Path("fujifilm_presets.json")
        self.presets = self.load_presets()
        self.current_preset_var = tk.StringVar(value=list(self.presets.keys())[0] if self.presets else "")

        self.settings_file = Path("fujifilm_settings.json")
        self.load_settings()

        self.undo_stack = []
        self.redo_stack = []
        self.max_undo = 50

        self.colors = {
            "bg": "#F3F8F4", "surface": "#FFFFFF", "surface_alt": "#EEF6F0",
            "border": "#D6E6D8", "accent": "#2E7D32", "accent_soft": "#E1F1E3",
            "accent_hover": "#256628", "text": "#17311A", "muted": "#6C8370",
            "danger": "#C84B4B", "drop": "#F8FCF8", "header": "#17311A", "selection": "#2196F3",
            "handle": "#FFFFFF"
        }
        self.dark_colors = {
            "bg": "#121212", "surface": "#1E1E1E", "surface_alt": "#2A2A2A",
            "border": "#404040", "accent": "#4CAF50", "accent_soft": "#2E2E2E",
            "accent_hover": "#388E3C", "text": "#FFFFFF", "muted": "#B0B0B0",
            "danger": "#F44336", "drop": "#2A2A2A", "header": "#FFFFFF", "selection": "#2196F3",
            "handle": "#FFFFFF"
        }

        self.configure_style()
        self.build_ui()
        self.setup_hotkeys()
        self.setup_settings_autosave()

    def configure_style(self):
        self.root.configure(bg=self.colors["bg"])
        style = ttk.Style()
        style.theme_use("clam")

        style.configure("TFrame", background=self.colors["bg"])
        style.configure("Surface.TFrame", background=self.colors["surface"])
        style.configure("Card.TFrame", background=self.colors["surface"], relief="flat")
        style.configure("Soft.TFrame", background=self.colors["surface_alt"])

        style.configure("TLabel", background=self.colors["bg"], foreground=self.colors["text"], font=("Segoe UI", 10))
        style.configure("Muted.TLabel", background=self.colors["surface"], foreground=self.colors["muted"], font=("Segoe UI", 10))
        style.configure("SectionTitle.TLabel", background=self.colors["surface"], foreground=self.colors["text"], font=("Segoe UI Semibold", 13))
        style.configure("HeroTitle.TLabel", background=self.colors["bg"], foreground=self.colors["header"], font=("Segoe UI Semibold", 24))
        style.configure("HeroSub.TLabel", background=self.colors["bg"], foreground=self.colors["muted"], font=("Segoe UI", 10))
        style.configure("Field.TLabel", background=self.colors["surface"], foreground=self.colors["muted"], font=("Segoe UI", 9))

        style.configure("TEntry", fieldbackground=self.colors["surface"], foreground=self.colors["text"], bordercolor=self.colors["border"], padding=8, relief="flat")
        style.configure("TCombobox", fieldbackground=self.colors["surface"], background=self.colors["surface"], foreground=self.colors["text"], bordercolor=self.colors["border"], padding=6, relief="flat")

        style.configure("TNotebook", background=self.colors["bg"], borderwidth=0, tabmargins=(0, 0, 0, 0))
        style.configure("TNotebook.Tab", background=self.colors["surface_alt"], foreground=self.colors["muted"], padding=(18, 10), font=("Segoe UI Semibold", 10), borderwidth=0)
        style.map("TNotebook.Tab", background=[("selected", self.colors["surface"])], foreground=[("selected", self.colors["accent"])])

        style.configure("Accent.TButton", font=("Segoe UI Semibold", 10), foreground="white", background=self.colors["accent"], padding=(14, 10), borderwidth=0, relief="flat")
        style.map("Accent.TButton", background=[("active", self.colors["accent_hover"])])

        style.configure("Secondary.TButton", font=("Segoe UI Semibold", 10), foreground=self.colors["text"], background=self.colors["accent_soft"], padding=(12, 9), borderwidth=0, relief="flat")
        style.configure("Ghost.TButton", font=("Segoe UI", 10), foreground=self.colors["text"], background=self.colors["surface"], padding=(10, 8), borderwidth=1, relief="flat", bordercolor=self.colors["border"])

        style.configure("Treeview", background=self.colors["surface"], fieldbackground=self.colors["surface"], foreground=self.colors["text"], rowheight=32, borderwidth=0)
        style.configure("Treeview.Heading", background=self.colors["surface_alt"], foreground=self.colors["text"], font=("Segoe UI Semibold", 10), borderwidth=0)

    def build_ui(self):
        outer = ttk.Frame(self.root, padding=(22, 18, 22, 18))
        outer.pack(fill="both", expand=True)
        outer.columnconfigure(0, weight=1)
        outer.rowconfigure(1, weight=1)

        self.build_header(outer)
        self.build_tabs(outer)
        self.build_statusbar(outer)

    def build_header(self, parent):
        header = ttk.Frame(parent)
        header.grid(row=0, column=0, sticky="ew", pady=(0, 14))
        header.columnconfigure(1, weight=1)

        brand = ttk.Frame(header)
        brand.grid(row=0, column=0, sticky="w")
        tk.Label(brand, text="FUJIFILM", bg=self.colors["accent"], fg="white", font=("Segoe UI Black", 13), padx=12, pady=7).pack(side="left")

        brand_text = ttk.Frame(brand)
        brand_text.pack(side="left", padx=(12, 0))
        ttk.Label(brand_text, text="Studio", style="HeroTitle.TLabel").pack(anchor="w")
        ttk.Label(brand_text, text="Инструментарий: Ретушь, Костюмер, Бланки, OCR, Конвертер.", style="HeroSub.TLabel").pack(anchor="w", pady=(2, 0))

        btn_wrap = tk.Frame(header, bg=self.colors["bg"])
        btn_wrap.grid(row=0, column=1, sticky="e")
        pkm_btn = tk.Button(btn_wrap, text="⊞", font=("Segoe UI", 14), bg=self.colors["surface"], fg=self.colors["muted"], relief="flat", cursor="hand2", width=3, height=1, bd=1, highlightthickness=1, highlightbackground=self.colors["border"], command=self.register_context_menu)
        pkm_btn.pack(side="right")
        Tooltip(pkm_btn, "Добавить в контекстное меню Windows (ПКМ)")

    def build_tabs(self, parent):
        tabs_wrap = ttk.Frame(parent)
        tabs_wrap.grid(row=1, column=0, sticky="nsew")
        tabs_wrap.columnconfigure(0, weight=1)
        tabs_wrap.rowconfigure(0, weight=1)

        self.notebook = ttk.Notebook(tabs_wrap)
        self.notebook.grid(row=0, column=0, sticky="nsew")

        self.build_filler_tab()
        self.build_editor_tab()
        self.build_retouch_tab()
        self.build_wardrobe_tab()
        self.build_converter_tab()
        self.build_font_tab()
        self.build_upscale_tab()
        self.build_ocr_tab()
        self.build_settings_tab()

    def build_statusbar(self, parent):
        status_wrap = tk.Frame(parent, bg=self.colors["surface"], highlightthickness=1, highlightbackground=self.colors["border"])
        status_wrap.grid(row=2, column=0, sticky="ew", pady=(14, 0))
        dot_color = self.colors["danger"] if not DND_AVAILABLE else self.colors["accent"]
        dot = tk.Canvas(status_wrap, width=18, height=18, bg=self.colors["surface"], highlightthickness=0)
        dot.create_oval(5, 5, 13, 13, fill=dot_color, outline="")
        dot.pack(side="left", padx=(10, 6), pady=8)
        tk.Label(status_wrap, textvariable=self.status_var, anchor="w", bg=self.colors["surface"], fg=self.colors["text"], font=("Segoe UI", 10), pady=8).pack(side="left", fill="x", expand=True)
        self.progress_bar = ttk.Progressbar(status_wrap, variable=self.progress_var, maximum=100, mode='determinate', length=200)
        self.progress_bar.pack(side="right", padx=(0, 10), pady=8)

    def make_card(self, parent, title, subtitle=None, padding=16):
        card = tk.Frame(parent, bg=self.colors["surface"], highlightthickness=1, highlightbackground=self.colors["border"])
        inner = ttk.Frame(card, style="Surface.TFrame", padding=padding)
        inner.pack(fill="both", expand=True)
        ttk.Label(inner, text=title, style="SectionTitle.TLabel").pack(anchor="w")
        if subtitle:
            tk.Label(inner, text=subtitle, bg=self.colors["surface"], fg=self.colors["muted"], font=("Segoe UI", 9)).pack(anchor="w", pady=(4, 12))
        return card, inner

    def build_drop_zone(self, parent, text, on_drop, compact=False):
        zone = tk.Label(parent, text=text, justify="center", bg=self.colors["drop"], fg=self.colors["muted"], relief="flat", bd=0, height=5 if compact else 6, font=("Segoe UI", 10), padx=10, pady=10, highlightthickness=1, highlightbackground=self.colors["border"], cursor="hand2")
        zone.pack(fill="x", pady=(0, 12))
        if DND_AVAILABLE:
            zone.drop_target_register(DND_FILES)
            zone.dnd_bind("<<Drop>>", on_drop)
        return zone

    def make_preview_panel(self, parent, title):
        frame = tk.Frame(parent, bg=self.colors["surface"], highlightthickness=1, highlightbackground=self.colors["border"])
        tk.Label(frame, text=title, bg=self.colors["surface"], fg=self.colors["muted"], font=("Segoe UI Semibold", 9)).pack(anchor="w", padx=14, pady=(12, 6))
        label = tk.Label(frame, text="Нет превью", bg="#FCFDFC", fg=self.colors["muted"], bd=0, relief="flat", highlightthickness=0)
        label.pack(fill="both", expand=True, padx=14, pady=(0, 14))
        return frame, label

    # --- УПРАВЛЕНИЕ БАЗАМИ ДАННЫХ И ХОТКЕИ ---
    def setup_hotkeys(self):
        self.root.bind("<Control-c>", self.hotkey_copy)
        self.root.bind("<Control-v>", self.hotkey_paste)
        self.root.bind("<Delete>", self.hotkey_delete)
        self.root.bind("<Control-j>", self.hotkey_duplicate)
        self.root.bind("<Control-J>", self.hotkey_duplicate)
        self.root.bind("<Control-o>", self.hotkey_duplicate)
        self.root.bind("<Control-O>", self.hotkey_duplicate)

    def is_editor_active(self):
        try: return self.notebook.index(self.notebook.select()) == 1
        except: return False

    def is_typing(self):
        focus = self.root.focus_get()
        return isinstance(focus, (tk.Entry, ttk.Entry, tk.Text, ttk.Combobox, ttk.Spinbox))

    def _generate_duplicate_name(self, original_name):
        base_name = original_name
        match = re.match(r"^(.*?)(?: копия(?: \((\d+)\))?)?$", original_name)
        if match: base_name = match.group(1).strip()

        existing_names = [f["name"] for f in self.editor_fields]
        candidate = f"{base_name} копия"
        if candidate not in existing_names: return candidate
            
        counter = 1
        while True:
            candidate = f"{base_name} копия ({counter})"
            if candidate not in existing_names: return candidate
            counter += 1

    def hotkey_copy(self, event):
        if self.is_typing() or not self.is_editor_active() or not self.editor_selected_id: return
        field = next((f for f in self.editor_fields if f["id"] == self.editor_selected_id), None)
        if field:
            self.clipboard_field = field.copy()
            self.set_status(tr("status_field_copied"))

    def hotkey_paste(self, event):
        if self.is_typing() or not self.is_editor_active() or not self.clipboard_field: return
        new_f = self.clipboard_field.copy()
        new_f["id"] = str(uuid.uuid4())
        new_f["name"] = self._generate_duplicate_name(new_f["name"])
        new_f["x"] += 30 
        new_f["y"] += 30
        
        if self.editor_bg_image:
            new_f["x"] = min(new_f["x"], self.editor_bg_image.width - 50)
            new_f["y"] = min(new_f["y"], self.editor_bg_image.height - 50)

        self.editor_fields.append(new_f)
        self.editor_selected_id = new_f["id"]
        self.update_editor_tree()
        self.editor_select_item(new_f["id"])
        self.set_status(tr("status_field_pasted"))

    def hotkey_delete(self, event):
        if self.is_typing() or not self.is_editor_active(): return
        self.editor_delete_field()

    def hotkey_duplicate(self, event):
        if self.is_typing() or not self.is_editor_active(): return
        self.editor_duplicate_field()

    def load_presets(self):
        default_presets = {"Ретушь (Базовая)": "Professional high-end skin retouching...", "Форма (Студия)": "Make the uniform fit perfectly..."}
        if self.presets_file.exists():
            try:
                with open(self.presets_file, "r", encoding="utf-8") as f: default_presets.update(json.load(f))
            except: pass
        return default_presets
        
    def load_forms_db(self) -> dict:
        if self.forms_db_file.exists():
            try:
                with open(self.forms_db_file, "r", encoding="utf-8") as f: return json.load(f)
            except: pass
        return {}

    def save_forms_db(self):
        try:
            with open(self.forms_db_file, "w", encoding="utf-8") as f: json.dump(self.forms_db, f, ensure_ascii=False, indent=4)
        except Exception as e: messagebox.showerror(tr("error_title"), f"Не удалось сохранить базу шаблонов: {e}")

    def save_preset_dialog(self, text_widget):
        prompt = text_widget.get("1.0", "end").strip()
        if not prompt: return
        name = simpledialog.askstring(tr("save_preset_title"), tr("save_preset_prompt"))
        if name and name.strip():
            self.presets[name.strip()] = prompt
            try:
                with open(self.presets_file, "w", encoding="utf-8") as f: json.dump(self.presets, f, ensure_ascii=False, indent=4)
                self.sync_preset_ui()
                self.current_preset_var.set(name.strip())
                self.set_status(tr("preset_saved"))
            except Exception as e: messagebox.showerror(tr("error_title"), str(e))

    def sync_preset_ui(self, event=None):
        keys = list(self.presets.keys())
        if hasattr(self, 'combo_retouch_preset'): self.combo_retouch_preset['values'] = keys
        if hasattr(self, 'combo_wardrobe_preset'): self.combo_wardrobe_preset['values'] = keys
        selected = self.current_preset_var.get()
        if selected in self.presets:
            prompt = self.presets[selected]
            if hasattr(self, 'retouch_prompt_text'):
                self.retouch_prompt_text.delete("1.0", "end")
                self.retouch_prompt_text.insert("1.0", prompt)
            if hasattr(self, 'wardrobe_prompt_text'):
                self.wardrobe_prompt_text.delete("1.0", "end")
                self.wardrobe_prompt_text.insert("1.0", prompt)

    def setup_settings_autosave(self):
        for var in (self.api_key, self.base_url, self.fal_api_key):
            var.trace_add("write", self._on_settings_changed)

    def _on_settings_changed(self, *args):
        self.save_settings()

    def load_settings(self):
        if not self.settings_file.exists():
            return
        try:
            with open(self.settings_file, "r", encoding="utf-8") as f:
                data = json.load(f)
        except Exception:
            return

        self.api_key.set(data.get("api_key", self.api_key.get()))
        self.base_url.set(data.get("base_url", self.base_url.get()))
        self.fal_api_key.set(data.get("fal_api_key", self.fal_api_key.get()))

    def save_settings(self):
        data = {
            "api_key": self.api_key.get(),
            "base_url": self.base_url.get(),
            "fal_api_key": self.fal_api_key.get(),
        }
        try:
            with open(self.settings_file, "w", encoding="utf-8") as f:
                json.dump(data, f, ensure_ascii=False, indent=4)
        except Exception:
            pass

    # --- ВСПОМОГАТЕЛЬНЫЕ И БЕЗОПАСНЫЕ ФУНКЦИИ ---
    def get_api_key(self): return self.api_key.get().strip()
    def get_fal_key(self): return self.fal_api_key.get().strip()
    def set_status(self, text): self.root.after(0, lambda: self.status_var.set(text))
    def require_path(self, path_var, message):
        if not path_var.get():
            messagebox.showwarning(tr("warn_file_required"), message)
            return False
        return True
    def safe_ui(self, callback, *args, **kwargs): self.root.after(0, lambda: callback(*args, **kwargs))
    
    def choose_single_file(self, target_var, preview_label=None, filetypes=None):
        path = filedialog.askopenfilename(filetypes=filetypes or [(tr("all_files"), "*.*")])
        if path:
            target_var.set(path)
        return path

    def start_background(self, target, *args): threading.Thread(target=target, args=args, daemon=True).start()

    def get_safe_font(self, font_name_or_path, size):
        if not font_name_or_path or font_name_or_path == "default":
            try: return ImageFont.load_default(size)
            except: return ImageFont.load_default()
        actual_path = self.available_fonts.get(str(font_name_or_path).lower(), font_name_or_path)
        try: return ImageFont.truetype(actual_path, size)
        except:
            try: return ImageFont.load_default(size)
            except: return ImageFont.load_default()

    def get_safe_bbox(self, draw, text, font, x, y):
        try: return draw.textbbox((x, y), text, font=font)
        except Exception:
            approx_w = len(text) * int(getattr(font, 'size', 20) * 0.6)
            approx_h = getattr(font, 'size', 20)
            return (x, y, x + approx_w, y + approx_h)

    # ------------------------- БЛАНКИ: ЗАПОЛНЕНИЕ (FILLER) -------------------------
    def build_filler_tab(self):
        tab = ttk.Frame(self.notebook, padding=12)
        tab.columnconfigure(0, weight=1)
        tab.columnconfigure(1, weight=2) # Сделали правую часть шире
        tab.rowconfigure(0, weight=1)
        self.notebook.add(tab, text="📝 Заполнение Бланков")

        left_frame = ttk.Frame(tab)
        left_frame.grid(row=0, column=0, sticky="nsew", padx=(0, 6))
        left_frame.rowconfigure(1, weight=1)

        card_sel, sel_inner = self.make_card(left_frame, "Выбор макета", "Выберите заранее созданный шаблон для заполнения.")
        card_sel.grid(row=0, column=0, sticky="ew", pady=(0, 12))

        controls = ttk.Frame(sel_inner, style="Surface.TFrame")
        controls.pack(fill="x")
        
        ttk.Label(controls, text="Шаблон:", style="Field.TLabel").pack(side="left")
        self.filler_combo = ttk.Combobox(controls, textvariable=self.filler_selected_template, state="readonly", values=list(self.forms_db.keys()))
        self.filler_combo.pack(side="left", fill="x", expand=True, padx=(8, 0))
        self.filler_combo.bind("<<ComboboxSelected>>", self.on_filler_template_selected)

        card_fields, self.filler_fields_inner = self.make_card(left_frame, "Данные клиента", "Вводите текст, он сразу появится на бланке.")
        card_fields.grid(row=1, column=0, sticky="nsew")
        
        self.filler_scroll = ScrollableFrame(self.filler_fields_inner)
        self.filler_scroll.pack(fill="both", expand=True)

        # --- ПРАВАЯ ПАНЕЛЬ С ЗУМОМ ---
        right_frame = ttk.Frame(tab)
        right_frame.grid(row=0, column=1, sticky="nsew", padx=(6, 0))
        right_frame.rowconfigure(1, weight=1)
        right_frame.columnconfigure(0, weight=1)

        zoom_bar = tk.Frame(right_frame, bg=self.colors["surface_alt"], highlightthickness=1, highlightbackground=self.colors["border"])
        zoom_bar.grid(row=0, column=0, sticky="ew", pady=(0, 4))
        
        ttk.Button(zoom_bar, text="🔍 Отдалить", style="Ghost.TButton", command=lambda: self.adjust_filler_zoom(0.8)).pack(side="left", padx=4, pady=4)
        ttk.Button(zoom_bar, text="🔍 Приблизить", style="Ghost.TButton", command=lambda: self.adjust_filler_zoom(1.25)).pack(side="left", padx=4, pady=4)
        ttk.Button(zoom_bar, text="По размеру окна", style="Ghost.TButton", command=self.reset_filler_zoom).pack(side="left", padx=4, pady=4)

        canvas_frame = tk.Frame(right_frame, bg="#E0E0E0", highlightthickness=1, highlightbackground=self.colors["border"])
        canvas_frame.grid(row=1, column=0, sticky="nsew")
        canvas_frame.rowconfigure(0, weight=1)
        canvas_frame.columnconfigure(0, weight=1)

        self.filler_canvas = tk.Canvas(canvas_frame, bg="#E0E0E0", cursor="arrow")
        self.filler_canvas.grid(row=0, column=0, sticky="nsew")
        
        self.f_v_scroll = ttk.Scrollbar(canvas_frame, orient="vertical", command=self.filler_canvas.yview)
        self.f_v_scroll.grid(row=0, column=1, sticky="ns")
        self.f_h_scroll = ttk.Scrollbar(canvas_frame, orient="horizontal", command=self.filler_canvas.xview)
        self.f_h_scroll.grid(row=1, column=0, sticky="ew")
        self.filler_canvas.configure(yscrollcommand=self.f_v_scroll.set, xscrollcommand=self.f_h_scroll.set)
        self.filler_canvas.bind("<MouseWheel>", self.on_filler_mouse_wheel)

        btn_row = ttk.Frame(right_frame, style="Surface.TFrame")
        btn_row.grid(row=2, column=0, sticky="ew", pady=(8, 0))
        
        ttk.Button(btn_row, text="💾 Сохранить", style="Ghost.TButton", command=self.save_filler_result).pack(side="left", fill="x", expand=True, padx=(0, 4))
        ttk.Button(btn_row, text="🖨 Печать напрямую", style="Accent.TButton", command=self.print_filler_result).pack(side="left", fill="x", expand=True, padx=(4, 0))

    def on_filler_template_selected(self, event=None):
        template_name = self.filler_selected_template.get()
        if not template_name or template_name not in self.forms_db: return

        template_data = self.forms_db[template_name]
        fields = template_data.get("fields", [])

        for widget in self.filler_scroll.scrollable_inner.winfo_children(): widget.destroy()
        self.filler_entries_vars.clear()

        if not Path(template_data.get("bg_path", "")).exists():
            tk.Label(self.filler_scroll.scrollable_inner, text="⚠️ Ошибка: Исходный файл бланка удален.", bg=self.colors["surface"], fg=self.colors["danger"]).pack(pady=10)
            return

        for field in fields:
            f_name = field.get("name", "Поле")
            row = ttk.Frame(self.filler_scroll.scrollable_inner, style="Surface.TFrame")
            row.pack(fill="x", pady=6)
            ttk.Label(row, text=f_name, style="Field.TLabel", width=20).pack(side="left")
            var = tk.StringVar(value="")
            var.trace_add("write", lambda *args: self.update_filler_preview())
            self.filler_entries_vars[f_name] = var
            ttk.Entry(row, textvariable=var).pack(side="left", fill="x", expand=True, padx=(8, 0))

        self.filler_zoom = 1.0
        self.filler_last_zoom = -1.0
        self.update_filler_preview()
        self.root.after(100, self.reset_filler_zoom)
        self.set_status(f"Шаблон '{template_name}' загружен.")

    def generate_filler_image(self) -> Optional[Image.Image]:
        template_name = self.filler_selected_template.get()
        if not template_name or template_name not in self.forms_db: return None
        template_data = self.forms_db[template_name]
        bg_path = template_data.get("bg_path")
        if not bg_path or not Path(bg_path).exists(): return None

        try:
            img = Image.open(bg_path).convert("RGB")
            draw = ImageDraw.Draw(img)

            for field in template_data.get("fields", []):
                text = self.filler_entries_vars.get(field.get("name"), tk.StringVar()).get()
                if not text: continue
                
                font = self.get_safe_font(field.get("font", "default"), field.get("size", 24))
                col_hex = field.get("color", "#000000").lstrip('#')
                rgb = tuple(int(col_hex[i:i+2], 16) for i in (0, 2, 4)) if len(col_hex) == 6 else (0,0,0)

                draw.text((field.get("x", 0), field.get("y", 0)), text, font=font, fill=rgb)

            return img
        except Exception as e:
            print(f"Filler error: {e}")
            return None

    def update_filler_preview(self):
        self.filler_current_image = self.generate_filler_image()
        # Принудительно сбрасываем зум-кэш для перерисовки
        self.filler_last_zoom = -1.0 
        self.render_filler_canvas()

    def adjust_filler_zoom(self, factor):
        if not self.filler_current_image: return
        self.filler_zoom *= factor
        self.filler_zoom = max(0.1, min(self.filler_zoom, 5.0))
        self.render_filler_canvas()

    def reset_filler_zoom(self):
        if not self.filler_current_image: return
        self.filler_canvas.update_idletasks()
        cw, ch = self.filler_canvas.winfo_width(), self.filler_canvas.winfo_height()
        if cw <= 1: cw = 800
        if ch <= 1: ch = 800
        img_w, img_h = self.filler_current_image.size
        self.filler_zoom = min(cw / img_w, ch / img_h)
        if self.filler_zoom > 1: self.filler_zoom = 1.0
        self.render_filler_canvas()

    def on_filler_mouse_wheel(self, event):
        if not self.filler_current_image: return
        factor = 1.1 if event.delta > 0 else 0.9
        self.adjust_filler_zoom(factor)

    def render_filler_canvas(self):
        if not self.filler_current_image:
            self.filler_canvas.delete("all")
            return
            
        img_w, img_h = self.filler_current_image.size
        new_w = max(1, int(img_w * self.filler_zoom))
        new_h = max(1, int(img_h * self.filler_zoom))
        
        if self.filler_last_zoom != self.filler_zoom or getattr(self, 'filler_tk_preview', None) is None:
            try: resample = Image.Resampling.BILINEAR
            except: resample = Image.BILINEAR
            preview_img = self.filler_current_image.resize((new_w, new_h), resample)
            self.filler_tk_preview = ImageTk.PhotoImage(preview_img)
            self.filler_last_zoom = self.filler_zoom
        
        c_width = self.filler_canvas.winfo_width()
        c_height = self.filler_canvas.winfo_height()
        
        offset_x = max(0, (c_width - new_w) // 2)
        offset_y = max(0, (c_height - new_h) // 2)
        
        self.filler_canvas.configure(scrollregion=(0, 0, new_w, new_h))
        
        if not getattr(self, 'filler_bg_item', None):
            self.filler_bg_item = self.filler_canvas.create_image(offset_x, offset_y, anchor="nw", image=self.filler_tk_preview)
        else:
            self.filler_canvas.itemconfig(self.filler_bg_item, image=self.filler_tk_preview)
            self.filler_canvas.coords(self.filler_bg_item, offset_x, offset_y)

    def save_filler_result(self):
        img = self.generate_filler_image()
        if not img: return
        out = filedialog.asksaveasfilename(defaultextension=".jpg", initialfile="Ready_Form.jpg", filetypes=[("JPEG", "*.jpg"), ("PNG", "*.png")])
        if out:
            img.save(out, quality=95)
            self.set_status("Бланк сохранен.")

    def print_filler_result(self):
        img = self.generate_filler_image()
        if not img: return
        temp_file = Path(os.environ.get('TEMP', '.')) / "fujifilm_print_temp.jpg"
        img.save(temp_file, quality=100)
        try:
            os.startfile(str(temp_file), "print")
            self.set_status("Отправлено на печать.")
        except Exception as e: messagebox.showerror(tr("error_title"), str(e))


    # ------------------------- БЛАНКИ: ВИЗУАЛЬНЫЙ РЕДАКТОР ШАБЛОНОВ -------------------------
    def build_editor_tab(self):
        tab = ttk.Frame(self.notebook, padding=12)
        tab.columnconfigure(0, weight=1)
        tab.columnconfigure(1, weight=2)
        tab.rowconfigure(0, weight=1)
        self.notebook.add(tab, text="🛠 Визуальный редактор шаблонов")

        # --- ЛЕВАЯ ПАНЕЛЬ С Скроллом ---
        left_outer = ttk.Frame(tab)
        left_outer.grid(row=0, column=0, sticky="nsew", padx=(0, 6))
        left_outer.rowconfigure(0, weight=1)
        left_outer.columnconfigure(0, weight=1)
        
        self.editor_settings_scroll = ScrollableFrame(left_outer)
        self.editor_settings_scroll.grid(row=0, column=0, sticky="nsew")
        left_frame = self.editor_settings_scroll.scrollable_inner

        card_io, io_inner = self.make_card(left_frame, "1. Основа шаблона", "Пустой макет (jpg/png)")
        card_io.pack(fill="x", pady=(0, 12))
        ttk.Button(io_inner, text="Выбрать файл основы", style="Secondary.TButton", command=self.load_editor_background).pack(fill="x")
        tk.Label(io_inner, textvariable=self.editor_bg_path, bg=self.colors["surface"], fg=self.colors["muted"], font=("Segoe UI", 8)).pack(anchor="w", pady=(4, 0))

        card_list, list_inner = self.make_card(left_frame, "2. Текстовые поля", "Добавьте поля на холст (Ctrl+C/V/J)")
        card_list.pack(fill="x", pady=(0, 12))
        
        btn_row = ttk.Frame(list_inner, style="Surface.TFrame")
        btn_row.pack(fill="x", pady=(0, 8))
        ttk.Button(btn_row, text="+ Добавить", style="Ghost.TButton", command=self.editor_add_field).pack(side="left", fill="x", expand=True, padx=(0, 2))
        ttk.Button(btn_row, text="📋 Дубликат", style="Ghost.TButton", command=self.editor_duplicate_field).pack(side="left", fill="x", expand=True, padx=(2, 2))
        ttk.Button(btn_row, text="✕ Удалить", style="Ghost.TButton", command=self.editor_delete_field).pack(side="left", fill="x", expand=True, padx=(2, 0))

        self.editor_tree = ttk.Treeview(list_inner, columns=("name",), show="tree", height=5)
        self.editor_tree.pack(fill="x")
        self.editor_tree.bind("<<TreeviewSelect>>", self.on_editor_tree_select)

        card_props, props_inner = self.make_card(left_frame, "3. Свойства элемента")
        card_props.pack(fill="x")

        def add_prop(parent, label_text, widget_class, textvariable, **kwargs):
            row = ttk.Frame(parent, style="Surface.TFrame")
            row.pack(fill="x", pady=4)
            ttk.Label(row, text=label_text, style="Field.TLabel", width=12).pack(side="left")
            w = widget_class(row, textvariable=textvariable, **kwargs)
            w.pack(side="left", fill="x", expand=True)
            return w

        add_prop(props_inner, "Название:", ttk.Entry, self.prop_name)
        add_prop(props_inner, "Превью:", ttk.Entry, self.prop_ph)
        add_prop(props_inner, "Размер:", ttk.Spinbox, self.prop_size, from_=8, to=800)
        
        row_f = ttk.Frame(props_inner, style="Surface.TFrame")
        row_f.pack(fill="x", pady=4)
        ttk.Label(row_f, text="Шрифт:", style="Field.TLabel", width=12).pack(side="left")
        
        self.font_names = sorted(list(self.available_fonts.keys()))
        self.editor_font_combo = ttk.Combobox(row_f, textvariable=self.prop_font, values=self.font_names, state="normal") 
        self.editor_font_combo.pack(side="left", fill="x", expand=True)
        
        def on_font_search(event):
            if event.keysym in ("Up", "Down", "Left", "Right", "Return"): return
            typed = self.prop_font.get().lower()
            if not typed: self.editor_font_combo['values'] = self.font_names
            else: self.editor_font_combo['values'] = [f for f in self.font_names if typed in f]
        self.editor_font_combo.bind('<KeyRelease>', on_font_search)

        row_c = ttk.Frame(props_inner, style="Surface.TFrame")
        row_c.pack(fill="x", pady=4)
        ttk.Label(row_c, text="Цвет:", style="Field.TLabel", width=12).pack(side="left")
        self.color_preview = tk.Label(row_c, bg=self.prop_color.get(), width=3, relief="solid", bd=1)
        self.color_preview.pack(side="left", padx=(0, 4))
        ttk.Button(row_c, text="Палитра", style="Ghost.TButton", command=self.editor_pick_color).pack(side="left")

        ttk.Button(left_frame, text="💾 Сохранить шаблон", style="Accent.TButton", command=self.save_editor_template).pack(fill="x", pady=(12, 0))

        # --- ПРАВАЯ ПАНЕЛЬ (Canvas WYSIWYG С ЗУМОМ) ---
        right_frame = ttk.Frame(tab)
        right_frame.grid(row=0, column=1, sticky="nsew", padx=(6, 0))
        right_frame.rowconfigure(1, weight=1)
        right_frame.columnconfigure(0, weight=1)

        zoom_bar = tk.Frame(right_frame, bg=self.colors["surface_alt"], highlightthickness=1, highlightbackground=self.colors["border"])
        zoom_bar.grid(row=0, column=0, sticky="ew")
        
        ttk.Button(zoom_bar, text="🔍 Отдалить", style="Ghost.TButton", command=lambda: self.adjust_zoom(0.8)).pack(side="left", padx=4, pady=4)
        ttk.Button(zoom_bar, text="🔍 Приблизить", style="Ghost.TButton", command=lambda: self.adjust_zoom(1.25)).pack(side="left", padx=4, pady=4)
        ttk.Button(zoom_bar, text="По размеру окна", style="Ghost.TButton", command=self.reset_zoom).pack(side="left", padx=4, pady=4)

        canvas_frame = tk.Frame(right_frame, bg="#E0E0E0", highlightthickness=1, highlightbackground=self.colors["border"])
        canvas_frame.grid(row=1, column=0, sticky="nsew")
        canvas_frame.rowconfigure(0, weight=1)
        canvas_frame.columnconfigure(0, weight=1)

        self.editor_canvas = tk.Canvas(canvas_frame, bg="#E0E0E0", cursor="arrow")
        self.editor_canvas.grid(row=0, column=0, sticky="nsew")
        
        self.v_scroll = ttk.Scrollbar(canvas_frame, orient="vertical", command=self.editor_canvas.yview)
        self.v_scroll.grid(row=0, column=1, sticky="ns")
        self.h_scroll = ttk.Scrollbar(canvas_frame, orient="horizontal", command=self.editor_canvas.xview)
        self.h_scroll.grid(row=1, column=0, sticky="ew")
        self.editor_canvas.configure(yscrollcommand=self.v_scroll.set, xscrollcommand=self.h_scroll.set)

        self.editor_canvas.bind("<ButtonPress-1>", self.on_canvas_press)
        self.editor_canvas.bind("<B1-Motion>", self.on_canvas_drag)
        self.editor_canvas.bind("<MouseWheel>", self.on_mouse_wheel)
        self.editor_canvas.bind("<Motion>", self.on_canvas_motion) 

    def adjust_zoom(self, factor):
        if not self.editor_bg_image: return
        self.editor_zoom *= factor
        self.editor_zoom = max(0.1, min(self.editor_zoom, 5.0))
        self.render_editor_canvas()

    def reset_zoom(self):
        if not self.editor_bg_image: return
        self.editor_canvas.update_idletasks()
        cw, ch = self.editor_canvas.winfo_width(), self.editor_canvas.winfo_height()
        if cw <= 1: cw = 800
        if ch <= 1: ch = 800
        img_w, img_h = self.editor_bg_image.size
        self.editor_zoom = min(cw / img_w, ch / img_h)
        if self.editor_zoom > 1: self.editor_zoom = 1.0
        self.render_editor_canvas()

    def on_mouse_wheel(self, event):
        if not self.editor_bg_image: return
        factor = 1.1 if event.delta > 0 else 0.9
        self.adjust_zoom(factor)

    def load_editor_background(self):
        path = filedialog.askopenfilename(filetypes=[("Images", "*.jpg *.png *.jpeg")])
        if not path: return
        self.editor_bg_path.set(path)
        self.editor_bg_image = Image.open(path).convert("RGB")
        self.editor_fields.clear()
        self.editor_selected_id = None
        self.editor_canvas.delete("all")
        self.bg_item = None
        self.sel_rect_item = None
        self.sel_handle_item = None
        self.update_editor_tree()
        self.clear_properties_panel()
        self.reset_zoom()

    def editor_add_field(self):
        if not getattr(self, 'editor_bg_image', None):
            messagebox.showwarning("Внимание", "Сначала загрузите основу бланка.")
            return
            
        fid = str(uuid.uuid4())
        default_f = "arial" if "arial" in self.available_fonts else list(self.available_fonts.keys())[0]
        
        new_field = {
            "id": fid, "name": f"Поле {len(self.editor_fields)+1}", "placeholder": "Текст",
            "x": int(self.editor_bg_image.width * 0.1), "y": int(self.editor_bg_image.height * 0.1) + len(self.editor_fields)*50,
            "size": 48, "font": default_f, "color": "#000000"
        }
        self.editor_fields.append(new_field)
        self.editor_selected_id = fid 
        self.update_editor_tree()
        self.editor_select_item(fid)

    def editor_delete_field(self):
        if not self.editor_selected_id: return
        self.editor_fields = [f for f in self.editor_fields if f["id"] != self.editor_selected_id]
        self.editor_selected_id = None
        self.update_editor_tree()
        self.clear_properties_panel()
        self.render_editor_canvas()

    def editor_duplicate_field(self):
        if not self.editor_selected_id: return
        field = next((f for f in self.editor_fields if f["id"] == self.editor_selected_id), None)
        if not field: return
        
        new_f = field.copy()
        new_f["id"] = str(uuid.uuid4())
        new_f["name"] = self._generate_duplicate_name(new_f["name"])
        new_f["x"] += 30 
        new_f["y"] += 30
        
        if self.editor_bg_image:
            new_f["x"] = min(new_f["x"], self.editor_bg_image.width - 50)
            new_f["y"] = min(new_f["y"], self.editor_bg_image.height - 50)

        self.editor_fields.append(new_f)
        self.editor_selected_id = new_f["id"]
        self.update_editor_tree()
        self.editor_select_item(new_f["id"])
        self.set_status("Слой дублирован.")

    def update_editor_tree(self):
        self.editor_tree.unbind("<<TreeviewSelect>>")
        for i in self.editor_tree.get_children(): self.editor_tree.delete(i)
        for f in self.editor_fields: self.editor_tree.insert("", "end", iid=f["id"], text=f["name"])
        if self.editor_selected_id: 
            try: self.editor_tree.selection_set(self.editor_selected_id)
            except: pass
        self.editor_tree.bind("<<TreeviewSelect>>", self.on_editor_tree_select)

    def on_editor_tree_select(self, event):
        sel = self.editor_tree.selection()
        if sel:
            if sel[0] == self.editor_selected_id: return
            self.editor_select_item(sel[0])

    def editor_select_item(self, fid):
        self.editor_selected_id = fid
        self.editor_tree.unbind("<<TreeviewSelect>>")
        try: self.editor_tree.selection_set(fid)
        except: pass
        self.editor_tree.bind("<<TreeviewSelect>>", self.on_editor_tree_select)

        field = next((f for f in self.editor_fields if f["id"] == fid), None)
        if field:
            self._updating_props = True
            self.prop_name.set(field["name"])
            self.prop_ph.set(field["placeholder"])
            self.prop_size.set(field["size"])
            self.prop_font.set(field["font"])
            self.prop_color.set(field["color"])
            self.color_preview.config(bg=field["color"])
            self._updating_props = False
            self.render_editor_canvas()

    def clear_properties_panel(self):
        self._updating_props = True
        self.prop_name.set("")
        self.prop_ph.set("")
        self._updating_props = False

    def on_prop_change(self, *args):
        if self._updating_props or not self.editor_selected_id: return
        field = next((f for f in self.editor_fields if f["id"] == self.editor_selected_id), None)
        if not field: return
        
        field["name"] = self.prop_name.get()
        field["placeholder"] = self.prop_ph.get()
        try: field["size"] = self.prop_size.get()
        except: pass
        field["font"] = self.prop_font.get()
        field["color"] = self.prop_color.get()
        self.color_preview.config(bg=field["color"])
        
        self.editor_tree.item(field["id"], text=field["name"])
        self.render_editor_canvas()

    def editor_pick_color(self):
        color_code = colorchooser.askcolor(title="Выберите цвет текста", initialcolor=self.prop_color.get())
        if color_code[1]: self.prop_color.set(color_code[1])

    # --- Движок отрисовки (Анти-Фриз) ---
    def render_editor_canvas(self):
        if getattr(self, 'editor_bg_image', None) is None: return
        
        img_w, img_h = self.editor_bg_image.size
        new_w = max(1, int(img_w * self.editor_zoom))
        new_h = max(1, int(img_h * self.editor_zoom))
        
        if self.last_zoom != self.editor_zoom or getattr(self, 'editor_bg_preview_base', None) is None:
            try: resample = Image.Resampling.BILINEAR
            except: resample = Image.BILINEAR
            self.editor_bg_preview_base = self.editor_bg_image.resize((new_w, new_h), resample)
            self.last_zoom = self.editor_zoom
            
        preview_img = self.editor_bg_preview_base.copy()
        draw = ImageDraw.Draw(preview_img)
        self.current_bboxes = {} 
        
        for field in self.editor_fields:
            scaled_size = max(8, int(field["size"] * self.editor_zoom))
            font = self.get_safe_font(field["font"], scaled_size)
            
            text = field["placeholder"] or "Текст"
            col_hex = field["color"].lstrip('#')
            rgb = tuple(int(col_hex[i:i+2], 16) for i in (0, 2, 4)) if len(col_hex) == 6 else (0,0,0)
            
            scaled_x = int(field["x"] * self.editor_zoom)
            scaled_y = int(field["y"] * self.editor_zoom)
            
            draw.text((scaled_x, scaled_y), text, font=font, fill=rgb)
            self.current_bboxes[field["id"]] = self.get_safe_bbox(draw, text, font, scaled_x, scaled_y)

        self.tk_preview = ImageTk.PhotoImage(preview_img)
        
        c_width = self.editor_canvas.winfo_width()
        c_height = self.editor_canvas.winfo_height()
        
        self.canvas_offset_x = max(0, (c_width - new_w) // 2)
        self.canvas_offset_y = max(0, (c_height - new_h) // 2)
        
        self.editor_canvas.configure(scrollregion=(0, 0, new_w, new_h))

        if not getattr(self, 'bg_item', None):
            self.bg_item = self.editor_canvas.create_image(self.canvas_offset_x, self.canvas_offset_y, anchor="nw", image=self.tk_preview)
        else:
            self.editor_canvas.itemconfig(self.bg_item, image=self.tk_preview)
            self.editor_canvas.coords(self.bg_item, self.canvas_offset_x, self.canvas_offset_y)

        if not getattr(self, 'sel_rect_item', None):
            self.sel_rect_item = self.editor_canvas.create_rectangle(0,0,0,0, outline=self.colors["selection"], width=2, dash=(4, 4), state="hidden")
            self.sel_handle_item = self.editor_canvas.create_rectangle(0,0,0,0, fill=self.colors["handle"], outline=self.colors["selection"], width=2, state="hidden")

        if self.editor_selected_id and self.editor_selected_id in self.current_bboxes:
            bx1, by1, bx2, by2 = self.current_bboxes[self.editor_selected_id]
            cx1, cy1 = bx1 + self.canvas_offset_x, by1 + self.canvas_offset_y
            cx2, cy2 = bx2 + self.canvas_offset_x, by2 + self.canvas_offset_y
            
            self.editor_canvas.coords(self.sel_rect_item, cx1-2, cy1-2, cx2+2, cy2+2)
            self.editor_canvas.itemconfig(self.sel_rect_item, state="normal")
            
            h_size = 5
            self.editor_canvas.coords(self.sel_handle_item, cx2-h_size, cy2-h_size, cx2+h_size, cy2+h_size)
            self.editor_canvas.itemconfig(self.sel_handle_item, state="normal")
        else:
            self.editor_canvas.itemconfig(self.sel_rect_item, state="hidden")
            self.editor_canvas.itemconfig(self.sel_handle_item, state="hidden")

    def _get_original_coords(self, cx, cy):
        ox = (cx - self.canvas_offset_x) / self.editor_zoom
        oy = (cy - self.canvas_offset_y) / self.editor_zoom
        return ox, oy

    # --- Умный курсор ---
    def on_canvas_motion(self, event):
        if not getattr(self, 'editor_bg_preview_base', None): return
        cx = self.editor_canvas.canvasx(event.x)
        cy = self.editor_canvas.canvasy(event.y)

        if self.editor_selected_id and hasattr(self, 'current_bboxes') and self.editor_selected_id in self.current_bboxes:
            bx1, by1, bx2, by2 = self.current_bboxes[self.editor_selected_id]
            rx2 = bx2 + self.canvas_offset_x
            ry2 = by2 + self.canvas_offset_y
            if abs(cx - rx2) <= 15 and abs(cy - ry2) <= 15:
                self.editor_canvas.config(cursor="size_nw_se")
                return

        if hasattr(self, 'current_bboxes'):
            for fid, (bx1, by1, bx2, by2) in self.current_bboxes.items():
                rx1 = bx1 + self.canvas_offset_x
                ry1 = by1 + self.canvas_offset_y
                rx2 = bx2 + self.canvas_offset_x
                ry2 = by2 + self.canvas_offset_y
                if rx1 <= cx <= rx2 and ry1 <= cy <= ry2:
                    self.editor_canvas.config(cursor="fleur")
                    return

        self.editor_canvas.config(cursor="arrow")

    def on_canvas_press(self, event):
        if not getattr(self, 'editor_bg_preview_base', None): return
        
        cx = self.editor_canvas.canvasx(event.x)
        cy = self.editor_canvas.canvasy(event.y)
        self.drag_mode = "move"
        
        if self.editor_selected_id and hasattr(self, 'current_bboxes') and self.editor_selected_id in self.current_bboxes:
            bx1, by1, bx2, by2 = self.current_bboxes[self.editor_selected_id]
            rx2, ry2 = bx2 + self.canvas_offset_x, by2 + self.canvas_offset_y
            
            if abs(cx - rx2) <= 15 and abs(cy - ry2) <= 15:
                self.drag_mode = "resize"
                self.drag_start_y = cy
                field = next((f for f in self.editor_fields if f["id"] == self.editor_selected_id), None)
                self.drag_start_size = field["size"] if field else 32
                return 

        clicked_id = None
        if hasattr(self, 'current_bboxes'):
            for field in reversed(self.editor_fields):
                fid = field["id"]
                if fid in self.current_bboxes:
                    bx1, by1, bx2, by2 = self.current_bboxes[fid]
                    rx1, ry1 = bx1 + self.canvas_offset_x, by1 + self.canvas_offset_y
                    rx2, ry2 = bx2 + self.canvas_offset_x, by2 + self.canvas_offset_y
                    
                    pad = 10
                    if (rx1 - pad <= cx <= rx2 + pad) and (ry1 - pad <= cy <= ry2 + pad):
                        clicked_id = fid
                        ox, oy = self._get_original_coords(cx, cy)
                        self.drag_data["offset_x"] = ox - field["x"]
                        self.drag_data["offset_y"] = oy - field["y"]
                        break
                
        if clicked_id:
            self.editor_select_item(clicked_id)
        else:
            self.editor_selected_id = None
            if self.editor_tree.selection():
                self.editor_tree.selection_remove(self.editor_tree.selection())
            self.clear_properties_panel()
            self.render_editor_canvas()

    def on_canvas_drag(self, event):
        if not self.editor_selected_id or getattr(self, 'editor_bg_preview_base', None) is None: return
        field = next((f for f in self.editor_fields if f["id"] == self.editor_selected_id), None)
        if not field: return
        
        cx = self.editor_canvas.canvasx(event.x)
        cy = self.editor_canvas.canvasy(event.y)
        
        if self.drag_mode == "resize":
            delta = (cy - self.drag_start_y) / self.editor_zoom
            new_size = max(8, int(self.drag_start_size + delta))
            field["size"] = new_size
            self._updating_props = True
            self.prop_size.set(new_size)
            self._updating_props = False
            self.render_editor_canvas()
        else:
            ox, oy = self._get_original_coords(cx, cy)
            field["x"] = int(ox - self.drag_data["offset_x"])
            field["y"] = int(oy - self.drag_data["offset_y"])
            
            field["x"] = max(0, min(field["x"], self.editor_bg_image.width))
            field["y"] = max(0, min(field["y"], self.editor_bg_image.height))
            self.render_editor_canvas()

    def save_editor_template(self):
        if not self.editor_bg_path.get():
            messagebox.showwarning("Внимание", "Нет основы бланка.")
            return
        if not self.editor_fields:
            messagebox.showwarning("Внимание", "Добавьте хотя бы одно поле.")
            return

        name = simpledialog.askstring("Сохранение", "Название шаблона (например, 'Справка'):")
        if not name or not name.strip(): return
        name = name.strip()

        export_fields = []
        for f in self.editor_fields:
            export_fields.append({"name": f["name"], "x": f["x"], "y": f["y"], "size": f["size"], "font": f["font"], "color": f["color"]})

        self.forms_db[name] = {"bg_path": self.editor_bg_path.get(), "fields": export_fields}
        self.save_forms_db()
        
        if hasattr(self, 'filler_combo'):
            self.filler_combo['values'] = list(self.forms_db.keys())
            self.filler_combo.set(name)
            self.on_filler_template_selected()
            
        messagebox.showinfo("Успех", f"Шаблон '{name}' сохранен. Перейдите во вкладку 'Заполнение'.")

    # ------------------------- ИИ-КОСТЮМЕР (WARDROBE) -------------------------
    def build_wardrobe_tab(self):
        tab = ttk.Frame(self.notebook, padding=12)
        tab.columnconfigure(0, weight=1)
        tab.columnconfigure(1, weight=2)
        tab.rowconfigure(0, weight=1)
        self.notebook.add(tab, text="ИИ-Костюмер")

        left_card, left = self.make_card(tab, "Установка формы", "Слияние фото человека с одеждой из базы.")
        left_card.grid(row=0, column=0, sticky="nsew", padx=(0, 12))

        ttk.Label(left, text="1. Фото человека", style="SectionTitle.TLabel").pack(anchor="w", pady=(0, 6))
        self.build_drop_zone(left, "Перетащите фото клиента", self.on_drop_person_wardrobe, compact=True)
        ttk.Button(left, text="Выбрать фото клиента", style="Secondary.TButton", command=self.pick_person_wardrobe).pack(fill="x", pady=(0, 16))

        ttk.Label(left, text="2. Выбор формы", style="SectionTitle.TLabel").pack(anchor="w", pady=(0, 6))

        bank_controls = ttk.Frame(left, style="Surface.TFrame")
        bank_controls.pack(fill="both", expand=True, pady=(0, 12))

        ttk.Button(bank_controls, text="Указать папку Банка Форм", style="Ghost.TButton", command=self.pick_wardrobe_bank).pack(fill="x", pady=(0, 8))

        cat_frame = ttk.Frame(bank_controls, style="Surface.TFrame")
        cat_frame.pack(fill="x", pady=(0, 8))
        ttk.Label(cat_frame, text="Категория:", style="Field.TLabel").pack(side="left")
        self.combo_wardrobe_cat = ttk.Combobox(cat_frame, textvariable=self.wardrobe_current_category, state="readonly")
        self.combo_wardrobe_cat.pack(side="left", fill="x", expand=True, padx=(8, 0))
        self.combo_wardrobe_cat.bind("<<ComboboxSelected>>", self.on_wardrobe_category_select)

        gallery_outer = tk.Frame(bank_controls, bg=self.colors["surface_alt"], highlightthickness=1, highlightbackground=self.colors["border"])
        gallery_outer.pack(fill="both", expand=True)
        self.gallery_canvas = tk.Canvas(gallery_outer, bg=self.colors["surface_alt"], highlightthickness=0, height=180)
        scrollbar = ttk.Scrollbar(gallery_outer, orient="vertical", command=self.gallery_canvas.yview)
        self.gallery_inner = ttk.Frame(self.gallery_canvas, style="Soft.TFrame")
        self.gallery_inner.bind("<Configure>", lambda e: self.gallery_canvas.configure(scrollregion=self.gallery_canvas.bbox("all")))
        self.gallery_canvas.create_window((0, 0), window=self.gallery_inner, anchor="nw")
        self.gallery_canvas.configure(yscrollcommand=scrollbar.set)
        self.gallery_canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

        prompt_top = ttk.Frame(left, style="Surface.TFrame")
        prompt_top.pack(fill="x", pady=(8, 4))
        ttk.Label(prompt_top, text="Промпт / Пресет:", style="Field.TLabel").pack(side="left")

        self.combo_wardrobe_preset = ttk.Combobox(prompt_top, textvariable=self.current_preset_var, values=list(self.presets.keys()), state="readonly", width=15)
        self.combo_wardrobe_preset.pack(side="left", fill="x", expand=True, padx=(8, 8))
        self.combo_wardrobe_preset.bind("<<ComboboxSelected>>", self.sync_preset_ui)

        self.wardrobe_prompt_text = tk.Text(left, height=2, font=("Segoe UI", 9))
        self.wardrobe_prompt_text.pack(fill="x", pady=(0, 6))
        self.wardrobe_prompt_text.insert("1.0", self.presets[self.current_preset_var.get()] if self.presets else "")

        btn_row = ttk.Frame(left, style="Surface.TFrame")
        btn_row.pack(fill="x", pady=(0, 12))
        ttk.Button(btn_row, text="💾 Сохранить пресет", style="Ghost.TButton", command=lambda: self.save_preset_dialog(self.wardrobe_prompt_text)).pack(side="left")

        ttk.Button(left, text="Смонтировать (Fal.ai)", style="Accent.TButton", command=self.run_wardrobe).pack(fill="x")

        previews = ttk.Frame(tab)
        previews.grid(row=0, column=1, sticky="nsew")
        previews.columnconfigure(0, weight=1)
        previews.columnconfigure(1, weight=1)
        previews.rowconfigure(0, weight=1)
        previews.rowconfigure(1, weight=2)

        src_frame, self.wardrobe_person_preview = self.make_preview_panel(previews, "Исходник (Человек)")
        src_frame.grid(row=0, column=0, sticky="nsew", padx=(0, 6), pady=(0, 6))

        uni_frame, self.wardrobe_uniform_preview = self.make_preview_panel(previews, "Одежда (Форма)")
        uni_frame.grid(row=0, column=1, sticky="nsew", padx=(6, 0), pady=(0, 6))

        res_frame, self.wardrobe_result_preview = self.make_preview_panel(previews, "Финальный результат")
        res_frame.grid(row=1, column=0, columnspan=2, sticky="nsew")

    def pick_person_wardrobe(self):
        path = self.choose_single_file(self.wardrobe_person_path, preview_label=self.wardrobe_person_preview, filetypes=[("Images", "*.jpg *.jpeg *.png *.webp")])
        if path: self.set_status("Фото клиента загружено.")

    def on_drop_person_wardrobe(self, event):
        paths = normalize_dropped_paths(event.data)
        if paths:
            self.wardrobe_person_path.set(paths[0])
            self.show_preview(paths[0], self.wardrobe_person_preview)
            self.set_status("Фото клиента загружено.")

    def pick_wardrobe_bank(self):
        bank_dir = filedialog.askdirectory(title="Выберите корневую папку с формами")
        if bank_dir:
            self.wardrobe_bank_dir.set(bank_dir)
            self.scan_wardrobe_bank(bank_dir)

    def scan_wardrobe_bank(self, bank_dir_path: str):
        self.wardrobe_categories.clear()
        base_path = Path(bank_dir_path)
        if not base_path.is_dir(): return

        for cat_dir in base_path.iterdir():
            if cat_dir.is_dir():
                clothes = [p for p in cat_dir.iterdir() if p.is_file() and p.suffix.lower() in SUPPORTED_IMAGE_SUFFIXES]
                if clothes: self.wardrobe_categories[cat_dir.name] = sorted(clothes, key=lambda x: x.name)

        categories = list(self.wardrobe_categories.keys())
        self.combo_wardrobe_cat['values'] = categories
        if categories:
            self.wardrobe_current_category.set(categories[0])
            self.on_wardrobe_category_select()
            self.set_status(f"Банк форм загружен. Категорий: {len(categories)}")
        else:
            self.combo_wardrobe_cat['values'] = []
            self.set_status("В папке не найдено подпапок с изображениями.")

    def on_wardrobe_category_select(self, event=None):
        cat = self.wardrobe_current_category.get()
        items = self.wardrobe_categories.get(cat, [])

        for widget in self.gallery_inner.winfo_children(): widget.destroy()
        self.wardrobe_thumbnails.clear()

        if not items:
            tk.Label(self.gallery_inner, text="Пусто", bg=self.colors["surface_alt"]).grid(row=0, column=0, padx=10, pady=10)
            return

        col, row = 0, 0
        for path in items:
            try:
                img = Image.open(path)
                img.thumbnail((80, 80))
                ph = ImageTk.PhotoImage(img)
                self.wardrobe_thumbnails.append(ph)

                btn = tk.Button(self.gallery_inner, image=ph, bg=self.colors["surface"], relief="flat", cursor="hand2", command=lambda p=path: self._select_uniform_from_gallery(p))
                btn.grid(row=row, column=col, padx=6, pady=(6, 0))

                lbl = tk.Label(self.gallery_inner, text=path.stem[:12], bg=self.colors["surface_alt"], fg=self.colors["text"], font=("Segoe UI", 8))
                lbl.grid(row=row + 1, column=col, padx=6, pady=(0, 6))

                col += 1
                if col > 2:
                    col = 0
                    row += 2
            except: pass
        if items: self._select_uniform_from_gallery(items[0])

    def _select_uniform_from_gallery(self, path):
        self.wardrobe_selected_uniform_path.set(str(path))
        self.show_preview(str(path), self.wardrobe_uniform_preview)
        self.set_status(f"Выбрана форма: {Path(path).stem}")

    def run_wardrobe(self):
        if not self.require_path(self.wardrobe_person_path, "Загрузите фото человека."): return
        if not self.require_path(self.wardrobe_selected_uniform_path, "Выберите форму из банка."): return
        if not self.get_fal_key():
            messagebox.showwarning(tr("no_key_title"), tr("no_key_msg"))
            return
        prompt = self.wardrobe_prompt_text.get("1.0", "end").strip()
        self.start_background(self._wardrobe_worker, self.wardrobe_person_path.get(), self.wardrobe_selected_uniform_path.get(), prompt)

    def _wardrobe_worker(self, person_path, uniform_path, prompt):
        self.set_status("Слияние формы и человека...")
        try:
            out = composite_uniform_fal(person_path, uniform_path, prompt, self.get_fal_key())
            self.safe_ui(self.show_preview, out, self.wardrobe_result_preview)
            self.set_status(f"Монтаж формы завершен: {Path(out).name}")
        except Exception as exc:
            self.safe_ui(messagebox.showerror, "Ошибка Костюмера", str(exc))
            self.set_status("Ошибка монтажа.")

    # ------------------------- RETOUCH (Fal.ai - Gemini Edit) -------------------------
    def build_retouch_tab(self):
        tab = ttk.Frame(self.notebook, padding=12)
        tab.columnconfigure(0, weight=1)
        tab.columnconfigure(1, weight=2)
        tab.rowconfigure(0, weight=1)
        self.notebook.add(tab, text="ИИ-Ретушь")

        left_card, left = self.make_card(tab, "Ретушь лица (Gemini Edit)", "Удаление акне без изменения черт лица.")
        left_card.grid(row=0, column=0, sticky="nsew", padx=(0, 12))

        self.build_drop_zone(left, "Перетащите фото лица", self.on_drop_retouch, compact=True)
        ttk.Button(left, text="Выбрать файл", style="Secondary.TButton", command=self.pick_retouch_file).pack(fill="x", pady=(0, 12))

        info = tk.Frame(left, bg=self.colors["surface_alt"], highlightthickness=1, highlightbackground=self.colors["border"])
        info.pack(fill="x", pady=(0, 12))
        self.retouch_path_label = tk.Label(info, text="—", bg=self.colors["surface_alt"], fg=self.colors["text"], anchor="w", justify="left", wraplength=320, font=("Segoe UI", 9))
        self.retouch_path_label.pack(fill="x", padx=12, pady=10)

        prompt_top = ttk.Frame(left, style="Surface.TFrame")
        prompt_top.pack(fill="x", pady=(8, 4))
        ttk.Label(prompt_top, text="Промпт / Пресет:", style="Field.TLabel").pack(side="left")

        self.combo_retouch_preset = ttk.Combobox(prompt_top, textvariable=self.current_preset_var, values=list(self.presets.keys()), state="readonly", width=15)
        self.combo_retouch_preset.pack(side="left", fill="x", expand=True, padx=(8, 8))
        self.combo_retouch_preset.bind("<<ComboboxSelected>>", self.sync_preset_ui)

        self.retouch_prompt_text = tk.Text(left, height=4, font=("Segoe UI", 9))
        self.retouch_prompt_text.pack(fill="x", pady=(0, 6))
        self.retouch_prompt_text.insert("1.0", self.presets[self.current_preset_var.get()] if self.presets else "")

        btn_row = ttk.Frame(left, style="Surface.TFrame")
        btn_row.pack(fill="x", pady=(0, 12))
        ttk.Button(btn_row, text="💾 Сохранить пресет", style="Ghost.TButton", command=lambda: self.save_preset_dialog(self.retouch_prompt_text)).pack(side="left")

        ttk.Button(left, text="Запустить генерацию", style="Accent.TButton", command=self.run_retouch).pack(fill="x")

        previews = ttk.Frame(tab)
        previews.grid(row=0, column=1, sticky="nsew")
        previews.columnconfigure(0, weight=1)
        previews.columnconfigure(1, weight=1)
        previews.rowconfigure(0, weight=1)

        src_frame, self.retouch_source_preview = self.make_preview_panel(previews, "Исходник")
        src_frame.grid(row=0, column=0, sticky="nsew", padx=(0, 6))
        out_frame, self.retouch_result_preview = self.make_preview_panel(previews, "Результат")
        out_frame.grid(row=0, column=1, sticky="nsew", padx=(6, 0))

    def pick_retouch_file(self):
        path = self.choose_single_file(self.retouch_file_path, preview_label=self.retouch_source_preview, filetypes=[("Images", "*.jpg *.jpeg *.png *.webp *.bmp")])
        if path: self.retouch_path_label.config(text=path)

    def on_drop_retouch(self, event):
        paths = normalize_dropped_paths(event.data)
        if paths:
            self.retouch_file_path.set(paths[0])
            self.retouch_path_label.config(text=paths[0])
            self.show_preview(paths[0], self.retouch_source_preview)

    def run_retouch(self):
        if not self.require_path(self.retouch_file_path, "Выберите фото для ретуши."): return
        if not self.get_fal_key():
            messagebox.showwarning(tr("no_key_title"), tr("no_key_msg"))
            return
        prompt = self.retouch_prompt_text.get("1.0", "end").strip()
        self.start_background(self._retouch_worker, self.retouch_file_path.get(), prompt)

    def _retouch_worker(self, path, prompt):
        self.set_status("Отправка фото в Fal.ai...")
        try:
            out = retouch_image_fal(path, prompt, self.get_fal_key())
            self.safe_ui(self.show_preview, out, self.retouch_result_preview)
            self.set_status(f"Ретушь завершена: {Path(out).name}")
        except Exception as exc:
            self.safe_ui(messagebox.showerror, "Ошибка API", str(exc))
            self.set_status("Ошибка генерации.")

    # ------------------------- CONVERTER -------------------------
    def build_converter_tab(self):
        tab = ttk.Frame(self.notebook, padding=12)
        tab.columnconfigure(1, weight=1)
        tab.rowconfigure(0, weight=1)
        self.notebook.add(tab, text=tr("converter_title"))

        left_card, left = self.make_card(tab, "Пакетная конвертация", "Перетащи файлы или папку.")
        left_card.grid(row=0, column=0, sticky="nsw", padx=(0, 12))
        self.build_drop_zone(left, "Перетащите сюда PSD, PDF, DOCX", self.on_drop_converter)

        controls = ttk.Frame(left, style="Surface.TFrame")
        controls.pack(fill="x")
        controls.columnconfigure(0, weight=1)
        controls.columnconfigure(1, weight=1)

        ttk.Button(controls, text="Добавить файлы", style="Secondary.TButton", command=self.pick_converter_files).grid(row=0, column=0, sticky="ew", padx=(0, 6), pady=(0, 8))
        ttk.Button(controls, text="Добавить папку", style="Ghost.TButton", command=self.pick_converter_folder).grid(row=0, column=1, sticky="ew", pady=(0, 8))
        ttk.Button(controls, text="Папка вывода", style="Ghost.TButton", command=self.pick_out).grid(row=1, column=0, sticky="ew", padx=(0, 6))
        ttk.Button(controls, text="Очистить очередь", style="Ghost.TButton", command=self.clear_converter).grid(row=1, column=1, sticky="ew")

        path_badge = tk.Frame(left, bg=self.colors["surface_alt"], highlightthickness=1, highlightbackground=self.colors["border"])
        path_badge.pack(fill="x", pady=(14, 0))
        tk.Label(path_badge, text="Папка вывода", bg=self.colors["surface_alt"], fg=self.colors["muted"], font=("Segoe UI", 9)).pack(anchor="w", padx=12, pady=(10, 2))
        tk.Label(path_badge, textvariable=self.converter_out_dir, bg=self.colors["surface_alt"], fg=self.colors["text"], font=("Segoe UI Semibold", 9), anchor="w").pack(fill="x", padx=12, pady=(0, 10))

        ttk.Button(left, text="Старт конвертации", style="Accent.TButton", command=self.run_conv).pack(fill="x", pady=(16, 0))

        right_card, right = self.make_card(tab, "Очередь")
        right_card.grid(row=0, column=1, sticky="nsew")
        right.rowconfigure(0, weight=1)
        right.columnconfigure(0, weight=1)

        tree_wrap = ttk.Frame(right, style="Surface.TFrame")
        tree_wrap.pack(fill="both", expand=True)
        tree_wrap.columnconfigure(0, weight=1)
        tree_wrap.rowconfigure(0, weight=1)

        self.conv_tree = ttk.Treeview(tree_wrap, columns=("path", "status"), show="headings")
        self.conv_tree.heading("path", text="Файл")
        self.conv_tree.heading("status", text="Статус")
        self.conv_tree.column("path", width=640, anchor="w")
        self.conv_tree.column("status", width=180, anchor="center")
        self.conv_tree.grid(row=0, column=0, sticky="nsew")

        scrollbar = ttk.Scrollbar(tree_wrap, orient="vertical", command=self.conv_tree.yview)
        scrollbar.grid(row=0, column=1, sticky="ns")
        self.conv_tree.configure(yscrollcommand=scrollbar.set)

    def pick_converter_files(self):
        self.add_converter_paths(filedialog.askopenfilenames())

    def pick_converter_folder(self):
        p = filedialog.askdirectory()
        if p: self.add_converter_paths([p])

    def add_converter_paths(self, paths):
        for p in expand_paths_for_converter(list(paths)):
            if p not in self.converter_files:
                self.converter_files.append(p)
                self.conv_tree.insert("", "end", iid=p, values=(p, tr("status_queue")))
        self.set_status(tr("status_queue_count", count=len(self.converter_files)))

    def on_drop_converter(self, event):
        self.add_converter_paths(normalize_dropped_paths(event.data))

    def clear_converter(self):
        self.converter_files.clear()
        self.conv_tree.delete(*self.conv_tree.get_children())
        self.set_status("Очищено.")

    def pick_out(self):
        p = filedialog.askdirectory()
        if p:
            self.converter_out_dir.set(p)
            self.set_status("Папка выбрана.")

    def run_conv(self):
        if not self.converter_files: return
        self.start_background(self._conv_worker)

    def _conv_worker(self):
        self.set_status("Идёт конвертация...")
        out_dir = self.converter_out_dir.get().strip() or None
        for path in list(self.converter_files):
            self.safe_ui(self.conv_tree.item, path, values=(path, tr("status_processing")))
            try:
                convert_any_to_jpeg(path, out_dir)
                self.safe_ui(self._remove_from_conv, path)
            except Exception as exc:
                self.safe_ui(self.conv_tree.item, path, values=(path, f"Ошибка: {str(exc)[:32]}"))
        self.set_status(tr("status_done"))

    def _remove_from_conv(self, path):
        if path in self.converter_files: self.converter_files.remove(path)
        if self.conv_tree.exists(path): self.conv_tree.delete(path)

    # ------------------------- FONT DETECTION -------------------------
    def build_font_tab(self):
        tab = ttk.Frame(self.notebook, padding=12)
        tab.columnconfigure(0, weight=0)
        tab.columnconfigure(1, weight=1)
        tab.rowconfigure(0, weight=1)
        self.notebook.add(tab, text=tr("fonts_title"))

        left_card, left = self.make_card(tab, "Анализ шрифта", "Поиск шрифтов через LLM.")
        left_card.grid(row=0, column=0, sticky="nsw", padx=(0, 12))

        self.build_drop_zone(left, "Перетащите картинку", self.on_drop_font, compact=True)
        ttk.Button(left, text="Выбрать файл", style="Secondary.TButton", command=self.pick_font_file).pack(fill="x", pady=(0, 12))
        ttk.Button(left, text="Анализ", style="Accent.TButton", command=self.run_font_detection).pack(fill="x", pady=(0, 8))

        preview_frame, self.font_source_preview = self.make_preview_panel(left, "Исходник")
        preview_frame.pack(fill="both", expand=True, pady=(12, 0))

        right_card, right = self.make_card(tab, "Результат")
        right_card.grid(row=0, column=1, sticky="nsew")
        right.rowconfigure(0, weight=1)
        right.columnconfigure(0, weight=1)

        text_wrap = tk.Frame(right, bg=self.colors["surface"], highlightthickness=1, highlightbackground=self.colors["border"])
        text_wrap.pack(fill="both", expand=True)
        self.font_text_result = tk.Text(text_wrap, wrap="word", bd=0, relief="flat", bg=self.colors["surface"], fg=self.colors["text"], font=("Segoe UI", 10), padx=14, pady=14)
        self.font_text_result.pack(fill="both", expand=True)

    def pick_font_file(self):
        self.choose_single_file(self.font_file_path, preview_label=self.font_source_preview)

    def on_drop_font(self, event):
        paths = normalize_dropped_paths(event.data)
        if paths:
            self.font_file_path.set(paths[0])
            self.show_preview(paths[0], self.font_source_preview)

    def run_font_detection(self):
        if not self.require_path(self.font_file_path, tr("select_image")): return
        self.font_text_result.delete("1.0", "end")
        self.font_text_result.insert("1.0", tr("font_wait"))
        self.start_background(self._font_worker, self.font_file_path.get())

    def _font_worker(self, path):
        try:
            result = detect_font_candidates(path, api_key=self.get_api_key(), base_url=self.base_url.get().strip(), model=FONT_MODEL)
            self.safe_ui(lambda res: (self.font_text_result.delete("1.0", "end"), self.font_text_result.insert("1.0", res)), result or tr("font_nothing"))
        except Exception as exc:
            self.safe_ui(lambda err: (self.font_text_result.delete("1.0", "end"), self.font_text_result.insert("1.0", f"Ошибка:\n{err}")), str(exc))

    # ------------------------- UPSCALE -------------------------
    def build_upscale_tab(self):
        tab = ttk.Frame(self.notebook, padding=12)
        tab.columnconfigure(0, weight=1)
        tab.columnconfigure(1, weight=2)
        tab.rowconfigure(0, weight=1)
        self.notebook.add(tab, text=tr("upscale_title"))

        left_card, left = self.make_card(tab, "Увеличение", "Fal.ai: ESRGAN или Clarity")
        left_card.grid(row=0, column=0, sticky="nsew", padx=(0, 12))

        self.build_drop_zone(left, "Перетащите изображение", self.on_drop_upscale, compact=True)
        ttk.Button(left, text="Выбрать файл", style="Secondary.TButton", command=self.pick_upscale_file).pack(fill="x", pady=(0, 12))

        controls = ttk.Frame(left, style="Surface.TFrame")
        controls.pack(fill="x", pady=(4, 10))

        ttk.Label(controls, text="Модель", style="Field.TLabel").pack(anchor="w")
        combo_model = ttk.Combobox(controls, textvariable=self.upscale_model_var, values=["ESRGAN", "Clarity"], state="readonly")
        combo_model.pack(fill="x", pady=(6, 10))
        combo_model.bind("<<ComboboxSelected>>", lambda e: self.refresh_upscale_cost())

        ttk.Label(controls, text="Кратность", style="Field.TLabel").pack(anchor="w")
        ttk.Combobox(controls, textvariable=self.up_scale_var, values=["2", "3", "4"], state="readonly", width=8).pack(fill="x", pady=(6, 10))

        tk.Label(left, textvariable=self.upscale_cost_var, bg=self.colors["surface"], fg=self.colors["accent"], justify="left", wraplength=320, font=("Segoe UI", 9)).pack(anchor="w", pady=(0, 12))
        ttk.Button(left, text="Запустить", style="Accent.TButton", command=self.run_up).pack(fill="x")

        previews = ttk.Frame(tab)
        previews.grid(row=0, column=1, sticky="nsew")
        previews.columnconfigure(0, weight=1)
        previews.columnconfigure(1, weight=1)
        previews.rowconfigure(0, weight=1)

        src_frame, self.upscale_source_preview = self.make_preview_panel(previews, "Исходник")
        src_frame.grid(row=0, column=0, sticky="nsew", padx=(0, 6))

        out_frame, self.upscale_result_preview = self.make_preview_panel(previews, "Результат")
        out_frame.grid(row=0, column=1, sticky="nsew", padx=(6, 0))

        self.refresh_upscale_cost()

    def refresh_upscale_cost(self):
        model = self.upscale_model_var.get().strip()
        path = self.upscale_file_path.get().strip()

        if model == "Clarity":
            if path and Path(path).exists():
                try:
                    mp = get_image_megapixels(path)
                    cost = estimate_clarity_cost(path)
                    self.upscale_cost_var.set(f"Clarity ≈ ${cost:.3f} (вход: {mp:.2f} MP × $0.03/MP)")
                except: self.upscale_cost_var.set("Clarity ≈ $0.03 за 1 MP входного изображения")
            else: self.upscale_cost_var.set("Clarity ≈ $0.03 за 1 MP входного изображения")
        else: self.upscale_cost_var.set(ESRGAN_COST_NOTE)

    def pick_upscale_file(self):
        path = self.choose_single_file(self.upscale_file_path, preview_label=self.upscale_source_preview, filetypes=[("Images", "*.jpg *.jpeg *.png *.webp *.bmp")])
        if path: self.refresh_upscale_cost()

    def on_drop_upscale(self, event):
        paths = normalize_dropped_paths(event.data)
        if paths:
            self.upscale_file_path.set(paths[0])
            self.show_preview(paths[0], self.upscale_source_preview)
            self.refresh_upscale_cost()

    def run_up(self):
        if not self.require_path(self.upscale_file_path, tr("select_image")): return
        if not self.get_fal_key():
            messagebox.showwarning(tr("no_key_title"), tr("no_key_msg"))
            return
        self.start_background(self._up_worker, self.upscale_file_path.get())

    def _up_worker(self, path):
        try:
            self.set_status(tr("upscale_start"))
            src = Path(path)
            out_dir = src.parent / "upscaled"
            out_dir.mkdir(exist_ok=True)

            image_uri = f"data:{_guess_mime(str(src))};base64,{encode_image_b64(str(src))}"
            scale = float(self.up_scale_var.get())
            model_choice = self.upscale_model_var.get().strip()

            if model_choice == "Clarity":
                endpoint_id = FAL_CLARITY_MODEL_ID
                payload = {"image_url": image_uri, "prompt": "masterpiece, best quality, highres", "upscale_factor": scale, "negative_prompt": "(worst quality, low quality, normal quality:2)", "creativity": 0.35, "resemblance": 0.6, "guidance_scale": 4, "num_inference_steps": 18, "enable_safety_checker": True}
            else:
                endpoint_id = FAL_ESRGAN_MODEL_ID
                payload = {"image_url": image_uri, "scale": scale, "tile": 0, "face": False, "model": "RealESRGAN_x4plus", "output_format": "png"}

            result = fal_submit_and_wait(endpoint_id, payload, self.get_fal_key(), status_callback=lambda s: self.set_status(f"Апскейл: {s.lower()}..."))

            image_url = result.get("image", {}).get("url") or result.get("images", [{}])[0].get("url") or result.get("url")
            if not image_url: raise Exception(f"Fal не вернул URL результата: {result}")

            img_res = requests.get(image_url, timeout=120)
            if img_res.status_code >= 400: raise Exception(f"Ошибка скачивания результата: HTTP {img_res.status_code}")

            out_path = out_dir / f"{src.stem}_{model_choice.lower()}_x{int(scale)}.png"
            with open(out_path, "wb") as f: f.write(img_res.content)

            self.safe_ui(self.show_preview, str(out_path), self.upscale_result_preview)
            self.set_status(tr("upscale_done", name=out_path.name))

        except Exception as exc:
            self.safe_ui(messagebox.showerror, "Fal Upscale Error", str(exc))
            self.set_status(tr("upscale_error"))

    # ------------------------- OCR -------------------------
    def build_ocr_tab(self):
        tab = ttk.Frame(self.notebook, padding=12)
        tab.columnconfigure(0, weight=0)
        tab.columnconfigure(1, weight=1)
        tab.rowconfigure(0, weight=1)
        self.notebook.add(tab, text=tr("ocr_tab_title"))

        left_card, left = self.make_card(tab, "Распознавание", "Для фото и PDF.")
        left_card.grid(row=0, column=0, sticky="nsw", padx=(0, 12))
        self.build_drop_zone(left, "Перетащите файл", self.on_drop_ocr, compact=True)
        ttk.Button(left, text="Выбрать файл", style="Secondary.TButton", command=self.pick_ocr_file).pack(fill="x", pady=(0, 12))
        ttk.Button(left, text="Старт", style="Accent.TButton", command=self.run_ocr).pack(fill="x", pady=(0, 8))
        ttk.Button(left, text="Очистить", style="Ghost.TButton", command=self.clear_ocr_result).pack(fill="x")

        right_card, right = self.make_card(tab, "Результат")
        right_card.grid(row=0, column=1, sticky="nsew")
        right.rowconfigure(1, weight=1)
        right.columnconfigure(0, weight=1)

        self.ocr_meta_var = tk.StringVar(value=tr("docx_not_created_yet"))
        meta = tk.Frame(right, bg=self.colors["surface_alt"])
        meta.pack(fill="x", pady=(0, 12))
        tk.Label(meta, textvariable=self.ocr_meta_var, bg=self.colors["surface_alt"], font=("Segoe UI", 9), pady=10).pack()

        text_wrap = tk.Frame(right, bg=self.colors["surface"])
        text_wrap.pack(fill="both", expand=True)
        self.ocr_text = tk.Text(text_wrap, wrap="word", font=("Segoe UI", 10))
        self.ocr_text.pack(fill="both", expand=True)

    def pick_ocr_file(self):
        self.choose_single_file(self.ocr_file_path)

    def on_drop_ocr(self, event):
        paths = normalize_dropped_paths(event.data)
        if paths: self.ocr_file_path.set(paths[0])

    def run_ocr(self):
        if not self.require_path(self.ocr_file_path, tr("select_file")): return
        self.start_background(self._ocr_worker, self.ocr_file_path.get())

    def _ocr_worker(self, path):
        try:
            text, docx_path = ocr_file(path, api_key=self.get_api_key(), base_url=self.base_url.get().strip(), model=OCR_MODEL, save_docx=True)
            self.safe_ui(self._set_ocr_result, text, docx_path)
        except Exception as exc: self.safe_ui(messagebox.showerror, tr("error_title"), str(exc))

    def _set_ocr_result(self, text, docx_path):
        self.ocr_text.delete("1.0", "end")
        self.ocr_text.insert("1.0", text or "")
        self.ocr_meta_var.set(f"DOCX: {docx_path}" if docx_path else tr("docx_not_created"))

    def clear_ocr_result(self):
        self.ocr_text.delete("1.0", "end")
        self.ocr_meta_var.set(tr("docx_not_created_yet"))

    # ------------------------- НАСТРОЙКИ -------------------------
    def build_settings_tab(self):
        tab = ttk.Frame(self.notebook, padding=12)
        tab.columnconfigure(0, weight=1)
        tab.rowconfigure(0, weight=1)
        self.notebook.add(tab, text=tr("settings_title"))

        card, inner = self.make_card(tab, "Технические настройки", "Ключи API и эндпоинты для работы нейросетей.")
        card.grid(row=0, column=0, sticky="nsw")

        grid_frame = ttk.Frame(inner, style="Surface.TFrame")
        grid_frame.pack(fill="x", expand=True, pady=(10, 0))
        grid_frame.columnconfigure(1, weight=1)

        ttk.Label(grid_frame, text="Ключ Fal.ai (Ретушь / Костюмер / Апскейл)", style="Field.TLabel", foreground=self.colors["accent"]).grid(row=0, column=0, sticky="w", pady=(0, 6))
        ttk.Entry(grid_frame, textvariable=self.fal_api_key, width=50, show="•").grid(row=0, column=1, sticky="ew", padx=(10, 0), pady=(0, 6))

        ttk.Label(grid_frame, text="Ключ Tokengate (Для OCR и Шрифтов)", style="Field.TLabel").grid(row=1, column=0, sticky="w", pady=(0, 6))
        ttk.Entry(grid_frame, textvariable=self.api_key, width=50, show="•").grid(row=1, column=1, sticky="ew", padx=(10, 0), pady=(0, 6))

        ttk.Label(grid_frame, text="URL Tokengate", style="Field.TLabel").grid(row=2, column=0, sticky="w", pady=(0, 6))
        ttk.Entry(grid_frame, textvariable=self.base_url, width=50).grid(row=2, column=1, sticky="ew", padx=(10, 0), pady=(0, 6))

    # ------------------------- REGISTRY (ПКМ) -------------------------
    def register_context_menu(self):
        if not winreg: return
        try:
            key_path = r"Software\Classes\*\shell\FujifilmConvert"
            with winreg.CreateKey(winreg.HKEY_CURRENT_USER, key_path) as key:
                winreg.SetValue(key, "", winreg.REG_SZ, "Конвертировать в JPEG (Fujifilm)")
                with winreg.CreateKey(key, "command") as cmd_key:
                    script_path = os.path.abspath(sys.argv[0])
                    python_exe = sys.executable.replace("python.exe", "pythonw.exe")
                    cmd = f'"{python_exe}" "{script_path}" --convert "%1"'
                    winreg.SetValue(cmd_key, "", winreg.REG_SZ, cmd)
            messagebox.showinfo("Успех", "Приложение добавлено в контекстное меню Windows!")
        except Exception as e: messagebox.showerror("Ошибка", f"{e}")

# --- ТОЧКА ВХОДА ---
if __name__ == "__main__":
    if len(sys.argv) > 2 and sys.argv[1] == "--convert":
        try: convert_any_to_jpeg(sys.argv[2])
        except: pass
        sys.exit(0)

    root = TkinterDnD.Tk() if DND_AVAILABLE else tk.Tk()
    app = FujifilmStudio(root)
    root.mainloop()
