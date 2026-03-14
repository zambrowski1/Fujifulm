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
import copy
import math
import tempfile
from dataclasses import dataclass
import tkinter as tk
from tkinter import colorchooser
from pathlib import Path
from typing import List, Optional, Tuple, Dict, Any
from tkinter import filedialog, messagebox, simpledialog, ttk

# Для контекстного меню Windows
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

try:
    import requests
except ImportError:
    import urllib.error
    import urllib.request

    class _RequestsCompatResponse:
        def __init__(self, response):
            self._response = response
            self.status_code = response.getcode()
            self.content = response.read()
            self.text = self.content.decode("utf-8", errors="replace")

        def json(self):
            return json.loads(self.text)

        def raise_for_status(self):
            if self.status_code >= 400:
                raise RuntimeError(f"HTTP error {self.status_code}: {self.text}")

    class _RequestsCompat:
        @staticmethod
        def get(url, headers=None, timeout=None):
            req = urllib.request.Request(url, headers=headers or {}, method="GET")
            try:
                return _RequestsCompatResponse(urllib.request.urlopen(req, timeout=timeout))
            except urllib.error.HTTPError as exc:
                return _RequestsCompatResponse(exc)

        @staticmethod
        def post(url, json=None, headers=None, timeout=None):
            body = None
            final_headers = dict(headers or {})
            if json is not None:
                body = __import__("json").dumps(json).encode("utf-8")
                final_headers.setdefault("Content-Type", "application/json")
            req = urllib.request.Request(url, data=body, headers=final_headers, method="POST")
            try:
                return _RequestsCompatResponse(urllib.request.urlopen(req, timeout=timeout))
            except urllib.error.HTTPError as exc:
                return _RequestsCompatResponse(exc)

    requests = _RequestsCompat()

from PIL import Image, ImageOps, ImageTk, ImageDraw, ImageFont

try:
    from psd_tools import PSDImage
except ImportError:
    PSDImage = None

try:
    from docx import Document
except ImportError:
    Document = None

# Cloudinary
try:
    import cloudinary
    import cloudinary.uploader
    CLOUDINARY_AVAILABLE = True
except ImportError:
    cloudinary = None
    CLOUDINARY_AVAILABLE = False

# OpenCV / face alignment
try:
    import cv2
    CV2_AVAILABLE = True
except Exception:
    cv2 = None
    CV2_AVAILABLE = False

try:
    import numpy as np
    NP_AVAILABLE = True
except Exception:
    np = None
    NP_AVAILABLE = False

try:
    from insightface.app import FaceAnalysis
    INSIGHTFACE_AVAILABLE = True
except Exception:
    FaceAnalysis = None
    INSIGHTFACE_AVAILABLE = False

# ==========================================
# --- ЛОКАЛИЗАЦИЯ И ТЕКСТОВЫЕ КОНСТАНТЫ ---
# ==========================================
# ==========================================
# --- ЛОКАЛИЗАЦИЯ И ТЕКСТОВЫЕ КОНСТАНТЫ ---
# ==========================================
STRINGS = {
    "app_title": "FUJIFILM Studio",
    "brand_name": "FUJIFILM",
    "brand_sub": "Studio",
    "brand_desc": "Умная печать, Ретушь, Костюмер, Фото на документы, Облако.",
    
    "status_ready": "Готово к работе.",
    "status_no_dnd": "ВНИМАНИЕ: Drag & Drop отключен",
    "active_tasks": "Активные задачи",
    "msg_done": "Завершено успешно!",
    "msg_error": "Ошибка: ",
    "msg_cancelled": "Отменено",
    "msg_wait": "Ожидает",
    "msg_process": "В процессе",
    "msg_no_preview": "Нет превью",

    "btn_cancel": "✕",
    "btn_save": "💾 Сохранить",
    "btn_start": "Старт",
    "btn_clear": "Очистить",
    "btn_clear_list": "Очистить список",
    "btn_add_files": "Добавить файлы",
    "btn_add_folder": "Добавить папку",
    "btn_choose_file": "Выбрать файл",
    "btn_save_preset": "💾 Сохранить пресет",
    "btn_zoom_in": "🔍 Приблизить",
    "btn_zoom_out": "🔍 Отдалить",
    "btn_zoom_fit": "По размеру окна",

    "lbl_size": "Размер:",
    "lbl_prompt": "Промпт:",
    "lbl_preset": "Пресет:",
    "lbl_file": "Файл",
    "lbl_status": "Статус",
    "lbl_model": "Модель:",
    "lbl_scale": "Кратность:",
    "lbl_category": "Категория:",

    "tab_filler": "📝 Заполнение Бланков",
    "tab_editor": "🛠 Визуальный редактор шаблонов",
    "tab_smart_crop": "✂ Умная печать (Smart Crop)",
    "tab_retouch": "ИИ-Ретушь",
    "tab_wardrobe": "ИИ-Костюмер",
    "tab_converter": "Конвертер",
    "tab_fonts": "Поиск шрифта",
    "tab_upscale": "Апскейл",
    "tab_ocr": "OCR",
    "tab_doc_photo": "📸 Фото на документы",
    "tab_batch": "📦 Batch",
    "tab_admin": "🔐 Админка",
    "tab_settings": "⚙ Настройки",

    "drop_general": "Перетащите фото",
    "drop_smart_crop": "Перетащите фото (PNG, WEBP, PDF и др.)",
    "drop_converter": "Перетащите сюда PSD, PDF, DOCX",
    "drop_folder": "Перетащите фото или папку",
    "drop_client": "Перетащите фото клиента",
    "drop_file": "Перетащите файл",

    "title_smart_crop": "Умная кадрировка",
    "desc_smart_crop": "Cloudinary (g_auto / gen_fill) и сохранение в 762 DPI.",
    "title_queue": "Очередь обработки",
    
    "title_converter": "Пакетная конвертация",
    
    "title_retouch": "Ретушь лица и Фон",
    "btn_run_retouch": "Ретушь",
    "btn_run_bg_rm": "Удалить фон (Cloudinary)",
    
    "title_wardrobe_setup": "Установка формы",
    "title_wardrobe_1": "1. Фото человека",
    "title_wardrobe_2": "2. Выбор формы",
    "btn_run_wardrobe": "Смонтировать (Fal.ai)",
    "preview_wardrobe_person": "Исходник (Человек)",
    "preview_wardrobe_uniform": "Одежда (Форма)",
    
    "title_font": "Анализ шрифта",
    "desc_font": "Поиск шрифтов через LLM.",
    "btn_run_font": "Анализ",
    "title_font_result": "Результат",
    
    "title_upscale": "Увеличение",
    "btn_run_upscale": "Запустить",
    
    "title_ocr": "Распознавание",
    "desc_ocr": "Для фото и PDF.",
    
    "title_doc_photo": "Workflow «Фото на документы»",
    "desc_doc_photo": "Авто-кроп по пресетам: Паспорт РФ / Шенген / Грин-карта",
    "btn_run_doc_crop": "Авто-кроп",
    "btn_run_doc_layout": "Разложить на 10x15",
    "btn_save_doc_crop": "Сохранить кроп",
    "btn_save_doc_layout": "Сохранить 10x15",
    
    "title_batch_retouch": "Пакетная ретушь",
    "desc_batch": "Закиньте папку или набор файлов.",
    "title_batch_upscale": "Пакетный апскейл",
    "btn_run_batch_retouch": "Старт batch-ретуши",
    "btn_run_batch_upscale": "Старт batch-апскейла",
    
    "title_filler_sel": "Выбор макета",
    "desc_filler_sel": "Выберите заранее созданный шаблон.",
    "title_filler_data": "Данные клиента",
    "btn_filler_print": "🖨 Печать напрямую",
    "title_editor_1": "1. Основа шаблона",
    "title_editor_2": "2. Текстовые поля (Ctrl+Z/Y)",
    "title_editor_3": "3. Свойства элемента",
    "btn_editor_bg": "Выбрать файл основы",
    "btn_editor_add": "+ Добавить",
    "btn_editor_dup": "📋 Дубликат",
    "btn_editor_del": "✕ Удалить",
    "btn_editor_align": "По левому краю",
    "btn_editor_save": "💾 Сохранить шаблон",
    
    "title_admin_server": "Онлайн-админка",
    "desc_admin_server": "Центральная конфигурация: шаблоны, банки форм, пресеты, API, feature flags.",
    "title_admin_flags": "Управление модулями",
    "desc_admin_flags": "Здесь можно скрывать вкладки на всех клиентских ПК."
}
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

CACHE_DIR = Path.cwd() / ".fujifilm_cache"
CACHE_DIR.mkdir(parents=True, exist_ok=True)

FONT_CACHE_FILE = Path("fujifilm_fonts_cache.json")
DOC_PHOTO_CACHE_DIR = CACHE_DIR / "doc_photo"
DOC_PHOTO_CACHE_DIR.mkdir(parents=True, exist_ok=True)

SMART_CROP_PRESETS = {
    "10x15 см (102x152 мм)": (102, 152),
    "15x21 см (152x210 мм)": (152, 210),
    "20x30 см (203x298 мм)": (203, 298),
}

DOC_PHOTO_PRESETS = {
    "Паспорт РФ": {"size_mm": (35, 45), "dpi": 300, "head_ratio_min": 0.70, "head_ratio_max": 0.80, "eye_line_ratio": 0.42, "top_margin_ratio": 0.10, "copies_10x15": 6, "bg": "light"},
    "Шенген": {"size_mm": (35, 45), "dpi": 300, "head_ratio_min": 0.70, "head_ratio_max": 0.80, "eye_line_ratio": 0.40, "top_margin_ratio": 0.12, "copies_10x15": 6, "bg": "light"},
    "Грин-карта": {"size_mm": (51, 51), "dpi": 300, "head_ratio_min": 0.50, "head_ratio_max": 0.69, "eye_line_ratio": 0.45, "top_margin_ratio": 0.08, "copies_10x15": 4, "bg": "light"},
}

class ApiResultError(Exception): pass

@dataclass
class FaceDetectionResult:
    bbox: Tuple[int, int, int, int]
    left_eye: Optional[Tuple[int, int]] = None
    right_eye: Optional[Tuple[int, int]] = None
    nose: Optional[Tuple[int, int]] = None
    mouth_left: Optional[Tuple[int, int]] = None
    mouth_right: Optional[Tuple[int, int]] = None
    score: float = 0.0

class BeforeAfterWidget(tk.Frame):
    def __init__(self, master, **kwargs):
        super().__init__(master, bg="#E0E0E0", highlightthickness=1, highlightbackground="#D6E6D8", **kwargs)
        self.canvas = tk.Canvas(self, bg="#E0E0E0", highlightthickness=0, cursor="sb_h_double_arrow")
        self.canvas.pack(fill="both", expand=True, padx=2, pady=2)
        self.img_before_pil = None
        self.img_after_pil = None
        self.tk_before = None
        self.tk_after = None
        self.slider_pos = 0.5
        self.canvas.bind("<B1-Motion>", self.on_drag)
        self.canvas.bind("<Button-1>", self.on_drag)
        self.canvas.bind("<Configure>", lambda e: self.render())

    def set_images(self, path_before, path_after):
        try:
            self.img_before_pil = Image.open(path_before).convert("RGB") if path_before else None
            self.img_after_pil = Image.open(path_after).convert("RGB") if path_after else None
            self.render()
        except Exception as e: print(f"BA Widget Error: {e}")

    def set_pil_images(self, before_img: Optional[Image.Image], after_img: Optional[Image.Image]):
        try:
            self.img_before_pil = before_img.convert("RGB") if before_img else None
            self.img_after_pil = after_img.convert("RGB") if after_img else None
            self.render()
        except Exception as e: print(f"BA Widget PIL Error: {e}")

    def on_drag(self, event):
        if not self.img_before_pil or not self.img_after_pil: return
        w = self.canvas.winfo_width()
        self.slider_pos = max(0.0, min(1.0, event.x / max(1, w)))
        self.render()

    def render(self):
        self.canvas.delete("all")
        w, h = self.canvas.winfo_width(), self.canvas.winfo_height()
        if w <= 1 or h <= 1 or not self.img_before_pil:
            self.canvas.create_text(w // 2, h // 2, text=STRINGS["msg_no_preview"], fill="#6C8370", font=("Segoe UI", 10))
            return
        img_w, img_h = self.img_before_pil.size
        ratio = min(w / img_w, h / img_h)
        new_w, new_h = max(1, int(img_w * ratio)), max(1, int(img_h * ratio))
        offset_x, offset_y = (w - new_w) // 2, (h - new_h) // 2
        try: resample = Image.Resampling.LANCZOS
        except: resample = Image.LANCZOS
        resized_before = self.img_before_pil.resize((new_w, new_h), resample)
        self.tk_before = ImageTk.PhotoImage(resized_before)
        self.canvas.create_image(offset_x, offset_y, image=self.tk_before, anchor="nw")
        self.canvas.create_text(offset_x + 10, offset_y + 10, text="ДО", fill="white", font=("Segoe UI Black", 12), anchor="nw")
        if self.img_after_pil:
            split_x = int(new_w * self.slider_pos)
            if split_x > 0:
                resized_after = self.img_after_pil.resize((new_w, new_h), resample)
                cropped_after = resized_after.crop((0, 0, split_x, new_h))
                self.tk_after = ImageTk.PhotoImage(cropped_after)
                self.canvas.create_image(offset_x, offset_y, image=self.tk_after, anchor="nw")
            line_x = offset_x + split_x
            self.canvas.create_line(line_x, offset_y, line_x, offset_y + new_h, fill="#2E7D32", width=3)
            self.canvas.create_oval(line_x - 8, offset_y + new_h // 2 - 8, line_x + 8, offset_y + new_h // 2 + 8, fill="#2E7D32", outline="white", width=2)
            if split_x < new_w - 50:
                self.canvas.create_text(offset_x + new_w - 10, offset_y + 10, text="ПОСЛЕ", fill="white", font=("Segoe UI Black", 12), anchor="ne")

class Tooltip:
    def __init__(self, widget, text):
        self.widget = widget; self.text = text; self.tooltip_window = None
        self.widget.bind("<Enter>", self.show); self.widget.bind("<Leave>", self.hide)
    def show(self, event=None):
        try: x, y, cx, cy = self.widget.bbox("insert")
        except: x, y = 0, 0
        x += self.widget.winfo_rootx() + 25; y += self.widget.winfo_rooty() + 25
        self.tooltip_window = tw = tk.Toplevel(self.widget)
        tw.wm_overrideredirect(True); tw.wm_geometry(f"+{x}+{y}")
        tk.Label(tw, text=self.text, justify="left", background="#17311A", foreground="white", relief="solid", borderwidth=0, font=("Segoe UI", 9), padx=8, pady=4).pack()
    def hide(self, event=None):
        if self.tooltip_window: self.tooltip_window.destroy(); self.tooltip_window = None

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

def _safe_stem(path: Path) -> str: return re.sub(r"[^a-zA-Z0-9а-яА-Я_-]+", "_", path.stem).strip("_") or "file"

def _smart_crop_quantity_folder_name(file_stem: str) -> str:
    match = re.fullmatch(r"([1-9])(?: \(\d+\))?", file_stem.strip())
    return match.group(1) if match else "1"

def _next_sequential_photo_name(target_dir: Path, extension: str = ".jpg") -> str:
    max_idx = 0
    for existing in target_dir.iterdir():
        if not existing.is_file() or existing.suffix.lower() != extension.lower():
            continue
        if existing.stem.isdigit():
            max_idx = max(max_idx, int(existing.stem))
    return f"{max_idx + 1}{extension.lower()}"

def _is_inside_smart_crop_output(path: Path) -> bool:
    return any(part.startswith("SmartCrop_") for part in path.parts)

def _ensure_rgb(img: Image.Image, background=(255, 255, 255)) -> Image.Image:
    img = ImageOps.exif_transpose(img)
    if img.mode in ("RGBA", "LA") or (img.mode == "P" and "transparency" in img.info):
        bg = Image.new("RGB", img.size, background); alpha = img.convert("RGBA")
        bg.paste(alpha, mask=alpha.split()[-1]); return bg
    return img.convert("RGB")

def encode_image_b64(file_path: str) -> str:
    with open(file_path, "rb") as f: return base64.b64encode(f.read()).decode("utf-8")

def _guess_mime(path: str) -> str:
    return {".jpg": "image/jpeg", ".jpeg": "image/jpeg", ".png": "image/png", ".webp": "image/webp"}.get(Path(path).suffix.lower(), "image/jpeg")

def normalize_dropped_paths(raw_data: str) -> List[str]:
    if not raw_data: return []
    if raw_data.startswith("{"): return re.findall(r"\{(.*?)\}", raw_data)
    try: return shlex.split(raw_data)
    except: return raw_data.split()

def expand_paths_for_converter(paths: List[str]) -> List[str]:
    result, seen = [], set()
    for p in paths:
        path = Path(p.strip('"'))
        if path.is_file() and path.suffix.lower() in SUPPORTED_INPUT_SUFFIXES:
            fp = str(path.resolve())
            if fp not in seen: seen.add(fp); result.append(fp)
        elif path.is_dir():
            for child in path.rglob("*"):
                if child.is_file() and child.suffix.lower() in SUPPORTED_INPUT_SUFFIXES:
                    fp = str(child.resolve())
                    if fp not in seen: seen.add(fp); result.append(fp)
    return result

def expand_paths_for_images(paths: List[str]) -> List[str]:
    result, seen = [], set()
    for p in paths:
        path = Path(p.strip('"'))
        if path.is_file() and path.suffix.lower() in SUPPORTED_IMAGE_SUFFIXES:
            fp = str(path.resolve())
            if fp not in seen: seen.add(fp); result.append(fp)
        elif path.is_dir():
            for child in path.rglob("*"):
                if child.is_file() and child.suffix.lower() in SUPPORTED_IMAGE_SUFFIXES:
                    fp = str(child.resolve())
                    if fp not in seen: seen.add(fp); result.append(fp)
    return result

def convert_any_to_jpeg(file_path: str, output_dir: Optional[str] = None) -> List[str]:
    src = Path(file_path); suffix = src.suffix.lower(); out_dir = Path(output_dir) if output_dir else src.parent
    out_dir.mkdir(parents=True, exist_ok=True)
    if suffix == ".psd":
        if PSDImage is None:
            raise RuntimeError("Для конвертации PSD установите пакет psd-tools.")
        out = out_dir / f"{_safe_stem(src)}.jpg"; PSDImage.open(src).composite().convert("RGB").save(out, "JPEG", quality=95); return [str(out)]
    if suffix == ".pdf":
        try:
            import fitz
            doc = fitz.open(src); paths = []
            for i in range(len(doc)):
                pix = doc[i].get_pixmap(dpi=200); img = Image.open(io.BytesIO(pix.tobytes("png")))
                p = out_dir / f"{_safe_stem(src)}_p{i+1}.jpg"; img.convert("RGB").save(p, "JPEG", quality=95); paths.append(str(p))
            doc.close(); return paths
        except: return []
    if suffix in SUPPORTED_OFFICE_SUFFIXES:
        subprocess.run(["soffice", "--headless", "--convert-to", "pdf", "--outdir", str(out_dir), str(src)], check=True)
        pdf_tmp = out_dir / f"{src.stem}.pdf"; res = convert_any_to_jpeg(str(pdf_tmp), str(out_dir))
        if pdf_tmp.exists(): os.remove(pdf_tmp)
        return res
    img = Image.open(src); out = out_dir / f"{_safe_stem(src)}.jpg"; _ensure_rgb(img).save(out, "JPEG", quality=95); return [str(out)]

def fal_submit_and_wait(model_id: str, payload: dict, fal_key: str, status_callback=None, cancel_event=None, timeout: int = 300) -> dict:
    headers = {"Authorization": f"Key {fal_key.strip()}", "Content-Type": "application/json"}
    submit_res = requests.post(f"{FAL_QUEUE_BASE}/{model_id}", json=payload, headers=headers, timeout=60).json()
    req_id = submit_res.get("request_id")
    if not req_id: raise Exception("Fal не вернул request_id")
    started = time.time()
    while time.time() - started < timeout:
        if cancel_event and cancel_event.is_set(): raise InterruptedError(STRINGS["msg_cancelled"])
        status = requests.get(f"{FAL_QUEUE_BASE}/{model_id}/requests/{req_id}/status", headers=headers).json()
        if status.get("status") == "COMPLETED": return requests.get(f"{FAL_QUEUE_BASE}/{model_id}/requests/{req_id}", headers=headers).json()
        time.sleep(2.0)
    raise TimeoutError("Fal не вернул результат вовремя.")

def retouch_image_fal(file_path: str, prompt: str, fal_key: str) -> str:
    src = Path(file_path); image_uri = f"data:{_guess_mime(str(src))};base64,{encode_image_b64(str(src))}"
    strict_prompt = prompt + " STRICT INSTRUCTION: DO NOT change the facial identity, geometry, eyes, or bone structure under any circumstances. Only perform skin retouching and blemish removal."
    headers = {"Authorization": f"Key {fal_key.strip()}", "Content-Type": "application/json"}
    res = requests.post(FAL_AI_URL, json={"image_urls": [image_uri], "prompt": strict_prompt}, headers=headers, timeout=120)
    if res.status_code != 200: raise Exception(f"API Error {res.status_code}: {res.text}")
    image_url = res.json().get("images", [{}])[0].get("url") or res.json().get("url")
    out_path = str(src.parent / f"retouched_{src.stem}.jpg")
    with open(out_path, "wb") as f: f.write(requests.get(image_url).content)
    return out_path

def composite_uniform_fal(person_path: str, uniform_path: str, prompt: str, fal_key: str) -> str:
    p_src, u_src = Path(person_path), Path(uniform_path)
    p_uri = f"data:{_guess_mime(str(p_src))};base64,{encode_image_b64(str(p_src))}"
    u_uri = f"data:{_guess_mime(str(u_src))};base64,{encode_image_b64(str(u_src))}"
    strict_prompt = "Task: Realistically composite the uniform from the second image onto the person in the first image. STRICT RULE: DO NOT change the facial identity. " + prompt
    headers = {"Authorization": f"Key {fal_key.strip()}", "Content-Type": "application/json"}
    res = requests.post(FAL_AI_URL, json={"image_urls": [p_uri, u_uri], "prompt": strict_prompt}, headers=headers, timeout=120)
    image_url = res.json().get("images", [{}])[0].get("url") or res.json().get("url")
    out_path = str(p_src.parent / f"uniformed_{p_src.stem}.jpg")
    with open(out_path, "wb") as f: f.write(requests.get(image_url).content)
    return out_path

def _scan_system_fonts() -> dict:
    fonts = {}; font_dirs = [Path("C:/Windows/Fonts"), Path(os.environ.get("LOCALAPPDATA", "")) / "Microsoft/Windows/Fonts"]
    for d in font_dirs:
        if d.exists():
            for f in d.glob("*.[tT][tT][fF]"): fonts[f.stem.lower()] = str(f)
            for f in d.glob("*.[oO][tT][fF]"): fonts[f.stem.lower()] = str(f)
    if not fonts: fonts["default"] = "default"
    return fonts

def get_system_fonts() -> dict:
    try:
        if FONT_CACHE_FILE.exists():
            with open(FONT_CACHE_FILE, "r", encoding="utf-8") as f:
                return json.load(f).get("fonts", {})
    except: pass
    fonts = _scan_system_fonts()
    try:
        with open(FONT_CACHE_FILE, "w", encoding="utf-8") as f: json.dump({"fonts": fonts, "updated_at": time.time()}, f, ensure_ascii=False, indent=2)
    except: pass
    return fonts

def rebuild_font_cache() -> dict:
    fonts = _scan_system_fonts()
    with open(FONT_CACHE_FILE, "w", encoding="utf-8") as f: json.dump({"fonts": fonts, "updated_at": time.time()}, f, ensure_ascii=False, indent=2)
    return fonts

def pil_to_cv(img: Image.Image):
    if not CV2_AVAILABLE or not NP_AVAILABLE: return None
    return cv2.cvtColor(np.array(img.convert("RGB")), cv2.COLOR_RGB2BGR)

def cv_to_pil(img_cv):
    if not CV2_AVAILABLE or not NP_AVAILABLE: return None
    return Image.fromarray(cv2.cvtColor(img_cv, cv2.COLOR_BGR2RGB))

def detect_face_with_insightface(img: Image.Image) -> Optional[FaceDetectionResult]:
    global _face_app_singleton
    if not INSIGHTFACE_AVAILABLE or not CV2_AVAILABLE or not NP_AVAILABLE: return None
    if _face_app_singleton is None:
        try:
            _face_app_singleton = FaceAnalysis(name="buffalo_l", providers=["CPUExecutionProvider"])
            _face_app_singleton.prepare(ctx_id=0, det_size=(640, 640))
        except: return None
    try:
        faces = _face_app_singleton.get(pil_to_cv(img))
        if not faces: return None
        face = sorted(faces, key=lambda x: (x.bbox[2]-x.bbox[0])*(x.bbox[3]-x.bbox[1]), reverse=True)[0]
        kps = getattr(face, "kps", None)
        le = (int(kps[0][0]), int(kps[0][1])) if kps is not None else None
        re = (int(kps[1][0]), int(kps[1][1])) if kps is not None else None
        return FaceDetectionResult(bbox=tuple(int(v) for v in face.bbox), left_eye=le, right_eye=re)
    except: return None

def detect_primary_face(img: Image.Image) -> Optional[FaceDetectionResult]:
    return detect_face_with_insightface(img)

def rotate_image_by_eye_line(img: Image.Image, face: FaceDetectionResult) -> Tuple[Image.Image, Optional[FaceDetectionResult]]:
    if not face.left_eye or not face.right_eye or not CV2_AVAILABLE: return img, face
    lx, ly = face.left_eye; rx, ry = face.right_eye
    angle = math.degrees(math.atan2(ry - ly, rx - lx))
    if abs(angle) < 0.3: return img, face
    img_cv = pil_to_cv(img); h, w = img_cv.shape[:2]; center = ((lx + rx) / 2.0, (ly + ry) / 2.0)
    rotated = cv2.warpAffine(img_cv, cv2.getRotationMatrix2D(center, angle, 1.0), (w, h), flags=cv2.INTER_CUBIC, borderMode=cv2.BORDER_REPLICATE)
    out_img = cv_to_pil(rotated); new_face = detect_primary_face(out_img)
    return out_img, new_face if new_face else face

def crop_doc_photo(img: Image.Image, preset_name: str, force_white_bg: bool = False) -> Image.Image:
    preset = DOC_PHOTO_PRESETS[preset_name]
    img = ImageOps.exif_transpose(img).convert("RGB")
    face = detect_primary_face(img)
    if face is None: raise ValueError("Лицо не найдено.")
    img, face = rotate_image_by_eye_line(img, face)
    out_w_px = int(round(preset["size_mm"][0] / 25.4 * preset["dpi"]))
    out_h_px = int(round(preset["size_mm"][1] / 25.4 * preset["dpi"]))
    x1, y1, x2, y2 = face.bbox; face_h = y2 - y1
    scale = (out_h_px * ((preset["head_ratio_min"] + preset["head_ratio_max"]) / 2.0)) / max(1, face_h)
    src_crop_w, src_crop_h = int(round(out_w_px / scale)), int(round(out_h_px / scale))
    eye_y = int((face.left_eye[1] + face.right_eye[1]) / 2) if face.left_eye and face.right_eye else int(y1 + face_h * 0.35)
    crop_y1 = int(round(eye_y - (out_h_px * preset["eye_line_ratio"]) / scale))
    crop_x1 = int(round(int((x1 + x2) / 2) - src_crop_w / 2))
    crop_x1 = max(0, min(crop_x1, img.size[0] - src_crop_w))
    crop_y1 = max(0, min(crop_y1, img.size[1] - src_crop_h))
    cropped = img.crop((crop_x1, crop_y1, crop_x1 + src_crop_w, crop_y1 + src_crop_h))
    resample = Image.Resampling.LANCZOS if hasattr(Image, "Resampling") else Image.LANCZOS
    cropped = cropped.resize((out_w_px, out_h_px), resample)
    if force_white_bg:
        bg = Image.new("RGB", cropped.size, (255, 255, 255)); bg.paste(cropped); cropped = bg
    cropped.info["dpi"] = (preset["dpi"], preset["dpi"]); return cropped

def save_doc_photo(img: Image.Image, src_path: str, preset_name: str, suffix: str = "cropped") -> str:
    out_path = DOC_PHOTO_CACHE_DIR / f"{_safe_stem(Path(src_path))}_{preset_name}_{suffix}.jpg"
    img.save(out_path, "JPEG", quality=95, dpi=(DOC_PHOTO_PRESETS[preset_name]["dpi"], DOC_PHOTO_PRESETS[preset_name]["dpi"]))
    return str(out_path)

def layout_doc_photos_on_10x15(photo_img: Image.Image, preset_name: str, margin_mm: float = 4.0, gap_mm: float = 3.0) -> Image.Image:
    preset = DOC_PHOTO_PRESETS[preset_name]; dpi = preset["dpi"]
    sheet_w_px = int(round(100.0 / 25.4 * dpi)); sheet_h_px = int(round(150.0 / 25.4 * dpi))
    margin_px = int(round(margin_mm / 25.4 * dpi)); gap_px = int(round(gap_mm / 25.4 * dpi))
    photo_w_px, photo_h_px = photo_img.size
    cols = max(1, (sheet_w_px - margin_px * 2 + gap_px) // (photo_w_px + gap_px))
    rows = max(1, (sheet_h_px - margin_px * 2 + gap_px) // (photo_h_px + gap_px))
    copies = min(preset.get("copies_10x15", cols * rows), cols * rows)
    canvas = Image.new("RGB", (sheet_w_px, sheet_h_px), "white"); draw = ImageDraw.Draw(canvas)
    start_x = max(margin_px, (sheet_w_px - (cols * photo_w_px + max(0, cols - 1) * gap_px)) // 2)
    start_y = max(margin_px, (sheet_h_px - (rows * photo_h_px + max(0, rows - 1) * gap_px)) // 2)
    count = 0
    for r in range(rows):
        for c in range(cols):
            if count >= copies: break
            x, y = start_x + c * (photo_w_px + gap_px), start_y + r * (photo_h_px + gap_px)
            canvas.paste(photo_img, (x, y))
            guide = 20
            draw.line((x, y, x + guide, y), fill="black"); draw.line((x, y, x, y + guide), fill="black")
            draw.line((x + photo_w_px, y, x + photo_w_px - guide, y), fill="black"); draw.line((x + photo_w_px, y, x + photo_w_px, y + guide), fill="black")
            draw.line((x, y + photo_h_px, x + guide, y + photo_h_px), fill="black"); draw.line((x, y + photo_h_px, x, y + photo_h_px - guide), fill="black")
            draw.line((x + photo_w_px, y + photo_h_px, x + photo_w_px - guide, y + photo_h_px), fill="black"); draw.line((x + photo_w_px, y + photo_h_px, x + photo_w_px, y + photo_h_px - guide), fill="black")
            count += 1
    canvas.info["dpi"] = (dpi, dpi); return canvas

def save_layout_10x15(img: Image.Image, src_path: str, preset_name: str) -> str:
    out_path = DOC_PHOTO_CACHE_DIR / f"{_safe_stem(Path(src_path))}_{preset_name}_10x15.jpg"
    img.save(out_path, "JPEG", quality=95, dpi=(DOC_PHOTO_PRESETS[preset_name]["dpi"], DOC_PHOTO_PRESETS[preset_name]["dpi"]))
    return str(out_path)

def batch_retouch_files(files: List[str], prompt: str, fal_key: str, per_file_callback=None, cancel_event=None) -> List[str]:
    outputs = []
    for i, path in enumerate(files, start=1):
        if cancel_event and cancel_event.is_set(): raise InterruptedError(STRINGS["msg_cancelled"])
        out = retouch_image_fal(path, prompt, fal_key); outputs.append(out)
        if per_file_callback: per_file_callback(i, len(files), path, out)
    return outputs

def batch_upscale_files(files: List[str], scale: float, model: str, fal_key: str, per_file_callback=None, cancel_event=None) -> List[str]:
    outputs = []
    for i, path in enumerate(files, start=1):
        if cancel_event and cancel_event.is_set(): raise InterruptedError(STRINGS["msg_cancelled"])
        src = Path(path); out_dir = src.parent / "upscaled"; out_dir.mkdir(exist_ok=True)
        img_uri = f"data:image/jpeg;base64,{encode_image_b64(path)}"
        endpoint = FAL_CLARITY_MODEL_ID if model == "Clarity" else FAL_ESRGAN_MODEL_ID
        payload = {"image_url": img_uri, "prompt": "masterpiece", "upscale_factor": scale} if model == "Clarity" else {"image_url": img_uri, "scale": scale, "output_format": "png"}
        res = fal_submit_and_wait(endpoint, payload, fal_key, cancel_event=cancel_event)
        url = res.get("image", {}).get("url") or res.get("images", [{}])[0].get("url") or res.get("url")
        out_path = out_dir / f"{src.stem}_{model.lower()}_x{int(scale)}.png"
        with open(out_path, "wb") as f: f.write(requests.get(url, timeout=120).content)
        outputs.append(str(out_path))
        if per_file_callback: per_file_callback(i, len(files), path, str(out_path))
    return outputs

REMOTE_CONFIG_URL = os.getenv("FUJIFILM_REMOTE_CONFIG_URL", "").strip()
LOCAL_RUNTIME_CONFIG_FILE = Path("fujifilm_runtime_config.json")
SESSION_FILE = Path("fujifilm_session.json")
DEFAULT_RUNTIME_CONFIG = {"features": {"photo_documents": True, "retouch": True, "wardrobe": True, "converter": True, "font_detect": True, "upscale": True, "ocr": True, "smart_crop": True, "batch": True, "forms_editor": True, "forms_filler": True, "admin_tab": True}}

def deep_merge_dict(base: dict, override: dict) -> dict:
    result = copy.deepcopy(base)
    for k, v in (override or {}).items():
        if isinstance(v, dict) and isinstance(result.get(k), dict): result[k] = deep_merge_dict(result[k], v)
        else: result[k] = copy.deepcopy(v)
    return result

def load_local_runtime_config() -> dict:
    if LOCAL_RUNTIME_CONFIG_FILE.exists():
        try:
            with open(LOCAL_RUNTIME_CONFIG_FILE, "r", encoding="utf-8") as f: return deep_merge_dict(DEFAULT_RUNTIME_CONFIG, json.load(f))
        except: pass
    return copy.deepcopy(DEFAULT_RUNTIME_CONFIG)

def save_local_runtime_config(data: dict):
    with open(LOCAL_RUNTIME_CONFIG_FILE, "w", encoding="utf-8") as f: json.dump(data, f, ensure_ascii=False, indent=4)

def get_feature_flag(runtime_config: dict, name: str, default=False) -> bool: return bool(runtime_config.get("features", {}).get(name, default))

class FujifilmStudio:
    def __init__(self, root):
        self.root = root
        self.root.title(STRINGS["app_title"])
        self.root.geometry("1680x1020")
        self.root.minsize(1320, 860)

        # --- УСТАНОВКА ЛОГОТИПА ПРИЛОЖЕНИЯ ---
        try:
            icon_path = os.path.abspath("logo.png")
            if Path(icon_path).exists():
                self.logo_img = tk.PhotoImage(file=icon_path)
                self.root.iconphoto(False, self.logo_img)
        except Exception as e:
            print(f"Ошибка загрузки логотипа: {e}")

        self.root.protocol("WM_DELETE_WINDOW", self.on_closing)

        self.api_key = tk.StringVar(value=os.getenv("FUJIFILM_API_KEY", ""))
        self.base_url = tk.StringVar(value=DEFAULT_BASE_URL)
        self.fal_api_key = tk.StringVar(value=os.getenv("FAL_API_KEY", DEFAULT_FAL_KEY))
        
        self.cloud_name = tk.StringVar(value="")
        self.cloud_api_key = tk.StringVar(value="")
        self.cloud_api_secret = tk.StringVar(value="")
        
        self.status_var = tk.StringVar(value=STRINGS["status_ready"] if DND_AVAILABLE else STRINGS["status_no_dnd"])
        self.progress_var = tk.DoubleVar(value=0.0)

        self.active_tasks = {}

        self.converter_files = []
        self.converter_out_dir = tk.StringVar(value="")

        self.font_file_path = tk.StringVar(value="")
        self.ocr_file_path = tk.StringVar(value="")
        self.retouch_file_path = tk.StringVar(value="")
        self.upscale_file_path = tk.StringVar(value="")
        
        self.smart_crop_files = []
        self.smart_crop_preset_var = tk.StringVar(value="10x15 см (102x152 мм)")
        self.smart_crop_gen_fill = tk.BooleanVar(value=False) 
        self.smart_crop_enhance_quality = tk.BooleanVar(value=False)

        self.up_scale_var = tk.StringVar(value="2")
        self.upscale_model_var = tk.StringVar(value="ESRGAN")
        self.upscale_cost_var = tk.StringVar(value=ESRGAN_COST_NOTE)

        self.wardrobe_person_path = tk.StringVar(value="")
        self.wardrobe_bank_dir = tk.StringVar(value="")
        self.wardrobe_selected_uniform_path = tk.StringVar(value="")
        self.wardrobe_categories = {}
        self.wardrobe_current_category = tk.StringVar(value="")
        self.wardrobe_thumbnails = []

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
        self.snap_to_grid_var = tk.BooleanVar(value=False)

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
        
        self.runtime_config = load_local_runtime_config()
        self.remote_config_url = tk.StringVar(value=os.getenv("FUJIFILM_REMOTE_CONFIG_URL", REMOTE_CONFIG_URL))
        self.admin_status_var = tk.StringVar(value="Локальная конфигурация")
        self.admin_feature_vars = {}

        self.undo_stack = []
        self.redo_stack = []
        self.max_undo = 50

        self.doc_photo_source_path = tk.StringVar(value="")
        self.doc_photo_preset_var = tk.StringVar(value="Паспорт РФ")
        self.doc_photo_force_white_bg = tk.BooleanVar(value=False)
        self.doc_photo_enhance_quality = tk.BooleanVar(value=False)
        self.doc_photo_cropped_path = tk.StringVar(value="")
        self.doc_photo_source_pil = None
        self.doc_photo_cropped_pil = None
        self.doc_photo_sheet_pil = None

        self.batch_retouch_files = []
        self.batch_upscale_files = []

        self.colors = {
            "bg": "#F3F8F4",
            "surface": "#FFFFFF",
            "surface_alt": "#EEF6F0",
            "border": "#D6E6D8",
            "accent": "#2E7D32",
            "accent_soft": "#E1F1E3",
            "accent_hover": "#256628",
            "text": "#17311A",
            "muted": "#6C8370",
            "danger": "#C84B4B",
            "drop": "#F8FCF8",
            "header": "#17311A",
            "selection": "#2196F3",
            "handle": "#FFFFFF",
        }

        self.configure_style()
        self.build_ui()
        self.apply_startup_runtime_config()
        self.setup_hotkeys()
        self.load_settings()
        self.load_session()
    def should_show_feature(self, feature_name: str, default=False) -> bool:
        return get_feature_flag(self.runtime_config, feature_name, default)

    def sync_admin_feature_vars_from_runtime(self):
        for key, var in (self.admin_feature_vars or {}).items():
            var.set(get_feature_flag(self.runtime_config, key, False))

    def sync_runtime_from_admin_feature_vars(self):
        features = self.runtime_config.setdefault("features", {})
        for key, var in (self.admin_feature_vars or {}).items():
            features[key] = bool(var.get())

    def pull_runtime_config_from_server(self):
        url = self.remote_config_url.get().strip()
        if not url:
            raise RuntimeError("Не указан Config URL.")

        res = requests.get(url, timeout=20)
        if getattr(res, "status_code", 500) >= 400:
            raise RuntimeError(f"Сервер вернул HTTP {res.status_code}: {getattr(res, 'text', '')}")

        data = res.json()
        if not isinstance(data, dict):
            raise RuntimeError("Некорректный формат runtime-конфига: ожидается JSON-объект.")

        self.runtime_config = deep_merge_dict(DEFAULT_RUNTIME_CONFIG, data)
        save_local_runtime_config(self.runtime_config)
        self.admin_status_var.set("Конфигурация загружена с сервера")

    def push_runtime_config_to_server(self):
        url = self.remote_config_url.get().strip()
        if not url:
            raise RuntimeError("Не указан Config URL.")

        payload = copy.deepcopy(self.runtime_config)
        res = requests.post(url, json=payload, timeout=20)
        if getattr(res, "status_code", 500) >= 400:
            raise RuntimeError(f"Сервер вернул HTTP {res.status_code}: {getattr(res, 'text', '')}")

        self.admin_status_var.set("Конфигурация отправлена на сервер")

    def _init_cloudinary(self):
        if not CLOUDINARY_AVAILABLE:
            raise Exception("Библиотека cloudinary не установлена. Выполните pip install cloudinary")
        c_name = self.cloud_name.get().strip()
        c_key = self.cloud_api_key.get().strip()
        c_secret = self.cloud_api_secret.get().strip()
        if not c_name or not c_key or not c_secret:
            raise Exception("Заполните доступы к Cloudinary (Cloud Name, API Key, API Secret) во вкладке Настройки!")
        cloudinary.config(cloud_name=c_name, api_key=c_key, api_secret=c_secret, secure=True)

    def on_closing(self):
        self.save_session()
        self.root.destroy()

    def save_session(self):
        session = {
            "notebook_tab": self.notebook.index(self.notebook.select()) if self.notebook.tabs() else 0,
            "vars": {
                "doc_photo_preset_var": self.doc_photo_preset_var.get(),
                "doc_photo_force_white_bg": self.doc_photo_force_white_bg.get(),
                "doc_photo_enhance_quality": self.doc_photo_enhance_quality.get(),
                "smart_crop_preset_var": self.smart_crop_preset_var.get(),
                "smart_crop_gen_fill": self.smart_crop_gen_fill.get(),
                "smart_crop_enhance_quality": self.smart_crop_enhance_quality.get(),
                "upscale_model_var": self.upscale_model_var.get(),
                "up_scale_var": self.up_scale_var.get(),
                "current_preset_var": self.current_preset_var.get(),
                "wardrobe_current_category": self.wardrobe_current_category.get(),
                "doc_photo_source_path": self.doc_photo_source_path.get(),
                "retouch_file_path": self.retouch_file_path.get(),
                "upscale_file_path": self.upscale_file_path.get(),
                "wardrobe_person_path": self.wardrobe_person_path.get(),
            }
        }
        try:
            with open(SESSION_FILE, "w", encoding="utf-8") as f:
                json.dump(session, f, ensure_ascii=False, indent=4)
        except Exception as e:
            print(f"Failed to save session: {e}")

    def load_session(self):
        if SESSION_FILE.exists():
            try:
                with open(SESSION_FILE, "r", encoding="utf-8") as f:
                    session = json.load(f)

                vars_data = session.get("vars", {})
                if "doc_photo_preset_var" in vars_data: self.doc_photo_preset_var.set(vars_data["doc_photo_preset_var"])
                if "doc_photo_force_white_bg" in vars_data: self.doc_photo_force_white_bg.set(vars_data["doc_photo_force_white_bg"])
                if "doc_photo_enhance_quality" in vars_data: self.doc_photo_enhance_quality.set(vars_data["doc_photo_enhance_quality"])
                if "smart_crop_enhance_quality" in vars_data: self.smart_crop_enhance_quality.set(vars_data["smart_crop_enhance_quality"])
                if "upscale_model_var" in vars_data: self.upscale_model_var.set(vars_data["upscale_model_var"])
                if "up_scale_var" in vars_data: self.up_scale_var.set(vars_data["up_scale_var"])
                if "current_preset_var" in vars_data: self.current_preset_var.set(vars_data["current_preset_var"])
                if "wardrobe_current_category" in vars_data: self.wardrobe_current_category.set(vars_data["wardrobe_current_category"])
                if "doc_photo_source_path" in vars_data: self.doc_photo_source_path.set(vars_data["doc_photo_source_path"])
                if "retouch_file_path" in vars_data: self.retouch_file_path.set(vars_data["retouch_file_path"])
                if "upscale_file_path" in vars_data: self.upscale_file_path.set(vars_data["upscale_file_path"])
                if "wardrobe_person_path" in vars_data: self.wardrobe_person_path.set(vars_data["wardrobe_person_path"])
                if "smart_crop_preset_var" in vars_data: self.smart_crop_preset_var.set(vars_data["smart_crop_preset_var"])
                if "smart_crop_gen_fill" in vars_data: self.smart_crop_gen_fill.set(vars_data["smart_crop_gen_fill"])

                tab_idx = session.get("notebook_tab", 0)
                self.root.after(500, lambda: self._safe_select_tab(tab_idx))
            except Exception as e:
                print(f"Failed to load session: {e}")

    def _safe_select_tab(self, idx):
        try:
            if idx < len(self.notebook.tabs()):
                self.notebook.select(idx)
        except Exception:
            pass

    def show_toast(self, message, is_error=False):
        color = self.colors["danger"] if is_error else self.colors["accent"]
        toast = tk.Label(self.root, text=message, bg=color, fg="white", font=("Segoe UI Semibold", 10), padx=20, pady=10, relief="flat")
        toast.place(relx=0.5, rely=0.9, anchor="center")
        self.root.after(3500, toast.destroy)

    def set_status(self, text: str):
        self.status_var.set(text)

    def load_settings(self):
        if self.settings_file.exists():
            try:
                with open(self.settings_file, "r", encoding="utf-8") as f:
                    data = json.load(f)
                    if "api_key" in data: self.api_key.set(data["api_key"])
                    if "base_url" in data: self.base_url.set(data["base_url"])
                    if "fal_api_key" in data: self.fal_api_key.set(data["fal_api_key"])
                    if "cloud_name" in data: self.cloud_name.set(data["cloud_name"])
                    if "cloud_api_key" in data: self.cloud_api_key.set(data["cloud_api_key"])
                    if "cloud_api_secret" in data: self.cloud_api_secret.set(data["cloud_api_secret"])
            except Exception as e:
                print(f"Ошибка загрузки настроек: {e}")

    def save_settings(self):
        data = {
            "api_key": self.api_key.get(),
            "base_url": self.base_url.get(),
            "fal_api_key": self.fal_api_key.get(),
            "cloud_name": self.cloud_name.get(),
            "cloud_api_key": self.cloud_api_key.get(),
            "cloud_api_secret": self.cloud_api_secret.get(),
        }
        try:
            with open(self.settings_file, "w", encoding="utf-8") as f:
                json.dump(data, f, ensure_ascii=False, indent=4)
            self.show_toast("Настройки успешно сохранены.")
        except Exception as e:
            messagebox.showerror(STRINGS["msg_error"], f"Не удалось сохранить настройки: {e}")

    def apply_startup_runtime_config(self):
        # Apply local cache config if available
        pass

    def build_notebook_tabs(self):
        # 1. Бланки и Шаблоны
        tab_forms = ttk.Frame(self.notebook, padding=0)
        self.notebook.add(tab_forms, text="📄 Бланки и Шаблоны")
        nb_forms = ttk.Notebook(tab_forms)
        nb_forms.pack(fill="both", expand=True)
        if self.should_show_feature("forms_filler", True):
            self.build_filler_tab(nb_forms)
        if self.should_show_feature("forms_editor", True):
            self.build_editor_tab(nb_forms)

        # 2. Фото и Печать
        tab_photo = ttk.Frame(self.notebook, padding=0)
        self.notebook.add(tab_photo, text="📸 Фото и Печать")
        nb_photo = ttk.Notebook(tab_photo)
        nb_photo.pack(fill="both", expand=True)
        if self.should_show_feature("photo_documents", True):
            self.build_doc_photo_tab(nb_photo)
        if self.should_show_feature("smart_crop", True):
            self.build_smart_crop_tab(nb_photo)

        # 3. ИИ-Студия
        tab_ai = ttk.Frame(self.notebook, padding=0)
        self.notebook.add(tab_ai, text="✨ ИИ-Студия")
        nb_ai = ttk.Notebook(tab_ai)
        nb_ai.pack(fill="both", expand=True)
        if self.should_show_feature("retouch", True):
            self.build_retouch_tab(nb_ai)
        if self.should_show_feature("wardrobe", True):
            self.build_wardrobe_tab(nb_ai)
        if self.should_show_feature("upscale", True):
            self.build_upscale_tab(nb_ai)

        # 4. Инструменты
        tab_tools = ttk.Frame(self.notebook, padding=0)
        self.notebook.add(tab_tools, text="🛠 Инструменты")
        nb_tools = ttk.Notebook(tab_tools)
        nb_tools.pack(fill="both", expand=True)
        if self.should_show_feature("converter", True):
            self.build_converter_tab(nb_tools)
        if self.should_show_feature("font_detect", True):
            self.build_font_tab(nb_tools)
        if self.should_show_feature("ocr", True):
            self.build_ocr_tab(nb_tools)
        if self.should_show_feature("batch", True):
            self.build_batch_tab(nb_tools)
        
        self.build_cloud_tab(nb_tools)

        # 5. Система
        tab_sys = ttk.Frame(self.notebook, padding=0)
        self.notebook.add(tab_sys, text="⚙ Система")
        nb_sys = ttk.Notebook(tab_sys)
        nb_sys.pack(fill="both", expand=True)
        if self.should_show_feature("admin_tab", True):
            self.build_admin_tab(nb_sys)
        self.build_settings_tab(nb_sys)

    def refresh_runtime_ui_after_sync(self):
        try:
            if hasattr(self, "filler_combo"):
                self.filler_combo["values"] = list(self.forms_db.keys())
            if hasattr(self, "combo_retouch_preset"):
                self.combo_retouch_preset["values"] = list(self.presets.keys())
            if hasattr(self, "combo_wardrobe_preset"):
                self.combo_wardrobe_preset["values"] = list(self.presets.keys())
        except Exception:
            pass
        self.rebuild_tabs_from_runtime()

    def configure_style(self):
        self.root.configure(bg=self.colors["bg"])
        style = ttk.Style()
        style.theme_use("clam")

        style.configure("TFrame", background=self.colors["bg"])
        style.configure("Surface.TFrame", background=self.colors["surface"])
        style.configure("Soft.TFrame", background=self.colors["surface_alt"])

        style.configure("TLabel", background=self.colors["bg"], foreground=self.colors["text"], font=("Segoe UI", 10))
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
        style.map("Secondary.TButton", background=[("active", self.colors["accent_soft"])])
        style.configure("Ghost.TButton", font=("Segoe UI", 10), foreground=self.colors["text"], background=self.colors["surface"], padding=(10, 8), borderwidth=1, relief="flat", bordercolor=self.colors["border"])
        style.configure("Treeview", background=self.colors["surface"], fieldbackground=self.colors["surface"], foreground=self.colors["text"], rowheight=32, borderwidth=0)
        style.configure("Treeview.Heading", background=self.colors["surface_alt"], foreground=self.colors["text"], font=("Segoe UI Semibold", 10), borderwidth=0)

    def build_ui(self):
        outer = ttk.Frame(self.root, padding=(22, 18, 22, 18))
        outer.pack(fill="both", expand=True)
        outer.columnconfigure(0, weight=1)
        outer.rowconfigure(1, weight=1)

        self.build_header(outer)

        body_frame = tk.Frame(outer, bg=self.colors["bg"])
        body_frame.grid(row=1, column=0, sticky="nsew")
        body_frame.columnconfigure(0, weight=1)
        body_frame.rowconfigure(0, weight=1)

        self.notebook = ttk.Notebook(body_frame)
        self.notebook.grid(row=0, column=0, sticky="nsew")

        task_panel = tk.Frame(body_frame, bg=self.colors["surface"], width=250, highlightthickness=1, highlightbackground=self.colors["border"])
        task_panel.grid(row=0, column=1, sticky="ns", padx=(14, 0))
        task_panel.pack_propagate(False)

        tk.Label(task_panel, text=STRINGS["active_tasks"], bg=self.colors["surface_alt"], fg=self.colors["text"], font=("Segoe UI Semibold", 10), pady=12).pack(fill="x")

        self.task_list_inner = ScrollableFrame(task_panel)
        self.task_list_inner.pack(fill="both", expand=True)

        self.build_notebook_tabs()
        self.build_statusbar(outer)

    def start_task(self, task_name, target_func, *args):
        task_id = str(uuid.uuid4())
        cancel_event = threading.Event()

        frame = tk.Frame(self.task_list_inner.scrollable_inner, bg=self.colors["surface_alt"], pady=4, padx=4)
        frame.pack(fill="x", pady=(0, 4), padx=4)

        title = task_name if len(task_name) <= 25 else task_name[:25] + "..."
        lbl = tk.Label(frame, text=title, bg=self.colors["surface_alt"], fg=self.colors["text"], font=("Segoe UI", 9))
        lbl.pack(side="left")

        btn = tk.Button(frame, text=STRINGS["btn_cancel"], bg=self.colors["danger"], fg="white", relief="flat", bd=0, cursor="hand2", command=lambda: self.cancel_task(task_id))
        btn.pack(side="right", padx=2)

        self.active_tasks[task_id] = {
            "name": task_name,
            "event": cancel_event,
            "ui": frame,
            "label": lbl,
        }

        def wrapper():
            try:
                target_func(cancel_event, *args)
            except InterruptedError as e:
                self.safe_ui(self.show_toast, str(e), True)
            except Exception as e:
                self.safe_ui(self.show_toast, f"{STRINGS['msg_error']}{e}", True)
            finally:
                self.safe_ui(self.finish_task, task_id)

        threading.Thread(target=wrapper, daemon=True).start()

    def update_task_label(self, task_name_startswith: str, new_text: str):
        for _, data in self.active_tasks.items():
            if data["name"].startswith(task_name_startswith):
                try: data["label"].config(text=new_text[:30] + ("..." if len(new_text) > 30 else ""))
                except Exception: pass

    def cancel_task(self, task_id):
        if task_id in self.active_tasks:
            self.active_tasks[task_id]["event"].set()
            self.show_toast(f"Отменяем: {self.active_tasks[task_id]['name']}")

    def finish_task(self, task_id):
        if task_id in self.active_tasks:
            try: self.active_tasks[task_id]["ui"].destroy()
            except Exception: pass
            del self.active_tasks[task_id]

    def build_header(self, parent):
        header = ttk.Frame(parent)
        header.grid(row=0, column=0, sticky="ew", pady=(0, 14))
        header.columnconfigure(1, weight=1)

        brand = ttk.Frame(header)
        brand.grid(row=0, column=0, sticky="w")
        tk.Label(brand, text=STRINGS["brand_name"], bg=self.colors["accent"], fg="white", font=("Segoe UI Black", 13), padx=12, pady=7).pack(side="left")

        brand_text = ttk.Frame(brand)
        brand_text.pack(side="left", padx=(12, 0))
        ttk.Label(brand_text, text=STRINGS["brand_sub"], style="HeroTitle.TLabel").pack(anchor="w")
        ttk.Label(brand_text, text=STRINGS["brand_desc"], style="HeroSub.TLabel").pack(anchor="w", pady=(2, 0))

        btn_wrap = tk.Frame(header, bg=self.colors["bg"])
        btn_wrap.grid(row=0, column=1, sticky="e")

        cache_btn = tk.Button(btn_wrap, text="🅵", font=("Segoe UI", 12), bg=self.colors["surface"], fg=self.colors["muted"], relief="flat", cursor="hand2", width=3, height=1, bd=1, highlightthickness=1, highlightbackground=self.colors["border"], command=self.rebuild_fonts_cache_ui)
        cache_btn.pack(side="right", padx=(0, 8))
        Tooltip(cache_btn, "Пересканировать и закэшировать системные шрифты")

        pkm_btn = tk.Button(btn_wrap, text="⊞", font=("Segoe UI", 14), bg=self.colors["surface"], fg=self.colors["muted"], relief="flat", cursor="hand2", width=3, height=1, bd=1, highlightthickness=1, highlightbackground=self.colors["border"], command=self.register_context_menu)
        pkm_btn.pack(side="right")
        Tooltip(pkm_btn, "Добавить в контекстное меню Windows (ПКМ)")

    def build_statusbar(self, parent):
        status_wrap = tk.Frame(parent, bg=self.colors["surface"], highlightthickness=1, highlightbackground=self.colors["border"])
        status_wrap.grid(row=2, column=0, sticky="ew", pady=(14, 0))
        dot_color = self.colors["danger"] if not DND_AVAILABLE else self.colors["accent"]
        dot = tk.Canvas(status_wrap, width=18, height=18, bg=self.colors["surface"], highlightthickness=0)
        dot.create_oval(5, 5, 13, 13, fill=dot_color, outline="")
        dot.pack(side="left", padx=(10, 6), pady=8)

        tk.Label(status_wrap, textvariable=self.status_var, anchor="w", bg=self.colors["surface"], fg=self.colors["text"], font=("Segoe UI", 10), pady=8).pack(side="left", fill="x", expand=True)

        self.progress_bar = ttk.Progressbar(status_wrap, variable=self.progress_var, maximum=100, mode="determinate", length=220)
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
        label = tk.Label(frame, text=STRINGS["msg_no_preview"], bg="#FCFDFC", fg=self.colors["muted"], bd=0, relief="flat", highlightthickness=0)
        label.pack(fill="both", expand=True, padx=14, pady=(0, 14))
        return frame, label

    def show_preview(self, path, label_widget, max_size=(300, 300)):
        try:
            img = Image.open(path)
            img.thumbnail(max_size)
            ph = ImageTk.PhotoImage(img)
            label_widget.config(image=ph, text="")
            label_widget.image = ph
        except Exception:
            pass

    def setup_hotkeys(self):
        self.root.bind("<Control-c>", self.hotkey_copy)
        self.root.bind("<Control-v>", self.hotkey_paste)
        self.root.bind("<Delete>", self.hotkey_delete)
        self.root.bind("<Control-j>", self.hotkey_duplicate)
        self.root.bind("<Control-z>", self.undo)
        self.root.bind("<Control-y>", self.redo)

    def is_editor_active(self):
        try:
            main_idx = self.notebook.index(self.notebook.select())
            if main_idx == 0:
                sub_nb = self.notebook.nametowidget(self.notebook.select()).winfo_children()[0]
                return sub_nb.index(sub_nb.select()) == 1
            return False
        except Exception:
            return False

    def is_typing(self):
        focus = self.root.focus_get()
        return isinstance(focus, (tk.Entry, ttk.Entry, tk.Text, ttk.Combobox, ttk.Spinbox))

    def _generate_duplicate_name(self, original_name):
        base_name = original_name
        match = re.match(r"^(.*?)(?: копия(?: \((\d+)\))?)?$", original_name)
        if match:
            base_name = match.group(1).strip()
        existing_names = [f["name"] for f in self.editor_fields]
        candidate = f"{base_name} копия"
        if candidate not in existing_names:
            return candidate
        counter = 1
        while True:
            candidate = f"{base_name} копия ({counter})"
            if candidate not in existing_names:
                return candidate
            counter += 1

    def save_state(self):
        if self.editor_fields is not None:
            self.undo_stack.append(copy.deepcopy(self.editor_fields))
            if len(self.undo_stack) > self.max_undo:
                self.undo_stack.pop(0)
            self.redo_stack.clear()

    def undo(self, event=None):
        if self.is_typing() or not self.is_editor_active() or len(self.undo_stack) <= 1:
            return
        self.redo_stack.append(self.undo_stack.pop())
        self.editor_fields = copy.deepcopy(self.undo_stack[-1])
        self.editor_selected_id = None
        self.update_editor_tree()
        self.render_editor_canvas()
        self.show_toast("Отмена действия")

    def redo(self, event=None):
        if self.is_typing() or not self.is_editor_active() or not self.redo_stack:
            return
        state = self.redo_stack.pop()
        self.editor_fields = copy.deepcopy(state)
        self.undo_stack.append(state)
        self.editor_selected_id = None
        self.update_editor_tree()
        self.render_editor_canvas()
        self.show_toast("Возврат действия")

    def hotkey_copy(self, event):
        if self.is_typing() or not self.is_editor_active() or not self.editor_selected_id:
            return
        field = next((f for f in self.editor_fields if f["id"] == self.editor_selected_id), None)
        if field:
            self.clipboard_field = field.copy()
            self.set_status("Поле скопировано.")

    def hotkey_paste(self, event):
        if self.is_typing() or not self.is_editor_active() or not self.clipboard_field:
            return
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
        self.save_state()
        self.update_editor_tree()
        self.editor_select_item(new_f["id"])
        self.set_status("Поле вставлено.")

    def hotkey_delete(self, event):
        if self.is_typing() or not self.is_editor_active():
            return
        self.editor_delete_field()

    def hotkey_duplicate(self, event):
        if self.is_typing() or not self.is_editor_active():
            return
        self.editor_duplicate_field()

    def load_presets(self):
        default_presets = {
            "Ретушь (Базовая)": "Professional high-end skin retouching, clean skin, remove blemishes, keep natural facial identity, realistic texture, no plastic skin.",
            "Форма (Студия)": "Make the uniform fit perfectly and naturally. Preserve body proportions and facial identity. Add realistic shadows and cloth folds.",
        }
        if self.presets_file.exists():
            try:
                with open(self.presets_file, "r", encoding="utf-8") as f:
                    default_presets.update(json.load(f))
            except Exception:
                pass
        return default_presets

    def load_forms_db(self) -> dict:
        if self.forms_db_file.exists():
            try:
                with open(self.forms_db_file, "r", encoding="utf-8") as f:
                    return json.load(f)
            except Exception:
                pass
        return {}

    def save_forms_db(self):
        try:
            with open(self.forms_db_file, "w", encoding="utf-8") as f:
                json.dump(self.forms_db, f, ensure_ascii=False, indent=4)
        except Exception as e:
            messagebox.showerror(STRINGS["msg_error"], f"Не удалось сохранить базу шаблонов: {e}")

    def save_preset_dialog(self, text_widget):
        prompt = text_widget.get("1.0", "end").strip()
        if not prompt:
            return
        name = simpledialog.askstring("Сохранить пресет", "Введите название для нового пресета:")
        if name and name.strip():
            self.presets[name.strip()] = prompt
            try:
                with open(self.presets_file, "w", encoding="utf-8") as f:
                    json.dump(self.presets, f, ensure_ascii=False, indent=4)
                self.sync_preset_ui()
                self.current_preset_var.set(name.strip())
                self.show_toast("Пресет успешно сохранен!")
            except Exception as e:
                messagebox.showerror(STRINGS["msg_error"], str(e))

    def sync_preset_ui(self, event=None):
        keys = list(self.presets.keys())
        if hasattr(self, "combo_retouch_preset"):
            self.combo_retouch_preset["values"] = keys
        if hasattr(self, "combo_wardrobe_preset"):
            self.combo_wardrobe_preset["values"] = keys

        selected = self.current_preset_var.get()
        if selected in self.presets:
            prompt = self.presets[selected]
            if hasattr(self, "retouch_prompt_text"):
                self.retouch_prompt_text.delete("1.0", "end")
                self.retouch_prompt_text.insert("1.0", prompt)
            if hasattr(self, "wardrobe_prompt_text"):
                self.wardrobe_prompt_text.delete("1.0", "end")
                self.wardrobe_prompt_text.insert("1.0", prompt)

    def get_api_key(self):
        return self.api_key.get().strip()

    def get_fal_key(self):
        return self.fal_api_key.get().strip()

    def require_path(self, path_var, message):
        if not path_var.get():
            self.show_toast(message, is_error=True)
            return False
        return True

    def safe_ui(self, callback, *args, **kwargs):
        self.root.after(0, lambda: callback(*args, **kwargs))

    def choose_single_file(self, target_var, preview_label=None, filetypes=None):
        path = filedialog.askopenfilename(filetypes=filetypes or [("Все файлы", "*.*")])
        if path:
            target_var.set(path)
            if preview_label:
                self.show_preview(path, preview_label)
        return path

    def get_safe_font(self, font_name_or_path, size):
        if not font_name_or_path or font_name_or_path == "default":
            try: return ImageFont.load_default(size)
            except Exception: return ImageFont.load_default()
        actual_path = self.available_fonts.get(str(font_name_or_path).lower(), font_name_or_path)
        try: return ImageFont.truetype(actual_path, size)
        except Exception:
            try: return ImageFont.load_default(size)
            except Exception: return ImageFont.load_default()

    def get_safe_bbox(self, draw, text, font, x, y):
        try: return draw.textbbox((x, y), text, font=font)
        except Exception:
            approx_w = len(text) * int(getattr(font, "size", 20) * 0.6)
            approx_h = getattr(font, "size", 20)
            return (x, y, x + approx_w, y + approx_h)

    def rebuild_fonts_cache_ui(self):
        try:
            self.available_fonts = rebuild_font_cache()
            if hasattr(self, "editor_font_combo"):
                self.font_names = sorted(list(self.available_fonts.keys()))
                self.editor_font_combo["values"] = self.font_names
            self.show_toast("Кэш шрифтов обновлён.")
        except Exception as e:
            self.show_toast(f"Ошибка кэша шрифтов: {e}", True)

    # ------------------------- БЛАНКИ: ЗАПОЛНЕНИЕ (FILLER) -------------------------
    def build_filler_tab(self, parent_notebook):
        tab = ttk.Frame(parent_notebook, padding=12)
        tab.columnconfigure(0, weight=1)
        tab.columnconfigure(1, weight=2)
        tab.rowconfigure(0, weight=1)
        parent_notebook.add(tab, text=STRINGS["tab_filler"])

        left_frame = ttk.Frame(tab)
        left_frame.grid(row=0, column=0, sticky="nsew", padx=(0, 6))
        left_frame.rowconfigure(1, weight=1)

        card_sel, sel_inner = self.make_card(left_frame, STRINGS["title_filler_sel"], STRINGS["desc_filler_sel"])
        card_sel.grid(row=0, column=0, sticky="ew", pady=(0, 12))

        controls = ttk.Frame(sel_inner, style="Surface.TFrame")
        controls.pack(fill="x")

        ttk.Label(controls, text="Шаблон:", style="Field.TLabel").pack(side="left")
        self.filler_combo = ttk.Combobox(
            controls,
            textvariable=self.filler_selected_template,
            state="readonly",
            values=list(self.forms_db.keys()),
        )
        self.filler_combo.pack(side="left", fill="x", expand=True, padx=(8, 0))
        self.filler_combo.bind("<<ComboboxSelected>>", self.on_filler_template_selected)

        card_fields, self.filler_fields_inner = self.make_card(left_frame, STRINGS["title_filler_data"])
        card_fields.grid(row=1, column=0, sticky="nsew")
        self.filler_scroll = ScrollableFrame(self.filler_fields_inner)
        self.filler_scroll.pack(fill="both", expand=True)

        right_frame = ttk.Frame(tab)
        right_frame.grid(row=0, column=1, sticky="nsew", padx=(6, 0))
        right_frame.rowconfigure(1, weight=1)
        right_frame.columnconfigure(0, weight=1)

        zoom_bar = tk.Frame(right_frame, bg=self.colors["surface_alt"], highlightthickness=1, highlightbackground=self.colors["border"])
        zoom_bar.grid(row=0, column=0, sticky="ew", pady=(0, 4))
        ttk.Button(zoom_bar, text=STRINGS["btn_zoom_out"], style="Ghost.TButton", command=lambda: self.adjust_filler_zoom(0.8)).pack(side="left", padx=4, pady=4)
        ttk.Button(zoom_bar, text=STRINGS["btn_zoom_in"], style="Ghost.TButton", command=lambda: self.adjust_filler_zoom(1.25)).pack(side="left", padx=4, pady=4)
        ttk.Button(zoom_bar, text=STRINGS["btn_zoom_fit"], style="Ghost.TButton", command=self.reset_filler_zoom).pack(side="left", padx=4, pady=4)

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
        ttk.Button(btn_row, text=STRINGS["btn_save"], style="Ghost.TButton", command=self.save_filler_result).pack(side="left", fill="x", expand=True, padx=(0, 4))
        ttk.Button(btn_row, text=STRINGS["btn_filler_print"], style="Accent.TButton", command=self.print_filler_result).pack(side="left", fill="x", expand=True, padx=(4, 0))

    def on_filler_template_selected(self, event=None):
        template_name = self.filler_selected_template.get()
        if not template_name or template_name not in self.forms_db:
            return

        template_data = self.forms_db[template_name]
        fields = template_data.get("fields", [])

        for widget in self.filler_scroll.scrollable_inner.winfo_children():
            widget.destroy()
        self.filler_entries_vars.clear()

        if not Path(template_data.get("bg_path", "")).exists():
            tk.Label(
                self.filler_scroll.scrollable_inner,
                text="⚠️ Исходник удален.",
                bg=self.colors["surface"],
                fg=self.colors["danger"],
            ).pack(pady=10)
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

    def generate_filler_image(self) -> Optional[Image.Image]:
        template_name = self.filler_selected_template.get()
        if not template_name or template_name not in self.forms_db:
            return None
        template_data = self.forms_db[template_name]
        bg_path = template_data.get("bg_path")
        if not bg_path or not Path(bg_path).exists():
            return None

        try:
            img = Image.open(bg_path).convert("RGB")
            draw = ImageDraw.Draw(img)
            for field in template_data.get("fields", []):
                text = self.filler_entries_vars.get(field.get("name"), tk.StringVar()).get()
                if not text:
                    continue
                font = self.get_safe_font(field.get("font", "default"), field.get("size", 24))
                col_hex = field.get("color", "#000000").lstrip("#")
                rgb = tuple(int(col_hex[i:i+2], 16) for i in (0, 2, 4)) if len(col_hex) == 6 else (0, 0, 0)
                draw.text((field.get("x", 0), field.get("y", 0)), text, font=font, fill=rgb)
            return img
        except Exception:
            return None

    def update_filler_preview(self):
        self.filler_current_image = self.generate_filler_image()
        self.filler_last_zoom = -1.0
        self.render_filler_canvas()

    def adjust_filler_zoom(self, factor):
        if not self.filler_current_image:
            return
        self.filler_zoom *= factor
        self.filler_zoom = max(0.1, min(self.filler_zoom, 5.0))
        self.render_filler_canvas()

    def reset_filler_zoom(self):
        if not self.filler_current_image:
            return
        self.filler_canvas.update_idletasks()
        cw, ch = self.filler_canvas.winfo_width(), self.filler_canvas.winfo_height()
        if cw <= 1:
            cw = 800
        if ch <= 1:
            ch = 800
        img_w, img_h = self.filler_current_image.size
        self.filler_zoom = min(cw / img_w, ch / img_h)
        if self.filler_zoom > 1:
            self.filler_zoom = 1.0
        self.render_filler_canvas()

    def on_filler_mouse_wheel(self, event):
        if not self.filler_current_image:
            return
        factor = 1.1 if event.delta > 0 else 0.9
        self.adjust_filler_zoom(factor)

    def render_filler_canvas(self):
        if not self.filler_current_image:
            self.filler_canvas.delete("all")
            return

        img_w, img_h = self.filler_current_image.size
        new_w = max(1, int(img_w * self.filler_zoom))
        new_h = max(1, int(img_h * self.filler_zoom))

        if self.filler_last_zoom != self.filler_zoom or getattr(self, "filler_tk_preview", None) is None:
            try:
                resample = Image.Resampling.BILINEAR
            except Exception:
                resample = Image.BILINEAR
            preview_img = self.filler_current_image.resize((new_w, new_h), resample)
            self.filler_tk_preview = ImageTk.PhotoImage(preview_img)
            self.filler_last_zoom = self.filler_zoom

        c_width = self.filler_canvas.winfo_width()
        c_height = self.filler_canvas.winfo_height()

        offset_x = max(0, (c_width - new_w) // 2)
        offset_y = max(0, (c_height - new_h) // 2)

        self.filler_canvas.configure(scrollregion=(0, 0, new_w, new_h))

        if not getattr(self, "filler_bg_item", None):
            self.filler_bg_item = self.filler_canvas.create_image(offset_x, offset_y, anchor="nw", image=self.filler_tk_preview)
        else:
            self.filler_canvas.itemconfig(self.filler_bg_item, image=self.filler_tk_preview)
            self.filler_canvas.coords(self.filler_bg_item, offset_x, offset_y)

    def save_filler_result(self):
        img = self.generate_filler_image()
        if not img:
            return
        out = filedialog.asksaveasfilename(defaultextension=".jpg", initialfile="Ready_Form.jpg")
        if out:
            img.save(out, quality=95)
            self.show_toast("Бланк сохранен.")

    def print_filler_result(self):
        img = self.generate_filler_image()
        if not img:
            return
        temp_file = CACHE_DIR / "print_temp.jpg"
        img.save(temp_file, quality=100)
        try:
            os.startfile(str(temp_file), "print")
        except Exception as e:
            self.show_toast(str(e), True)

    # ------------------------- БЛАНКИ: РЕДАКТОР -------------------------
    def build_editor_tab(self, parent_notebook):
        tab = ttk.Frame(parent_notebook, padding=12)
        tab.columnconfigure(0, weight=1)
        tab.columnconfigure(1, weight=2)
        tab.rowconfigure(0, weight=1)
        parent_notebook.add(tab, text=STRINGS["tab_editor"])

        left_outer = ttk.Frame(tab)
        left_outer.grid(row=0, column=0, sticky="nsew", padx=(0, 6))
        left_outer.rowconfigure(0, weight=1)
        left_outer.columnconfigure(0, weight=1)

        self.editor_settings_scroll = ScrollableFrame(left_outer)
        self.editor_settings_scroll.grid(row=0, column=0, sticky="nsew")
        left_frame = self.editor_settings_scroll.scrollable_inner

        card_io, io_inner = self.make_card(left_frame, STRINGS["title_editor_1"])
        card_io.pack(fill="x", pady=(0, 12))
        ttk.Button(io_inner, text=STRINGS["btn_editor_bg"], style="Secondary.TButton", command=self.load_editor_background).pack(fill="x")
        tk.Label(io_inner, textvariable=self.editor_bg_path, bg=self.colors["surface"], fg=self.colors["muted"], font=("Segoe UI", 8)).pack(anchor="w", pady=(4, 0))

        card_list, list_inner = self.make_card(left_frame, STRINGS["title_editor_2"])
        card_list.pack(fill="x", pady=(0, 12))

        btn_row = ttk.Frame(list_inner, style="Surface.TFrame")
        btn_row.pack(fill="x", pady=(0, 8))
        ttk.Button(btn_row, text=STRINGS["btn_editor_add"], style="Ghost.TButton", command=self.editor_add_field).pack(side="left", fill="x", expand=True, padx=(0, 2))
        ttk.Button(btn_row, text=STRINGS["btn_editor_dup"], style="Ghost.TButton", command=self.editor_duplicate_field).pack(side="left", fill="x", expand=True, padx=(2, 2))
        ttk.Button(btn_row, text=STRINGS["btn_editor_del"], style="Ghost.TButton", command=self.editor_delete_field).pack(side="left", fill="x", expand=True, padx=(2, 0))

        align_row = ttk.Frame(list_inner, style="Surface.TFrame")
        align_row.pack(fill="x", pady=(0, 8))
        ttk.Button(align_row, text=STRINGS["btn_editor_align"], style="Ghost.TButton", command=self.editor_align_left).pack(side="left", expand=True, fill="x", padx=(0, 4))
        ttk.Checkbutton(align_row, text="Сетка (10px)", variable=self.snap_to_grid_var).pack(side="left")

        self.editor_tree = ttk.Treeview(list_inner, columns=("name",), show="tree", height=5)
        self.editor_tree.pack(fill="x")
        self.editor_tree.bind("<<TreeviewSelect>>", self.on_editor_tree_select)

        card_props, props_inner = self.make_card(left_frame, STRINGS["title_editor_3"])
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
            if event.keysym in ("Up", "Down", "Left", "Right", "Return"):
                return
            typed = self.prop_font.get().lower()
            if not typed:
                self.editor_font_combo["values"] = self.font_names
            else:
                self.editor_font_combo["values"] = [f for f in self.font_names if typed in f]

        self.editor_font_combo.bind("<KeyRelease>", on_font_search)

        row_c = ttk.Frame(props_inner, style="Surface.TFrame")
        row_c.pack(fill="x", pady=4)
        ttk.Label(row_c, text="Цвет:", style="Field.TLabel", width=12).pack(side="left")
        self.color_preview = tk.Label(row_c, bg=self.prop_color.get(), width=3, relief="solid", bd=1)
        self.color_preview.pack(side="left", padx=(0, 4))
        ttk.Button(row_c, text="Палитра", style="Ghost.TButton", command=self.editor_pick_color).pack(side="left")

        ttk.Button(left_frame, text=STRINGS["btn_editor_save"], style="Accent.TButton", command=self.save_editor_template).pack(fill="x", pady=(12, 0))

        right_frame = ttk.Frame(tab)
        right_frame.grid(row=0, column=1, sticky="nsew", padx=(6, 0))
        right_frame.rowconfigure(1, weight=1)
        right_frame.columnconfigure(0, weight=1)

        zoom_bar = tk.Frame(right_frame, bg=self.colors["surface_alt"], highlightthickness=1, highlightbackground=self.colors["border"])
        zoom_bar.grid(row=0, column=0, sticky="ew")
        ttk.Button(zoom_bar, text=STRINGS["btn_zoom_out"], style="Ghost.TButton", command=lambda: self.adjust_zoom(0.8)).pack(side="left", padx=4, pady=4)
        ttk.Button(zoom_bar, text=STRINGS["btn_zoom_in"], style="Ghost.TButton", command=lambda: self.adjust_zoom(1.25)).pack(side="left", padx=4, pady=4)
        ttk.Button(zoom_bar, text=STRINGS["btn_zoom_fit"], style="Ghost.TButton", command=self.reset_zoom).pack(side="left", padx=4, pady=4)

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
        self.editor_canvas.bind("<ButtonRelease-1>", lambda e: self.save_state())
        self.editor_canvas.bind("<MouseWheel>", self.on_mouse_wheel)
        self.editor_canvas.bind("<Motion>", self.on_canvas_motion)

    def adjust_zoom(self, factor):
        if not self.editor_bg_image:
            return
        self.editor_zoom *= factor
        self.editor_zoom = max(0.1, min(self.editor_zoom, 5.0))
        self.render_editor_canvas()

    def reset_zoom(self):
        if not self.editor_bg_image:
            return
        self.editor_canvas.update_idletasks()
        cw, ch = self.editor_canvas.winfo_width(), self.editor_canvas.winfo_height()
        if cw <= 1:
            cw = 800
        if ch <= 1:
            ch = 800
        img_w, img_h = self.editor_bg_image.size
        self.editor_zoom = min(cw / img_w, ch / img_h)
        if self.editor_zoom > 1:
            self.editor_zoom = 1.0
        self.render_editor_canvas()

    def on_mouse_wheel(self, event):
        if not self.editor_bg_image:
            return
        factor = 1.1 if event.delta > 0 else 0.9
        self.adjust_zoom(factor)

    def load_editor_background(self):
        path = filedialog.askopenfilename(filetypes=[("Images", "*.jpg *.png *.jpeg")])
        if not path:
            return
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
        self.save_state()

    def editor_add_field(self):
        if not getattr(self, "editor_bg_image", None):
            return self.show_toast("Загрузите основу", True)
        fid = str(uuid.uuid4())
        default_f = "arial" if "arial" in self.available_fonts else list(self.available_fonts.keys())[0]

        new_field = {
            "id": fid,
            "name": f"Поле {len(self.editor_fields)+1}",
            "placeholder": "Текст",
            "x": int(self.editor_bg_image.width * 0.1),
            "y": int(self.editor_bg_image.height * 0.1) + len(self.editor_fields) * 50,
            "size": 48,
            "font": default_f,
            "color": "#000000",
        }
        self.editor_fields.append(new_field)
        self.editor_selected_id = fid
        self.save_state()
        self.update_editor_tree()
        self.editor_select_item(fid)

    def editor_delete_field(self):
        if not self.editor_selected_id:
            return
        self.editor_fields = [f for f in self.editor_fields if f["id"] != self.editor_selected_id]
        self.editor_selected_id = None
        self.save_state()
        self.update_editor_tree()
        self.clear_properties_panel()
        self.render_editor_canvas()

    def editor_duplicate_field(self):
        if not self.editor_selected_id:
            return
        field = next((f for f in self.editor_fields if f["id"] == self.editor_selected_id), None)
        if not field:
            return

        new_f = field.copy()
        new_f["id"] = str(uuid.uuid4())
        new_f["name"] = self._generate_duplicate_name(new_f["name"])
        new_f["x"] += 30
        new_f["y"] += 30

        self.editor_fields.append(new_f)
        self.editor_selected_id = new_f["id"]
        self.save_state()
        self.update_editor_tree()
        self.editor_select_item(new_f["id"])

    def editor_align_left(self):
        if not self.editor_fields:
            return
        min_x = min([f["x"] for f in self.editor_fields])
        for f in self.editor_fields:
            f["x"] = min_x
        self.save_state()
        self.render_editor_canvas()
        self.show_toast("Выровнено по левому краю")

    def update_editor_tree(self):
        self.editor_tree.unbind("<<TreeviewSelect>>")
        for i in self.editor_tree.get_children():
            self.editor_tree.delete(i)
        for f in self.editor_fields:
            self.editor_tree.insert("", "end", iid=f["id"], text=f["name"])
        if self.editor_selected_id:
            try:
                self.editor_tree.selection_set(self.editor_selected_id)
            except Exception:
                pass
        self.editor_tree.bind("<<TreeviewSelect>>", self.on_editor_tree_select)

    def on_editor_tree_select(self, event):
        sel = self.editor_tree.selection()
        if sel and sel[0] != self.editor_selected_id:
            self.editor_select_item(sel[0])

    def editor_select_item(self, fid):
        self.editor_selected_id = fid
        self.editor_tree.unbind("<<TreeviewSelect>>")
        try:
            self.editor_tree.selection_set(fid)
        except Exception:
            pass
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
        if self._updating_props or not self.editor_selected_id:
            return
        field = next((f for f in self.editor_fields if f["id"] == self.editor_selected_id), None)
        if not field:
            return

        field["name"] = self.prop_name.get()
        field["placeholder"] = self.prop_ph.get()
        try:
            field["size"] = self.prop_size.get()
        except Exception:
            pass
        field["font"] = self.prop_font.get()
        field["color"] = self.prop_color.get()
        self.color_preview.config(bg=field["color"])
        self.editor_tree.item(field["id"], text=field["name"])
        self.render_editor_canvas()

    def editor_pick_color(self):
        color_code = colorchooser.askcolor(title="Выберите цвет", initialcolor=self.prop_color.get())
        if color_code[1]:
            self.prop_color.set(color_code[1])

    def render_editor_canvas(self):
        if getattr(self, "editor_bg_image", None) is None:
            return

        img_w, img_h = self.editor_bg_image.size
        new_w = max(1, int(img_w * self.editor_zoom))
        new_h = max(1, int(img_h * self.editor_zoom))

        if self.last_zoom != self.editor_zoom or getattr(self, "editor_bg_preview_base", None) is None:
            try:
                resample = Image.Resampling.BILINEAR
            except Exception:
                resample = Image.BILINEAR
            self.editor_bg_preview_base = self.editor_bg_image.resize((new_w, new_h), resample)
            self.last_zoom = self.editor_zoom

        preview_img = self.editor_bg_preview_base.copy()
        draw = ImageDraw.Draw(preview_img)
        self.current_bboxes = {}

        for field in self.editor_fields:
            scaled_size = max(8, int(field["size"] * self.editor_zoom))
            font = self.get_safe_font(field["font"], scaled_size)
            text = field["placeholder"] or "Текст"
            col_hex = field["color"].lstrip("#")
            rgb = tuple(int(col_hex[i:i+2], 16) for i in (0, 2, 4)) if len(col_hex) == 6 else (0, 0, 0)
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

        if not getattr(self, "bg_item", None):
            self.bg_item = self.editor_canvas.create_image(self.canvas_offset_x, self.canvas_offset_y, anchor="nw", image=self.tk_preview)
        else:
            self.editor_canvas.itemconfig(self.bg_item, image=self.tk_preview)
            self.editor_canvas.coords(self.bg_item, self.canvas_offset_x, self.canvas_offset_y)

        if not getattr(self, "sel_rect_item", None):
            self.sel_rect_item = self.editor_canvas.create_rectangle(
                0, 0, 0, 0,
                outline=self.colors["selection"],
                width=2,
                dash=(4, 4),
                state="hidden",
            )
            self.sel_handle_item = self.editor_canvas.create_rectangle(
                0, 0, 0, 0,
                fill=self.colors["handle"],
                outline=self.colors["selection"],
                width=2,
                state="hidden",
            )

        if self.editor_selected_id and self.editor_selected_id in self.current_bboxes:
            bx1, by1, bx2, by2 = self.current_bboxes[self.editor_selected_id]
            cx1, cy1 = bx1 + self.canvas_offset_x, by1 + self.canvas_offset_y
            cx2, cy2 = bx2 + self.canvas_offset_x, by2 + self.canvas_offset_y

            self.editor_canvas.coords(self.sel_rect_item, cx1 - 2, cy1 - 2, cx2 + 2, cy2 + 2)
            self.editor_canvas.itemconfig(self.sel_rect_item, state="normal")

            h_size = 5
            self.editor_canvas.coords(self.sel_handle_item, cx2 - h_size, cy2 - h_size, cx2 + h_size, cy2 + h_size)
            self.editor_canvas.itemconfig(self.sel_handle_item, state="normal")
        else:
            self.editor_canvas.itemconfig(self.sel_rect_item, state="hidden")
            self.editor_canvas.itemconfig(self.sel_handle_item, state="hidden")

    def _get_original_coords(self, cx, cy):
        ox = (cx - self.canvas_offset_x) / self.editor_zoom
        oy = (cy - self.canvas_offset_y) / self.editor_zoom
        return ox, oy

    def on_canvas_motion(self, event):
        if not getattr(self, "editor_bg_preview_base", None):
            return
        cx = self.editor_canvas.canvasx(event.x)
        cy = self.editor_canvas.canvasy(event.y)

        if self.editor_selected_id and hasattr(self, "current_bboxes") and self.editor_selected_id in self.current_bboxes:
            bx1, by1, bx2, by2 = self.current_bboxes[self.editor_selected_id]
            rx2 = bx2 + self.canvas_offset_x
            ry2 = by2 + self.canvas_offset_y
            if abs(cx - rx2) <= 15 and abs(cy - ry2) <= 15:
                self.editor_canvas.config(cursor="size_nw_se")
                return

        if hasattr(self, "current_bboxes"):
            for fid, (bx1, by1, bx2, by2) in self.current_bboxes.items():
                if bx1 + self.canvas_offset_x <= cx <= bx2 + self.canvas_offset_x and by1 + self.canvas_offset_y <= cy <= by2 + self.canvas_offset_y:
                    self.editor_canvas.config(cursor="fleur")
                    return

        self.editor_canvas.config(cursor="arrow")

    def on_canvas_press(self, event):
        if not getattr(self, "editor_bg_preview_base", None):
            return
        cx = self.editor_canvas.canvasx(event.x)
        cy = self.editor_canvas.canvasy(event.y)
        self.drag_mode = "move"

        if self.editor_selected_id and hasattr(self, "current_bboxes") and self.editor_selected_id in self.current_bboxes:
            bx1, by1, bx2, by2 = self.current_bboxes[self.editor_selected_id]
            rx2, ry2 = bx2 + self.canvas_offset_x, by2 + self.canvas_offset_y
            if abs(cx - rx2) <= 15 and abs(cy - ry2) <= 15:
                self.drag_mode = "resize"
                self.drag_start_y = cy
                field = next((f for f in self.editor_fields if f["id"] == self.editor_selected_id), None)
                self.drag_start_size = field["size"] if field else 32
                return

        clicked_id = None
        if hasattr(self, "current_bboxes"):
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
        if not self.editor_selected_id or getattr(self, "editor_bg_preview_base", None) is None:
            return
        field = next((f for f in self.editor_fields if f["id"] == self.editor_selected_id), None)
        if not field:
            return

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
            nx = ox - self.drag_data["offset_x"]
            ny = oy - self.drag_data["offset_y"]

            if self.snap_to_grid_var.get():
                nx = round(nx / 10) * 10
                ny = round(ny / 10) * 10

            field["x"] = int(max(0, min(nx, self.editor_bg_image.width)))
            field["y"] = int(max(0, min(ny, self.editor_bg_image.height)))
            self.render_editor_canvas()

    def save_editor_template(self):
        if not self.editor_bg_path.get() or not self.editor_fields:
            return self.show_toast("Нет данных для сохранения", True)
        name = simpledialog.askstring("Сохранение", "Название шаблона:")
        if name and name.strip():
            self.forms_db[name.strip()] = {
                "bg_path": self.editor_bg_path.get(),
                "fields": self.editor_fields,
            }
            self.save_forms_db()
            if hasattr(self, "filler_combo"):
                self.filler_combo["values"] = list(self.forms_db.keys())
                self.filler_combo.set(name.strip())
                self.on_filler_template_selected()
            self.show_toast(f"Шаблон '{name}' сохранен.")

    # ------------------------- SMART CROP С GEN-FILL И УЛУЧШЕНИЕМ -------------------------
    def build_smart_crop_tab(self, parent_notebook):
        tab = ttk.Frame(parent_notebook, padding=12)
        tab.columnconfigure(1, weight=1)
        tab.rowconfigure(0, weight=1)
        parent_notebook.add(tab, text=STRINGS["tab_smart_crop"])

        left_card, left = self.make_card(tab, STRINGS["title_smart_crop"], STRINGS["desc_smart_crop"])
        left_card.grid(row=0, column=0, sticky="nsw", padx=(0, 12))
        
        self.build_drop_zone(left, STRINGS["drop_smart_crop"], self.on_drop_smart_crop)

        controls = ttk.Frame(left, style="Surface.TFrame")
        controls.pack(fill="x")
        controls.columnconfigure(0, weight=1)
        controls.columnconfigure(1, weight=1)

        ttk.Button(controls, text=STRINGS["btn_add_files"], style="Secondary.TButton", command=self.pick_smart_crop_files).grid(row=0, column=0, sticky="ew", padx=(0, 6), pady=(0, 8))
        ttk.Button(controls, text=STRINGS["btn_add_folder"], style="Ghost.TButton", command=self.pick_smart_crop_folder).grid(row=0, column=1, sticky="ew", pady=(0, 8))
        ttk.Button(controls, text=STRINGS["btn_clear"], style="Ghost.TButton", command=self.clear_smart_crop).grid(row=1, column=0, columnspan=2, sticky="ew")

        preset_row = ttk.Frame(left, style="Surface.TFrame")
        preset_row.pack(fill="x", pady=(16, 0))
        ttk.Label(preset_row, text=STRINGS["lbl_size"], style="Field.TLabel").pack(side="left")
        ttk.Combobox(
            preset_row,
            textvariable=self.smart_crop_preset_var,
            values=list(SMART_CROP_PRESETS.keys()),
            state="readonly",
        ).pack(side="left", fill="x", expand=True, padx=(8, 0))

        ttk.Checkbutton(left, text="Генеративная дорисовка фона (Gen Fill)", variable=self.smart_crop_gen_fill).pack(anchor="w", pady=(8, 0))
        ttk.Checkbutton(left, text="Улучшить качество (ИИ Cloudinary)", variable=self.smart_crop_enhance_quality).pack(anchor="w", pady=(2, 0))

        ttk.Button(left, text=STRINGS["btn_start"], style="Accent.TButton", command=self.run_smart_crop).pack(fill="x", pady=(16, 0))

        right_card, right = self.make_card(tab, STRINGS["title_queue"])
        right_card.grid(row=0, column=1, sticky="nsew")
        right.rowconfigure(0, weight=1)
        right.columnconfigure(0, weight=1)

        tree_wrap = ttk.Frame(right, style="Surface.TFrame")
        tree_wrap.pack(fill="both", expand=True)
        tree_wrap.columnconfigure(0, weight=1)
        tree_wrap.rowconfigure(0, weight=1)

        self.smart_crop_tree = ttk.Treeview(tree_wrap, columns=("path", "status"), show="headings")
        self.smart_crop_tree.heading("path", text=STRINGS["lbl_file"])
        self.smart_crop_tree.heading("status", text=STRINGS["lbl_status"])
        self.smart_crop_tree.column("path", width=640, anchor="w")
        self.smart_crop_tree.column("status", width=180, anchor="center")
        self.smart_crop_tree.grid(row=0, column=0, sticky="nsew")

        scrollbar = ttk.Scrollbar(tree_wrap, orient="vertical", command=self.smart_crop_tree.yview)
        scrollbar.grid(row=0, column=1, sticky="ns")
        self.smart_crop_tree.configure(yscrollcommand=scrollbar.set)

    def pick_smart_crop_files(self):
        self.add_smart_crop_paths(filedialog.askopenfilenames())

    def pick_smart_crop_folder(self):
        p = filedialog.askdirectory()
        if p:
            self.add_smart_crop_paths([p])

    def on_drop_smart_crop(self, event):
        self.add_smart_crop_paths(normalize_dropped_paths(event.data))

    def add_smart_crop_paths(self, paths):
        for p in expand_paths_for_converter(list(paths)):
            if _is_inside_smart_crop_output(Path(p)):
                continue
            if p not in self.smart_crop_files:
                self.smart_crop_files.append(p)
                self.smart_crop_tree.insert("", "end", iid=p, values=(p, STRINGS["msg_wait"]))

    def clear_smart_crop(self):
        self.smart_crop_files.clear()
        self.smart_crop_tree.delete(*self.smart_crop_tree.get_children())

    def run_smart_crop(self):
        if not self.smart_crop_files:
            return
        preset_name = self.smart_crop_preset_var.get()
        if preset_name not in SMART_CROP_PRESETS:
            return self.show_toast("Выберите корректный размер", True)
        
        self.start_task("Умная кадрировка", self._smart_crop_worker, preset_name)

    def _smart_crop_worker(self, cancel_event, preset_name):
        self._init_cloudinary()

        TARGET_DPI = 762
        w_mm, h_mm = SMART_CROP_PRESETS[preset_name]
        w_px = int(round(w_mm / 25.4 * TARGET_DPI))
        h_px = int(round(h_mm / 25.4 * TARGET_DPI))

        use_gen_fill = self.smart_crop_gen_fill.get()
        use_improve = self.smart_crop_enhance_quality.get()
        
        if use_gen_fill:
            transform_list = [{"width": w_px, "height": h_px, "crop": "pad", "background": "gen_fill"}]
        else:
            transform_list = [{"width": w_px, "height": h_px, "crop": "fill", "gravity": "auto"}]
            
        if use_improve:
            transform_list.append({"effect": "improve"})

        total = max(1, len(self.smart_crop_files))
        done = 0

        for path in list(self.smart_crop_files):
            if cancel_event.is_set():
                raise InterruptedError(STRINGS["msg_cancelled"])

            if _is_inside_smart_crop_output(Path(path)):
                self.safe_ui(self.smart_crop_tree.item, path, values=(path, "Пропущено (уже в SmartCrop)"))
                done += 1
                progress = round(done / total * 100, 2)
                self.safe_ui(self.progress_var.set, progress)
                if path in self.smart_crop_files:
                    self.smart_crop_files.remove(path)
                continue

            self.safe_ui(self.smart_crop_tree.item, path, values=(path, STRINGS["msg_process"]))
            try:
                temp_jpegs = convert_any_to_jpeg(path, str(CACHE_DIR / "smart_crop_tmp"))
                src = Path(path)
                out_dir = src.parent / f"SmartCrop_{preset_name.split()[0]}"
                quantity_dir = out_dir / _smart_crop_quantity_folder_name(src.stem)
                quantity_dir.mkdir(parents=True, exist_ok=True)

                for j_path in temp_jpegs:
                    upload_result = cloudinary.uploader.upload(
                        j_path,
                        folder="fujifilm_studio_crops",
                        transformation=transform_list,
                        format="jpg"
                    )
                    
                    result_url = upload_result.get("url")
                    if not result_url:
                        raise Exception("Cloudinary не вернул ссылку на результат")

                    img_data = requests.get(result_url, timeout=60).content
                    
                    final_name = _next_sequential_photo_name(quantity_dir, ".jpg")
                    final_path = quantity_dir / final_name
                    
                    with Image.open(io.BytesIO(img_data)) as img:
                        img.save(final_path, "JPEG", quality=95, dpi=(TARGET_DPI, TARGET_DPI))
                    
                    if "smart_crop_tmp" in j_path:
                        try: os.remove(j_path)
                        except: pass

                self.safe_ui(self.smart_crop_tree.item, path, values=(path, STRINGS["msg_done"]))
                if path in self.smart_crop_files:
                    self.smart_crop_files.remove(path)
            except Exception as e:
                print(f"Cloudinary error for {path}: {e}")
                self.safe_ui(self.smart_crop_tree.item, path, values=(path, STRINGS["msg_error"]))

            done += 1
            progress = round(done / total * 100, 2)
            self.safe_ui(self.progress_var.set, progress)

        self.safe_ui(self.progress_var.set, 0)
        self.safe_ui(self.show_toast, "Умная кадрировка завершена.")

    # ------------------------- ФОТО НА ДОКУМЕНТЫ -------------------------
    def build_doc_photo_tab(self, parent_notebook):
        tab = ttk.Frame(parent_notebook, padding=12)
        tab.columnconfigure(0, weight=1)
        tab.columnconfigure(1, weight=2)
        tab.rowconfigure(0, weight=1)
        parent_notebook.add(tab, text=STRINGS["tab_doc_photo"])

        left_card, left = self.make_card(tab, STRINGS["title_doc_photo"], STRINGS["desc_doc_photo"])
        left_card.grid(row=0, column=0, sticky="nsew", padx=(0, 12))

        self.build_drop_zone(left, STRINGS["drop_client"], self.on_drop_doc_photo, compact=True)
        ttk.Button(
            left,
            text=STRINGS["btn_choose_file"],
            style="Secondary.TButton",
            command=self.pick_doc_photo_file,
        ).pack(fill="x", pady=(0, 12))

        row_preset = ttk.Frame(left, style="Surface.TFrame")
        row_preset.pack(fill="x", pady=(0, 8))
        ttk.Label(row_preset, text=STRINGS["lbl_preset"], style="Field.TLabel").pack(side="left")
        ttk.Combobox(
            row_preset,
            textvariable=self.doc_photo_preset_var,
            values=list(DOC_PHOTO_PRESETS.keys()),
            state="readonly",
        ).pack(side="left", fill="x", expand=True, padx=(8, 0))

        row_opts = ttk.Frame(left, style="Surface.TFrame")
        row_opts.pack(fill="x", pady=(0, 10))
        ttk.Checkbutton(
            row_opts,
            text="Осветлить / белый фон",
            variable=self.doc_photo_force_white_bg,
        ).pack(side="left")

        ttk.Checkbutton(
            row_opts,
            text="Улучшить качество (ИИ Cloudinary)",
            variable=self.doc_photo_enhance_quality,
        ).pack(side="left", padx=(15, 0))

        btns = ttk.Frame(left, style="Surface.TFrame")
        btns.pack(fill="x", pady=(0, 8))
        ttk.Button(
            btns,
            text=STRINGS["btn_run_doc_crop"],
            style="Accent.TButton",
            command=self.run_doc_photo_crop,
        ).pack(side="left", fill="x", expand=True, padx=(0, 4))
        ttk.Button(
            btns,
            text=STRINGS["btn_run_doc_layout"],
            style="Ghost.TButton",
            command=self.run_doc_photo_layout,
        ).pack(side="left", fill="x", expand=True, padx=(4, 0))

        save_row = ttk.Frame(left, style="Surface.TFrame")
        save_row.pack(fill="x", pady=(0, 6))
        ttk.Button(save_row, text=STRINGS["btn_save_doc_crop"], style="Ghost.TButton", command=self.save_doc_photo_crop_as).pack(side="left", fill="x", expand=True, padx=(0, 4))
        ttk.Button(save_row, text=STRINGS["btn_save_doc_layout"], style="Ghost.TButton", command=self.save_doc_photo_sheet_as).pack(side="left", fill="x", expand=True, padx=(4, 0))

        info = tk.Label(
            left,
            text="InsightFace используется автоматически, если установлен. Иначе сработает fallback через OpenCV.",
            bg=self.colors["surface"],
            fg=self.colors["muted"],
            justify="left",
            wraplength=320,
            font=("Segoe UI", 8),
        )
        info.pack(anchor="w", pady=(10, 0))

        right = ttk.Frame(tab)
        right.grid(row=0, column=1, sticky="nsew")
        right.columnconfigure(0, weight=1)
        right.rowconfigure(0, weight=1)
        self.doc_photo_ba = BeforeAfterWidget(right)
        self.doc_photo_ba.grid(row=0, column=0, sticky="nsew")

    def pick_doc_photo_file(self):
        path = self.choose_single_file(
            self.doc_photo_source_path,
            filetypes=[("Images", "*.jpg *.jpeg *.png *.webp *.bmp")],
        )
        if path:
            try:
                self.doc_photo_source_pil = Image.open(path).convert("RGB")
                self.doc_photo_cropped_pil = None
                self.doc_photo_sheet_pil = None
                self.doc_photo_ba.set_pil_images(self.doc_photo_source_pil, None)
                self.show_toast("Фото загружено.")
            except Exception as e:
                self.show_toast(f"Ошибка загрузки: {e}", True)

    def on_drop_doc_photo(self, event):
        paths = normalize_dropped_paths(event.data)
        if not paths:
            return
        self.doc_photo_source_path.set(paths[0])
        try:
            self.doc_photo_source_pil = Image.open(paths[0]).convert("RGB")
            self.doc_photo_cropped_pil = None
            self.doc_photo_sheet_pil = None
            self.doc_photo_ba.set_pil_images(self.doc_photo_source_pil, None)
        except Exception as e:
            self.show_toast(f"Ошибка загрузки: {e}", True)

    def run_doc_photo_crop(self):
        if not self.require_path(self.doc_photo_source_path, "Выберите фото для документа."):
            return
        self.start_task(
            "Авто-кроп документа",
            self._doc_photo_crop_worker,
            self.doc_photo_source_path.get(),
            self.doc_photo_preset_var.get(),
            self.doc_photo_force_white_bg.get(),
            self.doc_photo_enhance_quality.get(),
        )

    def _doc_photo_crop_worker(self, cancel_event, src_path, preset_name, force_white_bg, enhance_quality):
        img = Image.open(src_path).convert("RGB")
        cropped = crop_doc_photo(img, preset_name, force_white_bg=force_white_bg)

        if enhance_quality:
            self.safe_ui(self.set_status, "ИИ-улучшение качества через Cloudinary...")
            try:
                self._init_cloudinary()
                with tempfile.NamedTemporaryFile(suffix=".jpg", delete=False) as tmp:
                    cropped.save(tmp.name, "JPEG", quality=100)
                    tmp_path = tmp.name

                upload_result = cloudinary.uploader.upload(
                    tmp_path,
                    transformation=[{"effect": "improve"}],
                    format="jpg"
                )
                
                result_url = upload_result.get("url")
                if result_url:
                    img_data = requests.get(result_url, timeout=60).content
                    cropped = Image.open(io.BytesIO(img_data)).convert("RGB")
                    dpi = DOC_PHOTO_PRESETS[preset_name]["dpi"]
                    cropped.info["dpi"] = (dpi, dpi)
                
                os.remove(tmp_path)
            except Exception as e:
                print(f"Ошибка ИИ-улучшения: {e}")

        cropped_path = save_doc_photo(cropped, src_path, preset_name, suffix="cropped")

        self.safe_ui(setattr, self, "doc_photo_source_pil", img)
        self.safe_ui(setattr, self, "doc_photo_cropped_pil", cropped)
        self.safe_ui(self.doc_photo_cropped_path.set, cropped_path)
        self.safe_ui(self.doc_photo_ba.set_pil_images, img, cropped)
        msg = "Авто-кроп готов (+ИИ улучшение)" if enhance_quality else f"Авто-кроп готов: {preset_name}"
        self.safe_ui(self.show_toast, msg)

    def run_doc_photo_layout(self):
        if self.doc_photo_cropped_pil is None:
            if not self.require_path(self.doc_photo_source_path, "Сначала загрузите фото."):
                return
            self.run_doc_photo_crop()
            self.show_toast("Сначала будет выполнен авто-кроп.", False)
            return

        self.start_task(
            "Раскладка 10x15",
            self._doc_photo_layout_worker,
            self.doc_photo_source_path.get(),
            self.doc_photo_preset_var.get(),
        )

    def _doc_photo_layout_worker(self, cancel_event, src_path, preset_name):
        if self.doc_photo_cropped_pil is None:
            raise ValueError("Нет подготовленного кропа")

        sheet = layout_doc_photos_on_10x15(self.doc_photo_cropped_pil, preset_name)
        sheet_path = save_layout_10x15(sheet, src_path, preset_name)

        self.safe_ui(setattr, self, "doc_photo_sheet_pil", sheet)
        self.safe_ui(self.doc_photo_sheet_path.set, sheet_path)
        self.safe_ui(self.doc_photo_ba.set_pil_images, self.doc_photo_cropped_pil, sheet)
        self.safe_ui(self.show_toast, "Лист 10x15 подготовлен.")

    def save_doc_photo_crop_as(self):
        if self.doc_photo_cropped_pil is None:
            return self.show_toast("Нет кропа для сохранения.", True)
        out = filedialog.asksaveasfilename(defaultextension=".jpg", initialfile="doc_photo_crop.jpg")
        if out:
            dpi = DOC_PHOTO_PRESETS[self.doc_photo_preset_var.get()]["dpi"]
            self.doc_photo_cropped_pil.save(out, "JPEG", quality=95, dpi=(dpi, dpi))
            self.show_toast("Кроп сохранён.")

    def save_doc_photo_sheet_as(self):
        if self.doc_photo_sheet_pil is None:
            return self.show_toast("Нет листа 10x15 для сохранения.", True)
        out = filedialog.asksaveasfilename(defaultextension=".jpg", initialfile="doc_photo_10x15.jpg")
        if out:
            dpi = DOC_PHOTO_PRESETS[self.doc_photo_preset_var.get()]["dpi"]
            self.doc_photo_sheet_pil.save(out, "JPEG", quality=95, dpi=(dpi, dpi))
            self.show_toast("Лист 10x15 сохранён.")

    # ------------------------- ИИ-РЕТУШЬ -------------------------
    def build_retouch_tab(self, parent_notebook):
        tab = ttk.Frame(parent_notebook, padding=12)
        tab.columnconfigure(0, weight=1)
        tab.columnconfigure(1, weight=2)
        tab.rowconfigure(0, weight=1)
        parent_notebook.add(tab, text=STRINGS["tab_retouch"])

        left_card, left = self.make_card(tab, STRINGS["title_retouch"])
        left_card.grid(row=0, column=0, sticky="nsew", padx=(0, 12))

        self.build_drop_zone(left, STRINGS["drop_general"], self.on_drop_retouch, compact=True)
        ttk.Button(left, text=STRINGS["btn_choose_file"], style="Secondary.TButton", command=self.pick_retouch_file).pack(fill="x", pady=(0, 12))

        preset_row = ttk.Frame(left, style="Surface.TFrame")
        preset_row.pack(fill="x", pady=(0, 6))
        ttk.Label(preset_row, text=STRINGS["lbl_preset"], style="Field.TLabel").pack(side="left")
        self.combo_retouch_preset = ttk.Combobox(
            preset_row,
            textvariable=self.current_preset_var,
            values=list(self.presets.keys()),
            state="readonly",
        )
        self.combo_retouch_preset.pack(side="left", fill="x", expand=True, padx=(8, 0))
        self.combo_retouch_preset.bind("<<ComboboxSelected>>", self.sync_preset_ui)

        ttk.Label(left, text=STRINGS["lbl_prompt"], style="Field.TLabel").pack(anchor="w")
        self.retouch_prompt_text = tk.Text(left, height=4, font=("Segoe UI", 9))
        self.retouch_prompt_text.pack(fill="x", pady=(0, 6))
        self.retouch_prompt_text.insert("1.0", self.presets.get(self.current_preset_var.get(), "Professional high-end skin retouching..."))

        actions = ttk.Frame(left, style="Surface.TFrame")
        actions.pack(fill="x")
        ttk.Button(actions, text=STRINGS["btn_save_preset"], style="Ghost.TButton", command=lambda: self.save_preset_dialog(self.retouch_prompt_text)).pack(side="left", fill="x", expand=True, padx=(0, 4))
        ttk.Button(actions, text=STRINGS["btn_run_retouch"], style="Accent.TButton", command=self.run_retouch).pack(side="left", fill="x", expand=True, padx=(4, 0))

        bg_actions = ttk.Frame(left, style="Surface.TFrame")
        bg_actions.pack(fill="x", pady=(8, 0))
        ttk.Button(bg_actions, text=STRINGS["btn_run_bg_rm"], style="Secondary.TButton", command=self.run_bg_removal).pack(fill="x")

        right = ttk.Frame(tab)
        right.grid(row=0, column=1, sticky="nsew")
        self.retouch_ba = BeforeAfterWidget(right)
        self.retouch_ba.pack(fill="both", expand=True)

    def pick_retouch_file(self):
        path = self.choose_single_file(self.retouch_file_path, filetypes=[("Images", "*.jpg *.png *.webp *.jpeg")])
        if path:
            self.retouch_ba.set_images(path, None)

    def on_drop_retouch(self, event):
        paths = normalize_dropped_paths(event.data)
        if paths:
            self.retouch_file_path.set(paths[0])
            self.retouch_ba.set_images(paths[0], None)

    def run_retouch(self):
        if not self.require_path(self.retouch_file_path, "Выберите фото."):
            return
        prompt = self.retouch_prompt_text.get("1.0", "end").strip()
        self.start_task("Ретушь фото", self._retouch_worker, self.retouch_file_path.get(), prompt)

    def _retouch_worker(self, cancel_event, path, prompt):
        out = retouch_image_fal(path, prompt, self.get_fal_key())
        self.safe_ui(self.retouch_ba.set_images, path, out)
        self.safe_ui(self.show_toast, "Ретушь завершена!")

    def run_bg_removal(self):
        if not self.require_path(self.retouch_file_path, "Выберите фото."):
            return
        self.start_task("Удаление фона", self._bg_removal_worker, self.retouch_file_path.get())

    def _bg_removal_worker(self, cancel_event, path):
        self._init_cloudinary()
        upload_result = cloudinary.uploader.upload(path, background_removal="cloudinary_ai")
        result_url = upload_result.get("url")
        
        if not result_url:
            raise Exception("Cloudinary не вернул ссылку на результат")

        img_data = requests.get(result_url, timeout=60).content
        out_path = str(Path(path).parent / f"nobg_{Path(path).name}")
        
        with open(out_path, "wb") as f:
            f.write(img_data)
            
        self.safe_ui(self.retouch_ba.set_images, path, out_path)
        self.safe_ui(self.show_toast, "Фон успешно удалён!")

    # ------------------------- ИИ-КОСТЮМЕР -------------------------
    def build_wardrobe_tab(self, parent_notebook):
        tab = ttk.Frame(parent_notebook, padding=12)
        tab.columnconfigure(0, weight=1)
        tab.columnconfigure(1, weight=2)
        tab.rowconfigure(0, weight=1)
        parent_notebook.add(tab, text=STRINGS["tab_wardrobe"])

        left_card, left = self.make_card(tab, STRINGS["title_wardrobe_setup"])
        left_card.grid(row=0, column=0, sticky="nsew", padx=(0, 12))

        ttk.Label(left, text=STRINGS["title_wardrobe_1"], style="SectionTitle.TLabel").pack(anchor="w", pady=(0, 6))
        self.build_drop_zone(left, STRINGS["drop_client"], self.on_drop_person_wardrobe, compact=True)
        ttk.Button(left, text=STRINGS["btn_choose_file"], style="Secondary.TButton", command=self.pick_person_wardrobe).pack(fill="x", pady=(0, 16))

        ttk.Label(left, text=STRINGS["title_wardrobe_2"], style="SectionTitle.TLabel").pack(anchor="w", pady=(0, 6))
        bank_controls = ttk.Frame(left, style="Surface.TFrame")
        bank_controls.pack(fill="both", expand=True, pady=(0, 12))

        cat_frame = ttk.Frame(bank_controls, style="Surface.TFrame")
        cat_frame.pack(fill="x", pady=(0, 8))
        ttk.Label(cat_frame, text=STRINGS["lbl_category"], style="Field.TLabel").pack(side="left")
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
        ttk.Label(prompt_top, text=STRINGS["lbl_prompt"], style="Field.TLabel").pack(side="left")

        self.wardrobe_prompt_text = tk.Text(left, height=3, font=("Segoe UI", 9))
        self.wardrobe_prompt_text.pack(fill="x", pady=(0, 6))
        self.wardrobe_prompt_text.insert("1.0", "Realistically composite the uniform onto the person. Preserve body proportions and facial identity.")

        ttk.Button(left, text=STRINGS["btn_run_wardrobe"], style="Accent.TButton", command=self.run_wardrobe).pack(fill="x")

        previews = ttk.Frame(tab)
        previews.grid(row=0, column=1, sticky="nsew")
        previews.columnconfigure(0, weight=1)
        previews.columnconfigure(1, weight=1)
        previews.rowconfigure(0, weight=0)
        previews.rowconfigure(1, weight=1)

        src_frame, self.wardrobe_person_preview = self.make_preview_panel(previews, STRINGS["preview_wardrobe_person"])
        src_frame.grid(row=0, column=0, sticky="nsew", padx=(0, 6), pady=(0, 6))

        uni_frame, self.wardrobe_uniform_preview = self.make_preview_panel(previews, STRINGS["preview_wardrobe_uniform"])
        uni_frame.grid(row=0, column=1, sticky="nsew", padx=(6, 0), pady=(0, 6))

        self.wardrobe_ba = BeforeAfterWidget(previews)
        self.wardrobe_ba.grid(row=1, column=0, columnspan=2, sticky="nsew")

    def pick_person_wardrobe(self):
        path = self.choose_single_file(
            self.wardrobe_person_path,
            preview_label=self.wardrobe_person_preview,
            filetypes=[("Images", "*.jpg *.png *.webp *.jpeg")],
        )
        if path:
            self.show_toast("Фото клиента загружено.")

    def on_drop_person_wardrobe(self, event):
        paths = normalize_dropped_paths(event.data)
        if paths:
            self.wardrobe_person_path.set(paths[0])
            self.show_preview(paths[0], self.wardrobe_person_preview)

    def scan_wardrobe_bank(self, bank_dir_path: str):
        self.wardrobe_categories.clear()
        base_path = Path(bank_dir_path)
        if not base_path.is_dir():
            return

        for cat_dir in base_path.iterdir():
            if cat_dir.is_dir():
                clothes = [p for p in cat_dir.iterdir() if p.is_file() and p.suffix.lower() in SUPPORTED_IMAGE_SUFFIXES]
                if clothes:
                    self.wardrobe_categories[cat_dir.name] = sorted(clothes, key=lambda x: x.name)

        categories = list(self.wardrobe_categories.keys())
        self.combo_wardrobe_cat["values"] = categories
        if categories:
            self.wardrobe_current_category.set(categories[0])
            self.on_wardrobe_category_select()
            self.show_toast(f"Банк форм загружен. Категорий: {len(categories)}")

    def on_wardrobe_category_select(self, event=None):
        cat = self.wardrobe_current_category.get()
        items = self.wardrobe_categories.get(cat, [])

        for widget in self.gallery_inner.winfo_children():
            widget.destroy()
        self.wardrobe_thumbnails.clear()

        if not items:
            return

        col, row = 0, 0
        for path in items:
            try:
                img = Image.open(path)
                img.thumbnail((80, 80))
                ph = ImageTk.PhotoImage(img)
                self.wardrobe_thumbnails.append(ph)

                btn = tk.Button(
                    self.gallery_inner,
                    image=ph,
                    bg=self.colors["surface"],
                    relief="flat",
                    cursor="hand2",
                    command=lambda p=path: self._select_uniform_from_gallery(p),
                )
                btn.grid(row=row, column=col, padx=6, pady=(6, 0))

                lbl = tk.Label(
                    self.gallery_inner,
                    text=path.stem[:12],
                    bg=self.colors["surface_alt"],
                    fg=self.colors["text"],
                    font=("Segoe UI", 8),
                )
                lbl.grid(row=row + 1, column=col, padx=6, pady=(0, 6))

                col += 1
                if col > 2:
                    col = 0
                    row += 2
            except Exception:
                pass

        if items:
            self._select_uniform_from_gallery(items[0])

    def _select_uniform_from_gallery(self, path):
        self.wardrobe_selected_uniform_path.set(str(path))
        self.show_preview(str(path), self.wardrobe_uniform_preview)

    def run_wardrobe(self):
        if not self.require_path(self.wardrobe_person_path, "Загрузите фото человека."):
            return
        if not self.require_path(self.wardrobe_selected_uniform_path, "Выберите форму."):
            return
        prompt = self.wardrobe_prompt_text.get("1.0", "end").strip()
        self.start_task(
            "Слияние формы",
            self._wardrobe_worker,
            self.wardrobe_person_path.get(),
            self.wardrobe_selected_uniform_path.get(),
            prompt,
        )

    def _wardrobe_worker(self, cancel_event, person_path, uniform_path, prompt):
        out = composite_uniform_fal(person_path, uniform_path, prompt, self.get_fal_key())
        self.safe_ui(self.wardrobe_ba.set_images, person_path, out)
        self.safe_ui(self.show_toast, "Монтаж формы завершен!")

    # ------------------------- UPSCALE И CLOUDINARY IMPROVE -------------------------
    def build_upscale_tab(self, parent_notebook):
        tab = ttk.Frame(parent_notebook, padding=12)
        tab.columnconfigure(0, weight=1)
        tab.columnconfigure(1, weight=2)
        tab.rowconfigure(0, weight=1)
        parent_notebook.add(tab, text=STRINGS["tab_upscale"])

        left_card, left = self.make_card(tab, STRINGS["title_upscale"])
        left_card.grid(row=0, column=0, sticky="nsew", padx=(0, 12))

        self.build_drop_zone(left, STRINGS["drop_general"], self.on_drop_upscale, compact=True)
        ttk.Button(left, text=STRINGS["btn_choose_file"], style="Secondary.TButton", command=self.pick_upscale_file).pack(fill="x", pady=(0, 12))

        ttk.Label(left, text=STRINGS["lbl_model"], style="Field.TLabel").pack(anchor="w")
        ttk.Combobox(left, textvariable=self.upscale_model_var, values=["ESRGAN", "Clarity", "Cloudinary AI Improve"], state="readonly").pack(fill="x", pady=(6, 10))

        ttk.Label(left, text=STRINGS["lbl_scale"], style="Field.TLabel").pack(anchor="w")
        ttk.Combobox(left, textvariable=self.up_scale_var, values=["2", "3", "4"], state="readonly", width=8).pack(fill="x", pady=(6, 10))

        ttk.Button(left, text=STRINGS["btn_run_upscale"], style="Accent.TButton", command=self.run_up).pack(fill="x")

        right = ttk.Frame(tab)
        right.grid(row=0, column=1, sticky="nsew")
        self.upscale_ba = BeforeAfterWidget(right)
        self.upscale_ba.pack(fill="both", expand=True)

    def pick_upscale_file(self):
        path = self.choose_single_file(self.upscale_file_path)
        if path:
            self.upscale_ba.set_images(path, None)

    def on_drop_upscale(self, event):
        paths = normalize_dropped_paths(event.data)
        if paths:
            self.upscale_file_path.set(paths[0])
            self.upscale_ba.set_images(paths[0], None)

    def run_up(self):
        if not self.require_path(self.upscale_file_path, "Выберите изображение."):
            return
        self.start_task("Апскейл / Улучшение", self._up_worker, self.upscale_file_path.get())

    def _up_worker(self, cancel_event, path):
        src = Path(path)
        out_dir = src.parent / "upscaled"
        out_dir.mkdir(exist_ok=True)
        scale = float(self.up_scale_var.get())
        model = self.upscale_model_var.get()

        if model == "Cloudinary AI Improve":
            self._init_cloudinary()
            img = Image.open(path)
            w, h = img.size
            new_w = int(w * scale)
            res = cloudinary.uploader.upload(
                str(path),
                transformation=[
                    {"width": new_w, "crop": "scale"},
                    {"effect": "improve"}
                ],
                format="jpg"
            )
            image_url = res.get("url")
            if not image_url: raise Exception("Не удалось получить результат из Cloudinary")
            
            img_res = requests.get(image_url, timeout=120)
            out_path = out_dir / f"{src.stem}_improved_x{int(scale)}.jpg"
            with open(out_path, "wb") as f:
                f.write(img_res.content)
        else:
            image_uri = f"data:image/jpeg;base64,{encode_image_b64(path)}"
            if model == "Clarity":
                endpoint = FAL_CLARITY_MODEL_ID
                payload = {"image_url": image_uri, "prompt": "masterpiece", "upscale_factor": scale}
            else:
                endpoint = FAL_ESRGAN_MODEL_ID
                payload = {"image_url": image_uri, "scale": scale, "output_format": "png"}

            res = fal_submit_and_wait(endpoint, payload, self.get_fal_key(), cancel_event=cancel_event)
            image_url = res.get("image", {}).get("url") or res.get("images", [{}])[0].get("url") or res.get("url")
            if not image_url:
                raise Exception("Не удалось получить результат апскейла")

            img_res = requests.get(image_url, timeout=120)
            out_path = out_dir / f"{src.stem}_{model.lower()}_x{int(scale)}.png"
            with open(out_path, "wb") as f:
                f.write(img_res.content)

        self.safe_ui(self.upscale_ba.set_images, path, str(out_path))
        self.safe_ui(self.show_toast, "Обработка завершена!")

    # ------------------------- CONVERTER -------------------------
    def build_converter_tab(self, parent_notebook):
        tab = ttk.Frame(parent_notebook, padding=12)
        tab.columnconfigure(1, weight=1)
        tab.rowconfigure(0, weight=1)
        parent_notebook.add(tab, text=STRINGS["tab_converter"])

        left_card, left = self.make_card(tab, STRINGS["title_converter"])
        left_card.grid(row=0, column=0, sticky="nsw", padx=(0, 12))
        self.build_drop_zone(left, STRINGS["drop_converter"], self.on_drop_converter)

        controls = ttk.Frame(left, style="Surface.TFrame")
        controls.pack(fill="x")
        controls.columnconfigure(0, weight=1)
        controls.columnconfigure(1, weight=1)

        ttk.Button(controls, text=STRINGS["btn_add_files"], style="Secondary.TButton", command=self.pick_converter_files).grid(row=0, column=0, sticky="ew", padx=(0, 6), pady=(0, 8))
        ttk.Button(controls, text=STRINGS["btn_add_folder"], style="Ghost.TButton", command=self.pick_converter_folder).grid(row=0, column=1, sticky="ew", pady=(0, 8))
        ttk.Button(controls, text=STRINGS["btn_clear"], style="Ghost.TButton", command=self.clear_converter).grid(row=1, column=0, columnspan=2, sticky="ew")

        ttk.Button(left, text=STRINGS["btn_start"], style="Accent.TButton", command=self.run_conv).pack(fill="x", pady=(16, 0))

        right_card, right = self.make_card(tab, STRINGS["title_queue"])
        right_card.grid(row=0, column=1, sticky="nsew")
        right.rowconfigure(0, weight=1)
        right.columnconfigure(0, weight=1)

        tree_wrap = ttk.Frame(right, style="Surface.TFrame")
        tree_wrap.pack(fill="both", expand=True)
        tree_wrap.columnconfigure(0, weight=1)
        tree_wrap.rowconfigure(0, weight=1)

        self.conv_tree = ttk.Treeview(tree_wrap, columns=("path", "status"), show="headings")
        self.conv_tree.heading("path", text=STRINGS["lbl_file"])
        self.conv_tree.heading("status", text=STRINGS["lbl_status"])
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
        if p:
            self.add_converter_paths([p])

    def on_drop_converter(self, event):
        self.add_converter_paths(normalize_dropped_paths(event.data))

    def add_converter_paths(self, paths):
        for p in expand_paths_for_converter(list(paths)):
            if p not in self.converter_files:
                self.converter_files.append(p)
                self.conv_tree.insert("", "end", iid=p, values=(p, STRINGS["msg_wait"]))

    def clear_converter(self):
        self.converter_files.clear()
        self.conv_tree.delete(*self.conv_tree.get_children())

    def run_conv(self):
        if not self.converter_files:
            return
        self.start_task("Конвертация", self._conv_worker)

    def _conv_worker(self, cancel_event):
        total = max(1, len(self.converter_files))
        done = 0

        for path in list(self.converter_files):
            if cancel_event.is_set():
                raise InterruptedError(STRINGS["msg_cancelled"])

            self.safe_ui(self.conv_tree.item, path, values=(path, STRINGS["msg_process"]))
            try:
                convert_any_to_jpeg(path)
                self.safe_ui(self.conv_tree.item, path, values=(path, STRINGS["msg_done"]))
                if path in self.converter_files:
                    self.converter_files.remove(path)
            except Exception:
                self.safe_ui(self.conv_tree.item, path, values=(path, STRINGS["msg_error"]))

            done += 1
            progress = round(done / total * 100, 2)
            self.safe_ui(self.progress_var.set, progress)

        self.safe_ui(self.progress_var.set, 0)
        self.safe_ui(self.show_toast, "Конвертация завершена.")

    # ------------------------- FONT DETECTION -------------------------
    def build_font_tab(self, parent_notebook):
        tab = ttk.Frame(parent_notebook, padding=12)
        tab.columnconfigure(0, weight=0)
        tab.columnconfigure(1, weight=1)
        tab.rowconfigure(0, weight=1)
        parent_notebook.add(tab, text=STRINGS["tab_fonts"])

        left_card, left = self.make_card(tab, STRINGS["title_font"], STRINGS["desc_font"])
        left_card.grid(row=0, column=0, sticky="nsw", padx=(0, 12))

        self.build_drop_zone(left, STRINGS["drop_general"], self.on_drop_font, compact=True)
        ttk.Button(left, text=STRINGS["btn_choose_file"], style="Secondary.TButton", command=self.pick_font_file).pack(fill="x", pady=(0, 12))
        ttk.Button(left, text=STRINGS["btn_run_font"], style="Accent.TButton", command=self.run_font_detection).pack(fill="x", pady=(0, 8))

        preview_frame, self.font_source_preview = self.make_preview_panel(left, "Исходник")
        preview_frame.pack(fill="both", expand=True, pady=(12, 0))

        right_card, right = self.make_card(tab, STRINGS["title_font_result"])
        right_card.grid(row=0, column=1, sticky="nsew")
        right.rowconfigure(0, weight=1)
        right.columnconfigure(0, weight=1)

        text_wrap = tk.Frame(right, bg=self.colors["surface"], highlightthickness=1, highlightbackground=self.colors["border"])
        text_wrap.pack(fill="both", expand=True)
        self.font_text_result = tk.Text(
            text_wrap,
            wrap="word",
            bd=0,
            relief="flat",
            bg=self.colors["surface"],
            fg=self.colors["text"],
            font=("Segoe UI", 10),
            padx=14,
            pady=14,
        )
        self.font_text_result.pack(fill="both", expand=True)

    def pick_font_file(self):
        self.choose_single_file(self.font_file_path, preview_label=self.font_source_preview)

    def on_drop_font(self, event):
        paths = normalize_dropped_paths(event.data)
        if paths:
            self.font_file_path.set(paths[0])
            self.show_preview(paths[0], self.font_source_preview)

    def run_font_detection(self):
        if not self.require_path(self.font_file_path, "Выберите изображение."):
            return
        self.font_text_result.delete("1.0", "end")
        self.start_task("Поиск шрифта", self._font_worker, self.font_file_path.get())

    def _font_worker(self, cancel_event, path):
        res = detect_font_candidates(
            path,
            api_key=self.get_api_key(),
            base_url=self.base_url.get().strip(),
            model=FONT_MODEL,
        )
        self.safe_ui(lambda: (self.font_text_result.delete("1.0", "end"), self.font_text_result.insert("1.0", res)))

    # ------------------------- OCR -------------------------
    def build_ocr_tab(self, parent_notebook):
        tab = ttk.Frame(parent_notebook, padding=12)
        tab.columnconfigure(0, weight=0)
        tab.columnconfigure(1, weight=1)
        tab.rowconfigure(0, weight=1)
        parent_notebook.add(tab, text=STRINGS["tab_ocr"])

        left_card, left = self.make_card(tab, STRINGS["title_ocr"], STRINGS["desc_ocr"])
        left_card.grid(row=0, column=0, sticky="nsw", padx=(0, 12))
        self.build_drop_zone(left, STRINGS["drop_file"], self.on_drop_ocr, compact=True)
        ttk.Button(left, text=STRINGS["btn_choose_file"], style="Secondary.TButton", command=lambda: self.choose_single_file(self.ocr_file_path)).pack(fill="x", pady=(0, 12))
        ttk.Button(left, text=STRINGS["btn_start"], style="Accent.TButton", command=self.run_ocr).pack(fill="x", pady=(0, 8))

        right_card, right = self.make_card(tab, "Результат")
        right_card.grid(row=0, column=1, sticky="nsew")
        right.rowconfigure(0, weight=1)
        right.columnconfigure(0, weight=1)

        text_wrap = tk.Frame(right, bg=self.colors["surface"])
        text_wrap.pack(fill="both", expand=True)
        self.ocr_text = tk.Text(text_wrap, wrap="word", font=("Segoe UI", 10))
        self.ocr_text.pack(fill="both", expand=True)

    def on_drop_ocr(self, event):
        paths = normalize_dropped_paths(event.data)
        if paths:
            self.ocr_file_path.set(paths[0])

    def run_ocr(self):
        if not self.require_path(self.ocr_file_path, "Выберите файл."):
            return
        self.start_task("OCR", self._ocr_worker, self.ocr_file_path.get())

    def _ocr_worker(self, cancel_event, path):
        text, docx_path = ocr_file(
            path,
            api_key=self.get_api_key(),
            base_url=self.base_url.get().strip(),
            model=OCR_MODEL,
            save_docx=True,
        )
        self.safe_ui(lambda: (self.ocr_text.delete("1.0", "end"), self.ocr_text.insert("1.0", text or "")))
        if docx_path:
            self.safe_ui(self.show_toast, f"OCR завершен. DOCX: {Path(docx_path).name}")

    # ------------------------- BATCH: РЕТУШЬ / АПСКЕЙЛ -------------------------
    def build_batch_tab(self, parent_notebook):
        tab = ttk.Frame(parent_notebook, padding=12)
        tab.columnconfigure(0, weight=1)
        tab.columnconfigure(1, weight=1)
        tab.rowconfigure(0, weight=1)
        parent_notebook.add(tab, text=STRINGS["tab_batch"])

        # Left: batch retouch
        left_card, left = self.make_card(tab, STRINGS["title_batch_retouch"], STRINGS["desc_batch"])
        left_card.grid(row=0, column=0, sticky="nsew", padx=(0, 6))

        self.build_drop_zone(left, STRINGS["drop_folder"], self.on_drop_batch_retouch, compact=True)

        row1 = ttk.Frame(left, style="Surface.TFrame")
        row1.pack(fill="x", pady=(0, 8))
        ttk.Button(row1, text=STRINGS["btn_add_files"], style="Secondary.TButton", command=self.pick_batch_retouch_files).pack(side="left", fill="x", expand=True, padx=(0, 4))
        ttk.Button(row1, text=STRINGS["btn_add_folder"], style="Ghost.TButton", command=self.pick_batch_retouch_folder).pack(side="left", fill="x", expand=True, padx=(4, 0))

        ttk.Label(left, text=STRINGS["lbl_prompt"], style="Field.TLabel").pack(anchor="w")
        self.batch_retouch_prompt = tk.Text(left, height=4, font=("Segoe UI", 9))
        self.batch_retouch_prompt.pack(fill="x", pady=(0, 8))
        self.batch_retouch_prompt.insert("1.0", self.presets.get("Ретушь (Базовая)", "Professional high-end skin retouching..."))

        self.batch_retouch_list = tk.Listbox(left, height=12)
        self.batch_retouch_list.pack(fill="both", expand=True, pady=(0, 8))

        row2 = ttk.Frame(left, style="Surface.TFrame")
        row2.pack(fill="x")
        ttk.Button(row2, text=STRINGS["btn_clear_list"], style="Ghost.TButton", command=self.clear_batch_retouch).pack(side="left", fill="x", expand=True, padx=(0, 4))
        ttk.Button(row2, text=STRINGS["btn_run_batch_retouch"], style="Accent.TButton", command=self.run_batch_retouch).pack(side="left", fill="x", expand=True, padx=(4, 0))

        # Right: batch upscale
        right_card, right = self.make_card(tab, STRINGS["title_batch_upscale"], "Очередь улетает по одному файлу.")
        right_card.grid(row=0, column=1, sticky="nsew", padx=(6, 0))

        self.build_drop_zone(right, STRINGS["drop_folder"], self.on_drop_batch_upscale, compact=True)

        row3 = ttk.Frame(right, style="Surface.TFrame")
        row3.pack(fill="x", pady=(0, 8))
        ttk.Button(row3, text=STRINGS["btn_add_files"], style="Secondary.TButton", command=self.pick_batch_upscale_files).pack(side="left", fill="x", expand=True, padx=(0, 4))
        ttk.Button(row3, text=STRINGS["btn_add_folder"], style="Ghost.TButton", command=self.pick_batch_upscale_folder).pack(side="left", fill="x", expand=True, padx=(4, 0))

        form = ttk.Frame(right, style="Surface.TFrame")
        form.pack(fill="x", pady=(0, 8))
        ttk.Label(form, text=STRINGS["lbl_model"], style="Field.TLabel").grid(row=0, column=0, sticky="w")
        ttk.Combobox(form, textvariable=self.upscale_model_var, values=["ESRGAN", "Clarity"], state="readonly").grid(row=0, column=1, sticky="ew", padx=(8, 0))
        ttk.Label(form, text=STRINGS["lbl_scale"], style="Field.TLabel").grid(row=1, column=0, sticky="w", pady=(8, 0))
        ttk.Combobox(form, textvariable=self.up_scale_var, values=["2", "3", "4"], state="readonly").grid(row=1, column=1, sticky="ew", padx=(8, 0), pady=(8, 0))
        form.columnconfigure(1, weight=1)

        self.batch_upscale_list = tk.Listbox(right, height=12)
        self.batch_upscale_list.pack(fill="both", expand=True, pady=(0, 8))

        row4 = ttk.Frame(right, style="Surface.TFrame")
        row4.pack(fill="x")
        ttk.Button(row4, text=STRINGS["btn_clear_list"], style="Ghost.TButton", command=self.clear_batch_upscale).pack(side="left", fill="x", expand=True, padx=(0, 4))
        ttk.Button(row4, text=STRINGS["btn_run_batch_upscale"], style="Accent.TButton", command=self.run_batch_upscale).pack(side="left", fill="x", expand=True, padx=(4, 0))

    def refresh_batch_lists(self):
        if hasattr(self, "batch_retouch_list"):
            self.batch_retouch_list.delete(0, "end")
            for p in self.batch_retouch_files:
                self.batch_retouch_list.insert("end", p)
        if hasattr(self, "batch_upscale_list"):
            self.batch_upscale_list.delete(0, "end")
            for p in self.batch_upscale_files:
                self.batch_upscale_list.insert("end", p)

    def pick_batch_retouch_files(self):
        files = filedialog.askopenfilenames(filetypes=[("Images", "*.jpg *.jpeg *.png *.webp *.bmp")])
        self.batch_retouch_files.extend([p for p in files if p not in self.batch_retouch_files])
        self.refresh_batch_lists()

    def pick_batch_retouch_folder(self):
        folder = filedialog.askdirectory()
        if folder:
            for p in expand_paths_for_images([folder]):
                if p not in self.batch_retouch_files:
                    self.batch_retouch_files.append(p)
            self.refresh_batch_lists()

    def on_drop_batch_retouch(self, event):
        paths = normalize_dropped_paths(event.data)
        for p in expand_paths_for_images(paths):
            if p not in self.batch_retouch_files:
                self.batch_retouch_files.append(p)
        self.refresh_batch_lists()

    def clear_batch_retouch(self):
        self.batch_retouch_files.clear()
        self.refresh_batch_lists()

    def run_batch_retouch(self):
        if not self.batch_retouch_files:
            return self.show_toast("Список batch-ретуши пуст.", True)
        prompt = self.batch_retouch_prompt.get("1.0", "end").strip()
        self.start_task("Batch ретушь", self._batch_retouch_worker, list(self.batch_retouch_files), prompt)

    def _batch_retouch_worker(self, cancel_event, files, prompt):
        total = len(files)

        def cb(i, total_count, path, out_path):
            progress = round(i / max(1, total_count) * 100, 2)
            self.safe_ui(self.progress_var.set, progress)
            self.safe_ui(self.set_status, f"Ретушь {i}/{total_count}: {Path(path).name}")

        batch_retouch_files(
            files=files,
            prompt=prompt,
            fal_key=self.get_fal_key(),
            per_file_callback=cb,
            cancel_event=cancel_event,
        )
        self.safe_ui(self.progress_var.set, 0)
        self.safe_ui(self.show_toast, f"Batch-ретушь завершена. Файлов: {total}")

    def pick_batch_upscale_files(self):
        files = filedialog.askopenfilenames(filetypes=[("Images", "*.jpg *.jpeg *.png *.webp *.bmp")])
        self.batch_upscale_files.extend([p for p in files if p not in self.batch_upscale_files])
        self.refresh_batch_lists()

    def pick_batch_upscale_folder(self):
        folder = filedialog.askdirectory()
        if folder:
            for p in expand_paths_for_images([folder]):
                if p not in self.batch_upscale_files:
                    self.batch_upscale_files.append(p)
            self.refresh_batch_lists()

    def on_drop_batch_upscale(self, event):
        paths = normalize_dropped_paths(event.data)
        for p in expand_paths_for_images(paths):
            if p not in self.batch_upscale_files:
                self.batch_upscale_files.append(p)
        self.refresh_batch_lists()

    def clear_batch_upscale(self):
        self.batch_upscale_files.clear()
        self.refresh_batch_lists()

    def run_batch_upscale(self):
        if not self.batch_upscale_files:
            return self.show_toast("Список batch-апскейла пуст.", True)
        self.start_task(
            "Batch апскейл",
            self._batch_upscale_worker,
            list(self.batch_upscale_files),
            float(self.up_scale_var.get()),
            self.upscale_model_var.get(),
        )

    def _batch_upscale_worker(self, cancel_event, files, scale, model):
        total = len(files)

        def cb(i, total_count, path, out_path):
            progress = round(i / max(1, total_count) * 100, 2)
            self.safe_ui(self.progress_var.set, progress)
            self.safe_ui(self.set_status, f"Апскейл {i}/{total_count}: {Path(path).name}")

        batch_upscale_files(
            files=files,
            scale=scale,
            model=model,
            fal_key=self.get_fal_key(),
            per_file_callback=cb,
            cancel_event=cancel_event,
        )
        self.safe_ui(self.progress_var.set, 0)
        self.safe_ui(self.show_toast, f"Batch-апскейл завершён. Файлов: {total}")

    # ------------------------- ОБЛАЧНАЯ ВЫГРУЗКА ПАПОК -------------------------
    def build_cloud_tab(self, parent_notebook):
        """Вкладка для выгрузки папок на Cloudinary"""
        tab = ttk.Frame(parent_notebook, padding=12)
        tab.columnconfigure(0, weight=1)
        tab.rowconfigure(1, weight=1)
        parent_notebook.add(tab, text="☁ Облачная выгрузка")

        card, inner = self.make_card(tab, "Загрузка папок в Облако", "Выберите папку. Программа загрузит все фото, сохраняя структуру подпапок.")
        card.grid(row=0, column=0, sticky="nsew", pady=(0, 12))

        ttk.Button(inner, text="Выбрать папку для загрузки", style="Accent.TButton", command=self.run_folder_upload).pack(pady=10)

        log_frame = tk.Frame(tab, bg=self.colors["surface"], highlightthickness=1, highlightbackground=self.colors["border"])
        log_frame.grid(row=1, column=0, sticky="nsew")
        self.cloud_log = tk.Text(log_frame, bg=self.colors["surface"], fg=self.colors["text"], font=("Consolas", 9), relief="flat")
        self.cloud_log.pack(fill="both", expand=True, padx=10, pady=10)

    def run_folder_upload(self):
        folder = filedialog.askdirectory()
        if folder:
            self.cloud_log.delete("1.0", "end")
            self.start_task("Выгрузка в облако", self._worker_folder_upload, folder)

    def _worker_folder_upload(self, cancel_event, root_folder):
        """Пан Войчех, эта функция рекурсивно обходит папки и льет их в Cloudinary"""
        self._init_cloudinary()
        path_obj = Path(root_folder)
        # Ищем все поддерживаемые типы фото
        files = [p for p in path_obj.rglob("*") if p.is_file() and p.suffix.lower() in SUPPORTED_IMAGE_SUFFIXES]
        total = len(files)
        
        if total == 0:
            self.safe_ui(lambda: self.cloud_log.insert("end", "Файлы не найдены.\n"))
            return

        for i, p in enumerate(files):
            if cancel_event.is_set(): raise InterruptedError("Отменено")
            
            # Создаем путь к папке в облаке на основе структуры на диске
            rel_path = p.relative_to(path_obj.parent)
            cloud_folder = f"FujifilmStudio/{rel_path.parent}".replace("\\", "/")
            
            self.safe_ui(lambda r=rel_path: self.cloud_log.insert("end", f"[{i+1}/{total}] {r.name} -> {cloud_folder}... "))
            try:
                cloudinary.uploader.upload(str(p), folder=cloud_folder, use_filename=True, unique_filename=False, overwrite=True)
                self.safe_ui(lambda: self.cloud_log.insert("end", "OK\n"))
            except Exception as e:
                self.safe_ui(lambda err=e: self.cloud_log.insert("end", f"ОШИБКА: {err}\n"))
            
            self.safe_ui(self.cloud_log.see, "end")
            self.safe_ui(self.progress_var.set, round((i + 1) / total * 100, 2))

        self.safe_ui(self.progress_var.set, 0)
        self.safe_ui(self.show_toast, f"Готово! Загружено файлов: {total}")

    # ------------------------- ONLINE ADMIN -------------------------
    def build_admin_tab(self, parent_notebook):
        tab = ttk.Frame(parent_notebook, padding=12)
        tab.columnconfigure(0, weight=1)
        tab.columnconfigure(1, weight=1)
        tab.rowconfigure(0, weight=1)
        parent_notebook.add(tab, text=STRINGS["tab_admin"])

        left_card, left = self.make_card(
            tab,
            STRINGS["title_admin_server"],
            STRINGS["desc_admin_server"]
        )
        left_card.grid(row=0, column=0, sticky="nsew", padx=(0, 6))

        url_row = ttk.Frame(left, style="Surface.TFrame")
        url_row.pack(fill="x", pady=(0, 8))
        ttk.Label(url_row, text="Config URL:", style="Field.TLabel").pack(anchor="w")
        ttk.Entry(url_row, textvariable=self.remote_config_url).pack(fill="x", pady=(4, 0))

        stat_row = ttk.Frame(left, style="Surface.TFrame")
        stat_row.pack(fill="x", pady=(0, 8))
        tk.Label(
            stat_row,
            textvariable=self.admin_status_var,
            bg=self.colors["surface"],
            fg=self.colors["muted"],
            anchor="w",
            font=("Segoe UI", 9),
        ).pack(fill="x")

        sync_row = ttk.Frame(left, style="Surface.TFrame")
        sync_row.pack(fill="x", pady=(0, 8))
        ttk.Button(
            sync_row,
            text="⬇ Загрузить с сервера",
            style="Secondary.TButton",
            command=self.admin_pull_from_server_ui,
        ).pack(side="left", fill="x", expand=True, padx=(0, 4))
        ttk.Button(
            sync_row,
            text="⬆ Отправить на сервер",
            style="Accent.TButton",
            command=self.admin_push_to_server_ui,
        ).pack(side="left", fill="x", expand=True, padx=(4, 0))

        local_row = ttk.Frame(left, style="Surface.TFrame")
        local_row.pack(fill="x", pady=(0, 8))
        ttk.Button(
            local_row,
            text="Применить локально",
            style="Ghost.TButton",
            command=self.admin_apply_local_flags_ui,
        ).pack(side="left", fill="x", expand=True, padx=(0, 4))
        ttk.Button(
            local_row,
            text="Сбросить конфиг",
            style="Ghost.TButton",
            command=self.admin_reset_runtime_ui,
        ).pack(side="left", fill="x", expand=True, padx=(4, 0))

        api_card = tk.Frame(left, bg=self.colors["surface_alt"], highlightthickness=1, highlightbackground=self.colors["border"])
        api_card.pack(fill="x", pady=(8, 0))
        api_inner = ttk.Frame(api_card, style="Soft.TFrame", padding=10)
        api_inner.pack(fill="both", expand=True)

        ttk.Label(api_inner, text="API / контент попадут в общий runtime bundle", style="Field.TLabel").pack(anchor="w", pady=(0, 8))

        ttk.Label(api_inner, text="Base URL", style="Field.TLabel").pack(anchor="w")
        ttk.Entry(api_inner, textvariable=self.base_url).pack(fill="x", pady=(4, 8))

        ttk.Label(api_inner, text="Tokengate key", style="Field.TLabel").pack(anchor="w")
        ttk.Entry(api_inner, textvariable=self.api_key, show="•").pack(fill="x", pady=(4, 8))

        ttk.Label(api_inner, text="Fal key", style="Field.TLabel").pack(anchor="w")
        ttk.Entry(api_inner, textvariable=self.fal_api_key, show="•").pack(fill="x", pady=(4, 8))

        ttk.Label(api_inner, text="Папка банка форм (исходник для сервера)", style="Field.TLabel").pack(anchor="w")
        ttk.Entry(api_inner, textvariable=self.wardrobe_bank_dir).pack(fill="x", pady=(4, 8))
        ttk.Button(api_inner, text="Указать папку исходников", style="Ghost.TButton", command=self.pick_wardrobe_bank_admin).pack(fill="x")

        # Правая часть: feature flags
        right_card, right = self.make_card(
            tab,
            STRINGS["title_admin_flags"],
            STRINGS["desc_admin_flags"]
        )
        right_card.grid(row=0, column=1, sticky="nsew", padx=(6, 0))

        flags_wrap = tk.Frame(right, bg=self.colors["surface"], highlightthickness=1, highlightbackground=self.colors["border"])
        flags_wrap.pack(fill="both", expand=True)

        flags_scroll = ScrollableFrame(flags_wrap)
        flags_scroll.pack(fill="both", expand=True)

        feature_defs = [
            ("photo_documents", "Фото на документы"),
            ("retouch", "ИИ-Ретушь"),
            ("wardrobe", "ИИ-Костюмер"),
            ("converter", "Конвертер"),
            ("font_detect", "Поиск шрифта"),
            ("upscale", "Апскейл"),
            ("ocr", "OCR"),
            ("smart_crop", "Умная кадрировка"), 
            ("batch", "Batch"),
            ("forms_editor", "Редактор шаблонов"),
            ("forms_filler", "Заполнение шаблонов"),
            ("admin_tab", "Админка"),
        ]

        self.admin_feature_vars = {}

        for key, title in feature_defs:
            var = tk.BooleanVar(value=get_feature_flag(self.runtime_config, key, False))
            self.admin_feature_vars[key] = var
            row = ttk.Frame(flags_scroll.scrollable_inner, style="Surface.TFrame")
            row.pack(fill="x", padx=8, pady=5)

            cb = ttk.Checkbutton(row, text=title, variable=var)
            cb.pack(side="left", anchor="w")

            key_lbl = tk.Label(
                row,
                text=key,
                bg=self.colors["surface"],
                fg=self.colors["muted"],
                font=("Consolas", 8),
            )
            key_lbl.pack(side="right")

        bottom = ttk.Frame(right, style="Surface.TFrame")
        bottom.pack(fill="x", pady=(8, 0))
        ttk.Button(
            bottom,
            text="Сохранить feature flags локально",
            style="Ghost.TButton",
            command=self.admin_save_flags_local_ui,
        ).pack(side="left", fill="x", expand=True, padx=(0, 4))
        ttk.Button(
            bottom,
            text="Применить и перестроить вкладки",
            style="Accent.TButton",
            command=self.admin_apply_local_flags_ui,
        ).pack(side="left", fill="x", expand=True, padx=(4, 0))

        self.sync_admin_feature_vars_from_runtime()

    def pick_wardrobe_bank_admin(self):
        bank_dir = filedialog.askdirectory(title="Выберите корневую папку с формами (исходники)")
        if bank_dir:
            self.wardrobe_bank_dir.set(bank_dir)
            self.scan_wardrobe_bank(bank_dir)

    def admin_save_flags_local_ui(self):
        try:
            self.sync_runtime_from_admin_feature_vars()
            save_local_runtime_config(self.runtime_config)
            self.admin_status_var.set("Feature flags сохранены локально")
            self.show_toast("Feature flags сохранены локально.")
        except Exception as e:
            self.show_toast(f"Ошибка сохранения flags: {e}", True)

    def admin_apply_local_flags_ui(self):
        try:
            self.sync_runtime_from_admin_feature_vars()
            save_local_runtime_config(self.runtime_config)
            self.refresh_runtime_ui_after_sync()
            self.admin_status_var.set("Локальная конфигурация применена")
            self.show_toast("Конфигурация применена.")
        except Exception as e:
            self.show_toast(f"Ошибка применения конфига: {e}", True)

    def admin_pull_from_server_ui(self):
        try:
            self.pull_runtime_config_from_server()
            self.sync_admin_feature_vars_from_runtime()
            self.refresh_runtime_ui_after_sync()
            self.show_toast("Конфигурация загружена с сервера.")
        except Exception as e:
            self.show_toast(f"Ошибка загрузки: {e}", True)

    def admin_push_to_server_ui(self):
        try:
            self.sync_runtime_from_admin_feature_vars()
            self.push_runtime_config_to_server()
            self.show_toast("Конфигурация отправлена на сервер.")
        except Exception as e:
            self.show_toast(f"Ошибка отправки: {e}", True)

    def admin_reset_runtime_ui(self):
        try:
            self.runtime_config = copy.deepcopy(DEFAULT_RUNTIME_CONFIG)
            self.remote_config_url.set(os.getenv("FUJIFILM_REMOTE_CONFIG_URL", REMOTE_CONFIG_URL))

            self.sync_admin_feature_vars_from_runtime()
            save_local_runtime_config(self.runtime_config)
            self.refresh_runtime_ui_after_sync()
            self.admin_status_var.set("Конфигурация сброшена")
            self.show_toast("Runtime-конфиг сброшен.")
        except Exception as e:
            self.show_toast(f"Ошибка сброса: {e}", True)

    def build_settings_tab(self, parent_notebook):
        tab = ttk.Frame(parent_notebook, padding=12)
        tab.columnconfigure(0, weight=1)
        tab.rowconfigure(0, weight=1)
        parent_notebook.add(tab, text=STRINGS["tab_settings"])

        card, inner = self.make_card(tab, "Технические настройки")
        card.grid(row=0, column=0, sticky="nsw")

        grid_frame = ttk.Frame(inner, style="Surface.TFrame")
        grid_frame.pack(fill="x", expand=True, pady=(10, 0))
        grid_frame.columnconfigure(1, weight=1)

        ttk.Label(grid_frame, text="Ключ Fal.ai", style="Field.TLabel", foreground=self.colors["accent"]).grid(row=0, column=0, sticky="w", pady=(0, 6))
        ttk.Entry(grid_frame, textvariable=self.fal_api_key, width=50, show="•").grid(row=0, column=1, sticky="ew", padx=(10, 0), pady=(0, 6))

        ttk.Label(grid_frame, text="Ключ Tokengate", style="Field.TLabel").grid(row=1, column=0, sticky="w", pady=(0, 6))
        ttk.Entry(grid_frame, textvariable=self.api_key, width=50, show="•").grid(row=1, column=1, sticky="ew", padx=(10, 0), pady=(0, 6))

        ttk.Label(grid_frame, text="Base URL", style="Field.TLabel").grid(row=2, column=0, sticky="w", pady=(0, 6))
        ttk.Entry(grid_frame, textvariable=self.base_url, width=50).grid(row=2, column=1, sticky="ew", padx=(10, 0), pady=(0, 6))

        ttk.Separator(grid_frame).grid(row=3, column=0, columnspan=2, sticky="ew", pady=(12, 12))

        ttk.Label(grid_frame, text="Cloudinary Cloud Name", style="Field.TLabel").grid(row=4, column=0, sticky="w", pady=(0, 6))
        ttk.Entry(grid_frame, textvariable=self.cloud_name, width=50).grid(row=4, column=1, sticky="ew", padx=(10, 0), pady=(0, 6))

        ttk.Label(grid_frame, text="Cloudinary API Key", style="Field.TLabel").grid(row=5, column=0, sticky="w", pady=(0, 6))
        ttk.Entry(grid_frame, textvariable=self.cloud_api_key, width=50, show="•").grid(row=5, column=1, sticky="ew", padx=(10, 0), pady=(0, 6))

        ttk.Label(grid_frame, text="Cloudinary API Secret", style="Field.TLabel").grid(row=6, column=0, sticky="w", pady=(0, 6))
        ttk.Entry(grid_frame, textvariable=self.cloud_api_secret, width=50, show="•").grid(row=6, column=1, sticky="ew", padx=(10, 0), pady=(0, 6))

        ttk.Button(grid_frame, text=STRINGS["btn_save"], style="Accent.TButton", command=self.save_settings).grid(row=7, column=0, columnspan=2, pady=(16, 0))

    def register_context_menu(self):
        """Регистрация в ПКМ с иконкой"""
        if not winreg: return
        try:
            key_path = r"Software\Classes\*\shell\FujifilmConvert"
            with winreg.CreateKey(winreg.HKEY_CURRENT_USER, key_path) as key:
                winreg.SetValue(key, "", winreg.REG_SZ, "Конвертировать в JPEG (Fujifilm)")
                
                # Пан Войчех, задаем логотип для пункта меню
                logo_path = os.path.abspath("logo.png")
                exe_path = sys.executable.replace("python.exe", "pythonw.exe")
                
                if Path(logo_path).exists():
                    winreg.SetValueEx(key, "Icon", 0, winreg.REG_SZ, logo_path)
                else:
                    winreg.SetValueEx(key, "Icon", 0, winreg.REG_SZ, exe_path)

                with winreg.CreateKey(key, "command") as cmd_key:
                    script_path = os.path.abspath(sys.argv[0])
                    cmd = f'"{exe_path}" "{script_path}" --convert "%1"'
                    winreg.SetValue(cmd_key, "", winreg.REG_SZ, cmd)
            self.show_toast("Контекстное меню Windows обновлено!")
        except Exception as e:
            messagebox.showerror(STRINGS["msg_error"], f"{e}")

# --- ТОЧКА ВХОДА ---
if __name__ == "__main__":
    if len(sys.argv) > 2 and sys.argv[1] == "--convert":
        try: convert_any_to_jpeg(sys.argv[2])
        except: pass
        sys.exit(0)

    root = TkinterDnD.Tk() if DND_AVAILABLE else tk.Tk()
    
    # Пытаемся поставить логотип на окно программы
    try:
        lp = os.path.abspath("logo.png")
        if os.path.exists(lp):
            img = tk.PhotoImage(file=lp)
            root.iconphoto(False, img)
    except: pass

    app = FujifilmStudio(root)
    root.mainloop()
    def should_show_feature(self, feature_name: str, default=False) -> bool:
        return get_feature_flag(self.runtime_config, feature_name, default)

    def _init_cloudinary(self):
        if not CLOUDINARY_AVAILABLE:
            raise Exception("Библиотека cloudinary не установлена. Выполните pip install cloudinary")
        c_name = self.cloud_name.get().strip()
        c_key = self.cloud_api_key.get().strip()
        c_secret = self.cloud_api_secret.get().strip()
        if not c_name or not c_key or not c_secret:
            raise Exception("Заполните доступы к Cloudinary (Cloud Name, API Key, API Secret) во вкладке Настройки!")
        cloudinary.config(cloud_name=c_name, api_key=c_key, api_secret=c_secret, secure=True)

    def on_closing(self):
        self.save_session()
        self.root.destroy()

    def save_session(self):
        session = {
            "notebook_tab": self.notebook.index(self.notebook.select()) if self.notebook.tabs() else 0,
            "vars": {
                "doc_photo_preset_var": self.doc_photo_preset_var.get(),
                "doc_photo_force_white_bg": self.doc_photo_force_white_bg.get(),
                "doc_photo_enhance_quality": self.doc_photo_enhance_quality.get(),
                "smart_crop_preset_var": self.smart_crop_preset_var.get(),
                "smart_crop_gen_fill": self.smart_crop_gen_fill.get(),
                "smart_crop_enhance_quality": self.smart_crop_enhance_quality.get(),
                "upscale_model_var": self.upscale_model_var.get(),
                "up_scale_var": self.up_scale_var.get(),
                "current_preset_var": self.current_preset_var.get(),
                "wardrobe_current_category": self.wardrobe_current_category.get(),
                "doc_photo_source_path": self.doc_photo_source_path.get(),
                "retouch_file_path": self.retouch_file_path.get(),
                "upscale_file_path": self.upscale_file_path.get(),
                "wardrobe_person_path": self.wardrobe_person_path.get(),
            }
        }
        try:
            with open(SESSION_FILE, "w", encoding="utf-8") as f:
                json.dump(session, f, ensure_ascii=False, indent=4)
        except Exception as e:
            print(f"Failed to save session: {e}")

    def load_session(self):
        if SESSION_FILE.exists():
            try:
                with open(SESSION_FILE, "r", encoding="utf-8") as f:
                    session = json.load(f)

                vars_data = session.get("vars", {})
                if "doc_photo_preset_var" in vars_data: self.doc_photo_preset_var.set(vars_data["doc_photo_preset_var"])
                if "doc_photo_force_white_bg" in vars_data: self.doc_photo_force_white_bg.set(vars_data["doc_photo_force_white_bg"])
                if "doc_photo_enhance_quality" in vars_data: self.doc_photo_enhance_quality.set(vars_data["doc_photo_enhance_quality"])
                if "smart_crop_enhance_quality" in vars_data: self.smart_crop_enhance_quality.set(vars_data["smart_crop_enhance_quality"])
                if "upscale_model_var" in vars_data: self.upscale_model_var.set(vars_data["upscale_model_var"])
                if "up_scale_var" in vars_data: self.up_scale_var.set(vars_data["up_scale_var"])
                if "current_preset_var" in vars_data: self.current_preset_var.set(vars_data["current_preset_var"])
                if "wardrobe_current_category" in vars_data: self.wardrobe_current_category.set(vars_data["wardrobe_current_category"])
                if "doc_photo_source_path" in vars_data: self.doc_photo_source_path.set(vars_data["doc_photo_source_path"])
                if "retouch_file_path" in vars_data: self.retouch_file_path.set(vars_data["retouch_file_path"])
                if "upscale_file_path" in vars_data: self.upscale_file_path.set(vars_data["upscale_file_path"])
                if "wardrobe_person_path" in vars_data: self.wardrobe_person_path.set(vars_data["wardrobe_person_path"])
                if "smart_crop_preset_var" in vars_data: self.smart_crop_preset_var.set(vars_data["smart_crop_preset_var"])
                if "smart_crop_gen_fill" in vars_data: self.smart_crop_gen_fill.set(vars_data["smart_crop_gen_fill"])

                tab_idx = session.get("notebook_tab", 0)
                self.root.after(500, lambda: self._safe_select_tab(tab_idx))
            except Exception as e:
                print(f"Failed to load session: {e}")

    def _safe_select_tab(self, idx):
        try:
            if idx < len(self.notebook.tabs()):
                self.notebook.select(idx)
        except Exception:
            pass

    def show_toast(self, message, is_error=False):
        color = self.colors["danger"] if is_error else self.colors["accent"]
        toast = tk.Label(self.root, text=message, bg=color, fg="white", font=("Segoe UI Semibold", 10), padx=20, pady=10, relief="flat")
        toast.place(relx=0.5, rely=0.9, anchor="center")
        self.root.after(3500, toast.destroy)

    def set_status(self, text: str):
        self.status_var.set(text)

    def load_settings(self):
        if self.settings_file.exists():
            try:
                with open(self.settings_file, "r", encoding="utf-8") as f:
                    data = json.load(f)
                    if "api_key" in data: self.api_key.set(data["api_key"])
                    if "base_url" in data: self.base_url.set(data["base_url"])
                    if "fal_api_key" in data: self.fal_api_key.set(data["fal_api_key"])
                    if "cloud_name" in data: self.cloud_name.set(data["cloud_name"])
                    if "cloud_api_key" in data: self.cloud_api_key.set(data["cloud_api_key"])
                    if "cloud_api_secret" in data: self.cloud_api_secret.set(data["cloud_api_secret"])
            except Exception as e:
                print(f"Ошибка загрузки настроек: {e}")

    def save_settings(self):
        data = {
            "api_key": self.api_key.get(),
            "base_url": self.base_url.get(),
            "fal_api_key": self.fal_api_key.get(),
            "cloud_name": self.cloud_name.get(),
            "cloud_api_key": self.cloud_api_key.get(),
            "cloud_api_secret": self.cloud_api_secret.get(),
        }
        try:
            with open(self.settings_file, "w", encoding="utf-8") as f:
                json.dump(data, f, ensure_ascii=False, indent=4)
            self.show_toast("Настройки успешно сохранены.")
        except Exception as e:
            messagebox.showerror(STRINGS["msg_error"], f"Не удалось сохранить настройки: {e}")

    def apply_startup_runtime_config(self):
        # Apply local cache config if available
        pass

    def build_notebook_tabs(self):
        # 1. Бланки и Шаблоны
        tab_forms = ttk.Frame(self.notebook, padding=0)
        self.notebook.add(tab_forms, text="📄 Бланки и Шаблоны")
        nb_forms = ttk.Notebook(tab_forms)
        nb_forms.pack(fill="both", expand=True)
        if self.should_show_feature("forms_filler", True):
            self.build_filler_tab(nb_forms)
        if self.should_show_feature("forms_editor", True):
            self.build_editor_tab(nb_forms)

        # 2. Фото и Печать
        tab_photo = ttk.Frame(self.notebook, padding=0)
        self.notebook.add(tab_photo, text="📸 Фото и Печать")
        nb_photo = ttk.Notebook(tab_photo)
        nb_photo.pack(fill="both", expand=True)
        if self.should_show_feature("photo_documents", True):
            self.build_doc_photo_tab(nb_photo)
        if self.should_show_feature("smart_crop", True):
            self.build_smart_crop_tab(nb_photo)

        # 3. ИИ-Студия
        tab_ai = ttk.Frame(self.notebook, padding=0)
        self.notebook.add(tab_ai, text="✨ ИИ-Студия")
        nb_ai = ttk.Notebook(tab_ai)
        nb_ai.pack(fill="both", expand=True)
        if self.should_show_feature("retouch", True):
            self.build_retouch_tab(nb_ai)
        if self.should_show_feature("wardrobe", True):
            self.build_wardrobe_tab(nb_ai)
        if self.should_show_feature("upscale", True):
            self.build_upscale_tab(nb_ai)

        # 4. Инструменты
        tab_tools = ttk.Frame(self.notebook, padding=0)
        self.notebook.add(tab_tools, text="🛠 Инструменты")
        nb_tools = ttk.Notebook(tab_tools)
        nb_tools.pack(fill="both", expand=True)
        if self.should_show_feature("converter", True):
            self.build_converter_tab(nb_tools)
        if self.should_show_feature("font_detect", True):
            self.build_font_tab(nb_tools)
        if self.should_show_feature("ocr", True):
            self.build_ocr_tab(nb_tools)
        if self.should_show_feature("batch", True):
            self.build_batch_tab(nb_tools)
        
        self.build_cloud_tab(nb_tools)

        # 5. Система
        tab_sys = ttk.Frame(self.notebook, padding=0)
        self.notebook.add(tab_sys, text="⚙ Система")
        nb_sys = ttk.Notebook(tab_sys)
        nb_sys.pack(fill="both", expand=True)
        if self.should_show_feature("admin_tab", True):
            self.build_admin_tab(nb_sys)
        self.build_settings_tab(nb_sys)

    def refresh_runtime_ui_after_sync(self):
        try:
            if hasattr(self, "filler_combo"):
                self.filler_combo["values"] = list(self.forms_db.keys())
            if hasattr(self, "combo_retouch_preset"):
                self.combo_retouch_preset["values"] = list(self.presets.keys())
            if hasattr(self, "combo_wardrobe_preset"):
                self.combo_wardrobe_preset["values"] = list(self.presets.keys())
        except Exception:
            pass
        self.rebuild_tabs_from_runtime()

    def configure_style(self):
        self.root.configure(bg=self.colors["bg"])
        style = ttk.Style()
        style.theme_use("clam")

        style.configure("TFrame", background=self.colors["bg"])
        style.configure("Surface.TFrame", background=self.colors["surface"])
        style.configure("Soft.TFrame", background=self.colors["surface_alt"])

        style.configure("TLabel", background=self.colors["bg"], foreground=self.colors["text"], font=("Segoe UI", 10))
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
        style.map("Secondary.TButton", background=[("active", self.colors["accent_soft"])])
        style.configure("Ghost.TButton", font=("Segoe UI", 10), foreground=self.colors["text"], background=self.colors["surface"], padding=(10, 8), borderwidth=1, relief="flat", bordercolor=self.colors["border"])
        style.configure("Treeview", background=self.colors["surface"], fieldbackground=self.colors["surface"], foreground=self.colors["text"], rowheight=32, borderwidth=0)
        style.configure("Treeview.Heading", background=self.colors["surface_alt"], foreground=self.colors["text"], font=("Segoe UI Semibold", 10), borderwidth=0)

    def build_ui(self):
        outer = ttk.Frame(self.root, padding=(22, 18, 22, 18))
        outer.pack(fill="both", expand=True)
        outer.columnconfigure(0, weight=1)
        outer.rowconfigure(1, weight=1)

        self.build_header(outer)

        body_frame = tk.Frame(outer, bg=self.colors["bg"])
        body_frame.grid(row=1, column=0, sticky="nsew")
        body_frame.columnconfigure(0, weight=1)
        body_frame.rowconfigure(0, weight=1)

        self.notebook = ttk.Notebook(body_frame)
        self.notebook.grid(row=0, column=0, sticky="nsew")

        task_panel = tk.Frame(body_frame, bg=self.colors["surface"], width=250, highlightthickness=1, highlightbackground=self.colors["border"])
        task_panel.grid(row=0, column=1, sticky="ns", padx=(14, 0))
        task_panel.pack_propagate(False)

        tk.Label(task_panel, text=STRINGS["active_tasks"], bg=self.colors["surface_alt"], fg=self.colors["text"], font=("Segoe UI Semibold", 10), pady=12).pack(fill="x")

        self.task_list_inner = ScrollableFrame(task_panel)
        self.task_list_inner.pack(fill="both", expand=True)

        self.build_notebook_tabs()
        self.build_statusbar(outer)

    def start_task(self, task_name, target_func, *args):
        task_id = str(uuid.uuid4())
        cancel_event = threading.Event()

        frame = tk.Frame(self.task_list_inner.scrollable_inner, bg=self.colors["surface_alt"], pady=4, padx=4)
        frame.pack(fill="x", pady=(0, 4), padx=4)

        title = task_name if len(task_name) <= 25 else task_name[:25] + "..."
        lbl = tk.Label(frame, text=title, bg=self.colors["surface_alt"], fg=self.colors["text"], font=("Segoe UI", 9))
        lbl.pack(side="left")

        btn = tk.Button(frame, text=STRINGS["btn_cancel"], bg=self.colors["danger"], fg="white", relief="flat", bd=0, cursor="hand2", command=lambda: self.cancel_task(task_id))
        btn.pack(side="right", padx=2)

        self.active_tasks[task_id] = {
            "name": task_name,
            "event": cancel_event,
            "ui": frame,
            "label": lbl,
        }

        def wrapper():
            try:
                target_func(cancel_event, *args)
            except InterruptedError as e:
                self.safe_ui(self.show_toast, str(e), True)
            except Exception as e:
                self.safe_ui(self.show_toast, f"{STRINGS['msg_error']}{e}", True)
            finally:
                self.safe_ui(self.finish_task, task_id)

        threading.Thread(target=wrapper, daemon=True).start()

    def update_task_label(self, task_name_startswith: str, new_text: str):
        for _, data in self.active_tasks.items():
            if data["name"].startswith(task_name_startswith):
                try: data["label"].config(text=new_text[:30] + ("..." if len(new_text) > 30 else ""))
                except Exception: pass

    def cancel_task(self, task_id):
        if task_id in self.active_tasks:
            self.active_tasks[task_id]["event"].set()
            self.show_toast(f"Отменяем: {self.active_tasks[task_id]['name']}")

    def finish_task(self, task_id):
        if task_id in self.active_tasks:
            try: self.active_tasks[task_id]["ui"].destroy()
            except Exception: pass
            del self.active_tasks[task_id]

    def build_header(self, parent):
        header = ttk.Frame(parent)
        header.grid(row=0, column=0, sticky="ew", pady=(0, 14))
        header.columnconfigure(1, weight=1)

        brand = ttk.Frame(header)
        brand.grid(row=0, column=0, sticky="w")
        tk.Label(brand, text=STRINGS["brand_name"], bg=self.colors["accent"], fg="white", font=("Segoe UI Black", 13), padx=12, pady=7).pack(side="left")

        brand_text = ttk.Frame(brand)
        brand_text.pack(side="left", padx=(12, 0))
        ttk.Label(brand_text, text=STRINGS["brand_sub"], style="HeroTitle.TLabel").pack(anchor="w")
        ttk.Label(brand_text, text=STRINGS["brand_desc"], style="HeroSub.TLabel").pack(anchor="w", pady=(2, 0))

        btn_wrap = tk.Frame(header, bg=self.colors["bg"])
        btn_wrap.grid(row=0, column=1, sticky="e")

        cache_btn = tk.Button(btn_wrap, text="🅵", font=("Segoe UI", 12), bg=self.colors["surface"], fg=self.colors["muted"], relief="flat", cursor="hand2", width=3, height=1, bd=1, highlightthickness=1, highlightbackground=self.colors["border"], command=self.rebuild_fonts_cache_ui)
        cache_btn.pack(side="right", padx=(0, 8))
        Tooltip(cache_btn, "Пересканировать и закэшировать системные шрифты")

        pkm_btn = tk.Button(btn_wrap, text="⊞", font=("Segoe UI", 14), bg=self.colors["surface"], fg=self.colors["muted"], relief="flat", cursor="hand2", width=3, height=1, bd=1, highlightthickness=1, highlightbackground=self.colors["border"], command=self.register_context_menu)
        pkm_btn.pack(side="right")
        Tooltip(pkm_btn, "Добавить в контекстное меню Windows (ПКМ)")

    def build_statusbar(self, parent):
        status_wrap = tk.Frame(parent, bg=self.colors["surface"], highlightthickness=1, highlightbackground=self.colors["border"])
        status_wrap.grid(row=2, column=0, sticky="ew", pady=(14, 0))
        dot_color = self.colors["danger"] if not DND_AVAILABLE else self.colors["accent"]
        dot = tk.Canvas(status_wrap, width=18, height=18, bg=self.colors["surface"], highlightthickness=0)
        dot.create_oval(5, 5, 13, 13, fill=dot_color, outline="")
        dot.pack(side="left", padx=(10, 6), pady=8)

        tk.Label(status_wrap, textvariable=self.status_var, anchor="w", bg=self.colors["surface"], fg=self.colors["text"], font=("Segoe UI", 10), pady=8).pack(side="left", fill="x", expand=True)

        self.progress_bar = ttk.Progressbar(status_wrap, variable=self.progress_var, maximum=100, mode="determinate", length=220)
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
        label = tk.Label(frame, text=STRINGS["msg_no_preview"], bg="#FCFDFC", fg=self.colors["muted"], bd=0, relief="flat", highlightthickness=0)
        label.pack(fill="both", expand=True, padx=14, pady=(0, 14))
        return frame, label

    def show_preview(self, path, label_widget, max_size=(300, 300)):
        try:
            img = Image.open(path)
            img.thumbnail(max_size)
            ph = ImageTk.PhotoImage(img)
            label_widget.config(image=ph, text="")
            label_widget.image = ph
        except Exception:
            pass

    def setup_hotkeys(self):
        self.root.bind("<Control-c>", self.hotkey_copy)
        self.root.bind("<Control-v>", self.hotkey_paste)
        self.root.bind("<Delete>", self.hotkey_delete)
        self.root.bind("<Control-j>", self.hotkey_duplicate)
        self.root.bind("<Control-z>", self.undo)
        self.root.bind("<Control-y>", self.redo)

    def is_editor_active(self):
        try:
            main_idx = self.notebook.index(self.notebook.select())
            if main_idx == 0:
                sub_nb = self.notebook.nametowidget(self.notebook.select()).winfo_children()[0]
                return sub_nb.index(sub_nb.select()) == 1
            return False
        except Exception:
            return False

    def is_typing(self):
        focus = self.root.focus_get()
        return isinstance(focus, (tk.Entry, ttk.Entry, tk.Text, ttk.Combobox, ttk.Spinbox))

    def _generate_duplicate_name(self, original_name):
        base_name = original_name
        match = re.match(r"^(.*?)(?: копия(?: \((\d+)\))?)?$", original_name)
        if match:
            base_name = match.group(1).strip()
        existing_names = [f["name"] for f in self.editor_fields]
        candidate = f"{base_name} копия"
        if candidate not in existing_names:
            return candidate
        counter = 1
        while True:
            candidate = f"{base_name} копия ({counter})"
            if candidate not in existing_names:
                return candidate
            counter += 1

    def save_state(self):
        if self.editor_fields is not None:
            self.undo_stack.append(copy.deepcopy(self.editor_fields))
            if len(self.undo_stack) > self.max_undo:
                self.undo_stack.pop(0)
            self.redo_stack.clear()

    def undo(self, event=None):
        if self.is_typing() or not self.is_editor_active() or len(self.undo_stack) <= 1:
            return
        self.redo_stack.append(self.undo_stack.pop())
        self.editor_fields = copy.deepcopy(self.undo_stack[-1])
        self.editor_selected_id = None
        self.update_editor_tree()
        self.render_editor_canvas()
        self.show_toast("Отмена действия")

    def redo(self, event=None):
        if self.is_typing() or not self.is_editor_active() or not self.redo_stack:
            return
        state = self.redo_stack.pop()
        self.editor_fields = copy.deepcopy(state)
        self.undo_stack.append(state)
        self.editor_selected_id = None
        self.update_editor_tree()
        self.render_editor_canvas()
        self.show_toast("Возврат действия")

    def hotkey_copy(self, event):
        if self.is_typing() or not self.is_editor_active() or not self.editor_selected_id:
            return
        field = next((f for f in self.editor_fields if f["id"] == self.editor_selected_id), None)
        if field:
            self.clipboard_field = field.copy()
            self.set_status("Поле скопировано.")

    def hotkey_paste(self, event):
        if self.is_typing() or not self.is_editor_active() or not self.clipboard_field:
            return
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
        self.save_state()
        self.update_editor_tree()
        self.editor_select_item(new_f["id"])
        self.set_status("Поле вставлено.")

    def hotkey_delete(self, event):
        if self.is_typing() or not self.is_editor_active():
            return
        self.editor_delete_field()

    def hotkey_duplicate(self, event):
        if self.is_typing() or not self.is_editor_active():
            return
        self.editor_duplicate_field()

    def load_presets(self):
        default_presets = {
            "Ретушь (Базовая)": "Professional high-end skin retouching, clean skin, remove blemishes, keep natural facial identity, realistic texture, no plastic skin.",
            "Форма (Студия)": "Make the uniform fit perfectly and naturally. Preserve body proportions and facial identity. Add realistic shadows and cloth folds.",
        }
        if self.presets_file.exists():
            try:
                with open(self.presets_file, "r", encoding="utf-8") as f:
                    default_presets.update(json.load(f))
            except Exception:
                pass
        return default_presets

    def load_forms_db(self) -> dict:
        if self.forms_db_file.exists():
            try:
                with open(self.forms_db_file, "r", encoding="utf-8") as f:
                    return json.load(f)
            except Exception:
                pass
        return {}

    def save_forms_db(self):
        try:
            with open(self.forms_db_file, "w", encoding="utf-8") as f:
                json.dump(self.forms_db, f, ensure_ascii=False, indent=4)
        except Exception as e:
            messagebox.showerror(STRINGS["msg_error"], f"Не удалось сохранить базу шаблонов: {e}")

    def save_preset_dialog(self, text_widget):
        prompt = text_widget.get("1.0", "end").strip()
        if not prompt:
            return
        name = simpledialog.askstring("Сохранить пресет", "Введите название для нового пресета:")
        if name and name.strip():
            self.presets[name.strip()] = prompt
            try:
                with open(self.presets_file, "w", encoding="utf-8") as f:
                    json.dump(self.presets, f, ensure_ascii=False, indent=4)
                self.sync_preset_ui()
                self.current_preset_var.set(name.strip())
                self.show_toast("Пресет успешно сохранен!")
            except Exception as e:
                messagebox.showerror(STRINGS["msg_error"], str(e))

    def sync_preset_ui(self, event=None):
        keys = list(self.presets.keys())
        if hasattr(self, "combo_retouch_preset"):
            self.combo_retouch_preset["values"] = keys
        if hasattr(self, "combo_wardrobe_preset"):
            self.combo_wardrobe_preset["values"] = keys

        selected = self.current_preset_var.get()
        if selected in self.presets:
            prompt = self.presets[selected]
            if hasattr(self, "retouch_prompt_text"):
                self.retouch_prompt_text.delete("1.0", "end")
                self.retouch_prompt_text.insert("1.0", prompt)
            if hasattr(self, "wardrobe_prompt_text"):
                self.wardrobe_prompt_text.delete("1.0", "end")
                self.wardrobe_prompt_text.insert("1.0", prompt)

    def get_api_key(self):
        return self.api_key.get().strip()

    def get_fal_key(self):
        return self.fal_api_key.get().strip()

    def require_path(self, path_var, message):
        if not path_var.get():
            self.show_toast(message, is_error=True)
            return False
        return True

    def safe_ui(self, callback, *args, **kwargs):
        self.root.after(0, lambda: callback(*args, **kwargs))

    def choose_single_file(self, target_var, preview_label=None, filetypes=None):
        path = filedialog.askopenfilename(filetypes=filetypes or [("Все файлы", "*.*")])
        if path:
            target_var.set(path)
            if preview_label:
                self.show_preview(path, preview_label)
        return path

    def get_safe_font(self, font_name_or_path, size):
        if not font_name_or_path or font_name_or_path == "default":
            try: return ImageFont.load_default(size)
            except Exception: return ImageFont.load_default()
        actual_path = self.available_fonts.get(str(font_name_or_path).lower(), font_name_or_path)
        try: return ImageFont.truetype(actual_path, size)
        except Exception:
            try: return ImageFont.load_default(size)
            except Exception: return ImageFont.load_default()

    def get_safe_bbox(self, draw, text, font, x, y):
        try: return draw.textbbox((x, y), text, font=font)
        except Exception:
            approx_w = len(text) * int(getattr(font, "size", 20) * 0.6)
            approx_h = getattr(font, "size", 20)
            return (x, y, x + approx_w, y + approx_h)

    def rebuild_fonts_cache_ui(self):
        try:
            self.available_fonts = rebuild_font_cache()
            if hasattr(self, "editor_font_combo"):
                self.font_names = sorted(list(self.available_fonts.keys()))
                self.editor_font_combo["values"] = self.font_names
            self.show_toast("Кэш шрифтов обновлён.")
        except Exception as e:
            self.show_toast(f"Ошибка кэша шрифтов: {e}", True)

    # ------------------------- БЛАНКИ: ЗАПОЛНЕНИЕ (FILLER) -------------------------
    def build_filler_tab(self, parent_notebook):
        tab = ttk.Frame(parent_notebook, padding=12)
        tab.columnconfigure(0, weight=1)
        tab.columnconfigure(1, weight=2)
        tab.rowconfigure(0, weight=1)
        parent_notebook.add(tab, text=STRINGS["tab_filler"])

        left_frame = ttk.Frame(tab)
        left_frame.grid(row=0, column=0, sticky="nsew", padx=(0, 6))
        left_frame.rowconfigure(1, weight=1)

        card_sel, sel_inner = self.make_card(left_frame, STRINGS["title_filler_sel"], STRINGS["desc_filler_sel"])
        card_sel.grid(row=0, column=0, sticky="ew", pady=(0, 12))

        controls = ttk.Frame(sel_inner, style="Surface.TFrame")
        controls.pack(fill="x")

        ttk.Label(controls, text="Шаблон:", style="Field.TLabel").pack(side="left")
        self.filler_combo = ttk.Combobox(
            controls,
            textvariable=self.filler_selected_template,
            state="readonly",
            values=list(self.forms_db.keys()),
        )
        self.filler_combo.pack(side="left", fill="x", expand=True, padx=(8, 0))
        self.filler_combo.bind("<<ComboboxSelected>>", self.on_filler_template_selected)

        card_fields, self.filler_fields_inner = self.make_card(left_frame, STRINGS["title_filler_data"])
        card_fields.grid(row=1, column=0, sticky="nsew")
        self.filler_scroll = ScrollableFrame(self.filler_fields_inner)
        self.filler_scroll.pack(fill="both", expand=True)

        right_frame = ttk.Frame(tab)
        right_frame.grid(row=0, column=1, sticky="nsew", padx=(6, 0))
        right_frame.rowconfigure(1, weight=1)
        right_frame.columnconfigure(0, weight=1)

        zoom_bar = tk.Frame(right_frame, bg=self.colors["surface_alt"], highlightthickness=1, highlightbackground=self.colors["border"])
        zoom_bar.grid(row=0, column=0, sticky="ew", pady=(0, 4))
        ttk.Button(zoom_bar, text=STRINGS["btn_zoom_out"], style="Ghost.TButton", command=lambda: self.adjust_filler_zoom(0.8)).pack(side="left", padx=4, pady=4)
        ttk.Button(zoom_bar, text=STRINGS["btn_zoom_in"], style="Ghost.TButton", command=lambda: self.adjust_filler_zoom(1.25)).pack(side="left", padx=4, pady=4)
        ttk.Button(zoom_bar, text=STRINGS["btn_zoom_fit"], style="Ghost.TButton", command=self.reset_filler_zoom).pack(side="left", padx=4, pady=4)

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
        ttk.Button(btn_row, text=STRINGS["btn_save"], style="Ghost.TButton", command=self.save_filler_result).pack(side="left", fill="x", expand=True, padx=(0, 4))
        ttk.Button(btn_row, text=STRINGS["btn_filler_print"], style="Accent.TButton", command=self.print_filler_result).pack(side="left", fill="x", expand=True, padx=(4, 0))

    def on_filler_template_selected(self, event=None):
        template_name = self.filler_selected_template.get()
        if not template_name or template_name not in self.forms_db:
            return

        template_data = self.forms_db[template_name]
        fields = template_data.get("fields", [])

        for widget in self.filler_scroll.scrollable_inner.winfo_children():
            widget.destroy()
        self.filler_entries_vars.clear()

        if not Path(template_data.get("bg_path", "")).exists():
            tk.Label(
                self.filler_scroll.scrollable_inner,
                text="⚠️ Исходник удален.",
                bg=self.colors["surface"],
                fg=self.colors["danger"],
            ).pack(pady=10)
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

    def generate_filler_image(self) -> Optional[Image.Image]:
        template_name = self.filler_selected_template.get()
        if not template_name or template_name not in self.forms_db:
            return None
        template_data = self.forms_db[template_name]
        bg_path = template_data.get("bg_path")
        if not bg_path or not Path(bg_path).exists():
            return None

        try:
            img = Image.open(bg_path).convert("RGB")
            draw = ImageDraw.Draw(img)
            for field in template_data.get("fields", []):
                text = self.filler_entries_vars.get(field.get("name"), tk.StringVar()).get()
                if not text:
                    continue
                font = self.get_safe_font(field.get("font", "default"), field.get("size", 24))
                col_hex = field.get("color", "#000000").lstrip("#")
                rgb = tuple(int(col_hex[i:i+2], 16) for i in (0, 2, 4)) if len(col_hex) == 6 else (0, 0, 0)
                draw.text((field.get("x", 0), field.get("y", 0)), text, font=font, fill=rgb)
            return img
        except Exception:
            return None

    def update_filler_preview(self):
        self.filler_current_image = self.generate_filler_image()
        self.filler_last_zoom = -1.0
        self.render_filler_canvas()

    def adjust_filler_zoom(self, factor):
        if not self.filler_current_image:
            return
        self.filler_zoom *= factor
        self.filler_zoom = max(0.1, min(self.filler_zoom, 5.0))
        self.render_filler_canvas()

    def reset_filler_zoom(self):
        if not self.filler_current_image:
            return
        self.filler_canvas.update_idletasks()
        cw, ch = self.filler_canvas.winfo_width(), self.filler_canvas.winfo_height()
        if cw <= 1:
            cw = 800
        if ch <= 1:
            ch = 800
        img_w, img_h = self.filler_current_image.size
        self.filler_zoom = min(cw / img_w, ch / img_h)
        if self.filler_zoom > 1:
            self.filler_zoom = 1.0
        self.render_filler_canvas()

    def on_filler_mouse_wheel(self, event):
        if not self.filler_current_image:
            return
        factor = 1.1 if event.delta > 0 else 0.9
        self.adjust_filler_zoom(factor)

    def render_filler_canvas(self):
        if not self.filler_current_image:
            self.filler_canvas.delete("all")
            return

        img_w, img_h = self.filler_current_image.size
        new_w = max(1, int(img_w * self.filler_zoom))
        new_h = max(1, int(img_h * self.filler_zoom))

        if self.filler_last_zoom != self.filler_zoom or getattr(self, "filler_tk_preview", None) is None:
            try:
                resample = Image.Resampling.BILINEAR
            except Exception:
                resample = Image.BILINEAR
            preview_img = self.filler_current_image.resize((new_w, new_h), resample)
            self.filler_tk_preview = ImageTk.PhotoImage(preview_img)
            self.filler_last_zoom = self.filler_zoom

        c_width = self.filler_canvas.winfo_width()
        c_height = self.filler_canvas.winfo_height()

        offset_x = max(0, (c_width - new_w) // 2)
        offset_y = max(0, (c_height - new_h) // 2)

        self.filler_canvas.configure(scrollregion=(0, 0, new_w, new_h))

        if not getattr(self, "filler_bg_item", None):
            self.filler_bg_item = self.filler_canvas.create_image(offset_x, offset_y, anchor="nw", image=self.filler_tk_preview)
        else:
            self.filler_canvas.itemconfig(self.filler_bg_item, image=self.filler_tk_preview)
            self.filler_canvas.coords(self.filler_bg_item, offset_x, offset_y)

    def save_filler_result(self):
        img = self.generate_filler_image()
        if not img:
            return
        out = filedialog.asksaveasfilename(defaultextension=".jpg", initialfile="Ready_Form.jpg")
        if out:
            img.save(out, quality=95)
            self.show_toast("Бланк сохранен.")

    def print_filler_result(self):
        img = self.generate_filler_image()
        if not img:
            return
        temp_file = CACHE_DIR / "print_temp.jpg"
        img.save(temp_file, quality=100)
        try:
            os.startfile(str(temp_file), "print")
        except Exception as e:
            self.show_toast(str(e), True)

    # ------------------------- БЛАНКИ: РЕДАКТОР -------------------------
    def build_editor_tab(self, parent_notebook):
        tab = ttk.Frame(parent_notebook, padding=12)
        tab.columnconfigure(0, weight=1)
        tab.columnconfigure(1, weight=2)
        tab.rowconfigure(0, weight=1)
        parent_notebook.add(tab, text=STRINGS["tab_editor"])

        left_outer = ttk.Frame(tab)
        left_outer.grid(row=0, column=0, sticky="nsew", padx=(0, 6))
        left_outer.rowconfigure(0, weight=1)
        left_outer.columnconfigure(0, weight=1)

        self.editor_settings_scroll = ScrollableFrame(left_outer)
        self.editor_settings_scroll.grid(row=0, column=0, sticky="nsew")
        left_frame = self.editor_settings_scroll.scrollable_inner

        card_io, io_inner = self.make_card(left_frame, STRINGS["title_editor_1"])
        card_io.pack(fill="x", pady=(0, 12))
        ttk.Button(io_inner, text=STRINGS["btn_editor_bg"], style="Secondary.TButton", command=self.load_editor_background).pack(fill="x")
        tk.Label(io_inner, textvariable=self.editor_bg_path, bg=self.colors["surface"], fg=self.colors["muted"], font=("Segoe UI", 8)).pack(anchor="w", pady=(4, 0))

        card_list, list_inner = self.make_card(left_frame, STRINGS["title_editor_2"])
        card_list.pack(fill="x", pady=(0, 12))

        btn_row = ttk.Frame(list_inner, style="Surface.TFrame")
        btn_row.pack(fill="x", pady=(0, 8))
        ttk.Button(btn_row, text=STRINGS["btn_editor_add"], style="Ghost.TButton", command=self.editor_add_field).pack(side="left", fill="x", expand=True, padx=(0, 2))
        ttk.Button(btn_row, text=STRINGS["btn_editor_dup"], style="Ghost.TButton", command=self.editor_duplicate_field).pack(side="left", fill="x", expand=True, padx=(2, 2))
        ttk.Button(btn_row, text=STRINGS["btn_editor_del"], style="Ghost.TButton", command=self.editor_delete_field).pack(side="left", fill="x", expand=True, padx=(2, 0))

        align_row = ttk.Frame(list_inner, style="Surface.TFrame")
        align_row.pack(fill="x", pady=(0, 8))
        ttk.Button(align_row, text=STRINGS["btn_editor_align"], style="Ghost.TButton", command=self.editor_align_left).pack(side="left", expand=True, fill="x", padx=(0, 4))
        ttk.Checkbutton(align_row, text="Сетка (10px)", variable=self.snap_to_grid_var).pack(side="left")

        self.editor_tree = ttk.Treeview(list_inner, columns=("name",), show="tree", height=5)
        self.editor_tree.pack(fill="x")
        self.editor_tree.bind("<<TreeviewSelect>>", self.on_editor_tree_select)

        card_props, props_inner = self.make_card(left_frame, STRINGS["title_editor_3"])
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
            if event.keysym in ("Up", "Down", "Left", "Right", "Return"):
                return
            typed = self.prop_font.get().lower()
            if not typed:
                self.editor_font_combo["values"] = self.font_names
            else:
                self.editor_font_combo["values"] = [f for f in self.font_names if typed in f]

        self.editor_font_combo.bind("<KeyRelease>", on_font_search)

        row_c = ttk.Frame(props_inner, style="Surface.TFrame")
        row_c.pack(fill="x", pady=4)
        ttk.Label(row_c, text="Цвет:", style="Field.TLabel", width=12).pack(side="left")
        self.color_preview = tk.Label(row_c, bg=self.prop_color.get(), width=3, relief="solid", bd=1)
        self.color_preview.pack(side="left", padx=(0, 4))
        ttk.Button(row_c, text="Палитра", style="Ghost.TButton", command=self.editor_pick_color).pack(side="left")

        ttk.Button(left_frame, text=STRINGS["btn_editor_save"], style="Accent.TButton", command=self.save_editor_template).pack(fill="x", pady=(12, 0))

        right_frame = ttk.Frame(tab)
        right_frame.grid(row=0, column=1, sticky="nsew", padx=(6, 0))
        right_frame.rowconfigure(1, weight=1)
        right_frame.columnconfigure(0, weight=1)

        zoom_bar = tk.Frame(right_frame, bg=self.colors["surface_alt"], highlightthickness=1, highlightbackground=self.colors["border"])
        zoom_bar.grid(row=0, column=0, sticky="ew")
        ttk.Button(zoom_bar, text=STRINGS["btn_zoom_out"], style="Ghost.TButton", command=lambda: self.adjust_zoom(0.8)).pack(side="left", padx=4, pady=4)
        ttk.Button(zoom_bar, text=STRINGS["btn_zoom_in"], style="Ghost.TButton", command=lambda: self.adjust_zoom(1.25)).pack(side="left", padx=4, pady=4)
        ttk.Button(zoom_bar, text=STRINGS["btn_zoom_fit"], style="Ghost.TButton", command=self.reset_zoom).pack(side="left", padx=4, pady=4)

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
        self.editor_canvas.bind("<ButtonRelease-1>", lambda e: self.save_state())
        self.editor_canvas.bind("<MouseWheel>", self.on_mouse_wheel)
        self.editor_canvas.bind("<Motion>", self.on_canvas_motion)

    def adjust_zoom(self, factor):
        if not self.editor_bg_image:
            return
        self.editor_zoom *= factor
        self.editor_zoom = max(0.1, min(self.editor_zoom, 5.0))
        self.render_editor_canvas()

    def reset_zoom(self):
        if not self.editor_bg_image:
            return
        self.editor_canvas.update_idletasks()
        cw, ch = self.editor_canvas.winfo_width(), self.editor_canvas.winfo_height()
        if cw <= 1:
            cw = 800
        if ch <= 1:
            ch = 800
        img_w, img_h = self.editor_bg_image.size
        self.editor_zoom = min(cw / img_w, ch / img_h)
        if self.editor_zoom > 1:
            self.editor_zoom = 1.0
        self.render_editor_canvas()

    def on_mouse_wheel(self, event):
        if not self.editor_bg_image:
            return
        factor = 1.1 if event.delta > 0 else 0.9
        self.adjust_zoom(factor)

    def load_editor_background(self):
        path = filedialog.askopenfilename(filetypes=[("Images", "*.jpg *.png *.jpeg")])
        if not path:
            return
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
        self.save_state()

    def editor_add_field(self):
        if not getattr(self, "editor_bg_image", None):
            return self.show_toast("Загрузите основу", True)
        fid = str(uuid.uuid4())
        default_f = "arial" if "arial" in self.available_fonts else list(self.available_fonts.keys())[0]

        new_field = {
            "id": fid,
            "name": f"Поле {len(self.editor_fields)+1}",
            "placeholder": "Текст",
            "x": int(self.editor_bg_image.width * 0.1),
            "y": int(self.editor_bg_image.height * 0.1) + len(self.editor_fields) * 50,
            "size": 48,
            "font": default_f,
            "color": "#000000",
        }
        self.editor_fields.append(new_field)
        self.editor_selected_id = fid
        self.save_state()
        self.update_editor_tree()
        self.editor_select_item(fid)

    def editor_delete_field(self):
        if not self.editor_selected_id:
            return
        self.editor_fields = [f for f in self.editor_fields if f["id"] != self.editor_selected_id]
        self.editor_selected_id = None
        self.save_state()
        self.update_editor_tree()
        self.clear_properties_panel()
        self.render_editor_canvas()

    def editor_duplicate_field(self):
        if not self.editor_selected_id:
            return
        field = next((f for f in self.editor_fields if f["id"] == self.editor_selected_id), None)
        if not field:
            return

        new_f = field.copy()
        new_f["id"] = str(uuid.uuid4())
        new_f["name"] = self._generate_duplicate_name(new_f["name"])
        new_f["x"] += 30
        new_f["y"] += 30

        self.editor_fields.append(new_f)
        self.editor_selected_id = new_f["id"]
        self.save_state()
        self.update_editor_tree()
        self.editor_select_item(new_f["id"])

    def editor_align_left(self):
        if not self.editor_fields:
            return
        min_x = min([f["x"] for f in self.editor_fields])
        for f in self.editor_fields:
            f["x"] = min_x
        self.save_state()
        self.render_editor_canvas()
        self.show_toast("Выровнено по левому краю")

    def update_editor_tree(self):
        self.editor_tree.unbind("<<TreeviewSelect>>")
        for i in self.editor_tree.get_children():
            self.editor_tree.delete(i)
        for f in self.editor_fields:
            self.editor_tree.insert("", "end", iid=f["id"], text=f["name"])
        if self.editor_selected_id:
            try:
                self.editor_tree.selection_set(self.editor_selected_id)
            except Exception:
                pass
        self.editor_tree.bind("<<TreeviewSelect>>", self.on_editor_tree_select)

    def on_editor_tree_select(self, event):
        sel = self.editor_tree.selection()
        if sel and sel[0] != self.editor_selected_id:
            self.editor_select_item(sel[0])

    def editor_select_item(self, fid):
        self.editor_selected_id = fid
        self.editor_tree.unbind("<<TreeviewSelect>>")
        try:
            self.editor_tree.selection_set(fid)
        except Exception:
            pass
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
        if self._updating_props or not self.editor_selected_id:
            return
        field = next((f for f in self.editor_fields if f["id"] == self.editor_selected_id), None)
        if not field:
            return

        field["name"] = self.prop_name.get()
        field["placeholder"] = self.prop_ph.get()
        try:
            field["size"] = self.prop_size.get()
        except Exception:
            pass
        field["font"] = self.prop_font.get()
        field["color"] = self.prop_color.get()
        self.color_preview.config(bg=field["color"])
        self.editor_tree.item(field["id"], text=field["name"])
        self.render_editor_canvas()

    def editor_pick_color(self):
        color_code = colorchooser.askcolor(title="Выберите цвет", initialcolor=self.prop_color.get())
        if color_code[1]:
            self.prop_color.set(color_code[1])

    def render_editor_canvas(self):
        if getattr(self, "editor_bg_image", None) is None:
            return

        img_w, img_h = self.editor_bg_image.size
        new_w = max(1, int(img_w * self.editor_zoom))
        new_h = max(1, int(img_h * self.editor_zoom))

        if self.last_zoom != self.editor_zoom or getattr(self, "editor_bg_preview_base", None) is None:
            try:
                resample = Image.Resampling.BILINEAR
            except Exception:
                resample = Image.BILINEAR
            self.editor_bg_preview_base = self.editor_bg_image.resize((new_w, new_h), resample)
            self.last_zoom = self.editor_zoom

        preview_img = self.editor_bg_preview_base.copy()
        draw = ImageDraw.Draw(preview_img)
        self.current_bboxes = {}

        for field in self.editor_fields:
            scaled_size = max(8, int(field["size"] * self.editor_zoom))
            font = self.get_safe_font(field["font"], scaled_size)
            text = field["placeholder"] or "Текст"
            col_hex = field["color"].lstrip("#")
            rgb = tuple(int(col_hex[i:i+2], 16) for i in (0, 2, 4)) if len(col_hex) == 6 else (0, 0, 0)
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

        if not getattr(self, "bg_item", None):
            self.bg_item = self.editor_canvas.create_image(self.canvas_offset_x, self.canvas_offset_y, anchor="nw", image=self.tk_preview)
        else:
            self.editor_canvas.itemconfig(self.bg_item, image=self.tk_preview)
            self.editor_canvas.coords(self.bg_item, self.canvas_offset_x, self.canvas_offset_y)

        if not getattr(self, "sel_rect_item", None):
            self.sel_rect_item = self.editor_canvas.create_rectangle(
                0, 0, 0, 0,
                outline=self.colors["selection"],
                width=2,
                dash=(4, 4),
                state="hidden",
            )
            self.sel_handle_item = self.editor_canvas.create_rectangle(
                0, 0, 0, 0,
                fill=self.colors["handle"],
                outline=self.colors["selection"],
                width=2,
                state="hidden",
            )

        if self.editor_selected_id and self.editor_selected_id in self.current_bboxes:
            bx1, by1, bx2, by2 = self.current_bboxes[self.editor_selected_id]
            cx1, cy1 = bx1 + self.canvas_offset_x, by1 + self.canvas_offset_y
            cx2, cy2 = bx2 + self.canvas_offset_x, by2 + self.canvas_offset_y

            self.editor_canvas.coords(self.sel_rect_item, cx1 - 2, cy1 - 2, cx2 + 2, cy2 + 2)
            self.editor_canvas.itemconfig(self.sel_rect_item, state="normal")

            h_size = 5
            self.editor_canvas.coords(self.sel_handle_item, cx2 - h_size, cy2 - h_size, cx2 + h_size, cy2 + h_size)
            self.editor_canvas.itemconfig(self.sel_handle_item, state="normal")
        else:
            self.editor_canvas.itemconfig(self.sel_rect_item, state="hidden")
            self.editor_canvas.itemconfig(self.sel_handle_item, state="hidden")

    def _get_original_coords(self, cx, cy):
        ox = (cx - self.canvas_offset_x) / self.editor_zoom
        oy = (cy - self.canvas_offset_y) / self.editor_zoom
        return ox, oy

    def on_canvas_motion(self, event):
        if not getattr(self, "editor_bg_preview_base", None):
            return
        cx = self.editor_canvas.canvasx(event.x)
        cy = self.editor_canvas.canvasy(event.y)

        if self.editor_selected_id and hasattr(self, "current_bboxes") and self.editor_selected_id in self.current_bboxes:
            bx1, by1, bx2, by2 = self.current_bboxes[self.editor_selected_id]
            rx2 = bx2 + self.canvas_offset_x
            ry2 = by2 + self.canvas_offset_y
            if abs(cx - rx2) <= 15 and abs(cy - ry2) <= 15:
                self.editor_canvas.config(cursor="size_nw_se")
                return

        if hasattr(self, "current_bboxes"):
            for fid, (bx1, by1, bx2, by2) in self.current_bboxes.items():
                if bx1 + self.canvas_offset_x <= cx <= bx2 + self.canvas_offset_x and by1 + self.canvas_offset_y <= cy <= by2 + self.canvas_offset_y:
                    self.editor_canvas.config(cursor="fleur")
                    return

        self.editor_canvas.config(cursor="arrow")

    def on_canvas_press(self, event):
        if not getattr(self, "editor_bg_preview_base", None):
            return
        cx = self.editor_canvas.canvasx(event.x)
        cy = self.editor_canvas.canvasy(event.y)
        self.drag_mode = "move"

        if self.editor_selected_id and hasattr(self, "current_bboxes") and self.editor_selected_id in self.current_bboxes:
            bx1, by1, bx2, by2 = self.current_bboxes[self.editor_selected_id]
            rx2, ry2 = bx2 + self.canvas_offset_x, by2 + self.canvas_offset_y
            if abs(cx - rx2) <= 15 and abs(cy - ry2) <= 15:
                self.drag_mode = "resize"
                self.drag_start_y = cy
                field = next((f for f in self.editor_fields if f["id"] == self.editor_selected_id), None)
                self.drag_start_size = field["size"] if field else 32
                return

        clicked_id = None
        if hasattr(self, "current_bboxes"):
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
        if not self.editor_selected_id or getattr(self, "editor_bg_preview_base", None) is None:
            return
        field = next((f for f in self.editor_fields if f["id"] == self.editor_selected_id), None)
        if not field:
            return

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
            nx = ox - self.drag_data["offset_x"]
            ny = oy - self.drag_data["offset_y"]

            if self.snap_to_grid_var.get():
                nx = round(nx / 10) * 10
                ny = round(ny / 10) * 10

            field["x"] = int(max(0, min(nx, self.editor_bg_image.width)))
            field["y"] = int(max(0, min(ny, self.editor_bg_image.height)))
            self.render_editor_canvas()

    def save_editor_template(self):
        if not self.editor_bg_path.get() or not self.editor_fields:
            return self.show_toast("Нет данных для сохранения", True)
        name = simpledialog.askstring("Сохранение", "Название шаблона:")
        if name and name.strip():
            self.forms_db[name.strip()] = {
                "bg_path": self.editor_bg_path.get(),
                "fields": self.editor_fields,
            }
            self.save_forms_db()
            if hasattr(self, "filler_combo"):
                self.filler_combo["values"] = list(self.forms_db.keys())
                self.filler_combo.set(name.strip())
                self.on_filler_template_selected()
            self.show_toast(f"Шаблон '{name}' сохранен.")

    # ------------------------- SMART CROP С GEN-FILL И УЛУЧШЕНИЕМ -------------------------
    def build_smart_crop_tab(self, parent_notebook):
        tab = ttk.Frame(parent_notebook, padding=12)
        tab.columnconfigure(1, weight=1)
        tab.rowconfigure(0, weight=1)
        parent_notebook.add(tab, text=STRINGS["tab_smart_crop"])

        left_card, left = self.make_card(tab, STRINGS["title_smart_crop"], STRINGS["desc_smart_crop"])
        left_card.grid(row=0, column=0, sticky="nsw", padx=(0, 12))
        
        self.build_drop_zone(left, STRINGS["drop_smart_crop"], self.on_drop_smart_crop)

        controls = ttk.Frame(left, style="Surface.TFrame")
        controls.pack(fill="x")
        controls.columnconfigure(0, weight=1)
        controls.columnconfigure(1, weight=1)

        ttk.Button(controls, text=STRINGS["btn_add_files"], style="Secondary.TButton", command=self.pick_smart_crop_files).grid(row=0, column=0, sticky="ew", padx=(0, 6), pady=(0, 8))
        ttk.Button(controls, text=STRINGS["btn_add_folder"], style="Ghost.TButton", command=self.pick_smart_crop_folder).grid(row=0, column=1, sticky="ew", pady=(0, 8))
        ttk.Button(controls, text=STRINGS["btn_clear"], style="Ghost.TButton", command=self.clear_smart_crop).grid(row=1, column=0, columnspan=2, sticky="ew")

        preset_row = ttk.Frame(left, style="Surface.TFrame")
        preset_row.pack(fill="x", pady=(16, 0))
        ttk.Label(preset_row, text=STRINGS["lbl_size"], style="Field.TLabel").pack(side="left")
        ttk.Combobox(
            preset_row,
            textvariable=self.smart_crop_preset_var,
            values=list(SMART_CROP_PRESETS.keys()),
            state="readonly",
        ).pack(side="left", fill="x", expand=True, padx=(8, 0))

        ttk.Checkbutton(left, text="Генеративная дорисовка фона (Gen Fill)", variable=self.smart_crop_gen_fill).pack(anchor="w", pady=(8, 0))
        ttk.Checkbutton(left, text="Улучшить качество (ИИ Cloudinary)", variable=self.smart_crop_enhance_quality).pack(anchor="w", pady=(2, 0))

        ttk.Button(left, text=STRINGS["btn_start"], style="Accent.TButton", command=self.run_smart_crop).pack(fill="x", pady=(16, 0))

        right_card, right = self.make_card(tab, STRINGS["title_queue"])
        right_card.grid(row=0, column=1, sticky="nsew")
        right.rowconfigure(0, weight=1)
        right.columnconfigure(0, weight=1)

        tree_wrap = ttk.Frame(right, style="Surface.TFrame")
        tree_wrap.pack(fill="both", expand=True)
        tree_wrap.columnconfigure(0, weight=1)
        tree_wrap.rowconfigure(0, weight=1)

        self.smart_crop_tree = ttk.Treeview(tree_wrap, columns=("path", "status"), show="headings")
        self.smart_crop_tree.heading("path", text=STRINGS["lbl_file"])
        self.smart_crop_tree.heading("status", text=STRINGS["lbl_status"])
        self.smart_crop_tree.column("path", width=640, anchor="w")
        self.smart_crop_tree.column("status", width=180, anchor="center")
        self.smart_crop_tree.grid(row=0, column=0, sticky="nsew")

        scrollbar = ttk.Scrollbar(tree_wrap, orient="vertical", command=self.smart_crop_tree.yview)
        scrollbar.grid(row=0, column=1, sticky="ns")
        self.smart_crop_tree.configure(yscrollcommand=scrollbar.set)

    def pick_smart_crop_files(self):
        self.add_smart_crop_paths(filedialog.askopenfilenames())

    def pick_smart_crop_folder(self):
        p = filedialog.askdirectory()
        if p:
            self.add_smart_crop_paths([p])

    def on_drop_smart_crop(self, event):
        self.add_smart_crop_paths(normalize_dropped_paths(event.data))

    def add_smart_crop_paths(self, paths):
        for p in expand_paths_for_converter(list(paths)):
            if _is_inside_smart_crop_output(Path(p)):
                continue
            if p not in self.smart_crop_files:
                self.smart_crop_files.append(p)
                self.smart_crop_tree.insert("", "end", iid=p, values=(p, STRINGS["msg_wait"]))

    def clear_smart_crop(self):
        self.smart_crop_files.clear()
        self.smart_crop_tree.delete(*self.smart_crop_tree.get_children())

    def run_smart_crop(self):
        if not self.smart_crop_files:
            return
        preset_name = self.smart_crop_preset_var.get()
        if preset_name not in SMART_CROP_PRESETS:
            return self.show_toast("Выберите корректный размер", True)
        
        self.start_task("Умная кадрировка", self._smart_crop_worker, preset_name)

    def _smart_crop_worker(self, cancel_event, preset_name):
        self._init_cloudinary()

        TARGET_DPI = 762
        w_mm, h_mm = SMART_CROP_PRESETS[preset_name]
        w_px = int(round(w_mm / 25.4 * TARGET_DPI))
        h_px = int(round(h_mm / 25.4 * TARGET_DPI))

        use_gen_fill = self.smart_crop_gen_fill.get()
        use_improve = self.smart_crop_enhance_quality.get()
        
        if use_gen_fill:
            transform_list = [{"width": w_px, "height": h_px, "crop": "pad", "background": "gen_fill"}]
        else:
            transform_list = [{"width": w_px, "height": h_px, "crop": "fill", "gravity": "auto"}]
            
        if use_improve:
            transform_list.append({"effect": "improve"})

        total = max(1, len(self.smart_crop_files))
        done = 0

        for path in list(self.smart_crop_files):
            if cancel_event.is_set():
                raise InterruptedError(STRINGS["msg_cancelled"])

            if _is_inside_smart_crop_output(Path(path)):
                self.safe_ui(self.smart_crop_tree.item, path, values=(path, "Пропущено (уже в SmartCrop)"))
                done += 1
                progress = round(done / total * 100, 2)
                self.safe_ui(self.progress_var.set, progress)
                if path in self.smart_crop_files:
                    self.smart_crop_files.remove(path)
                continue

            self.safe_ui(self.smart_crop_tree.item, path, values=(path, STRINGS["msg_process"]))
            try:
                temp_jpegs = convert_any_to_jpeg(path, str(CACHE_DIR / "smart_crop_tmp"))
                src = Path(path)
                out_dir = src.parent / f"SmartCrop_{preset_name.split()[0]}"
                quantity_dir = out_dir / _smart_crop_quantity_folder_name(src.stem)
                quantity_dir.mkdir(parents=True, exist_ok=True)

                for j_path in temp_jpegs:
                    upload_result = cloudinary.uploader.upload(
                        j_path,
                        folder="fujifilm_studio_crops",
                        transformation=transform_list,
                        format="jpg"
                    )
                    
                    result_url = upload_result.get("url")
                    if not result_url:
                        raise Exception("Cloudinary не вернул ссылку на результат")

                    img_data = requests.get(result_url, timeout=60).content
                    
                    final_name = _next_sequential_photo_name(quantity_dir, ".jpg")
                    final_path = quantity_dir / final_name
                    
                    with Image.open(io.BytesIO(img_data)) as img:
                        img.save(final_path, "JPEG", quality=95, dpi=(TARGET_DPI, TARGET_DPI))
                    
                    if "smart_crop_tmp" in j_path:
                        try: os.remove(j_path)
                        except: pass

                self.safe_ui(self.smart_crop_tree.item, path, values=(path, STRINGS["msg_done"]))
                if path in self.smart_crop_files:
                    self.smart_crop_files.remove(path)
            except Exception as e:
                print(f"Cloudinary error for {path}: {e}")
                self.safe_ui(self.smart_crop_tree.item, path, values=(path, STRINGS["msg_error"]))

            done += 1
            progress = round(done / total * 100, 2)
            self.safe_ui(self.progress_var.set, progress)

        self.safe_ui(self.progress_var.set, 0)
        self.safe_ui(self.show_toast, "Умная кадрировка завершена.")

    # ------------------------- ФОТО НА ДОКУМЕНТЫ -------------------------
    def build_doc_photo_tab(self, parent_notebook):
        tab = ttk.Frame(parent_notebook, padding=12)
        tab.columnconfigure(0, weight=1)
        tab.columnconfigure(1, weight=2)
        tab.rowconfigure(0, weight=1)
        parent_notebook.add(tab, text=STRINGS["tab_doc_photo"])

        left_card, left = self.make_card(tab, STRINGS["title_doc_photo"], STRINGS["desc_doc_photo"])
        left_card.grid(row=0, column=0, sticky="nsew", padx=(0, 12))

        self.build_drop_zone(left, STRINGS["drop_client"], self.on_drop_doc_photo, compact=True)
        ttk.Button(
            left,
            text=STRINGS["btn_choose_file"],
            style="Secondary.TButton",
            command=self.pick_doc_photo_file,
        ).pack(fill="x", pady=(0, 12))

        row_preset = ttk.Frame(left, style="Surface.TFrame")
        row_preset.pack(fill="x", pady=(0, 8))
        ttk.Label(row_preset, text=STRINGS["lbl_preset"], style="Field.TLabel").pack(side="left")
        ttk.Combobox(
            row_preset,
            textvariable=self.doc_photo_preset_var,
            values=list(DOC_PHOTO_PRESETS.keys()),
            state="readonly",
        ).pack(side="left", fill="x", expand=True, padx=(8, 0))

        row_opts = ttk.Frame(left, style="Surface.TFrame")
        row_opts.pack(fill="x", pady=(0, 10))
        ttk.Checkbutton(
            row_opts,
            text="Осветлить / белый фон",
            variable=self.doc_photo_force_white_bg,
        ).pack(side="left")

        ttk.Checkbutton(
            row_opts,
            text="Улучшить качество (ИИ Cloudinary)",
            variable=self.doc_photo_enhance_quality,
        ).pack(side="left", padx=(15, 0))

        btns = ttk.Frame(left, style="Surface.TFrame")
        btns.pack(fill="x", pady=(0, 8))
        ttk.Button(
            btns,
            text=STRINGS["btn_run_doc_crop"],
            style="Accent.TButton",
            command=self.run_doc_photo_crop,
        ).pack(side="left", fill="x", expand=True, padx=(0, 4))
        ttk.Button(
            btns,
            text=STRINGS["btn_run_doc_layout"],
            style="Ghost.TButton",
            command=self.run_doc_photo_layout,
        ).pack(side="left", fill="x", expand=True, padx=(4, 0))

        save_row = ttk.Frame(left, style="Surface.TFrame")
        save_row.pack(fill="x", pady=(0, 6))
        ttk.Button(save_row, text=STRINGS["btn_save_doc_crop"], style="Ghost.TButton", command=self.save_doc_photo_crop_as).pack(side="left", fill="x", expand=True, padx=(0, 4))
        ttk.Button(save_row, text=STRINGS["btn_save_doc_layout"], style="Ghost.TButton", command=self.save_doc_photo_sheet_as).pack(side="left", fill="x", expand=True, padx=(4, 0))

        info = tk.Label(
            left,
            text="InsightFace используется автоматически, если установлен. Иначе сработает fallback через OpenCV.",
            bg=self.colors["surface"],
            fg=self.colors["muted"],
            justify="left",
            wraplength=320,
            font=("Segoe UI", 8),
        )
        info.pack(anchor="w", pady=(10, 0))

        right = ttk.Frame(tab)
        right.grid(row=0, column=1, sticky="nsew")
        right.columnconfigure(0, weight=1)
        right.rowconfigure(0, weight=1)
        self.doc_photo_ba = BeforeAfterWidget(right)
        self.doc_photo_ba.grid(row=0, column=0, sticky="nsew")

    def pick_doc_photo_file(self):
        path = self.choose_single_file(
            self.doc_photo_source_path,
            filetypes=[("Images", "*.jpg *.jpeg *.png *.webp *.bmp")],
        )
        if path:
            try:
                self.doc_photo_source_pil = Image.open(path).convert("RGB")
                self.doc_photo_cropped_pil = None
                self.doc_photo_sheet_pil = None
                self.doc_photo_ba.set_pil_images(self.doc_photo_source_pil, None)
                self.show_toast("Фото загружено.")
            except Exception as e:
                self.show_toast(f"Ошибка загрузки: {e}", True)

    def on_drop_doc_photo(self, event):
        paths = normalize_dropped_paths(event.data)
        if not paths:
            return
        self.doc_photo_source_path.set(paths[0])
        try:
            self.doc_photo_source_pil = Image.open(paths[0]).convert("RGB")
            self.doc_photo_cropped_pil = None
            self.doc_photo_sheet_pil = None
            self.doc_photo_ba.set_pil_images(self.doc_photo_source_pil, None)
        except Exception as e:
            self.show_toast(f"Ошибка загрузки: {e}", True)

    def run_doc_photo_crop(self):
        if not self.require_path(self.doc_photo_source_path, "Выберите фото для документа."):
            return
        self.start_task(
            "Авто-кроп документа",
            self._doc_photo_crop_worker,
            self.doc_photo_source_path.get(),
            self.doc_photo_preset_var.get(),
            self.doc_photo_force_white_bg.get(),
            self.doc_photo_enhance_quality.get(),
        )

    def _doc_photo_crop_worker(self, cancel_event, src_path, preset_name, force_white_bg, enhance_quality):
        img = Image.open(src_path).convert("RGB")
        cropped = crop_doc_photo(img, preset_name, force_white_bg=force_white_bg)

        if enhance_quality:
            self.safe_ui(self.set_status, "ИИ-улучшение качества через Cloudinary...")
            try:
                self._init_cloudinary()
                with tempfile.NamedTemporaryFile(suffix=".jpg", delete=False) as tmp:
                    cropped.save(tmp.name, "JPEG", quality=100)
                    tmp_path = tmp.name

                upload_result = cloudinary.uploader.upload(
                    tmp_path,
                    transformation=[{"effect": "improve"}],
                    format="jpg"
                )
                
                result_url = upload_result.get("url")
                if result_url:
                    img_data = requests.get(result_url, timeout=60).content
                    cropped = Image.open(io.BytesIO(img_data)).convert("RGB")
                    dpi = DOC_PHOTO_PRESETS[preset_name]["dpi"]
                    cropped.info["dpi"] = (dpi, dpi)
                
                os.remove(tmp_path)
            except Exception as e:
                print(f"Ошибка ИИ-улучшения: {e}")

        cropped_path = save_doc_photo(cropped, src_path, preset_name, suffix="cropped")

        self.safe_ui(setattr, self, "doc_photo_source_pil", img)
        self.safe_ui(setattr, self, "doc_photo_cropped_pil", cropped)
        self.safe_ui(self.doc_photo_cropped_path.set, cropped_path)
        self.safe_ui(self.doc_photo_ba.set_pil_images, img, cropped)
        msg = "Авто-кроп готов (+ИИ улучшение)" if enhance_quality else f"Авто-кроп готов: {preset_name}"
        self.safe_ui(self.show_toast, msg)

    def run_doc_photo_layout(self):
        if self.doc_photo_cropped_pil is None:
            if not self.require_path(self.doc_photo_source_path, "Сначала загрузите фото."):
                return
            self.run_doc_photo_crop()
            self.show_toast("Сначала будет выполнен авто-кроп.", False)
            return

        self.start_task(
            "Раскладка 10x15",
            self._doc_photo_layout_worker,
            self.doc_photo_source_path.get(),
            self.doc_photo_preset_var.get(),
        )

    def _doc_photo_layout_worker(self, cancel_event, src_path, preset_name):
        if self.doc_photo_cropped_pil is None:
            raise ValueError("Нет подготовленного кропа")

        sheet = layout_doc_photos_on_10x15(self.doc_photo_cropped_pil, preset_name)
        sheet_path = save_layout_10x15(sheet, src_path, preset_name)

        self.safe_ui(setattr, self, "doc_photo_sheet_pil", sheet)
        self.safe_ui(self.doc_photo_sheet_path.set, sheet_path)
        self.safe_ui(self.doc_photo_ba.set_pil_images, self.doc_photo_cropped_pil, sheet)
        self.safe_ui(self.show_toast, "Лист 10x15 подготовлен.")

    def save_doc_photo_crop_as(self):
        if self.doc_photo_cropped_pil is None:
            return self.show_toast("Нет кропа для сохранения.", True)
        out = filedialog.asksaveasfilename(defaultextension=".jpg", initialfile="doc_photo_crop.jpg")
        if out:
            dpi = DOC_PHOTO_PRESETS[self.doc_photo_preset_var.get()]["dpi"]
            self.doc_photo_cropped_pil.save(out, "JPEG", quality=95, dpi=(dpi, dpi))
            self.show_toast("Кроп сохранён.")

    def save_doc_photo_sheet_as(self):
        if self.doc_photo_sheet_pil is None:
            return self.show_toast("Нет листа 10x15 для сохранения.", True)
        out = filedialog.asksaveasfilename(defaultextension=".jpg", initialfile="doc_photo_10x15.jpg")
        if out:
            dpi = DOC_PHOTO_PRESETS[self.doc_photo_preset_var.get()]["dpi"]
            self.doc_photo_sheet_pil.save(out, "JPEG", quality=95, dpi=(dpi, dpi))
            self.show_toast("Лист 10x15 сохранён.")

    # ------------------------- ИИ-РЕТУШЬ -------------------------
    def build_retouch_tab(self, parent_notebook):
        tab = ttk.Frame(parent_notebook, padding=12)
        tab.columnconfigure(0, weight=1)
        tab.columnconfigure(1, weight=2)
        tab.rowconfigure(0, weight=1)
        parent_notebook.add(tab, text=STRINGS["tab_retouch"])

        left_card, left = self.make_card(tab, STRINGS["title_retouch"])
        left_card.grid(row=0, column=0, sticky="nsew", padx=(0, 12))

        self.build_drop_zone(left, STRINGS["drop_general"], self.on_drop_retouch, compact=True)
        ttk.Button(left, text=STRINGS["btn_choose_file"], style="Secondary.TButton", command=self.pick_retouch_file).pack(fill="x", pady=(0, 12))

        preset_row = ttk.Frame(left, style="Surface.TFrame")
        preset_row.pack(fill="x", pady=(0, 6))
        ttk.Label(preset_row, text=STRINGS["lbl_preset"], style="Field.TLabel").pack(side="left")
        self.combo_retouch_preset = ttk.Combobox(
            preset_row,
            textvariable=self.current_preset_var,
            values=list(self.presets.keys()),
            state="readonly",
        )
        self.combo_retouch_preset.pack(side="left", fill="x", expand=True, padx=(8, 0))
        self.combo_retouch_preset.bind("<<ComboboxSelected>>", self.sync_preset_ui)

        ttk.Label(left, text=STRINGS["lbl_prompt"], style="Field.TLabel").pack(anchor="w")
        self.retouch_prompt_text = tk.Text(left, height=4, font=("Segoe UI", 9))
        self.retouch_prompt_text.pack(fill="x", pady=(0, 6))
        self.retouch_prompt_text.insert("1.0", self.presets.get(self.current_preset_var.get(), "Professional high-end skin retouching..."))

        actions = ttk.Frame(left, style="Surface.TFrame")
        actions.pack(fill="x")
        ttk.Button(actions, text=STRINGS["btn_save_preset"], style="Ghost.TButton", command=lambda: self.save_preset_dialog(self.retouch_prompt_text)).pack(side="left", fill="x", expand=True, padx=(0, 4))
        ttk.Button(actions, text=STRINGS["btn_run_retouch"], style="Accent.TButton", command=self.run_retouch).pack(side="left", fill="x", expand=True, padx=(4, 0))

        bg_actions = ttk.Frame(left, style="Surface.TFrame")
        bg_actions.pack(fill="x", pady=(8, 0))
        ttk.Button(bg_actions, text=STRINGS["btn_run_bg_rm"], style="Secondary.TButton", command=self.run_bg_removal).pack(fill="x")

        right = ttk.Frame(tab)
        right.grid(row=0, column=1, sticky="nsew")
        self.retouch_ba = BeforeAfterWidget(right)
        self.retouch_ba.pack(fill="both", expand=True)

    def pick_retouch_file(self):
        path = self.choose_single_file(self.retouch_file_path, filetypes=[("Images", "*.jpg *.png *.webp *.jpeg")])
        if path:
            self.retouch_ba.set_images(path, None)

    def on_drop_retouch(self, event):
        paths = normalize_dropped_paths(event.data)
        if paths:
            self.retouch_file_path.set(paths[0])
            self.retouch_ba.set_images(paths[0], None)

    def run_retouch(self):
        if not self.require_path(self.retouch_file_path, "Выберите фото."):
            return
        prompt = self.retouch_prompt_text.get("1.0", "end").strip()
        self.start_task("Ретушь фото", self._retouch_worker, self.retouch_file_path.get(), prompt)

    def _retouch_worker(self, cancel_event, path, prompt):
        out = retouch_image_fal(path, prompt, self.get_fal_key())
        self.safe_ui(self.retouch_ba.set_images, path, out)
        self.safe_ui(self.show_toast, "Ретушь завершена!")

    def run_bg_removal(self):
        if not self.require_path(self.retouch_file_path, "Выберите фото."):
            return
        self.start_task("Удаление фона", self._bg_removal_worker, self.retouch_file_path.get())

    def _bg_removal_worker(self, cancel_event, path):
        self._init_cloudinary()
        upload_result = cloudinary.uploader.upload(path, background_removal="cloudinary_ai")
        result_url = upload_result.get("url")
        
        if not result_url:
            raise Exception("Cloudinary не вернул ссылку на результат")

        img_data = requests.get(result_url, timeout=60).content
        out_path = str(Path(path).parent / f"nobg_{Path(path).name}")
        
        with open(out_path, "wb") as f:
            f.write(img_data)
            
        self.safe_ui(self.retouch_ba.set_images, path, out_path)
        self.safe_ui(self.show_toast, "Фон успешно удалён!")

    # ------------------------- ИИ-КОСТЮМЕР -------------------------
    def build_wardrobe_tab(self, parent_notebook):
        tab = ttk.Frame(parent_notebook, padding=12)
        tab.columnconfigure(0, weight=1)
        tab.columnconfigure(1, weight=2)
        tab.rowconfigure(0, weight=1)
        parent_notebook.add(tab, text=STRINGS["tab_wardrobe"])

        left_card, left = self.make_card(tab, STRINGS["title_wardrobe_setup"])
        left_card.grid(row=0, column=0, sticky="nsew", padx=(0, 12))

        ttk.Label(left, text=STRINGS["title_wardrobe_1"], style="SectionTitle.TLabel").pack(anchor="w", pady=(0, 6))
        self.build_drop_zone(left, STRINGS["drop_client"], self.on_drop_person_wardrobe, compact=True)
        ttk.Button(left, text=STRINGS["btn_choose_file"], style="Secondary.TButton", command=self.pick_person_wardrobe).pack(fill="x", pady=(0, 16))

        ttk.Label(left, text=STRINGS["title_wardrobe_2"], style="SectionTitle.TLabel").pack(anchor="w", pady=(0, 6))
        bank_controls = ttk.Frame(left, style="Surface.TFrame")
        bank_controls.pack(fill="both", expand=True, pady=(0, 12))

        cat_frame = ttk.Frame(bank_controls, style="Surface.TFrame")
        cat_frame.pack(fill="x", pady=(0, 8))
        ttk.Label(cat_frame, text=STRINGS["lbl_category"], style="Field.TLabel").pack(side="left")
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
        ttk.Label(prompt_top, text=STRINGS["lbl_prompt"], style="Field.TLabel").pack(side="left")

        self.wardrobe_prompt_text = tk.Text(left, height=3, font=("Segoe UI", 9))
        self.wardrobe_prompt_text.pack(fill="x", pady=(0, 6))
        self.wardrobe_prompt_text.insert("1.0", "Realistically composite the uniform onto the person. Preserve body proportions and facial identity.")

        ttk.Button(left, text=STRINGS["btn_run_wardrobe"], style="Accent.TButton", command=self.run_wardrobe).pack(fill="x")

        previews = ttk.Frame(tab)
        previews.grid(row=0, column=1, sticky="nsew")
        previews.columnconfigure(0, weight=1)
        previews.columnconfigure(1, weight=1)
        previews.rowconfigure(0, weight=0)
        previews.rowconfigure(1, weight=1)

        src_frame, self.wardrobe_person_preview = self.make_preview_panel(previews, STRINGS["preview_wardrobe_person"])
        src_frame.grid(row=0, column=0, sticky="nsew", padx=(0, 6), pady=(0, 6))

        uni_frame, self.wardrobe_uniform_preview = self.make_preview_panel(previews, STRINGS["preview_wardrobe_uniform"])
        uni_frame.grid(row=0, column=1, sticky="nsew", padx=(6, 0), pady=(0, 6))

        self.wardrobe_ba = BeforeAfterWidget(previews)
        self.wardrobe_ba.grid(row=1, column=0, columnspan=2, sticky="nsew")

    def pick_person_wardrobe(self):
        path = self.choose_single_file(
            self.wardrobe_person_path,
            preview_label=self.wardrobe_person_preview,
            filetypes=[("Images", "*.jpg *.png *.webp *.jpeg")],
        )
        if path:
            self.show_toast("Фото клиента загружено.")

    def on_drop_person_wardrobe(self, event):
        paths = normalize_dropped_paths(event.data)
        if paths:
            self.wardrobe_person_path.set(paths[0])
            self.show_preview(paths[0], self.wardrobe_person_preview)

    def scan_wardrobe_bank(self, bank_dir_path: str):
        self.wardrobe_categories.clear()
        base_path = Path(bank_dir_path)
        if not base_path.is_dir():
            return

        for cat_dir in base_path.iterdir():
            if cat_dir.is_dir():
                clothes = [p for p in cat_dir.iterdir() if p.is_file() and p.suffix.lower() in SUPPORTED_IMAGE_SUFFIXES]
                if clothes:
                    self.wardrobe_categories[cat_dir.name] = sorted(clothes, key=lambda x: x.name)

        categories = list(self.wardrobe_categories.keys())
        self.combo_wardrobe_cat["values"] = categories
        if categories:
            self.wardrobe_current_category.set(categories[0])
            self.on_wardrobe_category_select()
            self.show_toast(f"Банк форм загружен. Категорий: {len(categories)}")

    def on_wardrobe_category_select(self, event=None):
        cat = self.wardrobe_current_category.get()
        items = self.wardrobe_categories.get(cat, [])

        for widget in self.gallery_inner.winfo_children():
            widget.destroy()
        self.wardrobe_thumbnails.clear()

        if not items:
            return

        col, row = 0, 0
        for path in items:
            try:
                img = Image.open(path)
                img.thumbnail((80, 80))
                ph = ImageTk.PhotoImage(img)
                self.wardrobe_thumbnails.append(ph)

                btn = tk.Button(
                    self.gallery_inner,
                    image=ph,
                    bg=self.colors["surface"],
                    relief="flat",
                    cursor="hand2",
                    command=lambda p=path: self._select_uniform_from_gallery(p),
                )
                btn.grid(row=row, column=col, padx=6, pady=(6, 0))

                lbl = tk.Label(
                    self.gallery_inner,
                    text=path.stem[:12],
                    bg=self.colors["surface_alt"],
                    fg=self.colors["text"],
                    font=("Segoe UI", 8),
                )
                lbl.grid(row=row + 1, column=col, padx=6, pady=(0, 6))

                col += 1
                if col > 2:
                    col = 0
                    row += 2
            except Exception:
                pass

        if items:
            self._select_uniform_from_gallery(items[0])

    def _select_uniform_from_gallery(self, path):
        self.wardrobe_selected_uniform_path.set(str(path))
        self.show_preview(str(path), self.wardrobe_uniform_preview)

    def run_wardrobe(self):
        if not self.require_path(self.wardrobe_person_path, "Загрузите фото человека."):
            return
        if not self.require_path(self.wardrobe_selected_uniform_path, "Выберите форму."):
            return
        prompt = self.wardrobe_prompt_text.get("1.0", "end").strip()
        self.start_task(
            "Слияние формы",
            self._wardrobe_worker,
            self.wardrobe_person_path.get(),
            self.wardrobe_selected_uniform_path.get(),
            prompt,
        )

    def _wardrobe_worker(self, cancel_event, person_path, uniform_path, prompt):
        out = composite_uniform_fal(person_path, uniform_path, prompt, self.get_fal_key())
        self.safe_ui(self.wardrobe_ba.set_images, person_path, out)
        self.safe_ui(self.show_toast, "Монтаж формы завершен!")

    # ------------------------- UPSCALE И CLOUDINARY IMPROVE -------------------------
    def build_upscale_tab(self, parent_notebook):
        tab = ttk.Frame(parent_notebook, padding=12)
        tab.columnconfigure(0, weight=1)
        tab.columnconfigure(1, weight=2)
        tab.rowconfigure(0, weight=1)
        parent_notebook.add(tab, text=STRINGS["tab_upscale"])

        left_card, left = self.make_card(tab, STRINGS["title_upscale"])
        left_card.grid(row=0, column=0, sticky="nsew", padx=(0, 12))

        self.build_drop_zone(left, STRINGS["drop_general"], self.on_drop_upscale, compact=True)
        ttk.Button(left, text=STRINGS["btn_choose_file"], style="Secondary.TButton", command=self.pick_upscale_file).pack(fill="x", pady=(0, 12))

        ttk.Label(left, text=STRINGS["lbl_model"], style="Field.TLabel").pack(anchor="w")
        ttk.Combobox(left, textvariable=self.upscale_model_var, values=["ESRGAN", "Clarity", "Cloudinary AI Improve"], state="readonly").pack(fill="x", pady=(6, 10))

        ttk.Label(left, text=STRINGS["lbl_scale"], style="Field.TLabel").pack(anchor="w")
        ttk.Combobox(left, textvariable=self.up_scale_var, values=["2", "3", "4"], state="readonly", width=8).pack(fill="x", pady=(6, 10))

        ttk.Button(left, text=STRINGS["btn_run_upscale"], style="Accent.TButton", command=self.run_up).pack(fill="x")

        right = ttk.Frame(tab)
        right.grid(row=0, column=1, sticky="nsew")
        self.upscale_ba = BeforeAfterWidget(right)
        self.upscale_ba.pack(fill="both", expand=True)

    def pick_upscale_file(self):
        path = self.choose_single_file(self.upscale_file_path)
        if path:
            self.upscale_ba.set_images(path, None)

    def on_drop_upscale(self, event):
        paths = normalize_dropped_paths(event.data)
        if paths:
            self.upscale_file_path.set(paths[0])
            self.upscale_ba.set_images(paths[0], None)

    def run_up(self):
        if not self.require_path(self.upscale_file_path, "Выберите изображение."):
            return
        self.start_task("Апскейл / Улучшение", self._up_worker, self.upscale_file_path.get())

    def _up_worker(self, cancel_event, path):
        src = Path(path)
        out_dir = src.parent / "upscaled"
        out_dir.mkdir(exist_ok=True)
        scale = float(self.up_scale_var.get())
        model = self.upscale_model_var.get()

        if model == "Cloudinary AI Improve":
            self._init_cloudinary()
            img = Image.open(path)
            w, h = img.size
            new_w = int(w * scale)
            res = cloudinary.uploader.upload(
                str(path),
                transformation=[
                    {"width": new_w, "crop": "scale"},
                    {"effect": "improve"}
                ],
                format="jpg"
            )
            image_url = res.get("url")
            if not image_url: raise Exception("Не удалось получить результат из Cloudinary")
            
            img_res = requests.get(image_url, timeout=120)
            out_path = out_dir / f"{src.stem}_improved_x{int(scale)}.jpg"
            with open(out_path, "wb") as f:
                f.write(img_res.content)
        else:
            image_uri = f"data:image/jpeg;base64,{encode_image_b64(path)}"
            if model == "Clarity":
                endpoint = FAL_CLARITY_MODEL_ID
                payload = {"image_url": image_uri, "prompt": "masterpiece", "upscale_factor": scale}
            else:
                endpoint = FAL_ESRGAN_MODEL_ID
                payload = {"image_url": image_uri, "scale": scale, "output_format": "png"}

            res = fal_submit_and_wait(endpoint, payload, self.get_fal_key(), cancel_event=cancel_event)
            image_url = res.get("image", {}).get("url") or res.get("images", [{}])[0].get("url") or res.get("url")
            if not image_url:
                raise Exception("Не удалось получить результат апскейла")

            img_res = requests.get(image_url, timeout=120)
            out_path = out_dir / f"{src.stem}_{model.lower()}_x{int(scale)}.png"
            with open(out_path, "wb") as f:
                f.write(img_res.content)

        self.safe_ui(self.upscale_ba.set_images, path, str(out_path))
        self.safe_ui(self.show_toast, "Обработка завершена!")

    # ------------------------- CONVERTER -------------------------
    def build_converter_tab(self, parent_notebook):
        tab = ttk.Frame(parent_notebook, padding=12)
        tab.columnconfigure(1, weight=1)
        tab.rowconfigure(0, weight=1)
        parent_notebook.add(tab, text=STRINGS["tab_converter"])

        left_card, left = self.make_card(tab, STRINGS["title_converter"])
        left_card.grid(row=0, column=0, sticky="nsw", padx=(0, 12))
        self.build_drop_zone(left, STRINGS["drop_converter"], self.on_drop_converter)

        controls = ttk.Frame(left, style="Surface.TFrame")
        controls.pack(fill="x")
        controls.columnconfigure(0, weight=1)
        controls.columnconfigure(1, weight=1)

        ttk.Button(controls, text=STRINGS["btn_add_files"], style="Secondary.TButton", command=self.pick_converter_files).grid(row=0, column=0, sticky="ew", padx=(0, 6), pady=(0, 8))
        ttk.Button(controls, text=STRINGS["btn_add_folder"], style="Ghost.TButton", command=self.pick_converter_folder).grid(row=0, column=1, sticky="ew", pady=(0, 8))
        ttk.Button(controls, text=STRINGS["btn_clear"], style="Ghost.TButton", command=self.clear_converter).grid(row=1, column=0, columnspan=2, sticky="ew")

        ttk.Button(left, text=STRINGS["btn_start"], style="Accent.TButton", command=self.run_conv).pack(fill="x", pady=(16, 0))

        right_card, right = self.make_card(tab, STRINGS["title_queue"])
        right_card.grid(row=0, column=1, sticky="nsew")
        right.rowconfigure(0, weight=1)
        right.columnconfigure(0, weight=1)

        tree_wrap = ttk.Frame(right, style="Surface.TFrame")
        tree_wrap.pack(fill="both", expand=True)
        tree_wrap.columnconfigure(0, weight=1)
        tree_wrap.rowconfigure(0, weight=1)

        self.conv_tree = ttk.Treeview(tree_wrap, columns=("path", "status"), show="headings")
        self.conv_tree.heading("path", text=STRINGS["lbl_file"])
        self.conv_tree.heading("status", text=STRINGS["lbl_status"])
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
        if p:
            self.add_converter_paths([p])

    def on_drop_converter(self, event):
        self.add_converter_paths(normalize_dropped_paths(event.data))

    def add_converter_paths(self, paths):
        for p in expand_paths_for_converter(list(paths)):
            if p not in self.converter_files:
                self.converter_files.append(p)
                self.conv_tree.insert("", "end", iid=p, values=(p, STRINGS["msg_wait"]))

    def clear_converter(self):
        self.converter_files.clear()
        self.conv_tree.delete(*self.conv_tree.get_children())

    def run_conv(self):
        if not self.converter_files:
            return
        self.start_task("Конвертация", self._conv_worker)

    def _conv_worker(self, cancel_event):
        total = max(1, len(self.converter_files))
        done = 0

        for path in list(self.converter_files):
            if cancel_event.is_set():
                raise InterruptedError(STRINGS["msg_cancelled"])

            self.safe_ui(self.conv_tree.item, path, values=(path, STRINGS["msg_process"]))
            try:
                convert_any_to_jpeg(path)
                self.safe_ui(self.conv_tree.item, path, values=(path, STRINGS["msg_done"]))
                if path in self.converter_files:
                    self.converter_files.remove(path)
            except Exception:
                self.safe_ui(self.conv_tree.item, path, values=(path, STRINGS["msg_error"]))

            done += 1
            progress = round(done / total * 100, 2)
            self.safe_ui(self.progress_var.set, progress)

        self.safe_ui(self.progress_var.set, 0)
        self.safe_ui(self.show_toast, "Конвертация завершена.")

    # ------------------------- FONT DETECTION -------------------------
    def build_font_tab(self, parent_notebook):
        tab = ttk.Frame(parent_notebook, padding=12)
        tab.columnconfigure(0, weight=0)
        tab.columnconfigure(1, weight=1)
        tab.rowconfigure(0, weight=1)
        parent_notebook.add(tab, text=STRINGS["tab_fonts"])

        left_card, left = self.make_card(tab, STRINGS["title_font"], STRINGS["desc_font"])
        left_card.grid(row=0, column=0, sticky="nsw", padx=(0, 12))

        self.build_drop_zone(left, STRINGS["drop_general"], self.on_drop_font, compact=True)
        ttk.Button(left, text=STRINGS["btn_choose_file"], style="Secondary.TButton", command=self.pick_font_file).pack(fill="x", pady=(0, 12))
        ttk.Button(left, text=STRINGS["btn_run_font"], style="Accent.TButton", command=self.run_font_detection).pack(fill="x", pady=(0, 8))

        preview_frame, self.font_source_preview = self.make_preview_panel(left, "Исходник")
        preview_frame.pack(fill="both", expand=True, pady=(12, 0))

        right_card, right = self.make_card(tab, STRINGS["title_font_result"])
        right_card.grid(row=0, column=1, sticky="nsew")
        right.rowconfigure(0, weight=1)
        right.columnconfigure(0, weight=1)

        text_wrap = tk.Frame(right, bg=self.colors["surface"], highlightthickness=1, highlightbackground=self.colors["border"])
        text_wrap.pack(fill="both", expand=True)
        self.font_text_result = tk.Text(
            text_wrap,
            wrap="word",
            bd=0,
            relief="flat",
            bg=self.colors["surface"],
            fg=self.colors["text"],
            font=("Segoe UI", 10),
            padx=14,
            pady=14,
        )
        self.font_text_result.pack(fill="both", expand=True)

    def pick_font_file(self):
        self.choose_single_file(self.font_file_path, preview_label=self.font_source_preview)

    def on_drop_font(self, event):
        paths = normalize_dropped_paths(event.data)
        if paths:
            self.font_file_path.set(paths[0])
            self.show_preview(paths[0], self.font_source_preview)

    def run_font_detection(self):
        if not self.require_path(self.font_file_path, "Выберите изображение."):
            return
        self.font_text_result.delete("1.0", "end")
        self.start_task("Поиск шрифта", self._font_worker, self.font_file_path.get())

    def _font_worker(self, cancel_event, path):
        res = detect_font_candidates(
            path,
            api_key=self.get_api_key(),
            base_url=self.base_url.get().strip(),
            model=FONT_MODEL,
        )
        self.safe_ui(lambda: (self.font_text_result.delete("1.0", "end"), self.font_text_result.insert("1.0", res)))

    # ------------------------- OCR -------------------------
    def build_ocr_tab(self, parent_notebook):
        tab = ttk.Frame(parent_notebook, padding=12)
        tab.columnconfigure(0, weight=0)
        tab.columnconfigure(1, weight=1)
        tab.rowconfigure(0, weight=1)
        parent_notebook.add(tab, text=STRINGS["tab_ocr"])

        left_card, left = self.make_card(tab, STRINGS["title_ocr"], STRINGS["desc_ocr"])
        left_card.grid(row=0, column=0, sticky="nsw", padx=(0, 12))
        self.build_drop_zone(left, STRINGS["drop_file"], self.on_drop_ocr, compact=True)
        ttk.Button(left, text=STRINGS["btn_choose_file"], style="Secondary.TButton", command=lambda: self.choose_single_file(self.ocr_file_path)).pack(fill="x", pady=(0, 12))
        ttk.Button(left, text=STRINGS["btn_start"], style="Accent.TButton", command=self.run_ocr).pack(fill="x", pady=(0, 8))

        right_card, right = self.make_card(tab, "Результат")
        right_card.grid(row=0, column=1, sticky="nsew")
        right.rowconfigure(0, weight=1)
        right.columnconfigure(0, weight=1)

        text_wrap = tk.Frame(right, bg=self.colors["surface"])
        text_wrap.pack(fill="both", expand=True)
        self.ocr_text = tk.Text(text_wrap, wrap="word", font=("Segoe UI", 10))
        self.ocr_text.pack(fill="both", expand=True)

    def on_drop_ocr(self, event):
        paths = normalize_dropped_paths(event.data)
        if paths:
            self.ocr_file_path.set(paths[0])

    def run_ocr(self):
        if not self.require_path(self.ocr_file_path, "Выберите файл."):
            return
        self.start_task("OCR", self._ocr_worker, self.ocr_file_path.get())

    def _ocr_worker(self, cancel_event, path):
        text, docx_path = ocr_file(
            path,
            api_key=self.get_api_key(),
            base_url=self.base_url.get().strip(),
            model=OCR_MODEL,
            save_docx=True,
        )
        self.safe_ui(lambda: (self.ocr_text.delete("1.0", "end"), self.ocr_text.insert("1.0", text or "")))
        if docx_path:
            self.safe_ui(self.show_toast, f"OCR завершен. DOCX: {Path(docx_path).name}")

    # ------------------------- BATCH: РЕТУШЬ / АПСКЕЙЛ -------------------------
    def build_batch_tab(self, parent_notebook):
        tab = ttk.Frame(parent_notebook, padding=12)
        tab.columnconfigure(0, weight=1)
        tab.columnconfigure(1, weight=1)
        tab.rowconfigure(0, weight=1)
        parent_notebook.add(tab, text=STRINGS["tab_batch"])

        # Left: batch retouch
        left_card, left = self.make_card(tab, STRINGS["title_batch_retouch"], STRINGS["desc_batch"])
        left_card.grid(row=0, column=0, sticky="nsew", padx=(0, 6))

        self.build_drop_zone(left, STRINGS["drop_folder"], self.on_drop_batch_retouch, compact=True)

        row1 = ttk.Frame(left, style="Surface.TFrame")
        row1.pack(fill="x", pady=(0, 8))
        ttk.Button(row1, text=STRINGS["btn_add_files"], style="Secondary.TButton", command=self.pick_batch_retouch_files).pack(side="left", fill="x", expand=True, padx=(0, 4))
        ttk.Button(row1, text=STRINGS["btn_add_folder"], style="Ghost.TButton", command=self.pick_batch_retouch_folder).pack(side="left", fill="x", expand=True, padx=(4, 0))

        ttk.Label(left, text=STRINGS["lbl_prompt"], style="Field.TLabel").pack(anchor="w")
        self.batch_retouch_prompt = tk.Text(left, height=4, font=("Segoe UI", 9))
        self.batch_retouch_prompt.pack(fill="x", pady=(0, 8))
        self.batch_retouch_prompt.insert("1.0", self.presets.get("Ретушь (Базовая)", "Professional high-end skin retouching..."))

        self.batch_retouch_list = tk.Listbox(left, height=12)
        self.batch_retouch_list.pack(fill="both", expand=True, pady=(0, 8))

        row2 = ttk.Frame(left, style="Surface.TFrame")
        row2.pack(fill="x")
        ttk.Button(row2, text=STRINGS["btn_clear_list"], style="Ghost.TButton", command=self.clear_batch_retouch).pack(side="left", fill="x", expand=True, padx=(0, 4))
        ttk.Button(row2, text=STRINGS["btn_run_batch_retouch"], style="Accent.TButton", command=self.run_batch_retouch).pack(side="left", fill="x", expand=True, padx=(4, 0))

        # Right: batch upscale
        right_card, right = self.make_card(tab, STRINGS["title_batch_upscale"], "Очередь улетает по одному файлу.")
        right_card.grid(row=0, column=1, sticky="nsew", padx=(6, 0))

        self.build_drop_zone(right, STRINGS["drop_folder"], self.on_drop_batch_upscale, compact=True)

        row3 = ttk.Frame(right, style="Surface.TFrame")
        row3.pack(fill="x", pady=(0, 8))
        ttk.Button(row3, text=STRINGS["btn_add_files"], style="Secondary.TButton", command=self.pick_batch_upscale_files).pack(side="left", fill="x", expand=True, padx=(0, 4))
        ttk.Button(row3, text=STRINGS["btn_add_folder"], style="Ghost.TButton", command=self.pick_batch_upscale_folder).pack(side="left", fill="x", expand=True, padx=(4, 0))

        form = ttk.Frame(right, style="Surface.TFrame")
        form.pack(fill="x", pady=(0, 8))
        ttk.Label(form, text=STRINGS["lbl_model"], style="Field.TLabel").grid(row=0, column=0, sticky="w")
        ttk.Combobox(form, textvariable=self.upscale_model_var, values=["ESRGAN", "Clarity"], state="readonly").grid(row=0, column=1, sticky="ew", padx=(8, 0))
        ttk.Label(form, text=STRINGS["lbl_scale"], style="Field.TLabel").grid(row=1, column=0, sticky="w", pady=(8, 0))
        ttk.Combobox(form, textvariable=self.up_scale_var, values=["2", "3", "4"], state="readonly").grid(row=1, column=1, sticky="ew", padx=(8, 0), pady=(8, 0))
        form.columnconfigure(1, weight=1)

        self.batch_upscale_list = tk.Listbox(right, height=12)
        self.batch_upscale_list.pack(fill="both", expand=True, pady=(0, 8))

        row4 = ttk.Frame(right, style="Surface.TFrame")
        row4.pack(fill="x")
        ttk.Button(row4, text=STRINGS["btn_clear_list"], style="Ghost.TButton", command=self.clear_batch_upscale).pack(side="left", fill="x", expand=True, padx=(0, 4))
        ttk.Button(row4, text=STRINGS["btn_run_batch_upscale"], style="Accent.TButton", command=self.run_batch_upscale).pack(side="left", fill="x", expand=True, padx=(4, 0))

    def refresh_batch_lists(self):
        if hasattr(self, "batch_retouch_list"):
            self.batch_retouch_list.delete(0, "end")
            for p in self.batch_retouch_files:
                self.batch_retouch_list.insert("end", p)
        if hasattr(self, "batch_upscale_list"):
            self.batch_upscale_list.delete(0, "end")
            for p in self.batch_upscale_files:
                self.batch_upscale_list.insert("end", p)

    def pick_batch_retouch_files(self):
        files = filedialog.askopenfilenames(filetypes=[("Images", "*.jpg *.jpeg *.png *.webp *.bmp")])
        self.batch_retouch_files.extend([p for p in files if p not in self.batch_retouch_files])
        self.refresh_batch_lists()

    def pick_batch_retouch_folder(self):
        folder = filedialog.askdirectory()
        if folder:
            for p in expand_paths_for_images([folder]):
                if p not in self.batch_retouch_files:
                    self.batch_retouch_files.append(p)
            self.refresh_batch_lists()

    def on_drop_batch_retouch(self, event):
        paths = normalize_dropped_paths(event.data)
        for p in expand_paths_for_images(paths):
            if p not in self.batch_retouch_files:
                self.batch_retouch_files.append(p)
        self.refresh_batch_lists()

    def clear_batch_retouch(self):
        self.batch_retouch_files.clear()
        self.refresh_batch_lists()

    def run_batch_retouch(self):
        if not self.batch_retouch_files:
            return self.show_toast("Список batch-ретуши пуст.", True)
        prompt = self.batch_retouch_prompt.get("1.0", "end").strip()
        self.start_task("Batch ретушь", self._batch_retouch_worker, list(self.batch_retouch_files), prompt)

    def _batch_retouch_worker(self, cancel_event, files, prompt):
        total = len(files)

        def cb(i, total_count, path, out_path):
            progress = round(i / max(1, total_count) * 100, 2)
            self.safe_ui(self.progress_var.set, progress)
            self.safe_ui(self.set_status, f"Ретушь {i}/{total_count}: {Path(path).name}")

        batch_retouch_files(
            files=files,
            prompt=prompt,
            fal_key=self.get_fal_key(),
            per_file_callback=cb,
            cancel_event=cancel_event,
        )
        self.safe_ui(self.progress_var.set, 0)
        self.safe_ui(self.show_toast, f"Batch-ретушь завершена. Файлов: {total}")

    def pick_batch_upscale_files(self):
        files = filedialog.askopenfilenames(filetypes=[("Images", "*.jpg *.jpeg *.png *.webp *.bmp")])
        self.batch_upscale_files.extend([p for p in files if p not in self.batch_upscale_files])
        self.refresh_batch_lists()

    def pick_batch_upscale_folder(self):
        folder = filedialog.askdirectory()
        if folder:
            for p in expand_paths_for_images([folder]):
                if p not in self.batch_upscale_files:
                    self.batch_upscale_files.append(p)
            self.refresh_batch_lists()

    def on_drop_batch_upscale(self, event):
        paths = normalize_dropped_paths(event.data)
        for p in expand_paths_for_images(paths):
            if p not in self.batch_upscale_files:
                self.batch_upscale_files.append(p)
        self.refresh_batch_lists()

    def clear_batch_upscale(self):
        self.batch_upscale_files.clear()
        self.refresh_batch_lists()

    def run_batch_upscale(self):
        if not self.batch_upscale_files:
            return self.show_toast("Список batch-апскейла пуст.", True)
        self.start_task(
            "Batch апскейл",
            self._batch_upscale_worker,
            list(self.batch_upscale_files),
            float(self.up_scale_var.get()),
            self.upscale_model_var.get(),
        )

    def _batch_upscale_worker(self, cancel_event, files, scale, model):
        total = len(files)

        def cb(i, total_count, path, out_path):
            progress = round(i / max(1, total_count) * 100, 2)
            self.safe_ui(self.progress_var.set, progress)
            self.safe_ui(self.set_status, f"Апскейл {i}/{total_count}: {Path(path).name}")

        batch_upscale_files(
            files=files,
            scale=scale,
            model=model,
            fal_key=self.get_fal_key(),
            per_file_callback=cb,
            cancel_event=cancel_event,
        )
        self.safe_ui(self.progress_var.set, 0)
        self.safe_ui(self.show_toast, f"Batch-апскейл завершён. Файлов: {total}")

    # ------------------------- ОБЛАЧНАЯ ВЫГРУЗКА ПАПОК -------------------------
    def build_cloud_tab(self, parent_notebook):
        """Вкладка для выгрузки папок на Cloudinary"""
        tab = ttk.Frame(parent_notebook, padding=12)
        tab.columnconfigure(0, weight=1)
        tab.rowconfigure(1, weight=1)
        parent_notebook.add(tab, text="☁ Облачная выгрузка")

        card, inner = self.make_card(tab, "Загрузка папок в Облако", "Выберите папку. Программа загрузит все фото, сохраняя структуру подпапок.")
        card.grid(row=0, column=0, sticky="nsew", pady=(0, 12))

        ttk.Button(inner, text="Выбрать папку для загрузки", style="Accent.TButton", command=self.run_folder_upload).pack(pady=10)

        log_frame = tk.Frame(tab, bg=self.colors["surface"], highlightthickness=1, highlightbackground=self.colors["border"])
        log_frame.grid(row=1, column=0, sticky="nsew")
        self.cloud_log = tk.Text(log_frame, bg=self.colors["surface"], fg=self.colors["text"], font=("Consolas", 9), relief="flat")
        self.cloud_log.pack(fill="both", expand=True, padx=10, pady=10)

    def run_folder_upload(self):
        folder = filedialog.askdirectory()
        if folder:
            self.cloud_log.delete("1.0", "end")
            self.start_task("Выгрузка в облако", self._worker_folder_upload, folder)

    def _worker_folder_upload(self, cancel_event, root_folder):
        """Пан Войчех, эта функция рекурсивно обходит папки и льет их в Cloudinary"""
        self._init_cloudinary()
        path_obj = Path(root_folder)
        # Ищем все поддерживаемые типы фото
        files = [p for p in path_obj.rglob("*") if p.is_file() and p.suffix.lower() in SUPPORTED_IMAGE_SUFFIXES]
        total = len(files)
        
        if total == 0:
            self.safe_ui(lambda: self.cloud_log.insert("end", "Файлы не найдены.\n"))
            return

        for i, p in enumerate(files):
            if cancel_event.is_set(): raise InterruptedError("Отменено")
            
            # Создаем путь к папке в облаке на основе структуры на диске
            rel_path = p.relative_to(path_obj.parent)
            cloud_folder = f"FujifilmStudio/{rel_path.parent}".replace("\\", "/")
            
            self.safe_ui(lambda r=rel_path: self.cloud_log.insert("end", f"[{i+1}/{total}] {r.name} -> {cloud_folder}... "))
            try:
                cloudinary.uploader.upload(str(p), folder=cloud_folder, use_filename=True, unique_filename=False, overwrite=True)
                self.safe_ui(lambda: self.cloud_log.insert("end", "OK\n"))
            except Exception as e:
                self.safe_ui(lambda err=e: self.cloud_log.insert("end", f"ОШИБКА: {err}\n"))
            
            self.safe_ui(self.cloud_log.see, "end")
            self.safe_ui(self.progress_var.set, round((i + 1) / total * 100, 2))

        self.safe_ui(self.progress_var.set, 0)
        self.safe_ui(self.show_toast, f"Готово! Загружено файлов: {total}")

    # ------------------------- ONLINE ADMIN -------------------------
    def build_admin_tab(self, parent_notebook):
        tab = ttk.Frame(parent_notebook, padding=12)
        tab.columnconfigure(0, weight=1)
        tab.columnconfigure(1, weight=1)
        tab.rowconfigure(0, weight=1)
        parent_notebook.add(tab, text=STRINGS["tab_admin"])

        left_card, left = self.make_card(
            tab,
            STRINGS["title_admin_server"],
            STRINGS["desc_admin_server"]
        )
        left_card.grid(row=0, column=0, sticky="nsew", padx=(0, 6))

        url_row = ttk.Frame(left, style="Surface.TFrame")
        url_row.pack(fill="x", pady=(0, 8))
        ttk.Label(url_row, text="Config URL:", style="Field.TLabel").pack(anchor="w")
        ttk.Entry(url_row, textvariable=self.remote_config_url).pack(fill="x", pady=(4, 0))

        stat_row = ttk.Frame(left, style="Surface.TFrame")
        stat_row.pack(fill="x", pady=(0, 8))
        tk.Label(
            stat_row,
            textvariable=self.admin_status_var,
            bg=self.colors["surface"],
            fg=self.colors["muted"],
            anchor="w",
            font=("Segoe UI", 9),
        ).pack(fill="x")

        sync_row = ttk.Frame(left, style="Surface.TFrame")
        sync_row.pack(fill="x", pady=(0, 8))
        ttk.Button(
            sync_row,
            text="⬇ Загрузить с сервера",
            style="Secondary.TButton",
            command=self.admin_pull_from_server_ui,
        ).pack(side="left", fill="x", expand=True, padx=(0, 4))
        ttk.Button(
            sync_row,
            text="⬆ Отправить на сервер",
            style="Accent.TButton",
            command=self.admin_push_to_server_ui,
        ).pack(side="left", fill="x", expand=True, padx=(4, 0))

        local_row = ttk.Frame(left, style="Surface.TFrame")
        local_row.pack(fill="x", pady=(0, 8))
        ttk.Button(
            local_row,
            text="Применить локально",
            style="Ghost.TButton",
            command=self.admin_apply_local_flags_ui,
        ).pack(side="left", fill="x", expand=True, padx=(0, 4))
        ttk.Button(
            local_row,
            text="Сбросить конфиг",
            style="Ghost.TButton",
            command=self.admin_reset_runtime_ui,
        ).pack(side="left", fill="x", expand=True, padx=(4, 0))

        api_card = tk.Frame(left, bg=self.colors["surface_alt"], highlightthickness=1, highlightbackground=self.colors["border"])
        api_card.pack(fill="x", pady=(8, 0))
        api_inner = ttk.Frame(api_card, style="Soft.TFrame", padding=10)
        api_inner.pack(fill="both", expand=True)

        ttk.Label(api_inner, text="API / контент попадут в общий runtime bundle", style="Field.TLabel").pack(anchor="w", pady=(0, 8))

        ttk.Label(api_inner, text="Base URL", style="Field.TLabel").pack(anchor="w")
        ttk.Entry(api_inner, textvariable=self.base_url).pack(fill="x", pady=(4, 8))

        ttk.Label(api_inner, text="Tokengate key", style="Field.TLabel").pack(anchor="w")
        ttk.Entry(api_inner, textvariable=self.api_key, show="•").pack(fill="x", pady=(4, 8))

        ttk.Label(api_inner, text="Fal key", style="Field.TLabel").pack(anchor="w")
        ttk.Entry(api_inner, textvariable=self.fal_api_key, show="•").pack(fill="x", pady=(4, 8))

        ttk.Label(api_inner, text="Папка банка форм (исходник для сервера)", style="Field.TLabel").pack(anchor="w")
        ttk.Entry(api_inner, textvariable=self.wardrobe_bank_dir).pack(fill="x", pady=(4, 8))
        ttk.Button(api_inner, text="Указать папку исходников", style="Ghost.TButton", command=self.pick_wardrobe_bank_admin).pack(fill="x")

        # Правая часть: feature flags
        right_card, right = self.make_card(
            tab,
            STRINGS["title_admin_flags"],
            STRINGS["desc_admin_flags"]
        )
        right_card.grid(row=0, column=1, sticky="nsew", padx=(6, 0))

        flags_wrap = tk.Frame(right, bg=self.colors["surface"], highlightthickness=1, highlightbackground=self.colors["border"])
        flags_wrap.pack(fill="both", expand=True)

        flags_scroll = ScrollableFrame(flags_wrap)
        flags_scroll.pack(fill="both", expand=True)

        feature_defs = [
            ("photo_documents", "Фото на документы"),
            ("retouch", "ИИ-Ретушь"),
            ("wardrobe", "ИИ-Костюмер"),
            ("converter", "Конвертер"),
            ("font_detect", "Поиск шрифта"),
            ("upscale", "Апскейл"),
            ("ocr", "OCR"),
            ("smart_crop", "Умная кадрировка"), 
            ("batch", "Batch"),
            ("forms_editor", "Редактор шаблонов"),
            ("forms_filler", "Заполнение шаблонов"),
            ("admin_tab", "Админка"),
        ]

        self.admin_feature_vars = {}

        for key, title in feature_defs:
            var = tk.BooleanVar(value=get_feature_flag(self.runtime_config, key, False))
            self.admin_feature_vars[key] = var
            row = ttk.Frame(flags_scroll.scrollable_inner, style="Surface.TFrame")
            row.pack(fill="x", padx=8, pady=5)

            cb = ttk.Checkbutton(row, text=title, variable=var)
            cb.pack(side="left", anchor="w")

            key_lbl = tk.Label(
                row,
                text=key,
                bg=self.colors["surface"],
                fg=self.colors["muted"],
                font=("Consolas", 8),
            )
            key_lbl.pack(side="right")

        bottom = ttk.Frame(right, style="Surface.TFrame")
        bottom.pack(fill="x", pady=(8, 0))
        ttk.Button(
            bottom,
            text="Сохранить feature flags локально",
            style="Ghost.TButton",
            command=self.admin_save_flags_local_ui,
        ).pack(side="left", fill="x", expand=True, padx=(0, 4))
        ttk.Button(
            bottom,
            text="Применить и перестроить вкладки",
            style="Accent.TButton",
            command=self.admin_apply_local_flags_ui,
        ).pack(side="left", fill="x", expand=True, padx=(4, 0))

        self.sync_admin_feature_vars_from_runtime()

    def pick_wardrobe_bank_admin(self):
        bank_dir = filedialog.askdirectory(title="Выберите корневую папку с формами (исходники)")
        if bank_dir:
            self.wardrobe_bank_dir.set(bank_dir)
            self.scan_wardrobe_bank(bank_dir)

    def admin_save_flags_local_ui(self):
        try:
            self.sync_runtime_from_admin_feature_vars()
            save_local_runtime_config(self.runtime_config)
            self.admin_status_var.set("Feature flags сохранены локально")
            self.show_toast("Feature flags сохранены локально.")
        except Exception as e:
            self.show_toast(f"Ошибка сохранения flags: {e}", True)

    def admin_apply_local_flags_ui(self):
        try:
            self.sync_runtime_from_admin_feature_vars()
            save_local_runtime_config(self.runtime_config)
            self.refresh_runtime_ui_after_sync()
            self.admin_status_var.set("Локальная конфигурация применена")
            self.show_toast("Конфигурация применена.")
        except Exception as e:
            self.show_toast(f"Ошибка применения конфига: {e}", True)

    def admin_pull_from_server_ui(self):
        try:
            self.pull_runtime_config_from_server()
            self.sync_admin_feature_vars_from_runtime()
            self.refresh_runtime_ui_after_sync()
            self.show_toast("Конфигурация загружена с сервера.")
        except Exception as e:
            self.show_toast(f"Ошибка загрузки: {e}", True)

    def admin_push_to_server_ui(self):
        try:
            self.sync_runtime_from_admin_feature_vars()
            self.push_runtime_config_to_server()
            self.show_toast("Конфигурация отправлена на сервер.")
        except Exception as e:
            self.show_toast(f"Ошибка отправки: {e}", True)

    def admin_reset_runtime_ui(self):
        try:
            self.runtime_config = copy.deepcopy(DEFAULT_RUNTIME_CONFIG)
            self.remote_config_url.set(os.getenv("FUJIFILM_REMOTE_CONFIG_URL", REMOTE_CONFIG_URL))

            self.sync_admin_feature_vars_from_runtime()
            save_local_runtime_config(self.runtime_config)
            self.refresh_runtime_ui_after_sync()
            self.admin_status_var.set("Конфигурация сброшена")
            self.show_toast("Runtime-конфиг сброшен.")
        except Exception as e:
            self.show_toast(f"Ошибка сброса: {e}", True)

    def build_settings_tab(self, parent_notebook):
        tab = ttk.Frame(parent_notebook, padding=12)
        tab.columnconfigure(0, weight=1)
        tab.rowconfigure(0, weight=1)
        parent_notebook.add(tab, text=STRINGS["tab_settings"])

        card, inner = self.make_card(tab, "Технические настройки")
        card.grid(row=0, column=0, sticky="nsw")

        grid_frame = ttk.Frame(inner, style="Surface.TFrame")
        grid_frame.pack(fill="x", expand=True, pady=(10, 0))
        grid_frame.columnconfigure(1, weight=1)

        ttk.Label(grid_frame, text="Ключ Fal.ai", style="Field.TLabel", foreground=self.colors["accent"]).grid(row=0, column=0, sticky="w", pady=(0, 6))
        ttk.Entry(grid_frame, textvariable=self.fal_api_key, width=50, show="•").grid(row=0, column=1, sticky="ew", padx=(10, 0), pady=(0, 6))

        ttk.Label(grid_frame, text="Ключ Tokengate", style="Field.TLabel").grid(row=1, column=0, sticky="w", pady=(0, 6))
        ttk.Entry(grid_frame, textvariable=self.api_key, width=50, show="•").grid(row=1, column=1, sticky="ew", padx=(10, 0), pady=(0, 6))

        ttk.Label(grid_frame, text="Base URL", style="Field.TLabel").grid(row=2, column=0, sticky="w", pady=(0, 6))
        ttk.Entry(grid_frame, textvariable=self.base_url, width=50).grid(row=2, column=1, sticky="ew", padx=(10, 0), pady=(0, 6))

        ttk.Separator(grid_frame).grid(row=3, column=0, columnspan=2, sticky="ew", pady=(12, 12))

        ttk.Label(grid_frame, text="Cloudinary Cloud Name", style="Field.TLabel").grid(row=4, column=0, sticky="w", pady=(0, 6))
        ttk.Entry(grid_frame, textvariable=self.cloud_name, width=50).grid(row=4, column=1, sticky="ew", padx=(10, 0), pady=(0, 6))

        ttk.Label(grid_frame, text="Cloudinary API Key", style="Field.TLabel").grid(row=5, column=0, sticky="w", pady=(0, 6))
        ttk.Entry(grid_frame, textvariable=self.cloud_api_key, width=50, show="•").grid(row=5, column=1, sticky="ew", padx=(10, 0), pady=(0, 6))

        ttk.Label(grid_frame, text="Cloudinary API Secret", style="Field.TLabel").grid(row=6, column=0, sticky="w", pady=(0, 6))
        ttk.Entry(grid_frame, textvariable=self.cloud_api_secret, width=50, show="•").grid(row=6, column=1, sticky="ew", padx=(10, 0), pady=(0, 6))

        ttk.Button(grid_frame, text=STRINGS["btn_save"], style="Accent.TButton", command=self.save_settings).grid(row=7, column=0, columnspan=2, pady=(16, 0))

    def register_context_menu(self):
        """Регистрация в ПКМ с иконкой"""
        if not winreg: return
        try:
            key_path = r"Software\Classes\*\shell\FujifilmConvert"
            with winreg.CreateKey(winreg.HKEY_CURRENT_USER, key_path) as key:
                winreg.SetValue(key, "", winreg.REG_SZ, "Конвертировать в JPEG (Fujifilm)")
                
                # Пан Войчех, задаем логотип для пункта меню
                logo_path = os.path.abspath("logo.png")
                exe_path = sys.executable.replace("python.exe", "pythonw.exe")
                
                if Path(logo_path).exists():
                    winreg.SetValueEx(key, "Icon", 0, winreg.REG_SZ, logo_path)
                else:
                    winreg.SetValueEx(key, "Icon", 0, winreg.REG_SZ, exe_path)

                with winreg.CreateKey(key, "command") as cmd_key:
                    script_path = os.path.abspath(sys.argv[0])
                    cmd = f'"{exe_path}" "{script_path}" --convert "%1"'
                    winreg.SetValue(cmd_key, "", winreg.REG_SZ, cmd)
            self.show_toast("Контекстное меню Windows обновлено!")
        except Exception as e:
            messagebox.showerror(STRINGS["msg_error"], f"{e}")

# --- ТОЧКА ВХОДА ---
if __name__ == "__main__":
    if len(sys.argv) > 2 and sys.argv[1] == "--convert":
        try: convert_any_to_jpeg(sys.argv[2])
        except: pass
        sys.exit(0)

    root = TkinterDnD.Tk() if DND_AVAILABLE else tk.Tk()
    
    # Пытаемся поставить логотип на окно программы
    try:
        lp = os.path.abspath("logo.png")
        if os.path.exists(lp):
            img = tk.PhotoImage(file=lp)
            root.iconphoto(False, img)
    except: pass

    app = FujifilmStudio(root)
    root.mainloop()