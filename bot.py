import asyncio
import io
import json
import logging
import math
import os
import random
import re
import signal
import sys
import time
from collections import defaultdict
from dataclasses import dataclass
from pathlib import Path
from urllib.parse import quote
from xml.etree import ElementTree as ET

from aiogram import Bot, Dispatcher, F
from aiogram.exceptions import TelegramBadRequest
from aiogram.filters import Command, CommandStart
from aiogram.types import (
    BufferedInputFile,
    CallbackQuery,
    InlineKeyboardButton,
    InlineKeyboardMarkup,
    Message,
)
from aiohttp import ClientSession, ClientTimeout, web
from google import genai
from google.genai import types
from PIL import Image, ImageDraw, ImageFilter, ImageFont, ImageStat
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)s | %(name)s | %(message)s",
    stream=sys.stdout,
)
logger = logging.getLogger("pptx-bot")

# --- Актуальные модели Gemini (с поддержкой переопределения через env) ---
MODEL_NAME = (os.getenv("GEMINI_MODEL") or "gemini-3.5-flash-lite").strip()
_FALLBACK_RAW = (
    os.getenv("GEMINI_FALLBACK_MODELS") or "gemini-3.5-flash,gemini-3.8-flash"
).strip()
MODEL_CANDIDATES = list(
    dict.fromkeys([m.strip() for m in [MODEL_NAME, *_FALLBACK_RAW.split(",")] if m.strip()])
)
VISION_CHECK_MODEL = (os.getenv("GEMINI_VISION_MODEL") or "gemini-3.5-flash").strip()
IMAGE_AI_MODEL = (os.getenv("GEMINI_IMAGE_MODEL") or "gemini-2.5-flash-image").strip()
ENABLE_AI_IMAGES = (os.getenv("ENABLE_AI_IMAGES") or "0").strip().lower() in (
    "1", "true", "yes", "on",
)
CLAUDE_API_KEY = (os.getenv("ANTHROPIC_API_KEY") or "").strip()
CLAUDE_MODEL = (os.getenv("CLAUDE_MODEL") or "").strip()
PEXELS_API_KEY = (os.getenv("PEXELS_API_KEY") or "").strip()
PIXABAY_API_KEY = (os.getenv("PIXABAY_API_KEY") or "").strip()
FALLBACK_DIR = Path(os.getenv("FALLBACK_IMAGES_DIR") or "assets/fallback_images")

MIN_PHOTO_SCORE = 7
SOURCE_COOLDOWN_SECONDS = float(os.getenv("SOURCE_COOLDOWN_SECONDS") or "300")
DECK_BUDGET_BASE_SECONDS = float(os.getenv("DECK_BUDGET_BASE_SECONDS") or "180")
DECK_BUDGET_MAX_SECONDS = float(os.getenv("DECK_BUDGET_MAX_SECONDS") or "900")
PHOTO_CONCURRENCY = 2
GEMINI_CONCURRENCY = 2
MAX_DECK_RUNS = 3
MAX_PHOTO_ROUNDS = 3

DEFAULT_SLIDES = 6
DEFAULT_LANG = "ru"
MIN_SLIDES = 2
MAX_SLIDES = 25
MAX_TOPIC_LEN = 500
MAX_DETAILS_LEN = 700
MAX_CUSTOM_LANG_LEN = 50

CHECK_CODES: dict[str, str] = {
    "empty_title": "пустой заголовок презентации",
    "title_language_mismatch": "заголовок не совпадает с выбранным языком",
    "missing_review_questions": "нет контрольных вопросов (требовалось в деталях)",
    "missing_quiz_slide": "не сформирован отдельный слайд контрольных вопросов",
    "no_verified_images": "не найдено проверенных изображений",
    "duplicate_images_detected": "обнаружены дубликаты изображений между слайдами",
    "pptx_too_small": "файл презентации слишком мал или повреждён",
    "pptx_empty_text": "в готовом .pptx почти нет читаемого текста",
    "pptx_missing_pictures": "в готовом .pptx отсутствуют встроенные изображения",
    "thin_content_slide": "слишком мало текста на одном из слайдов",
    "empty_slide": "пустой слайд без заголовка или пунктов",
    "duplicate_heading_slide": "повторяющийся заголовок слайда",
    "language_mismatch_slide": "язык слайда не совпал с выбранным",
}

SOURCE_CODES: dict[str, str] = {
    "src_ok": "источник вернул валидные кадры",
    "src_cooldown": "источник временно на паузе после ошибок/лимита",
    "src_empty": "источник не нашёл подходящих кадров",
    "src_fallback_dir": "использован локальный резерв картинок",
    "src_procedural": "сгенерирована бесплатная тематическая иллюстрация",
}

LANG_META: dict[str, dict[str, str]] = {
    "uk": {
        "flag": "🇺🇦", "name": "Укр", "prompt_lang": "українською мовою",
        "default_title": "Презентація", "default_subtitle": "Ключові ідеї, приклади та факти",
        "default_bullet": "Ключові деталі та приклади за темою.", "fact_label": "Цікавий факт",
        "intro_heading": "Вступ", "facts_heading": "Цікаві факти",
        "conclusion_heading": "Висновок", "quiz_heading": "Контрольні запитання",
        "thanks_default": "Дякуємо за увагу!", "slides_word": "слайдів",
    },
    "ru": {
        "flag": "🇷🇺", "name": "Рус", "prompt_lang": "на русском языке",
        "default_title": "Презентация", "default_subtitle": "Ключевые идеи, примеры и факты",
        "default_bullet": "Ключевые детали и примеры по теме.", "fact_label": "Интересный факт",
        "intro_heading": "Вступление", "facts_heading": "Интересные факты",
        "conclusion_heading": "Вывод", "quiz_heading": "Контрольные вопросы",
        "thanks_default": "Спасибо за внимание!", "slides_word": "слайдов",
    },
    "en": {
        "flag": "🇬🇧", "name": "EN", "prompt_lang": "in English",
        "default_title": "Presentation", "default_subtitle": "Key ideas, examples, and facts",
        "default_bullet": "Key details and examples on the topic.", "fact_label": "Fun fact",
        "intro_heading": "Introduction", "facts_heading": "Interesting Facts",
        "conclusion_heading": "Conclusion", "quiz_heading": "Review Questions",
        "thanks_default": "Thank you for your attention!", "slides_word": "slides",
    },
}

CUSTOM_LANG_LABELS: dict[str, dict[str, str]] = {
    "de": {
        "intro_heading": "Einleitung", "facts_heading": "Interessante Fakten",
        "conclusion_heading": "Fazit", "quiz_heading": "Kontrollfragen",
        "fact_label": "Schon gewusst", "default_title": "Präsentation",
        "default_subtitle": "Wichtige Ideen, Beispiele und Fakten", "default_bullet": "Wichtige Punkte zum Thema.",
        "thanks_default": "Vielen Dank für Ihre Aufmerksamkeit!", "slides_word": "Folien",
    },
    "fr": {
        "intro_heading": "Introduction", "facts_heading": "Faits marquants",
        "conclusion_heading": "Conclusion", "quiz_heading": "Questions de contrôle",
        "fact_label": "Le saviez-vous", "default_title": "Présentation",
        "default_subtitle": "Idées clés, exemples et faits", "default_bullet": "Points clés sur le sujet.",
        "thanks_default": "Merci pour votre attention !", "slides_word": "diapositives",
    },
    "es": {
        "intro_heading": "Introducción", "facts_heading": "Datos curiosos",
        "conclusion_heading": "Conclusión", "quiz_heading": "Preguntas de repaso",
        "fact_label": "Dato curioso", "default_title": "Presentación",
        "default_subtitle": "Ideas clave, ejemplos y datos", "default_bullet": "Puntos clave del tema.",
        "thanks_default": "¡Gracias por su atención!", "slides_word": "diapositivas",
    },
}

STYLE_PRESETS: dict[str, dict] = {
    "modern_light": {
        "title_bg": RGBColor(18, 24, 38), "title_fg": RGBColor(255, 255, 255),
        "title_sub": RGBColor(191, 219, 254), "slide_bg": RGBColor(248, 250, 252),
        "accent": RGBColor(59, 130, 246), "text_fg": RGBColor(15, 23, 42),
        "muted_fg": RGBColor(71, 85, 105), "fact_bg": RGBColor(226, 232, 240),
        "label": "Светлый современный",
    },
    "dark_neon": {
        "title_bg": RGBColor(10, 12, 24), "title_fg": RGBColor(244, 247, 255),
        "title_sub": RGBColor(103, 232, 249), "slide_bg": RGBColor(15, 19, 36),
        "accent": RGBColor(34, 211, 238), "text_fg": RGBColor(226, 232, 240),
        "muted_fg": RGBColor(148, 163, 184), "fact_bg": RGBColor(30, 41, 59),
        "label": "Тёмный неон",
    },
    "corporate": {
        "title_bg": RGBColor(20, 40, 75), "title_fg": RGBColor(255, 255, 255),
        "title_sub": RGBColor(203, 213, 225), "slide_bg": RGBColor(250, 251, 253),
        "accent": RGBColor(29, 78, 216), "text_fg": RGBColor(17, 24, 39),
        "muted_fg": RGBColor(75, 85, 99), "fact_bg": RGBColor(219, 234, 254),
        "label": "Деловой",
    },
    "emerald_nature": {
        "title_bg": RGBColor(16, 46, 38), "title_fg": RGBColor(240, 253, 250),
        "title_sub": RGBColor(167, 243, 208), "slide_bg": RGBColor(227, 242, 233),
        "accent": RGBColor(16, 185, 129), "text_fg": RGBColor(15, 36, 29),
        "muted_fg": RGBColor(55, 82, 70), "fact_bg": RGBColor(198, 230, 210),
        "label": "Зелёный",
    },
    "pastel_warm": {
        "title_bg": RGBColor(67, 46, 62), "title_fg": RGBColor(255, 248, 245),
        "title_sub": RGBColor(253, 214, 227), "slide_bg": RGBColor(255, 250, 247),
        "accent": RGBColor(236, 72, 153), "text_fg": RGBColor(45, 31, 41),
        "muted_fg": RGBColor(115, 86, 105), "fact_bg": RGBColor(252, 231, 243),
        "label": "Тёплый пастельный",
    },
}

RAINBOW_SLIDE_PALETTES: list[dict] = [
    {"slide_bg": RGBColor(227, 242, 233), "accent": RGBColor(16, 185, 129), "text_fg": RGBColor(15, 36, 29), "muted_fg": RGBColor(55, 82, 70), "fact_bg": RGBColor(198, 230, 210)},
    {"slide_bg": RGBColor(224, 242, 254), "accent": RGBColor(2, 132, 199), "text_fg": RGBColor(12, 34, 64), "muted_fg": RGBColor(51, 80, 115), "fact_bg": RGBColor(186, 230, 253)},
    {"slide_bg": RGBColor(254, 249, 195), "accent": RGBColor(202, 138, 4), "text_fg": RGBColor(56, 41, 8), "muted_fg": RGBColor(113, 88, 24), "fact_bg": RGBColor(254, 240, 138)},
    {"slide_bg": RGBColor(243, 232, 255), "accent": RGBColor(147, 51, 234), "text_fg": RGBColor(42, 18, 66), "muted_fg": RGBColor(92, 58, 128), "fact_bg": RGBColor(233, 213, 255)},
    {"slide_bg": RGBColor(255, 228, 230), "accent": RGBColor(225, 29, 72), "text_fg": RGBColor(56, 14, 22), "muted_fg": RGBColor(110, 42, 55), "fact_bg": RGBColor(254, 205, 211)},
]

COLOR_OVERRIDES: list[tuple[tuple[str, ...], dict]] = [
    (("зелён", "зелен", "green", "emerald", "мятн"), STYLE_PRESETS["emerald_nature"]),
    (("син", "голуб", "blue", "sky"), {**STYLE_PRESETS["corporate"], "slide_bg": RGBColor(224, 242, 254), "accent": RGBColor(2, 132, 199), "fact_bg": RGBColor(186, 230, 253), "label": "Синий"}),
    (("красн", "бордов", "red", "crimson"), {"title_bg": RGBColor(65, 18, 24), "title_fg": RGBColor(255, 241, 242), "title_sub": RGBColor(254, 205, 211), "slide_bg": RGBColor(255, 228, 230), "accent": RGBColor(225, 29, 72), "text_fg": RGBColor(56, 14, 22), "muted_fg": RGBColor(110, 42, 55), "fact_bg": RGBColor(254, 205, 211), "label": "Красный"}),
    (("фиолет", "сирен", "purple", "violet"), {"title_bg": RGBColor(46, 22, 74), "title_fg": RGBColor(250, 245, 255), "title_sub": RGBColor(233, 213, 255), "slide_bg": RGBColor(243, 232, 255), "accent": RGBColor(147, 51, 234), "text_fg": RGBColor(42, 18, 66), "muted_fg": RGBColor(92, 58, 128), "fact_bg": RGBColor(233, 213, 255), "label": "Фиолетовый"}),
    (("жёлт", "желт", "золо", "yellow", "gold"), {"title_bg": RGBColor(66, 48, 10), "title_fg": RGBColor(254, 252, 232), "title_sub": RGBColor(254, 240, 138), "slide_bg": RGBColor(254, 249, 195), "accent": RGBColor(202, 138, 4), "text_fg": RGBColor(56, 41, 8), "muted_fg": RGBColor(113, 88, 24), "fact_bg": RGBColor(254, 240, 138), "label": "Жёлтый"}),
]

BAD_IMAGE_WORDS = (
    "logo", "logistics", "banner", "flag", "coat_of_arms", "seal", "icon",
    "map", "diagram", "chart", "poster", "election", "protest", "rally",
    "campaign", "wordmark", "button", "stamp", "screenshot", "placeholder",
)

FORBIDDEN_META_RE = re.compile(
    r"\b(details?|детал[іиь]|задний фон|фон слайд\w*|размер шрифт\w*|объём текст\w*|textmenge)\s*[:=-]?",
    flags=re.IGNORECASE,
)

_LEADING_NUM_RE = re.compile(r"^\s*\d+\s*[.)]\s*")

TRANSLIT_MAP = {
    "ä": "ae", "ö": "oe", "ü": "ue", "ß": "ss", "Ä": "Ae", "Ö": "Oe", "Ü": "Ue",
    "а": "a", "б": "b", "в": "v", "г": "g", "ґ": "g", "д": "d", "е": "e", "є": "e",
    "ё": "e", "ж": "zh", "з": "z", "и": "i", "і": "i", "ї": "yi", "й": "y", "к": "k",
    "л": "l", "м": "m", "н": "n", "о": "o", "п": "p", "р": "r", "с": "s", "т": "t",
    "у": "u", "ф": "f", "х": "kh", "ц": "ts", "ч": "ch", "ш": "sh", "щ": "shch",
    "ы": "y", "э": "e", "ю": "yu", "я": "ya",
}

user_slide_counts: dict[int, int] = {}
user_languages: dict[int, str] = {}
user_custom_languages: dict[int, str] = {}
user_details: dict[int, str] = {}
awaiting_input: dict[int, str] = {}
settings_locks: defaultdict[int, asyncio.Lock] = defaultdict(asyncio.Lock)
active_builds: set[int] = set()
build_state_lock = asyncio.Lock()

_source_blocked_until: dict[str, float] = {}
_source_lock = asyncio.Lock()


@dataclass
class Deadline:
    started_at: float
    budget_s: float

    @property
    def remaining(self) -> float:
        return max(0.0, self.budget_s - (time.monotonic() - self.started_at))

    def has_time(self, reserve_s: float = 8.0) -> bool:
        return self.remaining > reserve_s


class GeminiGate:
    """Единый контроллер параллелизма, автопроверки моделей и отказоустойчивости."""

    def __init__(self, client: genai.Client, concurrency: int = GEMINI_CONCURRENCY) -> None:
        self.client = client
        self._sem = asyncio.Semaphore(max(1, concurrency))
        self.models: list[str] = list(MODEL_CANDIDATES)
        self.vision_model: str = VISION_CHECK_MODEL
        self.image_model: str = IMAGE_AI_MODEL
        self._dead_models: set[str] = set()
        self._model_lock = asyncio.Lock()

    async def probe_models(self) -> None:
        try:
            listed = await asyncio.to_thread(self.client.models.list)
            available: set[str] = set()
            for m in listed or []:
                short = str(getattr(m, "name", "") or "").split("/")[-1].strip()
                if short:
                    available.add(short)
            if not available:
                return
            async with self._model_lock:
                probed = [m for m in self.models if m in available]
                if probed:
                    self.models = probed
                if self.vision_model not in available and probed:
                    self.vision_model = probed[0]
            logger.info("Active Gemini models: %s | vision: %s", self.models, self.vision_model)
        except Exception as exc:
            logger.warning("Model probe skipped: %s", exc)

    async def active_models(self) -> list[str]:
        async with self._model_lock:
            alive = [m for m in self.models if m not in self._dead_models]
            return alive or list(self.models)

    async def mark_dead(self, model_id: str) -> None:
        async with self._model_lock:
            self._dead_models.add(model_id)

    async def generate_content(
        self, model: str, contents: list | str, config: types.GenerateContentConfig
    ) -> types.GenerateContentResponse:
        async with self._sem:
            return await asyncio.to_thread(
                self.client.models.generate_content,
                model=model,
                contents=contents,
                config=config,
            )

    async def generate_image_bytes(self, prompt: str) -> bytes | None:
        if not ENABLE_AI_IMAGES:
            return None
        async with self._sem:
            try:
                resp = await asyncio.to_thread(
                    self.client.models.generate_content,
                    model=self.image_model,
                    contents=prompt,
                    config=types.GenerateContentConfig(
                        response_modalities=["IMAGE"],
                        image_config=types.ImageConfig(aspect_ratio="16:9"),
                    ),
                )
                for cand in getattr(resp, "candidates", None) or []:
                    content = getattr(cand, "content", None)
                    for part in getattr(content, "parts", None) or []:
                        inline = getattr(part, "inline_data", None)
                        data = getattr(inline, "data", None)
                        if isinstance(data, (bytes, bytearray)) and len(data) > 0:
                            return bytes(data)
            except Exception as exc:
                logger.warning("AI image generation failed (%s): %s", self.image_model, exc)
            return None


async def is_source_available(source_name: str) -> bool:
    async with _source_lock:
        return time.monotonic() >= _source_blocked_until.get(source_name, 0.0)


async def mark_source_cooldown(source_name: str, seconds: float = SOURCE_COOLDOWN_SECONDS) -> None:
    async with _source_lock:
        _source_blocked_until[source_name] = time.monotonic() + seconds


def clamp_slides(count: int) -> int:
    return max(MIN_SLIDES, min(MAX_SLIDES, int(count)))


def expected_body_slides_count(slide_count: int) -> int:
    return max(1, clamp_slides(slide_count) - 1)


def calc_deck_budget(slide_count: int, details: str) -> float:
    extra_slides = max(0, clamp_slides(slide_count) - 8)
    extra_details = 45.0 if len((details or "").strip()) > 120 else 0.0
    budget = DECK_BUDGET_BASE_SECONDS + extra_slides * 12.0 + extra_details
    return max(DECK_BUDGET_BASE_SECONDS, min(DECK_BUDGET_MAX_SECONDS, budget))


def require_env(name: str) -> str:
    value = (os.getenv(name) or "").strip()
    if not value:
        raise RuntimeError(f"Missing required environment variable: {name}")
    return value


def transliterate_filename(title: str) -> str:
    chars: list[str] = []
    for ch in title or "presentation":
        if ch in TRANSLIT_MAP:
            chars.append(TRANSLIT_MAP[ch])
        else:
            low = ch.lower()
            chars.append(TRANSLIT_MAP[low].capitalize() if low in TRANSLIT_MAP else ch)
    slug = re.sub(r"[^a-zA-Z0-9_-]+", "_", "".join(chars)).strip("_")
    return slug[:48] or "presentation"


def _detect_custom_iso(raw_lang: str) -> str:
    low = (raw_lang or "").lower()
    if any(k in low for k in ("немец", "німец", "deutsch", "german", "de")):
        return "de"
    if any(k in low for k in ("франц", "french", "français", "fr")):
        return "fr"
    if any(k in low for k in ("испан", "spanish", "español", "es")):
        return "es"
    return ""


def get_lang_config(user_id: int) -> tuple[str, str, dict[str, str]]:
    custom = (user_custom_languages.get(user_id) or "").strip()
    if custom:
        meta = dict(LANG_META["en"])
        iso = _detect_custom_iso(custom)
        if iso in CUSTOM_LANG_LABELS:
            meta.update(CUSTOM_LANG_LABELS[iso])
        meta.update({
            "flag": "🌐", "name": custom, "iso": iso,
            "prompt_lang": f"strictly in {custom}. Every heading, bullet, fact, and conclusion MUST be in {custom}.",
        })
        return f"custom:{custom}", custom, meta

    code = (user_languages.get(user_id) or DEFAULT_LANG).strip().lower()
    if code not in LANG_META:
        code = DEFAULT_LANG
    meta = dict(LANG_META[code])
    meta["iso"] = code
    return code, meta["name"], meta


def build_controls_keyboard(user_id: int) -> InlineKeyboardMarkup:
    selected_slides = clamp_slides(user_slide_counts.get(user_id, DEFAULT_SLIDES))
    custom_lang = (user_custom_languages.get(user_id) or "").strip()
    selected_code = (user_languages.get(user_id) or DEFAULT_LANG).strip().lower()
    has_details = bool((user_details.get(user_id) or "").strip())

    slide_row = [
        InlineKeyboardButton(text=f"✓ {n}" if n == selected_slides else f"{n}", callback_data=f"slides:{n}")
        for n in (4, 6, 8, 10)
    ] + [
        InlineKeyboardButton(
            text=f"✓ {selected_slides}" if selected_slides not in (4, 6, 8, 10) else "Другое",
            callback_data="slides:custom",
        )
    ]
    lang_row = [
        InlineKeyboardButton(
            text=f"✓ {meta['flag']} {meta['name']}" if (not custom_lang and code == selected_code) else f"{meta['flag']} {meta['name']}",
            callback_data=f"lang:{code}",
        )
        for code, meta in LANG_META.items()
    ] + [
        InlineKeyboardButton(
            text=f"✓ 🌐 {custom_lang[:10]}" if custom_lang else "🌐 Другое",
            callback_data="lang:custom",
        )
    ]
    details_row = [
        InlineKeyboardButton(text="✓ Детали" if has_details else "Детали", callback_data="details:set"),
        InlineKeyboardButton(text="Сбросить детали", callback_data="details:clear"),
    ]
    return InlineKeyboardMarkup(inline_keyboard=[slide_row, lang_row, details_row])


def parse_details_directives(details: str) -> dict:
    d = (details or "").lower()
    verbosity = "normal"
    if any(k in d for k in ("сжат", "корот", "минимум", "без воды", "brief", "short", "concise")):
        verbosity = "compact"
    elif any(k in d for k in ("подроб", "развёрн", "развернут", "детальн", "detailed")):
        verbosity = "detailed"

    rainbow_bg = any(k in d for k in ("разноцвет", "rainbow", "разные фон", "разный фон"))
    include_thanks = any(k in d for k in ("спасибо", "внимание", "danke", "thank", "дякую", "увагу"))
    require_quiz = any(k in d for k in ("контрольн", "вопрос", "запитан", "тест", "quiz", "questions"))
    illustrated_bg = any(k in d for k in ("задний фон с рисунками", "фон с рисунками", "рисунк", "ілюстрац", "background illustrations"))

    palette = dict(STYLE_PRESETS["modern_light"])
    preset_key = "modern_light"
    if rainbow_bg:
        palette = {**STYLE_PRESETS["emerald_nature"], "label": "Разноцветный"}
        preset_key = "rainbow"
    else:
        for keys, override in COLOR_OVERRIDES:
            if any(k in d for k in keys):
                palette = dict(override)
                preset_key = override["label"]
                break
        else:
            if any(k in d for k in ("неон", "кибер", "neon", "тёмн", "темн", "dark")):
                palette = dict(STYLE_PRESETS["dark_neon"])
                preset_key = "dark_neon"
            elif any(k in d for k in ("делов", "корпорат", "бизнес", "corporate")):
                palette = dict(STYLE_PRESETS["corporate"])
                preset_key = "corporate"
            elif any(k in d for k in ("пастел", "розов", "pastel", "warm")):
                palette = dict(STYLE_PRESETS["pastel_warm"])
                preset_key = "pastel_warm"

    photo_theme = ""
    m_photo = re.search(
        r"(?:фото|картинк\w*|изображен\w*|images?|photos?)\s+"
        r"(?:в\s+стиле\s+|с\s+тематик\w*\s+|только\s+|на\s+тему\s+)?([a-zа-яёіїєґ0-9 ,_-]{2,60})",
        d,
    )
    if m_photo:
        raw_p = re.split(r"[|;\n]|(?:фон|стиль|сжат|корот|подроб)", m_photo.group(1))[0].strip(" ,.-")
        if raw_p and raw_p not in ("в", "на", "из", "с", "по", "не", "нет", "интересн", "красивым"):
            photo_theme = raw_p

    no_images = any(k in d for k in ("без фото", "без картинок", "только текст", "no images", "text only"))
    return {
        "verbosity": verbosity, "preset_key": preset_key, "rainbow_bg": rainbow_bg,
        "include_thanks": include_thanks, "require_quiz": require_quiz,
        "illustrated_bg": illustrated_bg, "palette": palette,
        "photo_theme": photo_theme, "no_images": no_images,
    }


def parse_topic_count_lang_details(raw_text: str, user_id: int) -> tuple[str, int, dict[str, str], str]:
    text = (raw_text or "").strip()[:MAX_TOPIC_LEN]
    default_count = clamp_slides(user_slide_counts.get(user_id, DEFAULT_SLIDES))
    _, _, default_meta = get_lang_config(user_id)
    saved_details = (user_details.get(user_id) or "").strip()

    inline_details = ""
    main_part = text
    if "|" in text:
        main_part, inline_details = text.split("|", maxsplit=1)
    else:
        m_det = re.search(r"(?:^|[\n;])\s*(?:детал[іиь]|details?)\s*[:=-]\s*(.+)$", text, flags=re.IGNORECASE | re.DOTALL)
        if m_det:
            inline_details = m_det.group(1)
            main_part = text[: m_det.start()]

    found_count: int | None = None
    cleaned = main_part
    for pat in (
        r"(?:на\s+|по\s+)?(\d{1,2})\s*(?:слайд(?:а|ов|ы|ів)?|slides?)\b",
        r"\b(\d{1,2})\s*сл\.?\b",
    ):
        match = re.search(pat, cleaned, flags=re.IGNORECASE)
        if match:
            found_count = clamp_slides(int(match.group(1)))
            cleaned = re.sub(pat, " ", cleaned, count=1, flags=re.IGNORECASE)
            break

    lang_meta = dict(default_meta)
    matched_preset = False
    for pat, code in (
        (r"\b(?:українськ(?:а|ою|ий|ому)?|укр|uk|ua)\b", "uk"),
        (r"\b(?:русск(?:ий|ая|ом|ому)?|русс|rus|ru)\b", "ru"),
        (r"\b(?:англійськ(?:а|ою|ий)?|англ|английск(?:ий|ая|ом|ому)?|english|eng|en)\b", "en"),
    ):
        if re.search(pat, cleaned, flags=re.IGNORECASE):
            lang_meta = dict(LANG_META[code])
            lang_meta["iso"] = code
            cleaned = re.sub(pat, " ", cleaned, flags=re.IGNORECASE)
            matched_preset = True
            break

    if not matched_preset:
        m_custom = re.search(
            r"\b(?:на\s+)?(немецк\w*|німецьк\w*|deutsch|german|француз\w*|french|испан\w*|spanish|итальян\w*|italian|польск\w*|polish)\b",
            cleaned, flags=re.IGNORECASE,
        )
        if m_custom:
            raw_lang = m_custom.group(1).strip()
            lang_meta = dict(LANG_META["en"])
            iso = _detect_custom_iso(raw_lang)
            if iso in CUSTOM_LANG_LABELS:
                lang_meta.update(CUSTOM_LANG_LABELS[iso])
            lang_meta.update({"flag": "🌐", "name": raw_lang, "iso": iso})
            cleaned = re.sub(re.escape(m_custom.group(0)), " ", cleaned, flags=re.IGNORECASE)

    topic = (
        re.sub(r"\s+", " ", re.sub(r"\s*[-–—:,()\[\]]+\s*", " ", cleaned)).strip(" .,!?;:-")
        or main_part.strip()
    )[:MAX_TOPIC_LEN]
    details = " | ".join([p.strip() for p in (saved_details, inline_details.strip()) if p.strip()])[:MAX_DETAILS_LEN]
    return topic, found_count if found_count is not None else default_count, lang_meta, details


def _sanitize_query(query: str) -> str:
    q = re.sub(r"[^\w\s-]", " ", query or "", flags=re.UNICODE)
    words = [w for w in re.sub(r"\s+", " ", q).strip().split() if not re.search(r"[а-яёіїєґ]", w, re.I)]
    return " ".join(words[:4])


def _is_bad_image_url(url: str) -> bool:
    low = (url or "").lower()
    return any(w in low for w in BAD_IMAGE_WORDS)


def _dhash_rgb(img: Image.Image, hash_size: int = 8) -> str:
    gray = img.convert("L").resize((hash_size + 1, hash_size), Image.Resampling.BILINEAR)
    px = list(gray.getdata())
    bits: list[str] = []
    for r in range(hash_size):
        row_start = r * (hash_size + 1)
        for c in range(hash_size):
            bits.append("1" if px[row_start + c] > px[row_start + c + 1] else "0")
    return f"{int(''.join(bits), 2):016x}"


def _prepare_image_bytes(raw_bytes: bytes) -> tuple[bytes, str] | None:
    try:
        with Image.open(io.BytesIO(raw_bytes)) as img:
            w, h = img.size
            if w < 360 or h < 220 or max(w / h, h / w) > 2.6:
                return None
            rgb = img.convert("RGB")
            stat = ImageStat.Stat(rgb.resize((160, 100)))
            if sum(stat.stddev) / 3.0 < 14.0:
                return None
            rgb.thumbnail((1280, 720))
            digest = _dhash_rgb(rgb)
            out = io.BytesIO()
            rgb.save(out, format="JPEG", quality=88)
            return out.getvalue(), digest
    except Exception:
        return None


def _generate_procedural_illustration(
    topic: str, heading: str, slide_idx: int, palette: dict, seen_hashes: set[str]
) -> tuple[bytes, str]:
    """Бесплатная тематическая иллюстрация-карточка без внешних ключей."""
    w, h = 1280, 720
    bg_rgb = tuple(palette["slide_bg"])
    acc_rgb = tuple(palette["accent"])
    txt_rgb = tuple(palette["text_fg"])
    card_rgb = tuple(palette["fact_bg"])

    img = Image.new("RGB", (w, h), bg_rgb)
    draw = ImageDraw.Draw(img, "RGBA")

    rng = random.Random(f"{topic}:{heading}:{slide_idx}")
    for i in range(7):
        cx = rng.randint(120, w - 120)
        cy = rng.randint(120, h - 120)
        rad = rng.randint(90, 260)
        alpha = rng.randint(24, 52)
        color = acc_rgb if i % 2 == 0 else card_rgb
        draw.ellipse((cx - rad, cy - rad, cx + rad, cy + rad), fill=(*color, alpha))

    step = 80
    grid_col = (*txt_rgb, 14)
    for x in range(0, w, step):
        draw.line((x, 0, x, h), fill=grid_col, width=1)
    for y in range(0, h, step):
        draw.line((0, y, w, y), fill=grid_col, width=1)

    for k in range(5):
        angle = (slide_idx * 0.7) + k * (2 * math.pi / 5)
        x2 = int(w * 0.5 + math.cos(angle) * 280)
        y2 = int(h * 0.5 + math.sin(angle) * 180)
        draw.line((w // 2, h // 2, x2, y2), fill=(*acc_rgb, 110), width=4)
        draw.ellipse((x2 - 22, y2 - 22, x2 + 22, y2 + 22), fill=(*acc_rgb, 180))

    draw.rounded_rectangle(
        (110, 170, w - 110, h - 170),
        radius=36,
        fill=(*card_rgb, 200),
        outline=(*acc_rgb, 190),
        width=4,
    )

    font_big = ImageFont.load_default()
    label = (heading or topic or "SLIDE")[:54]
    sub = (topic or "")[:68]
    draw.text((160, 260), f"0{slide_idx}" if slide_idx < 10 else str(slide_idx), fill=acc_rgb, font=font_big)
    draw.text((160, 320), label, fill=txt_rgb, font=font_big)
    if sub:
        draw.text((160, 370), sub, fill=txt_rgb, font=font_big)

    img = img.filter(ImageFilter.SMOOTH)
    digest = _dhash_rgb(img)
    attempt = 0
    while digest in seen_hashes and attempt < 8:
        attempt += 1
        draw.ellipse((80 + attempt * 35, 80, 110 + attempt * 35, 110), fill=(*acc_rgb, 210))
        digest = _dhash_rgb(img)

    out = io.BytesIO()
    img.save(out, format="JPEG", quality=88)
    return out.getvalue(), digest


def load_local_fallback_images(seen_hashes: set[str], limit: int = 6) -> list[tuple[bytes, str]]:
    if not FALLBACK_DIR.exists() or not FALLBACK_DIR.is_dir():
        return []
    results: list[tuple[bytes, str]] = []
    for path in sorted(FALLBACK_DIR.iterdir()):
        if not path.is_file() or path.suffix.lower() not in {".jpg", ".jpeg", ".png", ".webp"}:
            continue
        try:
            prepared = _prepare_image_bytes(path.read_bytes())
        except Exception:
            continue
        if not prepared:
            continue
        data, digest = prepared
        if digest in seen_hashes:
            continue
        seen_hashes.add(digest)
        results.append((data, digest))
        if len(results) >= limit:
            break
    return results


async def _download_and_prepare(session: ClientSession, img_url: str, seen_hashes: set[str]) -> tuple[bytes, str] | None:
    if _is_bad_image_url(img_url):
        return None
    try:
        async with session.get(img_url) as resp:
            if resp.status in (401, 403, 429) or resp.status != 200:
                return None
            ctype = (resp.headers.get("Content-Type") or "").lower()
            if ctype and "image" not in ctype and "octet-stream" not in ctype:
                return None
            raw = await resp.read()
            if not raw or len(raw) > 12_000_000:
                return None
            prepared = await asyncio.to_thread(_prepare_image_bytes, raw)
            if prepared is None:
                return None
            data, digest = prepared
            if digest in seen_hashes:
                return None
            return data, digest
    except Exception:
        return None


async def _fetch_pexels_image(session: ClientSession, query: str, seen_hashes: set[str]) -> tuple[bytes, str] | None:
    if not PEXELS_API_KEY or not await is_source_available("pexels"):
        return None
    url = f"https://api.pexels.com/v1/search?query={quote(query)}&per_page=5&orientation=landscape"
    async with session.get(url, headers={"Authorization": PEXELS_API_KEY}) as resp:
        if resp.status in (401, 403, 429):
            await mark_source_cooldown("pexels")
            return None
        if resp.status != 200:
            return None
        data = await resp.json(content_type=None)
    for photo in data.get("photos") or []:
        src = (photo.get("src") or {}).get("large") or (photo.get("src") or {}).get("medium") or ""
        if src:
            prepared = await _download_and_prepare(session, src, seen_hashes)
            if prepared is not None:
                return prepared
    return None


async def _fetch_pixabay_image(session: ClientSession, query: str, seen_hashes: set[str]) -> tuple[bytes, str] | None:
    if not PIXABAY_API_KEY or not await is_source_available("pixabay"):
        return None
    url = f"https://pixabay.com/api/?key={quote(PIXABAY_API_KEY)}&q={quote(query)}&image_type=photo&orientation=horizontal&per_page=6&safesearch=true"
    async with session.get(url) as resp:
        if resp.status in (401, 403, 429):
            await mark_source_cooldown("pixabay")
            return None
        if resp.status != 200:
            return None
        data = await resp.json(content_type=None)
    for hit in data.get("hits") or []:
        src = hit.get("largeImageURL") or hit.get("webformatURL") or ""
        if src:
            prepared = await _download_and_prepare(session, src, seen_hashes)
            if prepared is not None:
                return prepared
    return None


async def _fetch_commons_image(session: ClientSession, query: str, seen_hashes: set[str]) -> tuple[bytes, str] | None:
    if not await is_source_available("commons"):
        return None
    url = (
        "https://commons.wikimedia.org/w/api.php?action=query&generator=search&gsrnamespace=6"
        f"&gsrlimit=8&prop=imageinfo&iiprop=url|mime&format=json&origin=*&gsrsearch={quote(query)}"
    )
    async with session.get(url) as resp:
        if resp.status in (403, 429):
            await mark_source_cooldown("commons")
            return None
        if resp.status != 200:
            return None
        data = await resp.json(content_type=None)
    pages = (data.get("query") or {}).get("pages") or {}
    for page in pages.values():
        info = (page.get("imageinfo") or [{}])[0]
        mime = (info.get("mime") or "").lower()
        img_url = info.get("url") or ""
        if mime in ("image/jpeg", "image/png", "image/webp") and img_url and not _is_bad_image_url(img_url):
            prepared = await _download_and_prepare(session, img_url, seen_hashes)
            if prepared is not None:
                return prepared
    return None


async def _fetch_openverse_image(session: ClientSession, query: str, seen_hashes: set[str]) -> tuple[bytes, str] | None:
    if not await is_source_available("openverse"):
        return None
    url = f"https://api.openverse.org/v1/images/?q={quote(query)}&page_size=6"
    async with session.get(url) as resp:
        if resp.status in (403, 429):
            await mark_source_cooldown("openverse")
            return None
        if resp.status != 200:
            return None
        data = await resp.json(content_type=None)
    for item in data.get("results") or []:
        img_url = item.get("url") or ""
        if img_url and not _is_bad_image_url(img_url):
            prepared = await _download_and_prepare(session, img_url, seen_hashes)
            if prepared is not None:
                return prepared
    return None


async def _fetch_wikipedia_fallback_image(session: ClientSession, query: str, seen_hashes: set[str]) -> tuple[bytes, str] | None:
    if not await is_source_available("wikipedia"):
        return None
    search_url = f"https://en.wikipedia.org/w/api.php?action=query&list=search&srlimit=3&format=json&origin=*&srsearch={quote(query)}"
    async with session.get(search_url) as resp:
        if resp.status in (403, 429):
            await mark_source_cooldown("wikipedia")
            return None
        if resp.status != 200:
            return None
        data = await resp.json(content_type=None)
    for item in ((data.get("query") or {}).get("search")) or []:
        title = (item.get("title") or "").strip()
        if not title:
            continue
        try:
            async with session.get(f"https://en.wikipedia.org/api/rest_v1/page/summary/{quote(title)}") as s_resp:
                if s_resp.status != 200:
                    continue
                s_data = await s_resp.json(content_type=None)
                for src in (
                    ((s_data.get("originalimage") or {}).get("source")) or "",
                    ((s_data.get("thumbnail") or {}).get("source")) or "",
                ):
                    if src:
                        prepared = await _download_and_prepare(session, src, seen_hashes)
                        if prepared is not None:
                            return prepared
        except Exception:
            continue
    return None


async def call_optional_claude(session: ClientSession, prompt: str, timeout_s: float = 10.0) -> str | None:
    if not CLAUDE_API_KEY or not CLAUDE_MODEL:
        return None
    headers = {"x-api-key": CLAUDE_API_KEY, "anthropic-version": "2023-06-01", "content-type": "application/json"}
    payload = {"model": CLAUDE_MODEL, "max_tokens": 500, "temperature": 0.2, "messages": [{"role": "user", "content": prompt}]}
    try:
        async with session.post("https://api.anthropic.com/v1/messages", headers=headers, json=payload, timeout=ClientTimeout(total=timeout_s)) as resp:
            if resp.status != 200:
                return None
            data = await resp.json(content_type=None)
            return "\n".join(b.get("text", "") for b in (data.get("content") or []) if isinstance(b, dict)).strip() or None
    except Exception:
        return None


async def _call_gemini_with_retries(gate: GeminiGate, prompt: str, temperature: float = 0.65, max_attempts: int = 3) -> str:
    last_exc: Exception | None = None
    models = await gate.active_models()
    for model_id in models:
        for attempt in range(max_attempts):
            try:
                cfg = types.GenerateContentConfig(response_mime_type="application/json", temperature=temperature)
                resp = await gate.generate_content(model=model_id, contents=prompt, config=cfg)
                text = getattr(resp, "text", "") or ""
                if text.strip():
                    return text
            except Exception as exc:
                last_exc = exc
                msg = str(exc)
                if "404" in msg or "NOT_FOUND" in msg or "no longer available" in msg:
                    await gate.mark_dead(model_id)
                    break
                if not any(code in msg for code in ("503", "429", "500", "UNAVAILABLE", "overloaded")):
                    break
                await asyncio.sleep(min(18.0, (2.0 * (2**attempt)) + random.uniform(0.3, 1.2)))
    if last_exc:
        raise last_exc
    return ""


async def _verify_image_with_ai(gate: GeminiGate, raw: bytes, topic: str, heading: str) -> tuple[int, str]:
    try:
        prompt = (
            "Score this presentation photo 0..10. Penalize text, watermarks, logos, flags, collages, blur.\n"
            f"Topic: {topic}. Slide: {heading}.\n"
            'Return JSON: {"score": 0..10, "reason": "short"}'
        )
        resp = await gate.generate_content(
            model=gate.vision_model,
            contents=[types.Part.from_bytes(data=raw, mime_type="image/jpeg"), prompt],
            config=types.GenerateContentConfig(response_mime_type="application/json", temperature=0.1),
        )
        match = re.search(r"\{.*\}", (getattr(resp, "text", "") or ""), flags=re.DOTALL)
        if not match:
            return 6, "no_json"
        obj = json.loads(match.group(0))
        return max(0, min(10, int(obj.get("score", 5)))), str(obj.get("reason") or "")
    except Exception as exc:
        return 6, f"vision_err:{exc}"


async def propose_photo_queries(gate: GeminiGate, session: ClientSession, topic: str, heading: str, mood: str, base_q: str) -> list[str]:
    prompt = (
        "Give 3 short English stock-photo search queries (2-4 words each) for this slide.\n"
        f"Topic: {topic}. Slide: {heading}. Style mood: {mood or 'editorial photography'}. Current: {base_q}.\n"
        'Return JSON: {"queries": ["...", "...", "..."]}'
    )
    variants: list[str] = []
    sources: list[str | None] = [await call_optional_claude(session, prompt, timeout_s=6.0)]
    if not base_q or re.search(r"[а-яёіїєґ]", topic, re.I):
        try:
            sources.append(await _call_gemini_with_retries(gate, prompt, 0.4, 2))
        except Exception:
            pass
    for raw_source in sources:
        if not raw_source:
            continue
        match = re.search(r"\{.*\}", raw_source, flags=re.DOTALL)
        if not match:
            continue
        try:
            for q in json.loads(match.group(0)).get("queries") or []:
                clean = _sanitize_query(str(q))
                if clean and clean not in variants:
                    variants.append(clean)
        except Exception:
            pass
    if base_q and base_q not in variants:
        variants.insert(0, base_q)
    for extra in (_sanitize_query(topic), "wildlife nature photography"):
        if extra and extra not in variants:
            variants.append(extra)
    return variants[:4]


async def _generate_ai_image(gate: GeminiGate, query: str, mood: str, seen_hashes: set[str]) -> tuple[bytes, str] | None:
    prompt = f"Editorial photograph of {query}, {mood or 'natural light'}, sharp, no text, no watermark, no border"
    raw = await gate.generate_image_bytes(prompt)
    if not raw:
        return None
    prepared = await asyncio.to_thread(_prepare_image_bytes, raw)
    if prepared is None:
        return None
    data, digest = prepared
    if digest in seen_hashes:
        return None
    return data, digest


async def attach_images_council(
    gate: GeminiGate, slides_data: list[dict], max_slides: int, directives: dict,
    topic: str, deadline: Deadline, seed_images: dict[str, tuple[bytes, str]] | None = None,
) -> list[dict]:
    if directives.get("no_images"):
        return [dict(s, _image_bytes=None, _image_hash="") for s in slides_data[:MAX_SLIDES]]

    mood = (directives.get("photo_theme") or "").strip()
    palette = directives["palette"]
    max_photos = max(2, min(12, (max_slides * 2 + 2) // 3))
    sem = asyncio.Semaphore(PHOTO_CONCURRENCY)
    hash_lock = asyncio.Lock()
    seen_hashes: set[str] = set()
    timeout = ClientTimeout(total=15)
    headers = {"User-Agent": "pptx-telegram-bot/18.0"}
    enriched = [dict(s, _image_bytes=None, _image_hash="") for s in slides_data[:MAX_SLIDES]]

    reused_indices: set[int] = set()
    if seed_images:
        for i, item in enumerate(enriched):
            role = str(item.get("role") or "content").lower()
            key = f"{role}:{(item.get('heading') or '').strip().lower()}"
            cached = seed_images.get(key)
            if cached:
                data, digest = cached
                if data and digest not in seen_hashes:
                    seen_hashes.add(digest)
                    item["_image_bytes"] = data
                    item["_image_hash"] = digest
                    reused_indices.add(i)

    candidates_idx = [
        i for i, item in enumerate(enriched)
        if i not in reused_indices and str(item.get("role") or "content").lower() not in ("facts", "quiz")
    ][: max(0, max_photos - len(reused_indices))]

    fetchers = (
        ("pexels", _fetch_pexels_image),
        ("pixabay", _fetch_pixabay_image),
        ("commons", _fetch_commons_image),
        ("openverse", _fetch_openverse_image),
        ("wikipedia", _fetch_wikipedia_fallback_image),
    )

    async def process_slide(session: ClientSession, idx: int) -> None:
        item = enriched[idx]
        heading = str(item.get("heading") or "")
        base_q = _sanitize_query(str(item.get("image_query") or ""))

        async with sem:
            queries = await propose_photo_queries(gate, session, topic, heading, mood, base_q)
            best_candidate: tuple[bytes, str] | None = None
            best_score = -1

            if deadline.has_time(12.0):
                for round_idx in range(MAX_PHOTO_ROUNDS):
                    if round_idx >= len(queries) or not deadline.has_time(10.0):
                        break
                    q = queries[round_idx]
                    async with hash_lock:
                        snapshot_hashes = set(seen_hashes)

                    for src_name, fetcher in fetchers:
                        if not await is_source_available(src_name):
                            continue
                        try:
                            candidate = await asyncio.wait_for(fetcher(session, q, snapshot_hashes), timeout=7.0)
                        except Exception:
                            candidate = None
                        if candidate is None:
                            continue
                        data, digest = candidate
                        try:
                            score, _ = await asyncio.wait_for(_verify_image_with_ai(gate, data, topic, heading), timeout=10.0)
                        except Exception:
                            score = 6
                        if score > best_score:
                            best_score = score
                            best_candidate = (data, digest)
                        if score >= MIN_PHOTO_SCORE:
                            logger.info("Photo selected (%s): %s", src_name, SOURCE_CODES["src_ok"])
                            break
                    if best_score >= MIN_PHOTO_SCORE:
                        break

            if (best_candidate is None or best_score < MIN_PHOTO_SCORE) and ENABLE_AI_IMAGES and deadline.has_time(12.0):
                async with hash_lock:
                    snapshot_hashes = set(seen_hashes)
                ai_candidate = await _generate_ai_image(gate, queries[0] if queries else topic, mood, snapshot_hashes)
                if ai_candidate is not None:
                    data, digest = ai_candidate
                    try:
                        score, _ = await asyncio.wait_for(_verify_image_with_ai(gate, data, topic, heading), timeout=10.0)
                    except Exception:
                        score = 7
                    if score >= best_score:
                        best_score = score
                        best_candidate = (data, digest)

        if best_candidate is not None and best_score >= 5:
            data, digest = best_candidate
            async with hash_lock:
                if digest not in seen_hashes:
                    seen_hashes.add(digest)
                    item["_image_bytes"] = data
                    item["_image_hash"] = digest
                    return

        async with hash_lock:
            local_pool = load_local_fallback_images(seen_hashes, limit=1)
            if local_pool:
                data, digest = local_pool[0]
                item["_image_bytes"] = data
                item["_image_hash"] = digest
                logger.info("Fallback image: %s", SOURCE_CODES["src_fallback_dir"])
                return
            data, digest = _generate_procedural_illustration(topic, heading, idx + 1, palette, seen_hashes)
            seen_hashes.add(digest)
            item["_image_bytes"] = data
            item["_image_hash"] = digest
            logger.info("Fallback image: %s", SOURCE_CODES["src_procedural"])

    if candidates_idx:
        async with ClientSession(timeout=timeout, headers=headers) as session:
            await asyncio.gather(*(process_slide(session, i) for i in candidates_idx))

    return enriched


def _set_shape_opacity(shape, opacity_percent: int) -> None:
    clamped = max(0, min(100, int(opacity_percent)))
    fill = shape.fill._fill
    solid = fill.find(qn("a:solidFill"))
    if solid is None:
        return
    for child in list(solid):
        alpha = child.find(qn("a:alpha"))
        if alpha is not None:
            child.remove(alpha)
        el = ET.SubElement(child, qn("a:alpha"))
        el.set("val", str(clamped * 1000))


def _clean_text_line(text: str) -> str:
    return re.sub(r"\s+", " ", FORBIDDEN_META_RE.sub("", text or "")).strip(" :;-")


def _strip_leading_number(text: str) -> str:
    return _LEADING_NUM_RE.sub("", (text or "").strip()).strip()


def _normalize_strict_order(
    slides: list[dict], lang_meta: dict[str, str], target_count: int, reserve_quiz: bool = False
) -> list[dict]:
    total_body = expected_body_slides_count(target_count)
    body_slots = max(1, total_body - (1 if reserve_quiz and total_body >= 2 else 0))

    intro = facts = conclusion = None
    body: list[dict] = []
    for item in slides:
        if not isinstance(item, dict):
            continue
        role = str(item.get("role") or "content").strip().lower()
        clean = {
            **item,
            "heading": _clean_text_line(str(item.get("heading") or "")),
            "lead": _clean_text_line(str(item.get("lead") or "")),
            "fact": _clean_text_line(str(item.get("fact") or "")),
            "bullets": [b for b in (_clean_text_line(str(x)) for x in (item.get("bullets") or [])) if b],
        }
        if role in ("intro", "introduction") and intro is None:
            intro = {**clean, "role": "intro", "heading": clean["heading"] or lang_meta["intro_heading"]}
        elif role in ("facts", "interesting_facts") and facts is None:
            facts = {**clean, "role": "facts", "heading": clean["heading"] or lang_meta["facts_heading"]}
        elif role in ("conclusion", "outro", "summary") and conclusion is None:
            conclusion = {**clean, "role": "conclusion", "heading": clean["heading"] or lang_meta["conclusion_heading"]}
        else:
            body.append({**clean, "role": "content", "heading": clean["heading"] or lang_meta["default_title"]})

    intro = intro or {"role": "intro", "heading": lang_meta["intro_heading"], "lead": lang_meta["default_subtitle"], "bullets": [], "fact": "", "image_query": ""}
    facts = facts or {"role": "facts", "heading": lang_meta["facts_heading"], "lead": "", "bullets": [], "fact": "", "image_query": ""}
    conclusion = conclusion or {"role": "conclusion", "heading": lang_meta["conclusion_heading"], "lead": "", "bullets": [], "fact": "", "image_query": ""}

    if body_slots == 1:
        return [intro]
    if body_slots == 2:
        return [intro, conclusion]
    if body_slots == 3:
        return [intro, facts, conclusion]
    content_needed = max(0, body_slots - 3)
    return ([intro] + body[:content_needed] + [facts, conclusion])[:body_slots]


def _check_language_match(text: str, lang_meta: dict[str, str]) -> bool:
    iso = (lang_meta.get("iso") or "").lower()
    sample = (text or "").strip()
    if not sample:
        return True
    if iso == "uk":
        has_uk = bool(re.search(r"[іїєґІЇЄҐ]", sample))
        has_ru_only = bool(re.search(r"[ыэъЫЭЪ]", sample))
        if has_ru_only and not has_uk:
            return False
    return True


def _extract_quiz_questions(slides: list[dict], topic: str, lang_meta: dict[str, str]) -> list[str]:
    questions: list[str] = []
    for s in slides:
        role = str(s.get("role") or "").lower()
        bullets = s.get("bullets") or []
        kept: list[str] = []
        for b in bullets:
            txt = _clean_text_line(str(b))
            if "?" in txt:
                clean_q = _strip_leading_number(txt)
                if clean_q and clean_q not in questions:
                    questions.append(clean_q)
                if role == "conclusion":
                    continue
            kept.append(txt)
        if role == "conclusion":
            s["bullets"] = kept or [lang_meta["default_bullet"]]

    if len(questions) < 3:
        iso = (lang_meta.get("iso") or "").lower()
        fallback = {
            "de": [
                f"Welche Hauptmerkmale prägen das Thema «{topic}»?",
                f"Welcher Fakt über «{topic}» überrascht am meisten?",
                f"Welche Schlussfolgerung lässt sich aus «{topic}» ziehen?",
            ],
            "uk": [
                f"Які ключові ознаки визначають тему «{topic}»?",
                f"Який факт про «{topic}» є найбільш показовим?",
                f"Який головний висновок можна зробити щодо «{topic}»?",
            ],
            "en": [
                f"What are the core traits of «{topic}»?",
                f"Which fact about «{topic}» stands out most?",
                f"What is the main takeaway from «{topic}»?",
            ],
        }.get(iso, [
            f"Какие главные признаки раскрывают тему «{topic}»?",
            f"Какой факт о «{topic}» наиболее показателен?",
            f"Какой основной вывод можно сделать по теме «{topic}»?",
        ])
        for q in fallback:
            clean_q = _strip_leading_number(q)
            if clean_q not in questions:
                questions.append(clean_q)
            if len(questions) >= 3:
                break
    return questions[:4]


def ensure_min_slide_content(slides: list[dict], topic: str, lang_meta: dict[str, str], min_chars: int = 45) -> None:
    iso = (lang_meta.get("iso") or "").lower()
    fallback_tail = {
        "uk": f"Ключовий підсумок теми «{topic}»: поєднання біології, поведінки та практичних спостережень.",
        "de": f"Wichtiges Fazit zu «{topic}»: Kombination aus Verhalten, Biologie und alltagsnahen Beobachtungen.",
        "en": f"Key takeaway on «{topic}»: a clear balance of biology, behavior, and practical observations.",
    }.get(iso, f"Главный итог по теме «{topic}»: сочетание биологии, поведения и наглядных фактов.")

    for s in slides:
        role = str(s.get("role") or "content").lower()
        bullets = [str(b).strip() for b in (s.get("bullets") or []) if str(b).strip()]
        if role == "quiz":
            if len(bullets) < 3:
                for q in _extract_quiz_questions(slides, topic, lang_meta):
                    if q not in bullets:
                        bullets.append(q)
                    if len(bullets) >= 3:
                        break
            s["bullets"] = bullets[:4]
            continue
        if sum(len(b) for b in bullets) < min_chars:
            bullets.append(fallback_tail)
            if len(bullets) < 2:
                bullets.append(lang_meta["default_bullet"])
            s["bullets"] = bullets[:5]


async def ai_audit_deck(
    gate: GeminiGate, topic: str, title: str, subtitle: str,
    slides: list[dict], lang_meta: dict[str, str], details: str, directives: dict,
) -> list[str]:
    compact_slides = [{"role": s.get("role"), "heading": s.get("heading"), "bullets": (s.get("bullets") or [])[:4]} for s in slides]
    prompt = (
        "You are a strict QA reviewer for a presentation.\n"
        f"Topic: {topic}. Target language: {lang_meta['name']} ({lang_meta.get('iso') or 'custom'}).\n"
        f"User details: {details or 'none'}. Require quiz: {bool(directives.get('require_quiz'))}.\n"
        f"Deck JSON: {json.dumps({'title': title, 'subtitle': subtitle, 'slides': compact_slides}, ensure_ascii=False)[:6000]}\n"
        'Return JSON: {"ok": true/false, "issues": ["short reason"]}'
    )
    try:
        raw = await _call_gemini_with_retries(gate, prompt, 0.1, 2)
        match = re.search(r"\{.*\}", raw, flags=re.DOTALL)
        if not match:
            return []
        obj = json.loads(match.group(0))
        if obj.get("ok") is False:
            reasons = [str(x).strip() for x in (obj.get("issues") or []) if str(x).strip()]
            return [f"ai_audit:{r}" for r in reasons[:5]] or ["ai_audit:quality_failed"]
    except Exception as exc:
        logger.warning("AI audit skipped: %s", exc)
    return []


def verify_presentation_requirements(
    title: str, subtitle: str, slides: list[dict], pptx_bytes: bytes,
    expected_count: int, lang_meta: dict[str, str], directives: dict,
) -> list[str]:
    issues: list[str] = []
    expected_body = expected_body_slides_count(expected_count)
    if len(slides) != expected_body:
        issues.append(f"body_slide_count:{len(slides)}!={expected_body}")
    if not _clean_text_line(title):
        issues.append("empty_title")
    if not _check_language_match(f"{title} {subtitle}", lang_meta):
        issues.append("title_language_mismatch")

    default_bullet = lang_meta["default_bullet"].lower()
    seen_headings: set[str] = set()
    seen_hashes: set[str] = set()
    all_text_parts: list[str] = [title, subtitle]

    for idx, s in enumerate(slides, start=1):
        heading = str(s.get("heading") or "").strip()
        bullets = [str(b).strip() for b in (s.get("bullets") or []) if str(b).strip()]
        if not heading or not bullets:
            issues.append(f"empty_slide_{idx}")
            continue
        h_key = heading.lower()
        if h_key in seen_headings:
            issues.append(f"duplicate_heading_slide_{idx}")
        seen_headings.add(h_key)
        if any(b.lower() == default_bullet for b in bullets):
            issues.append(f"placeholder_bullet_slide_{idx}")
        if sum(len(b) for b in bullets) < 35:
            issues.append(f"thin_content_slide_{idx}")
        if not _check_language_match(f"{heading} {' '.join(bullets)}", lang_meta):
            issues.append(f"language_mismatch_slide_{idx}")
        img_bytes = s.get("_image_bytes")
        if img_bytes is not None:
            if not isinstance(img_bytes, (bytes, bytearray)) or len(img_bytes) == 0:
                issues.append(f"empty_image_slide_{idx}")
            digest = str(s.get("_image_hash") or "")
            if digest:
                if digest in seen_hashes:
                    issues.append("duplicate_images_detected")
                seen_hashes.add(digest)
        all_text_parts.extend([heading, str(s.get("lead") or ""), *bullets])

    if directives.get("require_quiz"):
        if expected_body >= 2 and not any(str(s.get("role") or "").lower() == "quiz" for s in slides):
            issues.append("missing_quiz_slide")
        joined = " ".join(all_text_parts).lower()
        if "?" not in joined and not any(k in joined for k in ("запитан", "вопрос", "quiz", "питання", "fragen")):
            issues.append("missing_review_questions")

    if not directives.get("no_images"):
        img_count = sum(1 for s in slides if s.get("_image_bytes"))
        if img_count == 0:
            issues.append("no_verified_images")

    if not pptx_bytes or len(pptx_bytes) < 2000:
        issues.append("pptx_too_small")
    else:
        try:
            prs = Presentation(io.BytesIO(pptx_bytes))
            expected_total = 1 + expected_body
            if len(prs.slides) != expected_total:
                issues.append(f"pptx_slide_count:{len(prs.slides)}!={expected_total}")
            extracted_chars = 0
            picture_shapes = 0
            for sl in prs.slides:
                for sh in sl.shapes:
                    if sh.shape_type == 13:
                        picture_shapes += 1
                    if sh.has_text_frame:
                        extracted_chars += len((sh.text_frame.text or "").strip())
            if extracted_chars < 120:
                issues.append("pptx_empty_text")
            if not directives.get("no_images") and picture_shapes == 0:
                issues.append("pptx_missing_pictures")
        except Exception as exc:
            issues.append(f"pptx_corrupt:{exc}")

    return issues


def build_pptx(
    title: str,
    subtitle: str,
    slides_data: list[dict],
    lang_meta: dict[str, str],
    directives: dict,
) -> bytes:
    palette = directives["palette"]
    verbosity = directives["verbosity"]
    rainbow_bg = bool(directives.get("rainbow_bg"))
    include_thanks = bool(directives.get("include_thanks"))
    illustrated_bg = bool(directives.get("illustrated_bg"))

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    slide = prs.slides.add_slide(blank)
    bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(7.5))
    bg.fill.solid()
    bg.fill.fore_color.rgb = palette["title_bg"]
    bg.line.fill.background()

    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.9), Inches(2.05), Inches(1.4), Inches(0.1))
    bar.fill.solid()
    bar.fill.fore_color.rgb = palette["accent"]
    bar.line.fill.background()

    tf = slide.shapes.add_textbox(Inches(0.9), Inches(2.35), Inches(11.5), Inches(2.3)).text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = (_clean_text_line(title) or lang_meta["default_title"])[:120]
    p.font.size = Pt(44)
    p.font.bold = True
    p.font.color.rgb = palette["title_fg"]

    stf = slide.shapes.add_textbox(Inches(0.9), Inches(4.55), Inches(10.8), Inches(1.3)).text_frame
    stf.word_wrap = True
    sp = stf.paragraphs[0]
    sp.text = (_clean_text_line(subtitle) or lang_meta["default_subtitle"])[:180]
    sp.font.size = Pt(22)
    sp.font.color.rgb = palette["title_sub"]

    max_bullets = 4 if verbosity == "compact" else (8 if verbosity == "detailed" else 5)
    bullet_pt = Pt(20 if verbosity == "compact" else (15 if verbosity == "detailed" else 18))
    bullet_limit = 420 if verbosity == "detailed" else 280

    for idx, item in enumerate((slides_data or [])[:MAX_SLIDES], start=1):
        slide_pal = RAINBOW_SLIDE_PALETTES[(idx - 1) % len(RAINBOW_SLIDE_PALETTES)] if rainbow_bg else palette
        role = str(item.get("role") or "content").lower()
        heading = (_clean_text_line(str(item.get("heading") or "")) or f"{idx}")[:120]
        lead = "" if verbosity == "compact" else _clean_text_line(str(item.get("lead") or ""))[:240]
        fact = (
            ""
            if (verbosity == "compact" or role in ("facts", "conclusion", "quiz"))
            else _clean_text_line(str(item.get("fact") or ""))[:220]
        )
        raw_img = item.get("_image_bytes")
        img_bytes: bytes | None = bytes(raw_img) if isinstance(raw_img, (bytes, bytearray)) and len(raw_img) > 0 else None

        slide = prs.slides.add_slide(blank)
        s_bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(7.5))
        s_bg.fill.solid()
        s_bg.fill.fore_color.rgb = slide_pal["slide_bg"]
        s_bg.line.fill.background()

        if illustrated_bg and img_bytes:
            try:
                bg_pic = slide.shapes.add_picture(
                    io.BytesIO(img_bytes), Inches(0), Inches(0), width=Inches(13.333), height=Inches(7.5)
                )
                slide.shapes._spTree.remove(bg_pic._element)
                slide.shapes._spTree.insert(2, bg_pic._element)
                card = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.55), Inches(0.25), Inches(12.23), Inches(7.0))
                card.fill.solid()
                card.fill.fore_color.rgb = slide_pal["slide_bg"]
                _set_shape_opacity(card, 84)
                card.line.color.rgb = slide_pal["accent"]
            except Exception as exc:
                logger.warning("background picture failed on slide %d: %s", idx, exc)

        top_bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.7), Inches(0.42), Inches(0.12), Inches(0.72))
        top_bar.fill.solid()
        top_bar.fill.fore_color.rgb = slide_pal["accent"]
        top_bar.line.fill.background()

        t_tf = slide.shapes.add_textbox(Inches(0.98), Inches(0.35), Inches(11.65), Inches(0.9)).text_frame
        t_tf.word_wrap = True
        tp = t_tf.paragraphs[0]
        tp.text = heading
        tp.font.size = Pt(29)
        tp.font.bold = True
        tp.font.color.rgb = slide_pal["text_fg"]

        clean_bullets = [
            b[:bullet_limit]
            for b in (_clean_text_line(str(x)) for x in (item.get("bullets") or []))
            if b
        ][:max_bullets]
        use_side_photo = bool(img_bytes) and not illustrated_bg and role != "quiz"
        text_width = Inches(6.55) if use_side_photo else Inches(11.8)
        y_cursor = Inches(1.35)

        if lead:
            l_tf = slide.shapes.add_textbox(Inches(0.7), y_cursor, text_width, Inches(0.75)).text_frame
            l_tf.word_wrap = True
            lp = l_tf.paragraphs[0]
            lp.text = lead
            lp.font.size = Pt(18)
            lp.font.italic = True
            lp.font.color.rgb = slide_pal["muted_fg"]
            y_cursor += Inches(0.72)

        has_banner = bool(fact) or (role in ("conclusion", "quiz") and include_thanks)
        b_tf = slide.shapes.add_textbox(Inches(0.7), y_cursor, text_width, Inches(4.05 if has_banner else 5.2)).text_frame
        b_tf.word_wrap = True
        for b_idx, bullet in enumerate(clean_bullets):
            bp = b_tf.paragraphs[0] if b_idx == 0 else b_tf.add_paragraph()
            clean_b = _strip_leading_number(bullet) if role == "quiz" else bullet
            prefix = f"{b_idx + 1}. " if role == "quiz" else "▪ "
            bp.text = f"{prefix}{clean_b}"
            bp.font.size = bullet_pt if not use_side_photo else Pt(max(14, int(bullet_pt.pt) - 1))
            bp.font.color.rgb = slide_pal["text_fg"]
            bp.space_after = Pt(10 if role == "quiz" else (8 if verbosity == "detailed" else 10))

        if fact:
            f_card = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.7), Inches(6.22), text_width, Inches(0.76))
            f_card.fill.solid()
            f_card.fill.fore_color.rgb = slide_pal["fact_bg"]
            f_card.line.fill.background()
            f_tf = slide.shapes.add_textbox(Inches(0.88), Inches(6.26), text_width - Inches(0.35), Inches(0.68)).text_frame
            f_tf.word_wrap = True
            f_tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            fp = f_tf.paragraphs[0]
            fp.text = f"{lang_meta['fact_label']}: {fact[:170]}"
            fp.font.size = Pt(13)
            fp.font.bold = True
            fp.font.color.rgb = slide_pal["text_fg"]
        elif role in ("conclusion", "quiz") and include_thanks:
            t_card = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.7), Inches(6.22), Inches(11.93), Inches(0.82))
            t_card.fill.solid()
            t_card.fill.fore_color.rgb = slide_pal["fact_bg"]
            t_card.line.fill.background()
            t_tf = slide.shapes.add_textbox(Inches(0.9), Inches(6.34), Inches(11.53), Inches(0.6)).text_frame
            t_tf.word_wrap = True
            t_tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            tp_end = t_tf.paragraphs[0]
            tp_end.text = lang_meta["thanks_default"]
            tp_end.alignment = PP_ALIGN.CENTER
            tp_end.font.size = Pt(20)
            tp_end.font.bold = True
            tp_end.font.color.rgb = slide_pal["text_fg"]

        if use_side_photo and img_bytes:
            try:
                slide.shapes.add_picture(io.BytesIO(img_bytes), Inches(7.55), Inches(1.45), width=Inches(5.08))
            except Exception as exc:
                logger.warning("add_picture failed on slide %d: %s", idx, exc)

    out = io.BytesIO()
    prs.save(out)
    return out.getvalue()


def _parse_deck_json(raw_text: str, fallback_topic: str) -> tuple[str, str, list[dict]]:
    text = re.sub(r"^```(?:json)?\s*|\s*```$", "", (raw_text or "").strip(), flags=re.MULTILINE).strip()
    match = re.search(r"\{.*\}", text, flags=re.DOTALL)
    data = json.loads(match.group(0) if match else text)
    slides = data.get("slides")
    if not isinstance(data, dict) or not isinstance(slides, list) or not slides:
        raise ValueError("Invalid deck JSON")
    return (
        str(data.get("title") or fallback_topic).strip()[:120],
        str(data.get("subtitle") or "").strip()[:180],
        slides,
    )


async def generate_deck(
    gate: GeminiGate, topic: str, slide_count: int, lang_meta: dict[str, str],
    details: str, directives: dict, strict_retry_note: str = "",
) -> tuple[str, str, list[dict], str]:
    reserve_quiz = bool(directives.get("require_quiz")) and expected_body_slides_count(slide_count) >= 2
    content_slides = max(0, slide_count - (5 if reserve_quiz else 4))
    bullets_hint = "5-7 detailed points" if directives["verbosity"] == "detailed" else "3-5 concise points"
    quiz_req = (
        f" Also provide 3-4 clear review questions for '{lang_meta['quiz_heading']}'."
        if reserve_quiz else ""
    )
    prompt = (
        f"Create a presentation JSON for topic «{topic}» {lang_meta['prompt_lang']}. "
        f"Verbosity: {directives['verbosity']} ({bullets_hint}). Details: {details or 'none'}.{quiz_req} "
        f"Strict order: 1 intro ('{lang_meta['intro_heading']}'), {content_slides} content, "
        f"1 facts ('{lang_meta['facts_heading']}'), 1 conclusion ('{lang_meta['conclusion_heading']}'). "
        f"{strict_retry_note}"
        'Return ONLY JSON: {"title":"...","subtitle":"...","slides":[{"role":"intro","heading":"...","lead":"...","bullets":["..."],"fact":"...","image_query":"short english photo query"}]}'
    )
    raw = await _call_gemini_with_retries(gate, prompt, 0.55 if strict_retry_note else 0.65, 3)
    title, subtitle, raw_slides = _parse_deck_json(raw, topic)
    normalized = _normalize_strict_order(raw_slides, lang_meta, slide_count, reserve_quiz=reserve_quiz)
    if reserve_quiz:
        quiz_items = _extract_quiz_questions(normalized, topic, lang_meta)
        normalized.append({
            "role": "quiz",
            "heading": lang_meta["quiz_heading"],
            "lead": "",
            "bullets": quiz_items,
            "fact": "",
            "image_query": "",
        })
    ensure_min_slide_content(normalized, topic, lang_meta)
    return title, subtitle, normalized, topic


async def start_http_server() -> web.AppRunner:
    port_raw = (os.getenv("PORT") or "10000").strip()
    port = int(port_raw) if port_raw.isdigit() else 10000
    app = web.Application()
    app.router.add_get("/", lambda _r: web.Response(text="ok"))
    app.router.add_get("/health", lambda _r: web.Response(text="ok"))
    runner = web.AppRunner(app, access_log=None)
    await runner.setup()
    await web.TCPSite(runner, host="0.0.0.0", port=port).start()
    return runner


async def _try_acquire_build(uid: int) -> bool:
    async with build_state_lock:
        if uid in active_builds:
            return False
        active_builds.add(uid)
        return True


async def _release_build(uid: int) -> None:
    async with build_state_lock:
        active_builds.discard(uid)


def _format_issue(item: str) -> str:
    if item.startswith("generation_error:"):
        logger.error("Generation error detail: %s", item)
        return "ошибка ответа модели (подробности в логах)"
    if item.startswith("build_timeout:"):
        return f"превышен лимит времени сборки ({item.split(':', 1)[-1]})"
    for prefix in (
        "thin_content_slide_",
        "empty_slide_",
        "duplicate_heading_slide_",
        "language_mismatch_slide_",
    ):
        if item.startswith(prefix):
            idx = item.rsplit("_", 1)[-1]
            base = CHECK_CODES.get(prefix[:-1], prefix[:-1])
            return f"{base} (слайд {idx})"
    return CHECK_CODES.get(item, item)


async def main() -> None:
    bot_token = require_env("BOT_TOKEN")
    gemini_api_key = require_env("GEMINI_API_KEY")
    runner = await start_http_server()
    bot = Bot(token=bot_token)
    dp = Dispatcher()
    gate = GeminiGate(genai.Client(api_key=gemini_api_key), concurrency=GEMINI_CONCURRENCY)
    await gate.probe_models()

    stop_event = asyncio.Event()
    loop = asyncio.get_running_loop()
    for sig in (signal.SIGINT, signal.SIGTERM):
        try:
            loop.add_signal_handler(sig, stop_event.set)
        except NotImplementedError:
            pass

    @dp.message(CommandStart())
    async def cmd_start(message: Message) -> None:
        uid = message.from_user.id if message.from_user else 0
        async with settings_locks[uid]:
            awaiting_input.pop(uid, None)
            kb = build_controls_keyboard(uid)
        await message.answer("Готов к сборке презентаций. Выбери параметры или отправь тему.", reply_markup=kb)

    @dp.message(Command("slides"))
    async def cmd_slides(message: Message) -> None:
        uid = message.from_user.id if message.from_user else 0
        parts = (message.text or "").split(maxsplit=1)
        if len(parts) == 2 and parts[1].strip().isdigit():
            async with settings_locks[uid]:
                user_slide_counts[uid] = clamp_slides(int(parts[1].strip()))
                count = user_slide_counts[uid]
                kb = build_controls_keyboard(uid)
            await message.answer(f"Слайдов: {count}", reply_markup=kb)
            return
        async with settings_locks[uid]:
            awaiting_input[uid] = "slides"
        await message.answer(f"Число слайдов ({MIN_SLIDES}–{MAX_SLIDES}):")

    @dp.message(Command("lang"))
    async def cmd_lang(message: Message) -> None:
        uid = message.from_user.id if message.from_user else 0
        parts = (message.text or "").split(maxsplit=1)
        if len(parts) == 2:
            val = parts[1].strip()
            async with settings_locks[uid]:
                if val.lower() in LANG_META:
                    user_languages[uid] = val.lower()
                    user_custom_languages.pop(uid, None)
                else:
                    user_custom_languages[uid] = val[:MAX_CUSTOM_LANG_LEN]
                kb = build_controls_keyboard(uid)
            await message.answer("Язык обновлён.", reply_markup=kb)
            return
        async with settings_locks[uid]:
            awaiting_input[uid] = "lang"
        await message.answer("Напиши язык:")

    @dp.message(Command("details"))
    async def cmd_details(message: Message) -> None:
        uid = message.from_user.id if message.from_user else 0
        parts = (message.text or "").split(maxsplit=1)
        if len(parts) == 2:
            val = parts[1].strip()
            async with settings_locks[uid]:
                if val.lower() in ("clear", "reset", "сброс"):
                    user_details.pop(uid, None)
                else:
                    user_details[uid] = val[:MAX_DETAILS_LEN]
                kb = build_controls_keyboard(uid)
            await message.answer("Детали обновлены.", reply_markup=kb)
            return
        async with settings_locks[uid]:
            awaiting_input[uid] = "details"
        await message.answer("Напиши детали:")

    @dp.callback_query(F.data.startswith("slides:"))
    async def on_slides_cb(callback: CallbackQuery) -> None:
        uid = callback.from_user.id if callback.from_user else 0
        val = (callback.data or "").split(":", 1)[-1]
        kb = None
        async with settings_locks[uid]:
            if val == "custom":
                awaiting_input[uid] = "slides"
            elif val.isdigit():
                user_slide_counts[uid] = clamp_slides(int(val))
                kb = build_controls_keyboard(uid)
        if val == "custom" and callback.message:
            await callback.message.answer(f"Число слайдов ({MIN_SLIDES}–{MAX_SLIDES}):")
        elif kb is not None and callback.message:
            try:
                await callback.message.edit_reply_markup(reply_markup=kb)
            except TelegramBadRequest:
                pass
        await callback.answer()

    @dp.callback_query(F.data.startswith("lang:"))
    async def on_lang_cb(callback: CallbackQuery) -> None:
        uid = callback.from_user.id if callback.from_user else 0
        val = (callback.data or "").split(":", 1)[-1]
        kb = None
        async with settings_locks[uid]:
            if val == "custom":
                awaiting_input[uid] = "lang"
            elif val in LANG_META:
                user_languages[uid] = val
                user_custom_languages.pop(uid, None)
                kb = build_controls_keyboard(uid)
        if val == "custom" and callback.message:
            await callback.message.answer("Напиши язык:")
        elif kb is not None and callback.message:
            try:
                await callback.message.edit_reply_markup(reply_markup=kb)
            except TelegramBadRequest:
                pass
        await callback.answer()

    @dp.callback_query(F.data.startswith("details:"))
    async def on_details_cb(callback: CallbackQuery) -> None:
        uid = callback.from_user.id if callback.from_user else 0
        act = (callback.data or "").split(":", 1)[-1]
        async with settings_locks[uid]:
            if act == "clear":
                user_details.pop(uid, None)
            else:
                awaiting_input[uid] = "details"
            kb = build_controls_keyboard(uid)
        if act != "clear" and callback.message:
            await callback.message.answer("Напиши детали:")
        if callback.message:
            try:
                await callback.message.edit_reply_markup(reply_markup=kb)
            except TelegramBadRequest:
                pass
        await callback.answer()

    @dp.message(F.text)
    async def handle_topic(message: Message) -> None:
        raw_text = (message.text or "").strip()
        if not raw_text or raw_text.startswith("/"):
            return
        uid = message.from_user.id if message.from_user else 0

        async with settings_locks[uid]:
            mode = awaiting_input.pop(uid, None)
            if mode == "slides":
                digits = re.findall(r"\d+", raw_text)
                if digits:
                    user_slide_counts[uid] = clamp_slides(int(digits[0]))
                count = user_slide_counts.get(uid, DEFAULT_SLIDES)
                kb = build_controls_keyboard(uid)
                await message.answer(f"Слайдов: {count}", reply_markup=kb)
                return
            if mode == "lang":
                if raw_text.lower() in LANG_META:
                    user_languages[uid] = raw_text.lower()
                    user_custom_languages.pop(uid, None)
                else:
                    user_custom_languages[uid] = raw_text[:MAX_CUSTOM_LANG_LEN]
                kb = build_controls_keyboard(uid)
                await message.answer("Язык сохранён.", reply_markup=kb)
                return
            if mode == "details":
                user_details[uid] = raw_text[:MAX_DETAILS_LEN]
                kb = build_controls_keyboard(uid)
                await message.answer("Детали сохранены.", reply_markup=kb)
                return

            topic, slide_count, lang_meta, details = parse_topic_count_lang_details(raw_text, uid)

        if not await _try_acquire_build(uid):
            await message.answer("Уже собираю твою презентацию. Дождись завершения текущей.")
            return

        budget_s = calc_deck_budget(slide_count, details)
        deadline = Deadline(started_at=time.monotonic(), budget_s=budget_s)
        wait_msg = await message.answer(
            f"Собираю и проверяю презентацию (потолок {int(budget_s)}с): {topic} "
            f"({slide_count} {lang_meta['slides_word']})..."
        )

        stop_heartbeat = asyncio.Event()

        async def _heartbeat() -> None:
            while not stop_heartbeat.is_set():
                try:
                    await bot.send_chat_action(message.chat.id, "upload_document")
                except Exception:
                    pass
                try:
                    await asyncio.wait_for(stop_heartbeat.wait(), timeout=6.0)
                except asyncio.TimeoutError:
                    pass

        hb_task = asyncio.create_task(_heartbeat())

        async def _run_pipeline() -> tuple[str, list[dict], bytes, list[str]]:
            directives = parse_details_directives(details)
            seed_images: dict[str, tuple[bytes, str]] = {}
            title = ""
            enriched: list[dict] = []
            pptx_bytes = b""
            issues: list[str] = ["not_started"]

            for attempt in range(MAX_DECK_RUNS):
                retry_note = (
                    "" if attempt == 0 else (
                        f"PREVIOUS ATTEMPT FAILED CHECKS: {', '.join(issues)}. "
                        "Fix every issue strictly, keep exact language, fill all bullets with real facts."
                    )
                )
                try:
                    title, subtitle, slides, en_topic = await generate_deck(
                        gate, topic, slide_count, lang_meta, details, directives, strict_retry_note=retry_note,
                    )
                except Exception as exc:
                    logger.error("Deck generation failed on attempt %d: %s", attempt + 1, exc)
                    issues = [f"generation_error:{exc}"]
                    continue

                enriched = await attach_images_council(gate, slides, slide_count, directives, en_topic, deadline, seed_images=seed_images)
                ensure_min_slide_content(enriched, topic, lang_meta)
                for s in enriched:
                    img_b = s.get("_image_bytes")
                    img_h = s.get("_image_hash")
                    if img_b and img_h:
                        role = str(s.get("role") or "content").lower()
                        seed_images[f"{role}:{(s.get('heading') or '').strip().lower()}"] = (img_b, img_h)

                pptx_bytes = await asyncio.to_thread(build_pptx, title, subtitle, enriched, lang_meta, directives)
                issues = verify_presentation_requirements(title, subtitle, enriched, pptx_bytes, slide_count, lang_meta, directives)
                if not issues:
                    audit_issues = await ai_audit_deck(gate, topic, title, subtitle, enriched, lang_meta, details, directives)
                    issues.extend(audit_issues)
                if not issues:
                    break
                logger.warning("Attempt %d failed verification: %s", attempt + 1, issues)

            return title, enriched, pptx_bytes, issues

        try:
            try:
                title, enriched, pptx_bytes, issues = await asyncio.wait_for(_run_pipeline(), timeout=budget_s)
            except asyncio.TimeoutError:
                issues = [f"build_timeout:{int(budget_s)}s"]
                enriched = []
                pptx_bytes = b""
                title = topic

            if issues:
                human_issues = [_format_issue(item) for item in issues]
                await message.answer(
                    "Презентация не отправлена, так как не прошла проверку требований:\n"
                    + "\n".join(f"• {x}" for x in human_issues)
                )
                return

            img_attached = sum(1 for s in enriched if s.get("_image_bytes"))
            caption = f"{title} ({len(enriched) + 1} {lang_meta['slides_word']})"
            if img_attached > 0:
                caption += f" · фото/иллюстраций: {img_attached}"
            doc = BufferedInputFile(pptx_bytes, filename=f"{transliterate_filename(title)}.pptx")
            await message.answer_document(doc, caption=caption)
        finally:
            stop_heartbeat.set()
            try:
                await hb_task
            except Exception:
                pass
            try:
                await wait_msg.delete()
            except TelegramBadRequest:
                pass
            await _release_build(uid)

    polling_task = asyncio.create_task(
        dp.start_polling(bot, allowed_updates=dp.resolve_used_update_types())
    )
    try:
        await bot.delete_webhook(drop_pending_updates=False)
        stop_task = asyncio.create_task(stop_event.wait())
        done, _ = await asyncio.wait(
            {polling_task, stop_task}, return_when=asyncio.FIRST_COMPLETED
        )
        if stop_task in done and not polling_task.done():
            await dp.stop_polling()
            await polling_task
    finally:
        if not polling_task.done():
            polling_task.cancel()
        await bot.session.close()
        await runner.cleanup()


if __name__ == "__main__":
    asyncio.run(main())
    
