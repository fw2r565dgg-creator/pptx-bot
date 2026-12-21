import asyncio
import io
import json
import logging
import os
import random
import re
import sys
import time
from urllib.parse import quote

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
from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)s | %(name)s | %(message)s",
    stream=sys.stdout,
)
logger = logging.getLogger("pptx-bot")

MODEL_NAME = (os.getenv("GEMINI_MODEL") or "gemini-3.5-flash-lite").strip()
_FALLBACK_RAW = (os.getenv("GEMINI_FALLBACK_MODELS") or "").strip()
_FALLBACK_MODELS = [m.strip() for m in _FALLBACK_RAW.split(",") if m.strip()]
MODEL_CANDIDATES = list(dict.fromkeys([m for m in [MODEL_NAME, *_FALLBACK_MODELS] if m]))

VISION_CHECK_MODEL = (os.getenv("GEMINI_VISION_MODEL") or MODEL_NAME).strip()
IMAGE_AI_MODEL = (os.getenv("GEMINI_IMAGE_MODEL") or "imagen-3.0-generate-002").strip()
ENABLE_AI_IMAGES = (os.getenv("ENABLE_AI_IMAGES") or "0").strip().lower() in (
    "1",
    "true",
    "yes",
    "on",
)
MIN_PHOTO_SCORE = 7

DEFAULT_SLIDES = 6
DEFAULT_LANG = "ru"
MIN_SLIDES = 2
MAX_SLIDES = 25

LANG_META: dict[str, dict[str, str]] = {
    "uk": {
        "flag": "🇺🇦",
        "name": "Укр",
        "prompt_lang": "українською мовою",
        "default_title": "Презентація",
        "default_subtitle": "Ключові ідеї, приклади та факти",
        "default_bullet": "Ключові деталі та приклади за темою.",
        "fact_label": "Цікавий факт",
        "intro_heading": "Вступ",
        "facts_heading": "Цікаві факти",
        "conclusion_heading": "Висновок",
        "thanks_default": "Дякуємо за увагу!",
        "slides_word": "слайдів",
    },
    "ru": {
        "flag": "🇷🇺",
        "name": "Рус",
        "prompt_lang": "на русском языке",
        "default_title": "Презентация",
        "default_subtitle": "Ключевые идеи, примеры и факты",
        "default_bullet": "Ключевые детали и примеры по теме.",
        "fact_label": "Интересный факт",
        "intro_heading": "Вступление",
        "facts_heading": "Интересные факты",
        "conclusion_heading": "Вывод",
        "thanks_default": "Спасибо за внимание!",
        "slides_word": "слайдов",
    },
    "en": {
        "flag": "🇬🇧",
        "name": "EN",
        "prompt_lang": "in English",
        "default_title": "Presentation",
        "default_subtitle": "Key ideas, examples, and facts",
        "default_bullet": "Key details and examples on the topic.",
        "fact_label": "Fun fact",
        "intro_heading": "Introduction",
        "facts_heading": "Interesting Facts",
        "conclusion_heading": "Conclusion",
        "thanks_default": "Thank you for your attention!",
        "slides_word": "slides",
    },
}

CUSTOM_LANG_LABELS: dict[str, dict[str, str]] = {
    "de": {
        "intro_heading": "Einleitung",
        "facts_heading": "Interessante Fakten",
        "conclusion_heading": "Fazit",
        "fact_label": "Schon gewusst",
        "default_title": "Präsentation",
        "default_subtitle": "Wichtige Ideen, Beispiele und Fakten",
        "default_bullet": "Wichtige Punkte zum Thema.",
        "thanks_default": "Vielen Dank für Ihre Aufmerksamkeit!",
        "slides_word": "Folien",
    },
    "fr": {
        "intro_heading": "Introduction",
        "facts_heading": "Faits marquants",
        "conclusion_heading": "Conclusion",
        "fact_label": "Le saviez-vous",
        "default_title": "Présentation",
        "default_subtitle": "Idées clés, exemples et faits",
        "default_bullet": "Points clés sur le sujet.",
        "thanks_default": "Merci pour votre attention !",
        "slides_word": "diapositives",
    },
    "es": {
        "intro_heading": "Introducción",
        "facts_heading": "Datos curiosos",
        "conclusion_heading": "Conclusión",
        "fact_label": "Dato curioso",
        "default_title": "Presentación",
        "default_subtitle": "Ideas clave, ejemplos y datos",
        "default_bullet": "Puntos clave del tema.",
        "thanks_default": "¡Gracias por su atención!",
        "slides_word": "diapositivas",
    },
}

STYLE_PRESETS: dict[str, dict] = {
    "modern_light": {
        "title_bg": RGBColor(18, 24, 38),
        "title_fg": RGBColor(255, 255, 255),
        "title_sub": RGBColor(191, 219, 254),
        "slide_bg": RGBColor(248, 250, 252),
        "accent": RGBColor(59, 130, 246),
        "text_fg": RGBColor(15, 23, 42),
        "muted_fg": RGBColor(71, 85, 105),
        "fact_bg": RGBColor(226, 232, 240),
        "label": "Светлый современный",
    },
    "dark_neon": {
        "title_bg": RGBColor(10, 12, 24),
        "title_fg": RGBColor(244, 247, 255),
        "title_sub": RGBColor(103, 232, 249),
        "slide_bg": RGBColor(15, 19, 36),
        "accent": RGBColor(34, 211, 238),
        "text_fg": RGBColor(226, 232, 240),
        "muted_fg": RGBColor(148, 163, 184),
        "fact_bg": RGBColor(30, 41, 59),
        "label": "Тёмный неон",
    },
    "corporate": {
        "title_bg": RGBColor(20, 40, 75),
        "title_fg": RGBColor(255, 255, 255),
        "title_sub": RGBColor(203, 213, 225),
        "slide_bg": RGBColor(250, 251, 253),
        "accent": RGBColor(29, 78, 216),
        "text_fg": RGBColor(17, 24, 39),
        "muted_fg": RGBColor(75, 85, 99),
        "fact_bg": RGBColor(219, 234, 254),
        "label": "Деловой",
    },
    "emerald_nature": {
        "title_bg": RGBColor(16, 46, 38),
        "title_fg": RGBColor(240, 253, 250),
        "title_sub": RGBColor(167, 243, 208),
        "slide_bg": RGBColor(227, 242, 233),
        "accent": RGBColor(16, 185, 129),
        "text_fg": RGBColor(15, 36, 29),
        "muted_fg": RGBColor(55, 82, 70),
        "fact_bg": RGBColor(198, 230, 210),
        "label": "Зелёный",
    },
    "pastel_warm": {
        "title_bg": RGBColor(67, 46, 62),
        "title_fg": RGBColor(255, 248, 245),
        "title_sub": RGBColor(253, 214, 227),
        "slide_bg": RGBColor(255, 250, 247),
        "accent": RGBColor(236, 72, 153),
        "text_fg": RGBColor(45, 31, 41),
        "muted_fg": RGBColor(115, 86, 105),
        "fact_bg": RGBColor(252, 231, 243),
        "label": "Тёплый пастельный",
    },
}

RAINBOW_SLIDE_PALETTES: list[dict] = [
    {
        "slide_bg": RGBColor(227, 242, 233),
        "accent": RGBColor(16, 185, 129),
        "text_fg": RGBColor(15, 36, 29),
        "muted_fg": RGBColor(55, 82, 70),
        "fact_bg": RGBColor(198, 230, 210),
    },
    {
        "slide_bg": RGBColor(224, 242, 254),
        "accent": RGBColor(2, 132, 199),
        "text_fg": RGBColor(12, 34, 64),
        "muted_fg": RGBColor(51, 80, 115),
        "fact_bg": RGBColor(186, 230, 253),
    },
    {
        "slide_bg": RGBColor(254, 249, 195),
        "accent": RGBColor(202, 138, 4),
        "text_fg": RGBColor(56, 41, 8),
        "muted_fg": RGBColor(113, 88, 24),
        "fact_bg": RGBColor(254, 240, 138),
    },
    {
        "slide_bg": RGBColor(243, 232, 255),
        "accent": RGBColor(147, 51, 234),
        "text_fg": RGBColor(42, 18, 66),
        "muted_fg": RGBColor(92, 58, 128),
        "fact_bg": RGBColor(233, 213, 255),
    },
    {
        "slide_bg": RGBColor(255, 228, 230),
        "accent": RGBColor(225, 29, 72),
        "text_fg": RGBColor(56, 14, 22),
        "muted_fg": RGBColor(110, 42, 55),
        "fact_bg": RGBColor(254, 205, 211),
    },
]

COLOR_OVERRIDES: list[tuple[tuple[str, ...], dict]] = [
    (
        ("зелён", "зелен", "green", "emerald", "мятн"),
        {
            "title_bg": RGBColor(16, 46, 38),
            "title_fg": RGBColor(240, 253, 250),
            "title_sub": RGBColor(167, 243, 208),
            "slide_bg": RGBColor(227, 242, 233),
            "accent": RGBColor(16, 185, 129),
            "text_fg": RGBColor(15, 36, 29),
            "muted_fg": RGBColor(55, 82, 70),
            "fact_bg": RGBColor(198, 230, 210),
            "label": "Зелёный",
        },
    ),
    (
        ("син", "голуб", "blue", "sky"),
        {
            "title_bg": RGBColor(15, 35, 70),
            "title_fg": RGBColor(240, 249, 255),
            "title_sub": RGBColor(186, 230, 253),
            "slide_bg": RGBColor(224, 242, 254),
            "accent": RGBColor(2, 132, 199),
            "text_fg": RGBColor(12, 34, 64),
            "muted_fg": RGBColor(51, 80, 115),
            "fact_bg": RGBColor(186, 230, 253),
            "label": "Синий",
        },
    ),
    (
        ("красн", "бордов", "red", "crimson"),
        {
            "title_bg": RGBColor(65, 18, 24),
            "title_fg": RGBColor(255, 241, 242),
            "title_sub": RGBColor(254, 205, 211),
            "slide_bg": RGBColor(255, 228, 230),
            "accent": RGBColor(225, 29, 72),
            "text_fg": RGBColor(56, 14, 22),
            "muted_fg": RGBColor(110, 42, 55),
            "fact_bg": RGBColor(254, 205, 211),
            "label": "Красный",
        },
    ),
    (
        ("фиолет", "сирен", "purple", "violet"),
        {
            "title_bg": RGBColor(46, 22, 74),
            "title_fg": RGBColor(250, 245, 255),
            "title_sub": RGBColor(233, 213, 255),
            "slide_bg": RGBColor(243, 232, 255),
            "accent": RGBColor(147, 51, 234),
            "text_fg": RGBColor(42, 18, 66),
            "muted_fg": RGBColor(92, 58, 128),
            "fact_bg": RGBColor(233, 213, 255),
            "label": "Фиолетовый",
        },
    ),
    (
        ("жёлт", "желт", "золо", "yellow", "gold"),
        {
            "title_bg": RGBColor(66, 48, 10),
            "title_fg": RGBColor(254, 252, 232),
            "title_sub": RGBColor(254, 240, 138),
            "slide_bg": RGBColor(254, 249, 195),
            "accent": RGBColor(202, 138, 4),
            "text_fg": RGBColor(56, 41, 8),
            "muted_fg": RGBColor(113, 88, 24),
            "fact_bg": RGBColor(254, 240, 138),
            "label": "Жёлтый",
        },
    ),
]

BAD_IMAGE_WORDS = (
    "logo",
    "logistics",
    "banner",
    "flag",
    "coat_of_arms",
    "seal",
    "icon",
    "map",
    "diagram",
    "chart",
    "poster",
    "election",
    "protest",
    "rally",
    "campaign",
    "wordmark",
    "button",
    "stamp",
    "screenshot",
)

FORBIDDEN_META_RE = re.compile(
    r"\b(details?|детал[іиь]|задний фон|фон слайд\w*|размер шрифт\w*|объём текст\w*|textmenge)\s*[:=-]?",
    flags=re.IGNORECASE,
)

TRANSLIT_MAP = {
    "ä": "ae",
    "ö": "oe",
    "ü": "ue",
    "ß": "ss",
    "Ä": "Ae",
    "Ö": "Oe",
    "Ü": "Ue",
    "а": "a",
    "б": "b",
    "в": "v",
    "г": "g",
    "ґ": "g",
    "д": "d",
    "е": "e",
    "є": "e",
    "ё": "e",
    "ж": "zh",
    "з": "z",
    "и": "i",
    "і": "i",
    "ї": "yi",
    "й": "y",
    "к": "k",
    "л": "l",
    "м": "m",
    "н": "n",
    "о": "o",
    "п": "p",
    "р": "r",
    "с": "s",
    "т": "t",
    "у": "u",
    "ф": "f",
    "х": "kh",
    "ц": "ts",
    "ч": "ch",
    "ш": "sh",
    "щ": "shch",
    "ы": "y",
    "э": "e",
    "ю": "yu",
    "я": "ya",
}

user_slide_counts: dict[int, int] = {}
user_languages: dict[int, str] = {}
user_custom_languages: dict[int, str] = {}
user_details: dict[int, str] = {}
awaiting_input: dict[int, str] = {}


def require_env(name: str) -> str:
    value = (os.getenv(name) or "").strip()
    if not value:
        raise RuntimeError(f"Missing required environment variable: {name}")
    return value


def clamp_slides(count: int) -> int:
    return max(MIN_SLIDES, min(MAX_SLIDES, count))


def transliterate_filename(title: str) -> str:
    chars: list[str] = []
    for ch in title or "presentation":
        if ch in TRANSLIT_MAP:
            chars.append(TRANSLIT_MAP[ch])
        else:
            low = ch.lower()
            if low in TRANSLIT_MAP:
                chars.append(TRANSLIT_MAP[low].capitalize())
            else:
                chars.append(ch)
    slug = re.sub(r"[^a-zA-Z0-9_-]+", "_", "".join(chars)).strip("_")
    return slug[:48] or "presentation"


def _detect_custom_iso(raw_lang: str) -> str:
    low = raw_lang.lower()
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
        meta["flag"] = "🌐"
        meta["name"] = custom
        meta["iso"] = iso
        meta["prompt_lang"] = (
            f"strictly in {custom}. Every single heading, subtitle, bullet, fact, and conclusion "
            f"MUST be written in {custom} — zero English or Russian filler words."
        )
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

    slide_options = [4, 6, 8, 10]
    slide_row = [
        InlineKeyboardButton(
            text=f"✓ {n}" if n == selected_slides else f"{n}",
            callback_data=f"slides:{n}",
        )
        for n in slide_options
    ]
    slide_row.append(
        InlineKeyboardButton(
            text=f"✓ {selected_slides}" if selected_slides not in slide_options else "Другое",
            callback_data="slides:custom",
        )
    )

    lang_row = [
        InlineKeyboardButton(
            text=f"✓ {meta['flag']} {meta['name']}"
            if (not custom_lang and code == selected_code)
            else f"{meta['flag']} {meta['name']}",
            callback_data=f"lang:{code}",
        )
        for code, meta in LANG_META.items()
    ]
    lang_row.append(
        InlineKeyboardButton(
            text=f"✓ 🌐 {custom_lang[:10]}" if custom_lang else "🌐 Другое",
            callback_data="lang:custom",
        )
    )

    details_row = [
        InlineKeyboardButton(
            text="✓ Детали" if has_details else "Детали",
            callback_data="details:set",
        ),
        InlineKeyboardButton(text="Сбросить детали", callback_data="details:clear"),
    ]
    return InlineKeyboardMarkup(inline_keyboard=[slide_row, lang_row, details_row])


def parse_details_directives(details: str) -> dict:
    d = (details or "").lower()

    verbosity = "normal"
    if any(
        k in d
        for k in (
            "сжат",
            "корот",
            "минимум",
            "стисло",
            "без воды",
            "маленьк",
            "brief",
            "short",
            "concise",
        )
    ):
        verbosity = "compact"
    elif any(
        k in d
        for k in (
            "подроб",
            "развёрн",
            "развернут",
            "детальн",
            "побольше текст",
            "максимум текст",
            "detailed",
        )
    ):
        verbosity = "detailed"

    rainbow_bg = any(k in d for k in ("разноцвет", "rainbow", "разные фон", "разный фон"))
    include_thanks = any(k in d for k in ("спасибо", "внимание", "danke", "thank", "дякую", "увагу"))

    palette = dict(STYLE_PRESETS["modern_light"])
    preset_key = "modern_light"

    if rainbow_bg:
        palette = dict(STYLE_PRESETS["emerald_nature"])
        palette["label"] = "Разноцветный"
        preset_key = "rainbow"
    else:
        for keys, override in COLOR_OVERRIDES:
            if any(k in d for k in keys):
                palette = dict(override)
                preset_key = override["label"]
                break
        else:
            if any(k in d for k in ("неон", "кибер", "neon", "cyber")):
                palette = dict(STYLE_PRESETS["dark_neon"])
                preset_key = "dark_neon"
            elif any(k in d for k in ("делов", "офис", "корпорат", "бизнес", "business", "corporate")):
                palette = dict(STYLE_PRESETS["corporate"])
                preset_key = "corporate"
            elif any(k in d for k in ("пастел", "розов", "нежный", "pastel", "warm")):
                palette = dict(STYLE_PRESETS["pastel_warm"])
                preset_key = "pastel_warm"
            elif any(k in d for k in ("тёмн", "темн", "чёрн", "черн", "dark", "black")):
                palette = dict(STYLE_PRESETS["dark_neon"])
                preset_key = "dark_neon"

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
        "verbosity": verbosity,
        "preset_key": preset_key,
        "rainbow_bg": rainbow_bg,
        "include_thanks": include_thanks,
        "palette": palette,
        "photo_theme": photo_theme,
        "no_images": no_images,
    }


def parse_topic_count_lang_details(raw_text: str, user_id: int) -> tuple[str, int, dict[str, str], str]:
    text = raw_text.strip()
    default_count = clamp_slides(user_slide_counts.get(user_id, DEFAULT_SLIDES))
    _, _, default_meta = get_lang_config(user_id)
    saved_details = (user_details.get(user_id) or "").strip()

    inline_details = ""
    main_part = text

    if "|" in text:
        main_part, inline_details = text.split("|", maxsplit=1)
    else:
        m_det = re.search(
            r"(?:^|[\n;])\s*(?:детал[іиь]|details?)\s*[:=-]\s*(.+)$",
            text,
            flags=re.IGNORECASE | re.DOTALL,
        )
        if m_det:
            inline_details = m_det.group(1)
            main_part = text[: m_det.start()]

    slide_patterns = [
        r"(?:на\s+|по\s+)?(\d{1,2})\s*(?:слайд(?:а|ов|ы|ів)?|slides?)\b",
        r"\b(\d{1,2})\s*сл\.?\b",
    ]
    found_count: int | None = None
    cleaned = main_part

    for pat in slide_patterns:
        match = re.search(pat, cleaned, flags=re.IGNORECASE)
        if match:
            found_count = clamp_slides(int(match.group(1)))
            cleaned = re.sub(pat, " ", cleaned, count=1, flags=re.IGNORECASE)
            break

    lang_meta = dict(default_meta)
    lang_patterns = [
        (r"\b(?:українськ(?:а|ою|ий|ому)?|укр|uk|ua)\b", "uk"),
        (r"\b(?:русск(?:ий|ая|ом|ому)?|русс|rus|ru)\b", "ru"),
        (r"\b(?:англійськ(?:а|ою|ий)?|англ|английск(?:ий|ая|ом|ому)?|english|eng|en)\b", "en"),
    ]
    matched_preset = False
    for pat, code in lang_patterns:
        if re.search(pat, cleaned, flags=re.IGNORECASE):
            lang_meta = dict(LANG_META[code])
            lang_meta["iso"] = code
            cleaned = re.sub(pat, " ", cleaned, flags=re.IGNORECASE)
            matched_preset = True
            break

    if not matched_preset:
        m_custom_lang = re.search(
            r"\b(?:на\s+)?(немецк\w*|німецьк\w*|deutsch|german|француз\w*|french|испан\w*|spanish|итальян\w*|italian|польск\w*|polish|япон\w*|japanese|корейск\w*|korean|китайск\w*|chinese|турец\w*|turkish)\b",
            cleaned,
            flags=re.IGNORECASE,
        )
        if m_custom_lang:
            raw_lang = m_custom_lang.group(1).strip()
            lang_meta = dict(LANG_META["en"])
            iso = _detect_custom_iso(raw_lang)
            if iso in CUSTOM_LANG_LABELS:
                lang_meta.update(CUSTOM_LANG_LABELS[iso])
            lang_meta["flag"] = "🌐"
            lang_meta["name"] = raw_lang
            lang_meta["iso"] = iso
            lang_meta["prompt_lang"] = (
                f"strictly in {raw_lang}. Every single heading, subtitle, bullet, fact, and conclusion "
                f"MUST be written in {raw_lang} — zero English or Russian filler words."
            )
            cleaned = re.sub(re.escape(m_custom_lang.group(0)), " ", cleaned, flags=re.IGNORECASE)

    cleaned = re.sub(r"\s*[-–—:,()\[\]]+\s*", " ", cleaned)
    cleaned = re.sub(r"\s+", " ", cleaned).strip(" .,!?;:-")

    topic = cleaned if cleaned else main_part.strip()
    slide_count = found_count if found_count is not None else default_count

    parts_details = [p.strip() for p in (saved_details, inline_details.strip()) if p.strip()]
    details = " | ".join(parts_details)[:700]
    return topic, slide_count, lang_meta, details


def _sanitize_query(query: str) -> str:
    q = re.sub(r"[^\w\s-]", " ", query or "", flags=re.UNICODE)
    q = re.sub(r"\s+", " ", q).strip()
    return " ".join(q.split()[:4])


def _is_bad_image_url(url: str) -> bool:
    low = url.lower()
    return any(w in low for w in BAD_IMAGE_WORDS)


def _prepare_image_bytes(raw_bytes: bytes) -> io.BytesIO | None:
    try:
        with Image.open(io.BytesIO(raw_bytes)) as img:
            w, h = img.size
            if w < 220 or h < 160:
                return None
            ratio = max(w / h, h / w)
            if ratio > 2.8:
                return None
            img = img.convert("RGB")
            img.thumbnail((1280, 720))
            out = io.BytesIO()
            img.save(out, format="JPEG", quality=86)
            out.seek(0)
            return out
    except Exception as exc:
        logger.warning("Pillow image preparation failed: %s", exc)
        return None


def _make_fallback_card(title: str, accent_rgb: tuple[int, int, int]) -> io.BytesIO:
    img = Image.new("RGB", (1120, 680), (20, 28, 44))
    draw = ImageDraw.Draw(img)
    draw.rectangle([0, 0, 1120, 24], fill=accent_rgb)
    draw.rounded_rectangle(
        [64, 110, 1056, 570],
        radius=28,
        fill=(34, 46, 70),
        outline=accent_rgb,
        width=4,
    )
    safe_label = (title or "Slide")[:46]
    draw.text((120, 315), safe_label, fill=(248, 250, 252))
    out = io.BytesIO()
    img.save(out, format="JPEG", quality=88)
    out.seek(0)
    return out


async def _download_and_prepare(session: ClientSession, img_url: str) -> io.BytesIO | None:
    if _is_bad_image_url(img_url):
        return None
    try:
        async with session.get(img_url) as img_resp:
            if img_resp.status != 200:
                return None
            ctype = (img_resp.headers.get("Content-Type") or "").lower()
            if ctype and "image" not in ctype and "octet-stream" not in ctype:
                return None
            raw = await img_resp.read()
            if not raw or len(raw) > 10_000_000:
                return None
            return await asyncio.to_thread(_prepare_image_bytes, raw)
    except Exception:
        return None


async def _fetch_pexels_image(session: ClientSession, query: str) -> io.BytesIO | None:
    api_key = (os.getenv("PEXELS_API_KEY") or "").strip()
    if not api_key:
        return None
    url = f"https://api.pexels.com/v1/search?query={quote(query)}&per_page=4&orientation=landscape"
    async with session.get(url, headers={"Authorization": api_key}) as resp:
        if resp.status != 200:
            return None
        data = await resp.json(content_type=None)
    for photo in data.get("photos") or []:
        src = (photo.get("src") or {}).get("large") or (photo.get("src") or {}).get("medium") or ""
        if src:
            prepared = await _download_and_prepare(session, src)
            if prepared is not None:
                return prepared
    return None


async def _fetch_commons_image(session: ClientSession, query: str) -> io.BytesIO | None:
    url = (
        "https://commons.wikimedia.org/w/api.php"
        "?action=query&generator=search&gsrnamespace=6&gsrlimit=8"
        "&prop=imageinfo&iiprop=url|mime&format=json&origin=*"
        f"&gsrsearch={quote(query)}"
    )
    async with session.get(url) as resp:
        if resp.status != 200:
            return None
        data = await resp.json(content_type=None)

    pages = (data.get("query") or {}).get("pages") or {}
    candidates = [
        info.get("url") or ""
        for page in pages.values()
        for info in (page.get("imageinfo") or [])[:1]
        if (info.get("mime") or "").lower() in ("image/jpeg", "image/png", "image/webp")
        and not _is_bad_image_url(info.get("url") or "")
    ]
    for img_url in candidates[:4]:
        prepared = await _download_and_prepare(session, img_url)
        if prepared is not None:
            return prepared
    return None


async def _fetch_openverse_image(session: ClientSession, query: str) -> io.BytesIO | None:
    url = f"https://api.openverse.org/v1/images/?q={quote(query)}&page_size=6"
    async with session.get(url) as resp:
        if resp.status != 200:
            return None
        data = await resp.json(content_type=None)

    for item in data.get("results") or []:
        img_url = item.get("url") or ""
        if not img_url or _is_bad_image_url(img_url):
            continue
        prepared = await _download_and_prepare(session, img_url)
        if prepared is not None:
            return prepared
    return None


async def _fetch_wikipedia_fallback_image(session: ClientSession, query: str) -> io.BytesIO | None:
    search_url = (
        "https://en.wikipedia.org/w/api.php"
        "?action=query&list=search&srlimit=3&format=json&origin=*"
        f"&srsearch={quote(query)}"
    )
    async with session.get(search_url) as resp:
        if resp.status != 200:
            return None
        data = await resp.json(content_type=None)

    for item in ((data.get("query") or {}).get("search")) or []:
        title = (item.get("title") or "").strip()
        if not title:
            continue
        summary_url = f"https://en.wikipedia.org/api/rest_v1/page/summary/{quote(title)}"
        try:
            async with session.get(summary_url) as s_resp:
                if s_resp.status != 200:
                    continue
                s_data = await s_resp.json(content_type=None)
                for candidate in (
                    ((s_data.get("originalimage") or {}).get("source")) or "",
                    ((s_data.get("thumbnail") or {}).get("source")) or "",
                ):
                    if candidate:
                        prepared = await _download_and_prepare(session, candidate)
                        if prepared is not None:
                            return prepared
        except Exception:
            continue
    return None


async def fetch_image_for_query_v2(session: ClientSession, query: str) -> io.BytesIO | None:
    q = _sanitize_query(query)
    if not q:
        return None
    for fetcher in (
        _fetch_pexels_image,
        _fetch_commons_image,
        _fetch_openverse_image,
        _fetch_wikipedia_fallback_image,
    ):
        try:
            stream = await fetcher(session, q)
            if stream is not None:
                return stream
        except Exception as exc:
            logger.warning("Photo fetcher %s error for %r: %s", fetcher.__name__, q, exc)
    return None


def _call_gemini_with_retries(client: genai.Client, prompt: str, temperature: float = 0.65) -> str:
    last_exc: Exception | None = None
    for model_id in MODEL_CANDIDATES:
        for attempt in range(4):
            try:
                cfg = types.GenerateContentConfig(
                    response_mime_type="application/json",
                    temperature=temperature,
                )
                resp = client.models.generate_content(model=model_id, contents=prompt, config=cfg)
                text = getattr(resp, "text", "") or ""
                if text.strip():
                    return text
            except Exception as exc:
                last_exc = exc
                msg = str(exc)
                if "404" in msg or "NOT_FOUND" in msg:
                    logger.error("Gemini model %s returned 404 NOT_FOUND; switching model", model_id)
                    break
                transient = any(
                    code in msg for code in ("503", "429", "500", "UNAVAILABLE", "overloaded")
                )
                logger.warning(
                    "Gemini call failed (model=%s, attempt=%d): %s", model_id, attempt + 1, exc
                )
                if not transient:
                    break
                sleep_s = min(28.0, (2.5 * (2**attempt)) + random.uniform(0.4, 1.5))
                time.sleep(sleep_s)
    if last_exc:
        raise last_exc
    return ""


async def ai_plan_photo_specs(
    client: genai.Client, topic: str, slides_data: list[dict], directives: dict
) -> list[dict]:
    if directives.get("no_images"):
        return [{"use_photo": False, "query": ""} for _ in slides_data]

    compact_slides = [
        {
            "idx": i,
            "role": s.get("role", "content"),
            "heading": str(s.get("heading") or "")[:90],
            "bullets": [str(b)[:70] for b in (s.get("bullets") or [])[:2]],
        }
        for i, s in enumerate(slides_data)
    ]
    photo_theme = (directives.get("photo_theme") or "").strip()
    prompt = (
        "You are a strict photo art-director for a presentation.\n"
        f"Topic: {topic}\nExtra visual mood: {photo_theme or 'editorial photography'}\n"
        "Rules: NO text, NO watermarks, NO logos, NO flags, NO collages, NO UI screenshots.\n"
        "Pick photos for intro, main content slides, and optionally conclusion; usually skip 'facts'.\n"
        "Return ONLY JSON array of objects: "
        '[{"idx":0,"use_photo":true,"query":"short 2-4 word english photo query","fallback_query":"broader 2 word query"}]\n'
        f"Slides: {json.dumps(compact_slides, ensure_ascii=False)}"
    )
    try:
        raw = await asyncio.to_thread(_call_gemini_with_retries, client, prompt, 0.25)
        cleaned = re.sub(r"^```(?:json)?\s*|\s*```$", "", raw.strip(), flags=re.MULTILINE).strip()
        match = re.search(r"\[.*\]", cleaned, flags=re.DOTALL)
        if not match:
            return []
        data = json.loads(match.group(0))
        if not isinstance(data, list):
            return []
        by_idx = {int(x.get("idx", -1)): x for x in data if isinstance(x, dict)}
        return [
            by_idx.get(i, {"use_photo": True, "query": topic, "fallback_query": topic})
            for i in range(len(slides_data))
        ]
    except Exception as exc:
        logger.warning("ai_plan_photo_specs failed: %s", exc)
        return []


def _verify_image_with_ai_sync(
    client: genai.Client, img_stream: io.BytesIO, topic: str, slide_heading: str
) -> tuple[int, str]:
    try:
        img_stream.seek(0)
        raw_bytes = img_stream.read()
        img_stream.seek(0)

        prompt = (
            "Rate this presentation photo from 0 to 10.\n"
            f"Presentation topic: {topic}\nSlide heading: {slide_heading}\n"
            "Penalize heavily: visible text/captions, watermarks, logos, flags, collages, "
            "blurry/tiny images, unrelated subject.\n"
            'Return ONLY JSON: {"score": 0..10, "reason": "short note"}'
        )
        resp = client.models.generate_content(
            model=VISION_CHECK_MODEL,
            contents=[
                types.Part.from_bytes(data=raw_bytes, mime_type="image/jpeg"),
                prompt,
            ],
            config=types.GenerateContentConfig(response_mime_type="application/json", temperature=0.1),
        )
        txt = (getattr(resp, "text", "") or "").strip()
        txt = re.sub(r"^```(?:json)?\s*|\s*```$", "", txt, flags=re.MULTILINE).strip()
        match = re.search(r"\{.*\}", txt, flags=re.DOTALL)
        if not match:
            return 6, "no_json"
        obj = json.loads(match.group(0))
        score = int(obj.get("score", 5))
        reason = str(obj.get("reason") or "")
        return max(0, min(10, score)), reason
    except Exception as exc:
        logger.warning("Vision check skipped: %s", exc)
        return 6, f"vision_err:{exc}"


async def _ai_repair_query(
    client: genai.Client, topic: str, heading: str, failed_query: str, reason: str
) -> str:
    prompt = (
        "Previous photo search failed or was rejected.\n"
        f"Topic: {topic}\nSlide: {heading}\nFailed query: {failed_query}\nReason: {reason}\n"
        'Return ONLY JSON: {"query": "new 2-4 word english photography query"}'
    )
    try:
        raw = await asyncio.to_thread(_call_gemini_with_retries, client, prompt, 0.3)
        match = re.search(r"\{.*\}", raw, flags=re.DOTALL)
        if match:
            q = str(json.loads(match.group(0)).get("query") or "").strip()
            return _sanitize_query(q)
    except Exception:
        pass
    return _sanitize_query(topic)


def _generate_ai_image_sync(client: genai.Client, query: str, mood: str) -> io.BytesIO | None:
    if not ENABLE_AI_IMAGES:
        return None
    try:
        prompt = (
            f"Editorial photograph of {query}, {mood or 'natural lighting'}, "
            "sharp focus, high resolution, no text, no letters, no watermark, no border"
        )
        res = client.models.generate_images(
            model=IMAGE_AI_MODEL,
            prompt=prompt,
            config=types.GenerateImagesConfig(number_of_images=1, aspect_ratio="16:9"),
        )
        imgs = getattr(res, "generated_images", None) or []
        if not imgs:
            return None
        raw = getattr(getattr(imgs[0], "image", None), "image_bytes", None)
        return _prepare_image_bytes(raw) if raw else None
    except Exception as exc:
        logger.warning("AI image generation failed: %s", exc)
        return None


async def attach_images_with_ai_qa(
    client: genai.Client,
    slides_data: list[dict],
    max_slides: int,
    directives: dict,
    topic: str,
) -> list[dict]:
    if directives.get("no_images"):
        return [dict(s, _image_stream=None) for s in slides_data[:MAX_SLIDES]]

    specs = await ai_plan_photo_specs(client, topic, slides_data, directives)
    timeout = ClientTimeout(total=18)
    headers = {"User-Agent": "pptx-telegram-bot/5.0 (https://github.com/fw2r565dgg-creator/pptx-bot)"}

    enriched: list[dict] = []
    attached = 0
    max_photos = max(2, min(8, (max_slides * 2 + 2) // 3))
    mood = (directives.get("photo_theme") or "").strip()
    accent_rgb = tuple(directives["palette"]["accent"])

    async with ClientSession(timeout=timeout, headers=headers) as session:
        for idx, item in enumerate(slides_data[:MAX_SLIDES]):
            copy_item = dict(item)
            copy_item["_image_stream"] = None

            spec = specs[idx] if idx < len(specs) else {}
            role = str(copy_item.get("role") or "content").lower()
            use_photo = bool(spec.get("use_photo", role != "facts"))

            if not use_photo or attached >= max_photos:
                enriched.append(copy_item)
                continue

            query = _sanitize_query(str(spec.get("query") or copy_item.get("image_query") or topic))
            fallback_q = _sanitize_query(str(spec.get("fallback_query") or topic))
            heading = str(copy_item.get("heading") or "")

            best_stream: io.BytesIO | None = None
            best_score = -1

            for repair_round in range(3):
                if repair_round == 0:
                    candidate_q = query
                elif repair_round == 1:
                    candidate_q = fallback_q
                else:
                    candidate_q = await _ai_repair_query(
                        client, topic, heading, query, "low_score_or_empty"
                    )
                if mood and candidate_q and mood.lower() not in candidate_q.lower():
                    candidate_q = _sanitize_query(f"{mood} {candidate_q}")

                stream = await fetch_image_for_query_v2(session, candidate_q)
                if stream is not None:
                    score, reason = await asyncio.to_thread(
                        _verify_image_with_ai_sync, client, stream, topic, heading
                    )
                    logger.info(
                        "Slide %d photo QA (%r): score=%d (%s)", idx + 1, candidate_q, score, reason
                    )
                    if score > best_score:
                        best_score = score
                        best_stream = stream
                    if score >= MIN_PHOTO_SCORE:
                        break
                query = candidate_q

            if best_stream is None or best_score < MIN_PHOTO_SCORE:
                ai_stream = await asyncio.to_thread(
                    _generate_ai_image_sync, client, query or topic, mood
                )
                if ai_stream is not None:
                    score, reason = await asyncio.to_thread(
                        _verify_image_with_ai_sync, client, ai_stream, topic, heading
                    )
                    logger.info("Slide %d AI fallback photo QA: score=%d (%s)", idx + 1, score, reason)
                    if score >= best_score:
                        best_stream = ai_stream
                        best_score = score

            if best_stream is not None and best_score >= 5:
                copy_item["_image_stream"] = best_stream
                attached += 1
            else:
                copy_item["_image_stream"] = None

            enriched.append(copy_item)

    if attached == 0 and enriched:
        for item in enriched:
            if str(item.get("role") or "").lower() in ("intro", "content"):
                item["_image_stream"] = _make_fallback_card(
                    str(item.get("heading") or topic), accent_rgb
                )
                attached += 1
                if attached >= 2:
                    break

    logger.info("AI photo QA attached %d/%d slides", attached, len(enriched))
    return enriched


def _clean_text_line(text: str) -> str:
    cleaned = FORBIDDEN_META_RE.sub("", text or "")
    cleaned = re.sub(r"\s+", " ", cleaned).strip(" :;-")
    return cleaned


def _normalize_strict_order(
    slides: list[dict], lang_meta: dict[str, str], target_count: int
) -> list[dict]:
    content_slides_needed = max(0, target_count - 1 - 3)

    intro_slide: dict | None = None
    facts_slide: dict | None = None
    conclusion_slide: dict | None = None
    body_slides: list[dict] = []

    for item in slides:
        if not isinstance(item, dict):
            continue
        role = str(item.get("role") or "content").strip().lower()
        clean_item = dict(item)
        clean_item["heading"] = _clean_text_line(str(clean_item.get("heading") or ""))
        clean_item["lead"] = _clean_text_line(str(clean_item.get("lead") or ""))
        clean_item["fact"] = _clean_text_line(str(clean_item.get("fact") or ""))
        raw_bullets = clean_item.get("bullets") if isinstance(clean_item.get("bullets"), list) else []
        clean_item["bullets"] = [b for b in (_clean_text_line(str(x)) for x in raw_bullets) if b]

        if role in ("intro", "introduction") and intro_slide is None:
            intro_slide = clean_item
            intro_slide["role"] = "intro"
            intro_slide["heading"] = intro_slide["heading"] or lang_meta["intro_heading"]
        elif role in ("facts", "interesting_facts") and facts_slide is None:
            facts_slide = clean_item
            facts_slide["role"] = "facts"
            facts_slide["heading"] = facts_slide["heading"] or lang_meta["facts_heading"]
        elif role in ("conclusion", "outro", "summary") and conclusion_slide is None:
            conclusion_slide = clean_item
            conclusion_slide["role"] = "conclusion"
            conclusion_slide["heading"] = conclusion_slide["heading"] or lang_meta["conclusion_heading"]
        else:
            clean_item["role"] = "content"
            clean_item["heading"] = clean_item["heading"] or lang_meta["default_title"]
            body_slides.append(clean_item)

    if intro_slide is None:
        intro_slide = {
            "role": "intro",
            "heading": lang_meta["intro_heading"],
            "lead": lang_meta["default_subtitle"],
            "bullets": [lang_meta["default_bullet"]],
            "fact": "",
            "image_query": "",
        }
    if facts_slide is None:
        facts_slide = {
            "role": "facts",
            "heading": lang_meta["facts_heading"],
            "lead": "",
            "bullets": [lang_meta["default_bullet"]],
            "fact": "",
            "image_query": "",
        }
    if conclusion_slide is None:
        conclusion_slide = {
            "role": "conclusion",
            "heading": lang_meta["conclusion_heading"],
            "lead": "",
            "bullets": [lang_meta["default_bullet"]],
            "fact": "",
            "image_query": "",
        }

    body_slides = body_slides[:content_slides_needed]
    ordered = [intro_slide] + body_slides + [facts_slide, conclusion_slide]
    return ordered[: max(1, target_count - 1)]


def build_emergency_deck(
    topic: str, slide_count: int, lang_meta: dict[str, str]
) -> tuple[str, str, list[dict], str]:
    content_slides_needed = max(0, slide_count - 1 - 3)
    title = f"{topic}: {lang_meta['default_title']}" if topic else lang_meta["default_title"]
    subtitle = lang_meta["default_subtitle"]
    slides: list[dict] = [
        {
            "role": "intro",
            "heading": lang_meta["intro_heading"],
            "lead": topic,
            "bullets": [lang_meta["default_bullet"], topic],
            "fact": "",
            "image_query": topic,
        }
    ]
    for i in range(content_slides_needed):
        slides.append(
            {
                "role": "content",
                "heading": f"{topic} — {i + 1}",
                "lead": "",
                "bullets": [lang_meta["default_bullet"]],
                "fact": "",
                "image_query": topic,
            }
        )
    slides.append(
        {
            "role": "facts",
            "heading": lang_meta["facts_heading"],
            "lead": "",
            "bullets": [lang_meta["default_bullet"]],
            "fact": "",
            "image_query": "",
        }
    )
    slides.append(
        {
            "role": "conclusion",
            "heading": lang_meta["conclusion_heading"],
            "lead": "",
            "bullets": [lang_meta["default_bullet"]],
            "fact": "",
            "image_query": "",
        }
    )
    return title, subtitle, _normalize_strict_order(slides, lang_meta, slide_count), topic


def verify_deck_strict(
    title: str,
    slides: list[dict],
    expected_count: int,
    lang_meta: dict[str, str],
) -> list[str]:
    issues: list[str] = []
    if len(slides) + 1 != expected_count:
        issues.append(f"slide_count:{len(slides) + 1}!={expected_count}")
    if not _clean_text_line(title):
        issues.append("empty_title")

    iso = lang_meta.get("iso", "")
    forbidden_en_headers = {"introduction", "interesting facts", "conclusion", "fun fact"}

    for idx, s in enumerate(slides, start=1):
        h = str(s.get("heading") or "").strip()
        bullets = s.get("bullets") or []
        if not h or not bullets:
            issues.append(f"empty_slide_{idx}")
        joined = " ".join([h] + [str(b) for b in bullets] + [str(s.get("fact") or "")])
        if FORBIDDEN_META_RE.search(joined):
            issues.append(f"meta_leak_slide_{idx}")
        if iso == "de" and h.lower() in forbidden_en_headers:
            issues.append(f"wrong_lang_heading_{idx}")
        stream = s.get("_image_stream")
        if stream is not None and (not hasattr(stream, "getbuffer") or stream.getbuffer().nbytes == 0):
            issues.append(f"empty_image_slide_{idx}")

    return issues


def verify_pptx_bytes(pptx_bytes: bytes, expected_count: int) -> list[str]:
    if not pptx_bytes or len(pptx_bytes) < 2000:
        return ["pptx_too_small"]
    try:
        prs = Presentation(io.BytesIO(pptx_bytes))
    except Exception as exc:
        return [f"pptx_corrupt:{exc}"]
    if len(prs.slides) != expected_count:
        return [f"pptx_slide_count:{len(prs.slides)}!={expected_count}"]
    return []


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

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    safe_title = _clean_text_line(title) or lang_meta["default_title"]
    safe_subtitle = _clean_text_line(subtitle) or lang_meta["default_subtitle"]

    slide = prs.slides.add_slide(blank)
    bg = slide.shapes.add_shape(1, Inches(0), Inches(0), Inches(13.333), Inches(7.5))
    bg.fill.solid()
    bg.fill.fore_color.rgb = palette["title_bg"]
    bg.line.fill.background()

    bar = slide.shapes.add_shape(1, Inches(0.9), Inches(2.05), Inches(1.4), Inches(0.1))
    bar.fill.solid()
    bar.fill.fore_color.rgb = palette["accent"]
    bar.line.fill.background()

    box = slide.shapes.add_textbox(Inches(0.9), Inches(2.35), Inches(11.5), Inches(2.3))
    tf = box.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = safe_title[:120]
    p.font.size = Pt(44)
    p.font.bold = True
    p.font.color.rgb = palette["title_fg"]

    sub_box = slide.shapes.add_textbox(Inches(0.9), Inches(4.55), Inches(10.8), Inches(1.3))
    stf = sub_box.text_frame
    stf.word_wrap = True
    sp = stf.paragraphs[0]
    sp.text = safe_subtitle[:180]
    sp.font.size = Pt(22)
    sp.font.color.rgb = palette["title_sub"]

    max_bullets = 3 if verbosity == "compact" else (6 if verbosity == "detailed" else 4)
    bullet_pt = Pt(21 if verbosity == "compact" else (17 if verbosity == "detailed" else 19))

    for idx, item in enumerate((slides_data or [])[:MAX_SLIDES], start=1):
        if not isinstance(item, dict):
            continue
        slide_pal = (
            RAINBOW_SLIDE_PALETTES[(idx - 1) % len(RAINBOW_SLIDE_PALETTES)]
            if rainbow_bg
            else palette
        )

        role = str(item.get("role") or "content").lower()
        heading = (_clean_text_line(str(item.get("heading") or "")) or f"{idx}")[:120]
        lead = "" if verbosity == "compact" else _clean_text_line(str(item.get("lead") or ""))[:240]
        fact = (
            ""
            if (verbosity == "compact" or role in ("facts", "conclusion"))
            else _clean_text_line(str(item.get("fact") or ""))[:220]
        )
        bullets = item.get("bullets") if isinstance(item.get("bullets"), list) else []

        slide = prs.slides.add_slide(blank)
        s_bg = slide.shapes.add_shape(1, Inches(0), Inches(0), Inches(13.333), Inches(7.5))
        s_bg.fill.solid()
        s_bg.fill.fore_color.rgb = slide_pal["slide_bg"]
        s_bg.line.fill.background()

        top_bar = slide.shapes.add_shape(1, Inches(0.7), Inches(0.42), Inches(0.12), Inches(0.72))
        top_bar.fill.solid()
        top_bar.fill.fore_color.rgb = slide_pal["accent"]
        top_bar.line.fill.background()

        t_box = slide.shapes.add_textbox(Inches(0.98), Inches(0.35), Inches(11.65), Inches(0.9))
        t_tf = t_box.text_frame
        t_tf.word_wrap = True
        tp = t_tf.paragraphs[0]
        tp.text = heading
        tp.font.size = Pt(29)
        tp.font.bold = True
        tp.font.color.rgb = slide_pal["text_fg"]

        img_stream: io.BytesIO | None = item.get("_image_stream")
        clean_bullets = [b[:280] for b in (_clean_text_line(str(x)) for x in bullets) if b][:max_bullets]
        if not clean_bullets:
            clean_bullets = [lang_meta["default_bullet"]]

        text_width = Inches(6.55) if img_stream is not None else Inches(11.8)
        y_cursor = Inches(1.35)

        if lead:
            l_box = slide.shapes.add_textbox(Inches(0.7), y_cursor, text_width, Inches(0.75))
            l_tf = l_box.text_frame
            l_tf.word_wrap = True
            lp = l_tf.paragraphs[0]
            lp.text = lead
            lp.font.size = Pt(18)
            lp.font.italic = True
            lp.font.color.rgb = slide_pal["muted_fg"]
            y_cursor += Inches(0.72)

        has_bottom_banner = bool(fact) or (role == "conclusion" and include_thanks)
        bullets_height = (
            Inches(3.45 if has_bottom_banner else 4.55)
            if lead
            else Inches(4.15 if has_bottom_banner else 5.2)
        )
        b_box = slide.shapes.add_textbox(Inches(0.7), y_cursor, text_width, bullets_height)
        b_tf = b_box.text_frame
        b_tf.word_wrap = True
        for b_idx, bullet in enumerate(clean_bullets):
            bp = b_tf.paragraphs[0] if b_idx == 0 else b_tf.add_paragraph()
            bp.text = f"▪ {bullet}"
            bp.font.size = bullet_pt if img_stream is None else Pt(max(16, int(bullet_pt.pt) - 1))
            bp.font.color.rgb = slide_pal["text_fg"]
            bp.space_after = Pt(12 if verbosity == "compact" else 10)

        if fact:
            f_card = slide.shapes.add_shape(1, Inches(0.7), Inches(6.28), text_width, Inches(0.78))
            f_card.fill.solid()
            f_card.fill.fore_color.rgb = slide_pal["fact_bg"]
            f_card.line.fill.background()

            f_box = slide.shapes.add_textbox(
                Inches(0.88), Inches(6.35), text_width - Inches(0.35), Inches(0.65)
            )
            f_tf = f_box.text_frame
            f_tf.word_wrap = True
            fp = f_tf.paragraphs[0]
            fp.text = f"{lang_meta['fact_label']}: {fact}"
            fp.font.size = Pt(14)
            fp.font.bold = True
            fp.font.color.rgb = slide_pal["text_fg"]
        elif role == "conclusion" and include_thanks:
            t_card = slide.shapes.add_shape(1, Inches(0.7), Inches(6.22), Inches(11.93), Inches(0.82))
            t_card.fill.solid()
            t_card.fill.fore_color.rgb = slide_pal["fact_bg"]
            t_card.line.fill.background()

            t_box_end = slide.shapes.add_textbox(Inches(0.9), Inches(6.34), Inches(11.53), Inches(0.6))
            t_tf_end = t_box_end.text_frame
            t_tf_end.word_wrap = True
            tp_end = t_tf_end.paragraphs[0]
            tp_end.text = lang_meta["thanks_default"]
            tp_end.alignment = PP_ALIGN.CENTER
            tp_end.font.size = Pt(20)
            tp_end.font.bold = True
            tp_end.font.color.rgb = slide_pal["text_fg"]

        if img_stream is not None:
            try:
                img_stream.seek(0)
                slide.shapes.add_picture(img_stream, Inches(7.55), Inches(1.45), width=Inches(5.08))
            except Exception as exc:
                logger.warning("add_picture failed on slide %d: %s", idx, exc)

    out = io.BytesIO()
    prs.save(out)
    return out.getvalue()


def _parse_deck_json(raw_text: str, fallback_topic: str) -> tuple[str, str, list[dict]]:
    text = (raw_text or "").strip()
    if not text:
        raise ValueError("Empty response from Gemini")
    text = re.sub(r"^```(?:json)?\s*|\s*```$", "", text, flags=re.MULTILINE).strip()
    try:
        data = json.loads(text)
    except json.JSONDecodeError:
        match = re.search(r"\{.*\}", text, flags=re.DOTALL)
        if not match:
            raise ValueError("Could not parse JSON from Gemini response")
        data = json.loads(match.group(0))
    if not isinstance(data, dict):
        raise ValueError("Gemini JSON root is not an object")
    title = str(data.get("title") or fallback_topic).strip()[:120]
    subtitle = str(data.get("subtitle") or "").strip()[:180]
    slides = data.get("slides")
    if not isinstance(slides, list) or not slides:
        raise ValueError("Gemini JSON has no slides")
    return title, subtitle, slides


async def refine_request_loop(
    client: genai.Client,
    topic: str,
    slide_count: int,
    lang_meta: dict[str, str],
    details: str,
    directives: dict,
) -> dict:
    spec = {
        "topic": topic,
        "slide_count": slide_count,
        "target_language": lang_meta["name"],
        "details": details,
        "verbosity": directives["verbosity"],
        "photo_theme": directives["photo_theme"],
        "no_images": directives["no_images"],
        "ending_goal": "",
        "english_topic": topic,
    }
    if not details and topic.isascii():
        return spec

    for round_idx in range(1, 3):
        prompt = (
            f"Audit and refine user presentation request (pass {round_idx}/2). "
            "Separate visual/formatting instructions from actual slide content. "
            "Return ONLY valid JSON: "
            '{"clean_topic": "...", "english_topic": "...", "ending_goal": "...", "photo_hint": "...", "approved": true}\n'
            f"Topic: {spec['topic']}\nLanguage: {spec['target_language']}\n"
            f"Slides: {spec['slide_count']}\nVerbosity: {spec['verbosity']}\nRaw details: {details}"
        )
        try:
            raw = await asyncio.to_thread(_call_gemini_with_retries, client, prompt, 0.25)
            cleaned = re.sub(r"^```(?:json)?\s*|\s*```$", "", raw.strip(), flags=re.MULTILINE).strip()
            match = re.search(r"\{.*\}", cleaned, flags=re.DOTALL)
            if match:
                data = json.loads(match.group(0))
                if isinstance(data, dict):
                    spec["topic"] = str(data.get("clean_topic") or spec["topic"]).strip()[:200]
                    spec["english_topic"] = str(
                        data.get("english_topic") or spec["english_topic"]
                    ).strip()[:100]
                    spec["ending_goal"] = str(data.get("ending_goal") or "").strip()[:200]
                    if data.get("photo_hint") and not spec["photo_theme"]:
                        spec["photo_theme"] = str(data.get("photo_hint")).strip()[:80]
                    if data.get("approved"):
                        break
        except Exception as exc:
            logger.warning("Request audit pass %d skipped: %s", round_idx, exc)
            break
    return spec


async def audit_and_polish_deck_loop(
    client: genai.Client,
    title: str,
    subtitle: str,
    slides: list[dict],
    lang_meta: dict[str, str],
    spec: dict,
) -> tuple[str, str, list[dict]]:
    cur_title, cur_subtitle, cur_slides = title, subtitle, slides
    saved_queries = [str(s.get("image_query") or "") for s in cur_slides]
    ending_goal = spec.get("ending_goal") or ""
    verbosity = spec.get("verbosity") or "normal"

    for pass_idx in range(1, 3):
        payload = json.dumps(
            {"title": cur_title, "subtitle": cur_subtitle, "slides": cur_slides},
            ensure_ascii=False,
        )
        prompt = (
            f"Strict presentation QA & polish pass {pass_idx}/2.\n"
            f"1) ALL text MUST be {lang_meta['prompt_lang']}.\n"
            "2) REMOVE any meta-comments about background color, font size, layout, or 'Details:'.\n"
            f"3) Enforce verbosity='{verbosity}'. Keep strict order: intro -> content -> facts -> conclusion.\n"
            f"4) Fulfill ending goal naturally: {ending_goal or 'strong summary'}.\n"
            "Return ONLY valid JSON.\nDraft:\n"
            f"{payload[:14000]}"
        )
        try:
            raw = await asyncio.to_thread(_call_gemini_with_retries, client, prompt, 0.3)
            new_title, new_subtitle, new_slides = _parse_deck_json(raw, cur_title)
            for i, s in enumerate(new_slides):
                if not str(s.get("image_query") or "").strip() and i < len(saved_queries):
                    s["image_query"] = saved_queries[i]
            cur_title, cur_subtitle, cur_slides = new_title, new_subtitle, new_slides
        except Exception as exc:
            logger.warning("Deck QA pass %d skipped: %s", pass_idx, exc)
            break
    return cur_title, cur_subtitle, cur_slides


async def generate_deck(
    client: genai.Client,
    topic: str,
    slide_count: int,
    lang_meta: dict[str, str],
    details: str,
    directives: dict,
) -> tuple[str, str, list[dict], str]:
    spec = await refine_request_loop(client, topic, slide_count, lang_meta, details, directives)
    if spec.get("photo_theme") and not directives.get("photo_theme"):
        directives["photo_theme"] = spec["photo_theme"]

    content_slides = max(0, slide_count - 4)
    image_hint_slides = 0 if directives.get("no_images") else max(1, min(10, (slide_count * 2 + 2) // 3))
    verbosity_rule = {
        "compact": "Keep text VERY concise: 2-3 short bullets per slide (6-11 words each), empty lead/fact.",
        "detailed": "Provide rich, detailed text: 5-6 bullets per slide (18-28 words each) with metrics and examples.",
        "normal": "Medium text density: 3-4 clear, well-balanced bullets per slide (12-18 words each).",
    }[directives["verbosity"]]
    photo_rule = (
        f"All image_query values MUST match «{directives['photo_theme']}» + slide topic (real photography, NO logos/flags/banners)."
        if directives.get("photo_theme")
        else "Use short English photography keywords (2-4 words for Wikimedia, NO logos/flags/banners)."
    )
    details_block = (
        f"User wishes (styling/density/ending only; NEVER write meta-comments about background/font/length in bullets): {details}.\n"
        if details
        else ""
    )

    prompt = (
        f"You are an editor creating presentations. Topic: «{spec['topic']}». "
        f"Write ALL text {lang_meta['prompt_lang']}. {verbosity_rule}\n{details_block}"
        "Follow STRICT slide order:\n"
        f"1) 1 slide role='intro' (heading='{lang_meta['intro_heading']}').\n"
        f"2) {content_slides} slides role='content'.\n"
        f"3) 1 slide role='facts' (heading='{lang_meta['facts_heading']}').\n"
        f"4) 1 slide role='conclusion' (heading='{lang_meta['conclusion_heading']}').\n"
        'Return ONLY valid JSON: {"title": "...", "subtitle": "...", "slides": [{"role": "intro", "heading": "...", "lead": "...", "bullets": ["..."], "fact": "...", "image_query": "..."}]} '
        f"{photo_rule} Active for {image_hint_slides} slides; empty string for others."
    )

    try:
        raw = await asyncio.to_thread(
            _call_gemini_with_retries,
            client,
            prompt,
            0.55 if directives["verbosity"] == "compact" else 0.7,
        )
        title, subtitle, raw_slides = _parse_deck_json(raw, spec["topic"])
        ordered = _normalize_strict_order(raw_slides, lang_meta, slide_count)
        polished_title, polished_subtitle, polished_slides = await audit_and_polish_deck_loop(
            client, title, subtitle, ordered, lang_meta, spec
        )
        final_slides = _normalize_strict_order(polished_slides, lang_meta, slide_count)
        return polished_title, polished_subtitle, final_slides, spec.get("english_topic") or topic
    except Exception as exc:
        logger.warning("Gemini deck generation exhausted retries (%s); using resilient fallback deck", exc)
        return build_emergency_deck(spec["topic"], slide_count, lang_meta)


async def start_http_server() -> web.AppRunner:
    port_raw = (os.getenv("PORT") or "10000").strip()
    port = int(port_raw) if port_raw.isdigit() else 10000

    async def health(_request: web.Request) -> web.Response:
        return web.Response(text="ok")

    app = web.Application()
    for path in ("/", "/health"):
        try:
            app.router.add_get(path, health)
        except RuntimeError:
            pass

    runner = web.AppRunner(app, access_log=None)
    await runner.setup()
    await web.TCPSite(runner, host="0.0.0.0", port=port).start()
    logger.info("HTTP health server listening on 0.0.0.0:%s", port)
    return runner


async def main() -> None:
    bot_token = require_env("BOT_TOKEN")
    gemini_api_key = require_env("GEMINI_API_KEY")
    runner = await start_http_server()

    bot = Bot(token=bot_token)
    dp = Dispatcher()
    client = genai.Client(api_key=gemini_api_key)

    def _status_text(uid: int) -> str:
        s = clamp_slides(user_slide_counts.get(uid, DEFAULT_SLIDES))
        _, lang_name, _ = get_lang_config(uid)
        det = (user_details.get(uid) or "").strip()
        directives = parse_details_directives(det)
        style_name = directives["palette"]["label"]
        det_line = f"Детали: {det} (стиль: {style_name})" if det else "Детали: не заданы"
        return (
            f"Настройки: {s} слайдов · {lang_name}\n{det_line}\n"
            "Порядок: Титул → Вступление → Темы → Интересные факты → Вывод.\n"
            "Команды: /slides <число>, /lang <язык>, /details <текст> или /details clear."
        )

    @dp.message(CommandStart())
    async def cmd_start(message: Message) -> None:
        uid = message.from_user.id if message.from_user else 0
        awaiting_input.pop(uid, None)
        await message.answer(_status_text(uid), reply_markup=build_controls_keyboard(uid))

    @dp.message(Command("slides"))
    async def cmd_slides(message: Message) -> None:
        uid = message.from_user.id if message.from_user else 0
        parts = (message.text or "").split(maxsplit=1)
        if len(parts) == 2 and parts[1].strip().isdigit():
            user_slide_counts[uid] = clamp_slides(int(parts[1].strip()))
            awaiting_input.pop(uid, None)
            await message.answer(_status_text(uid), reply_markup=build_controls_keyboard(uid))
            return
        awaiting_input[uid] = "slides"
        await message.answer(
            f"Напиши любое число слайдов ({MIN_SLIDES}–{MAX_SLIDES}):",
            reply_markup=build_controls_keyboard(uid),
        )

    @dp.message(Command("lang"))
    async def cmd_lang(message: Message) -> None:
        uid = message.from_user.id if message.from_user else 0
        parts = (message.text or "").split(maxsplit=1)
        if len(parts) == 2:
            raw_code = parts[1].strip()
            low = raw_code.lower()
            mapped = {"ua": "uk", "ukr": "uk", "rus": "ru", "eng": "en"}.get(low, low)
            if mapped in LANG_META:
                user_languages[uid] = mapped
                user_custom_languages.pop(uid, None)
            else:
                user_custom_languages[uid] = raw_code[:50]
            awaiting_input.pop(uid, None)
            await message.answer(_status_text(uid), reply_markup=build_controls_keyboard(uid))
            return
        awaiting_input[uid] = "lang"
        await message.answer(
            "Напиши язык (например: немецкий, Deutsch, испанский):",
            reply_markup=build_controls_keyboard(uid),
        )

    @dp.message(Command("details"))
    async def cmd_details(message: Message) -> None:
        uid = message.from_user.id if message.from_user else 0
        parts = (message.text or "").split(maxsplit=1)
        if len(parts) == 2:
            val = parts[1].strip()
            if val.lower() in ("clear", "reset", "off", "сброс"):
                user_details.pop(uid, None)
            else:
                user_details[uid] = val[:700]
            awaiting_input.pop(uid, None)
            await message.answer(_status_text(uid), reply_markup=build_controls_keyboard(uid))
            return
        awaiting_input[uid] = "details"
        await message.answer(
            "Напиши детали (объём текста, фон, тематика фото, что добавить в конце):",
            reply_markup=build_controls_keyboard(uid),
        )

    @dp.callback_query(F.data.startswith("slides:"))
    async def on_slides_callback(callback: CallbackQuery) -> None:
        uid = callback.from_user.id if callback.from_user else 0
        raw_val = (callback.data or "").split(":", maxsplit=1)[-1]
        if raw_val == "custom":
            awaiting_input[uid] = "slides"
            if callback.message:
                await callback.message.answer(f"Напиши любое число слайдов ({MIN_SLIDES}–{MAX_SLIDES}).")
            await callback.answer("Своё число")
            return
        if not raw_val.isdigit():
            await callback.answer()
            return
        count = clamp_slides(int(raw_val))
        user_slide_counts[uid] = count
        awaiting_input.pop(uid, None)
        if callback.message:
            try:
                await callback.message.edit_reply_markup(reply_markup=build_controls_keyboard(uid))
            except TelegramBadRequest:
                pass
            await callback.message.answer(f"Ок, {count} слайдов. Теперь отправь тему.")
        await callback.answer(f"{count} слайдов")

    @dp.callback_query(F.data.startswith("lang:"))
    async def on_lang_callback(callback: CallbackQuery) -> None:
        uid = callback.from_user.id if callback.from_user else 0
        raw_code = (callback.data or "").split(":", maxsplit=1)[-1]
        if raw_code == "custom":
            awaiting_input[uid] = "lang"
            if callback.message:
                await callback.message.answer("Напиши язык (например: немецкий, Deutsch, французский).")
            await callback.answer("Другой язык")
            return
        if raw_code not in LANG_META:
            await callback.answer()
            return
        user_languages[uid] = raw_code
        user_custom_languages.pop(uid, None)
        awaiting_input.pop(uid, None)
        if callback.message:
            try:
                await callback.message.edit_reply_markup(reply_markup=build_controls_keyboard(uid))
            except TelegramBadRequest:
                pass
            await callback.message.answer(f"Язык: {LANG_META[raw_code]['name']}. Теперь отправь тему.")
        await callback.answer(LANG_META[raw_code]["name"])

    @dp.callback_query(F.data.startswith("details:"))
    async def on_details_callback(callback: CallbackQuery) -> None:
        uid = callback.from_user.id if callback.from_user else 0
        action = (callback.data or "").split(":", maxsplit=1)[-1]
        if action == "clear":
            user_details.pop(uid, None)
            awaiting_input.pop(uid, None)
            msg = "Детали сброшены."
        else:
            awaiting_input[uid] = "details"
            msg = "Напиши детали (объём текста, фон, тематика фото, что добавить в конце)."
        if callback.message:
            try:
                await callback.message.edit_reply_markup(reply_markup=build_controls_keyboard(uid))
            except TelegramBadRequest:
                pass
            await callback.message.answer(msg)
        await callback.answer()

    @dp.message(F.text)
    async def handle_topic(message: Message) -> None:
        raw_text = (message.text or "").strip()
        if not raw_text or raw_text.startswith("/"):
            return

        uid = message.from_user.id if message.from_user else 0
        mode = awaiting_input.get(uid)

        if mode == "slides":
            digits = re.findall(r"\d+", raw_text)
            if not digits:
                await message.answer(f"Нужно число от {MIN_SLIDES} до {MAX_SLIDES}, например: 7")
                return
            user_slide_counts[uid] = clamp_slides(int(digits[0]))
            awaiting_input.pop(uid, None)
            await message.answer(
                f"Установлено: {user_slide_counts[uid]} слайдов. Теперь отправь тему.",
                reply_markup=build_controls_keyboard(uid),
            )
            return

        if mode == "lang":
            if len(raw_text) > 40 or "\n" in raw_text or ":" in raw_text or "детал" in raw_text.lower():
                await message.answer(
                    "Похоже, это детали, а не язык. Напиши коротко название языка (например: Немецкий или Deutsch)."
                )
                return
            low = raw_text.lower()
            mapped = {
                "украинский": "uk",
                "українська": "uk",
                "uk": "uk",
                "русский": "ru",
                "ru": "ru",
                "английский": "en",
                "english": "en",
                "en": "en",
            }.get(low)
            if mapped:
                user_languages[uid] = mapped
                user_custom_languages.pop(uid, None)
                label = LANG_META[mapped]["name"]
            else:
                user_custom_languages[uid] = raw_text[:50]
                label = user_custom_languages[uid]
            awaiting_input.pop(uid, None)
            await message.answer(
                f"Язык установлен: {label}. Теперь отправь тему.",
                reply_markup=build_controls_keyboard(uid),
            )
            return

        if mode == "details":
            cleaned_details = re.sub(
                r"^\s*детал[іиь]\s*[:=-]?\s*", "", raw_text, flags=re.IGNORECASE
            ).strip()
            user_details[uid] = (cleaned_details or raw_text)[:700]
            awaiting_input.pop(uid, None)
            await message.answer(
                f"Детали сохранены: {user_details[uid]}\nТеперь отправь тему.",
                reply_markup=build_controls_keyboard(uid),
            )
            return

        topic, slide_count, lang_meta, details = parse_topic_count_lang_details(raw_text, uid)
        directives = parse_details_directives(details)

        wait_msg = await message.answer(
            f"Проверяю запрос, подбираю и проверяю фото, собираю презентацию "
            f"({slide_count} {lang_meta['slides_word']}, {lang_meta['name']})..."
        )
        try:
            title, subtitle, slides, en_topic = await generate_deck(
                client, topic[:500], slide_count, lang_meta, details, directives
            )
            enriched_slides = await attach_images_with_ai_qa(
                client, slides, slide_count, directives, en_topic
            )
            pptx_bytes = b""
            issues: list[str] = []

            for attempt in range(3):
                issues = verify_deck_strict(title, enriched_slides, slide_count, lang_meta)
                if not issues:
                    pptx_bytes = await asyncio.to_thread(
                        build_pptx, title, subtitle, enriched_slides, lang_meta, directives
                    )
                    pptx_issues = verify_pptx_bytes(pptx_bytes, slide_count)
                    if not pptx_issues:
                        break
                    issues = pptx_issues

                logger.warning("Strict gate retry (attempt %d/3): %s", attempt + 1, issues)
                title, subtitle, slides, en_topic = await generate_deck(
                    client, topic[:500], slide_count, lang_meta, details, directives
                )
                enriched_slides = await attach_images_with_ai_qa(
                    client, slides, slide_count, directives, en_topic
                )

            if not pptx_bytes:
                title, subtitle, slides, en_topic = build_emergency_deck(topic[:500], slide_count, lang_meta)
                enriched_slides = await attach_images_with_ai_qa(
                    client, slides, slide_count, directives, en_topic
                )
                pptx_bytes = await asyncio.to_thread(
                    build_pptx, title, subtitle, enriched_slides, lang_meta, directives
                )

            caption = f"{title} ({len(enriched_slides) + 1} {lang_meta['slides_word']})"
            safe_name = transliterate_filename(title)
            doc = BufferedInputFile(pptx_bytes, filename=f"{safe_name}.pptx")
            await message.answer_document(doc, caption=caption)
        except Exception as exc:
            logger.exception("Presentation generation failed")
            await message.answer(f"Не удалось собрать презентацию: {exc}")
        finally:
            try:
                await wait_msg.delete()
            except TelegramBadRequest:
                pass

    try:
        await bot.delete_webhook(drop_pending_updates=False)
        logger.info("Starting polling with models %s", MODEL_CANDIDATES)
        await dp.start_polling(bot, allowed_updates=dp.resolve_used_update_types())
    finally:
        logger.info("Shutting down...")
        await bot.session.close()
        await runner.cleanup()


if __name__ == "__main__":
    try:
        asyncio.run(main())
    except Exception:
        logger.exception("Fatal error in main()")
        sys.exit(1)
