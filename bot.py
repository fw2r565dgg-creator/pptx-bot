import asyncio
import io
import json
import logging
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
from PIL import Image, ImageStat
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)s | %(name)s | %(message)s",
    stream=sys.stdout,
)
logger = logging.getLogger("pptx-bot")

MODEL_NAME = (os.getenv("GEMINI_MODEL") or "gemini-3.5-flash-lite").strip()
_FALLBACK_RAW = (
    os.getenv("GEMINI_FALLBACK_MODELS") or "gemini-3.5-flash,gemini-3.8-flash"
).strip()
MODEL_CANDIDATES = list(
    dict.fromkeys([m.strip() for m in [MODEL_NAME, *_FALLBACK_RAW.split(",")] if m.strip()])
)
PEXELS_API_KEY = (os.getenv("PEXELS_API_KEY") or "").strip()
PIXABAY_API_KEY = (os.getenv("PIXABAY_API_KEY") or "").strip()
FALLBACK_DIR = Path(os.getenv("FALLBACK_IMAGES_DIR") or "assets/fallback_images")

DECK_BUDGET_BASE_SECONDS = float(os.getenv("DECK_BUDGET_BASE_SECONDS") or "150")
DECK_BUDGET_MAX_SECONDS = float(os.getenv("DECK_BUDGET_MAX_SECONDS") or "600")
PHOTO_CONCURRENCY = 2
GEMINI_CONCURRENCY = 2

DEFAULT_SLIDES = 6
DEFAULT_LANG = "ru"
MIN_SLIDES = 2
MAX_SLIDES = 25
MAX_TOPIC_LEN = 500
MAX_DETAILS_LEN = 700
MAX_CUSTOM_LANG_LEN = 50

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
}

STYLE_PRESETS: dict[str, dict] = {
    "modern_light": {
        "title_bg": RGBColor(18, 24, 38), "title_fg": RGBColor(255, 255, 255),
        "title_sub": RGBColor(191, 219, 254), "slide_bg": RGBColor(248, 250, 252),
        "accent": RGBColor(59, 130, 246), "text_fg": RGBColor(15, 23, 42),
        "muted_fg": RGBColor(71, 85, 105), "fact_bg": RGBColor(226, 232, 240),
    },
    "dark_neon": {
        "title_bg": RGBColor(10, 12, 24), "title_fg": RGBColor(244, 247, 255),
        "title_sub": RGBColor(103, 232, 249), "slide_bg": RGBColor(15, 19, 36),
        "accent": RGBColor(34, 211, 238), "text_fg": RGBColor(226, 232, 240),
        "muted_fg": RGBColor(148, 163, 184), "fact_bg": RGBColor(30, 41, 59),
    },
    "emerald_nature": {
        "title_bg": RGBColor(16, 46, 38), "title_fg": RGBColor(240, 253, 250),
        "title_sub": RGBColor(167, 243, 208), "slide_bg": RGBColor(227, 242, 233),
        "accent": RGBColor(16, 185, 129), "text_fg": RGBColor(15, 36, 29),
        "muted_fg": RGBColor(55, 82, 70), "fact_bg": RGBColor(198, 230, 210),
    },
}

_LEADING_NUM_RE = re.compile(r"^\s*\d+\s*[.)]\s*")
TRANSLIT_MAP = {
    "ä": "ae", "ö": "oe", "ü": "ue", "ß": "ss",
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


@dataclass
class Deadline:
    started_at: float
    budget_s: float

    def has_time(self, reserve_s: float = 8.0) -> bool:
        return (self.budget_s - (time.monotonic() - self.started_at)) > reserve_s


class GeminiGate:
    def __init__(self, client: genai.Client, concurrency: int = GEMINI_CONCURRENCY) -> None:
        self.client = client
        self._sem = asyncio.Semaphore(max(1, concurrency))
        self.models = list(MODEL_CANDIDATES)
        self._dead: set[str] = set()

    async def generate_json(self, prompt: str, temperature: float = 0.65) -> str:
        last_exc: Exception | None = None
        for model_id in [m for m in self.models if m not in self._dead] or self.models:
            for attempt in range(2):
                try:
                    async with self._sem:
                        cfg = types.GenerateContentConfig(
                            response_mime_type="application/json",
                            temperature=temperature,
                        )
                        resp = await asyncio.to_thread(
                            self.client.models.generate_content,
                            model=model_id,
                            contents=prompt,
                            config=cfg,
                        )
                    txt = (getattr(resp, "text", "") or "").strip()
                    if txt:
                        return txt
                except Exception as exc:
                    last_exc = exc
                    msg = str(exc)
                    if "404" in msg or "NOT_FOUND" in msg:
                        self._dead.add(model_id)
                        break
                    await asyncio.sleep(1.5 * (attempt + 1))
        if last_exc:
            raise last_exc
        return ""


def clamp_slides(count: int) -> int:
    return max(MIN_SLIDES, min(MAX_SLIDES, int(count)))


def expected_body_slides_count(slide_count: int) -> int:
    return max(1, clamp_slides(slide_count) - 1)


def calc_deck_budget(slide_count: int, details: str) -> float:
    extra = max(0, clamp_slides(slide_count) - 8) * 10.0 + (30.0 if len((details or "").strip()) > 120 else 0.0)
    return max(DECK_BUDGET_BASE_SECONDS, min(DECK_BUDGET_MAX_SECONDS, DECK_BUDGET_BASE_SECONDS + extra))


def require_env(name: str) -> str:
    val = (os.getenv(name) or "").strip()
    if not val:
        raise RuntimeError(f"Missing required environment variable: {name}")
    return val


def transliterate_filename(title: str) -> str:
    out = []
    for ch in title or "presentation":
        low = ch.lower()
        out.append(TRANSLIT_MAP.get(low, ch))
    slug = re.sub(r"[^a-zA-Z0-9_-]+", "_", "".join(out)).strip("_")
    return slug[:48] or "presentation"


def get_lang_config(user_id: int) -> tuple[str, str, dict[str, str]]:
    custom = (user_custom_languages.get(user_id) or "").strip()
    if custom:
        meta = dict(LANG_META["en"])
        low = custom.lower()
        if any(k in low for k in ("немец", "німец", "deutsch", "german", "de")):
            meta.update(CUSTOM_LANG_LABELS["de"])
            meta["iso"] = "de"
        else:
            meta["iso"] = ""
        meta.update({
            "flag": "🌐", "name": custom,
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
    if any(k in d for k in ("сжат", "корот", "минимум", "без воды", "brief", "short")):
        verbosity = "compact"
    elif any(k in d for k in ("подроб", "развёрн", "развернут", "детальн", "detailed")):
        verbosity = "detailed"
    require_quiz = any(k in d for k in ("контрольн", "вопрос", "запитан", "тест", "quiz"))
    include_thanks = any(k in d for k in ("спасибо", "внимание", "danke", "thank", "дякую", "увагу"))
    palette = dict(STYLE_PRESETS["modern_light"])
    if any(k in d for k in ("неон", "тёмн", "темн", "dark")):
        palette = dict(STYLE_PRESETS["dark_neon"])
    elif any(k in d for k in ("зелён", "зелен", "green", "emerald")):
        palette = dict(STYLE_PRESETS["emerald_nature"])
    return {
        "verbosity": verbosity,
        "require_quiz": require_quiz,
        "include_thanks": include_thanks,
        "palette": palette,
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

    found_count = None
    m_cnt = re.search(r"(?:на\s+|по\s+)?(\d{1,2})\s*(?:слайд\w*|slides?)\b", main_part, flags=re.I)
    if m_cnt:
        found_count = clamp_slides(int(m_cnt.group(1)))
        main_part = re.sub(r"(?:на\s+|по\s+)?\d{1,2}\s*(?:слайд\w*|slides?)\b", " ", main_part, count=1, flags=re.I)

    topic = re.sub(r"\s+", " ", main_part).strip(" .,!?;:-") or text
    details = " | ".join([p.strip() for p in (saved_details, inline_details.strip()) if p.strip()])[:MAX_DETAILS_LEN]
    return topic, found_count if found_count is not None else default_count, default_meta, details


def _clean_text_line(text: str) -> str:
    return re.sub(r"\s+", " ", (text or "").strip()).strip(" :;-")


def _strip_leading_number(text: str) -> str:
    return _LEADING_NUM_RE.sub("", (text or "").strip()).strip()


def _dhash_rgb(img: Image.Image) -> str:
    gray = img.convert("L").resize((9, 8), Image.Resampling.BILINEAR)
    px = list(gray.getdata())
    bits = ["1" if px[r * 9 + c] > px[r * 9 + c + 1] else "0" for r in range(8) for c in range(8)]
    return f"{int(''.join(bits), 2):016x}"


def _prepare_image_bytes(raw: bytes) -> tuple[bytes, str] | None:
    try:
        with Image.open(io.BytesIO(raw)) as img:
            w, h = img.size
            if w < 320 or h < 200:
                return None
            rgb = img.convert("RGB")
            stat = ImageStat.Stat(rgb.resize((160, 100)))
            if sum(stat.stddev) / 3.0 < 12.0:
                return None
            rgb.thumbnail((1280, 720))
            digest = _dhash_rgb(rgb)
            buf = io.BytesIO()
            rgb.save(buf, format="JPEG", quality=86)
            return buf.getvalue(), digest
    except Exception:
        return None


def _sanitize_query(q: str) -> str:
    words = [w for w in re.sub(r"[^\w\s-]", " ", q or "").split() if not re.search(r"[а-яёіїєґ]", w, re.I)]
    return " ".join(words[:4]) or "nature photography"


async def _fetch_photo_for_query(session: ClientSession, query: str, seen: set[str]) -> tuple[bytes, str] | None:
    q = quote(_sanitize_query(query))
    candidates: list[str] = []
    try:
        if PEXELS_API_KEY:
            async with session.get(
                f"https://api.pexels.com/v1/search?query={q}&per_page=3&orientation=landscape",
                headers={"Authorization": PEXELS_API_KEY},
            ) as resp:
                if resp.status == 200:
                    data = await resp.json(content_type=None)
                    for ph in data.get("photos") or []:
                        u = (ph.get("src") or {}).get("large") or ""
                        if u:
                            candidates.append(u)
        if not candidates and PIXABAY_API_KEY:
            async with session.get(
                f"https://pixabay.com/api/?key={quote(PIXABAY_API_KEY)}&q={q}&image_type=photo&per_page=3&safesearch=true"
            ) as resp:
                if resp.status == 200:
                    data = await resp.json(content_type=None)
                    for hit in data.get("hits") or []:
                        u = hit.get("largeImageURL") or ""
                        if u:
                            candidates.append(u)
        if not candidates:
            async with session.get(
                "https://commons.wikimedia.org/w/api.php?action=query&generator=search&gsrnamespace=6"
                f"&gsrlimit=4&prop=imageinfo&iiprop=url|mime&format=json&origin=*&gsrsearch={q}"
            ) as resp:
                if resp.status == 200:
                    data = await resp.json(content_type=None)
                    for pg in ((data.get("query") or {}).get("pages") or {}).values():
                        info = (pg.get("imageinfo") or [{}])[0]
                        if (info.get("mime") or "").lower() in ("image/jpeg", "image/png", "image/webp"):
                            u = info.get("url") or ""
                            if u:
                                candidates.append(u)
    except Exception:
        return None

    for u in candidates:
        try:
            async with session.get(u) as r:
                if r.status != 200:
                    continue
                raw = await r.read()
                prep = await asyncio.to_thread(_prepare_image_bytes, raw)
                if prep and prep[1] not in seen:
                    return prep
        except Exception:
            continue
    return None


async def attach_images_simple(slides: list[dict], slide_count: int, topic: str, deadline: Deadline) -> list[dict]:
    enriched = [dict(s, _image_bytes=None, _image_hash="") for s in slides]
    max_photos = max(2, min(8, slide_count - 1))
    idxs = [
        i for i, s in enumerate(enriched)
        if str(s.get("role") or "content").lower() not in ("facts", "quiz")
    ][:max_photos]
    if not idxs or not deadline.has_time(10.0):
        return enriched

    seen: set[str] = set()
    lock = asyncio.Lock()
    sem = asyncio.Semaphore(PHOTO_CONCURRENCY)
    timeout = ClientTimeout(total=12)
    headers = {"User-Agent": "pptx-telegram-bot/clean"}

    async def worker(session: ClientSession, i: int) -> None:
        async with sem:
            if not deadline.has_time(6.0):
                return
            q = str(enriched[i].get("image_query") or topic)
            res = await _fetch_photo_for_query(session, q, seen)
            if res:
                async with lock:
                    if res[1] not in seen:
                        seen.add(res[1])
                        enriched[i]["_image_bytes"], enriched[i]["_image_hash"] = res

    async with ClientSession(timeout=timeout, headers=headers) as session:
        await asyncio.gather(*(worker(session, i) for i in idxs))

    # Локальный резерв, если сеть ничего не вернула
    if not any(s.get("_image_bytes") for s in enriched) and FALLBACK_DIR.exists():
        for p in sorted(FALLBACK_DIR.iterdir()):
            if p.suffix.lower() in (".jpg", ".jpeg", ".png", ".webp"):
                prep = _prepare_image_bytes(p.read_bytes())
                if prep:
                    enriched[0]["_image_bytes"], enriched[0]["_image_hash"] = prep
                    break
    return enriched


def _extract_quiz_questions(slides: list[dict], topic: str, lang_meta: dict[str, str]) -> list[str]:
    questions: list[str] = []
    for s in slides:
        role = str(s.get("role") or "").lower()
        kept = []
        for b in s.get("bullets") or []:
            txt = _clean_text_line(str(b))
            if "?" in txt:
                q = _strip_leading_number(txt)
                if q and q not in questions:
                    questions.append(q)
                if role == "conclusion":
                    continue
            kept.append(txt)
        if role == "conclusion":
            s["bullets"] = kept or [lang_meta["default_bullet"]]
    while len(questions) < 3:
        questions.append(f"{lang_meta['quiz_heading']}: {topic}?")
    return questions[:4]


async def generate_deck(gate: GeminiGate, topic: str, slide_count: int, lang_meta: dict[str, str], details: str, directives: dict) -> tuple[str, str, list[dict]]:
    reserve_quiz = bool(directives.get("require_quiz")) and expected_body_slides_count(slide_count) >= 2
    content_slides = max(0, slide_count - (5 if reserve_quiz else 4))
    prompt = (
        f"Create a clean presentation JSON for «{topic}» {lang_meta['prompt_lang']}. "
        f"Details: {details or 'none'}. "
        f"Structure: 1 intro, {content_slides} content, 1 facts, 1 conclusion. "
        "Each slide: 3-4 informative bullets, short lead, 1 concise fact, short english image_query. "
        'Return ONLY JSON: {"title":"...","subtitle":"...","slides":[{"role":"intro","heading":"...","lead":"...","bullets":["..."],"fact":"...","image_query":"..."}]}'
    )
    raw = await gate.generate_json(prompt, 0.65)
    txt = re.sub(r"^```(?:json)?\s*|\s*```$", "", raw, flags=re.M).strip()
    m = re.search(r"\{.*\}", txt, flags=re.S)
    data = json.loads(m.group(0) if m else txt)

    title = _clean_text_line(str(data.get("title") or topic))[:120]
    subtitle = _clean_text_line(str(data.get("subtitle") or lang_meta["default_subtitle"]))[:180]
    raw_slides = [s for s in (data.get("slides") or []) if isinstance(s, dict)]

    total_body = expected_body_slides_count(slide_count)
    slots = max(1, total_body - (1 if reserve_quiz and total_body >= 2 else 0))
    slides = raw_slides[:slots]
    while len(slides) < slots:
        slides.append({
            "role": "content",
            "heading": f"{topic} ({len(slides) + 1})",
            "lead": "",
            "bullets": [lang_meta["default_bullet"]],
            "fact": "",
            "image_query": topic,
        })

    if reserve_quiz:
        qs = _extract_quiz_questions(slides, topic, lang_meta)
        slides.append({
            "role": "quiz",
            "heading": lang_meta["quiz_heading"],
            "lead": "",
            "bullets": qs,
            "fact": "",
            "image_query": "",
        })
    return title, subtitle, slides


def build_pptx(title: str, subtitle: str, slides_data: list[dict], lang_meta: dict[str, str], directives: dict) -> bytes:
    palette = directives["palette"]
    include_thanks = bool(directives.get("include_thanks"))
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    # Титульный слайд
    s0 = prs.slides.add_slide(blank)
    bg0 = s0.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(7.5))
    bg0.fill.solid()
    bg0.fill.fore_color.rgb = palette["title_bg"]
    bg0.line.fill.background()

    bar0 = s0.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.9), Inches(2.05), Inches(1.4), Inches(0.1))
    bar0.fill.solid()
    bar0.fill.fore_color.rgb = palette["accent"]
    bar0.line.fill.background()

    tf0 = s0.shapes.add_textbox(Inches(0.9), Inches(2.35), Inches(11.5), Inches(2.2)).text_frame
    tf0.word_wrap = True
    p0 = tf0.paragraphs[0]
    p0.text = title
    p0.font.size = Pt(44)
    p0.font.bold = True
    p0.font.color.rgb = palette["title_fg"]

    stf0 = s0.shapes.add_textbox(Inches(0.9), Inches(4.5), Inches(10.8), Inches(1.2)).text_frame
    stf0.word_wrap = True
    sp0 = stf0.paragraphs[0]
    sp0.text = subtitle
    sp0.font.size = Pt(22)
    sp0.font.color.rgb = palette["title_sub"]

    total_slides = len(slides_data) + 1
    for idx, item in enumerate(slides_data[:MAX_SLIDES], start=2):
        role = str(item.get("role") or "content").lower()
        heading = _clean_text_line(str(item.get("heading") or f"{idx}"))[:110]
        lead = _clean_text_line(str(item.get("lead") or ""))[:220]
        fact = "" if role in ("facts", "conclusion", "quiz") else _clean_text_line(str(item.get("fact") or ""))[:180]
        raw_img = item.get("_image_bytes")
        img_bytes = bytes(raw_img) if isinstance(raw_img, (bytes, bytearray)) and raw_img else None

        sl = prs.slides.add_slide(blank)
        bg = sl.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(7.5))
        bg.fill.solid()
        bg.fill.fore_color.rgb = palette["slide_bg"]
        bg.line.fill.background()

        top_bar = sl.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.7), Inches(0.42), Inches(0.12), Inches(0.72))
        top_bar.fill.solid()
        top_bar.fill.fore_color.rgb = palette["accent"]
        top_bar.line.fill.background()

        t_tf = sl.shapes.add_textbox(Inches(0.98), Inches(0.35), Inches(10.4), Inches(0.9)).text_frame
        t_tf.word_wrap = True
        tp = t_tf.paragraphs[0]
        tp.text = heading
        tp.font.size = Pt(29)
        tp.font.bold = True
        tp.font.color.rgb = palette["text_fg"]

        cnt_tf = sl.shapes.add_textbox(Inches(11.6), Inches(0.42), Inches(1.05), Inches(0.6)).text_frame
        cp = cnt_tf.paragraphs[0]
        cp.text = f"{idx}/{total_slides}"
        cp.alignment = PP_ALIGN.RIGHT
        cp.font.size = Pt(18)
        cp.font.color.rgb = palette["muted_fg"]

        use_side_photo = bool(img_bytes) and role != "quiz"
        text_w = Inches(6.75) if use_side_photo else Inches(11.9)
        y = Inches(1.35)

        if lead:
            l_tf = sl.shapes.add_textbox(Inches(0.7), y, text_w, Inches(0.75)).text_frame
            l_tf.word_wrap = True
            lp = l_tf.paragraphs[0]
            lp.text = lead
            lp.font.size = Pt(18)
            lp.font.italic = True
            lp.font.color.rgb = palette["muted_fg"]
            y += Inches(0.75)

        bullets = [_clean_text_line(str(b)) for b in (item.get("bullets") or []) if _clean_text_line(str(b))][:5]
        b_tf = sl.shapes.add_textbox(Inches(0.7), y, text_w, Inches(4.1 if fact else 5.1)).text_frame
        b_tf.word_wrap = True
        for b_idx, b in enumerate(bullets):
            bp = b_tf.paragraphs[0] if b_idx == 0 else b_tf.add_paragraph()
            clean_b = _strip_leading_number(b) if role == "quiz" else b
            prefix = f"{b_idx + 1}. " if role == "quiz" else "• "
            bp.text = f"{prefix}{clean_b}"
            bp.font.size = Pt(17 if use_side_photo else 19)
            bp.font.color.rgb = palette["text_fg"]
            bp.space_after = Pt(10)

        if fact:
            f_card = sl.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.7), Inches(6.22), text_w, Inches(0.76))
            f_card.fill.solid()
            f_card.fill.fore_color.rgb = palette["fact_bg"]
            f_card.line.fill.background()
            f_tf = sl.shapes.add_textbox(Inches(0.88), Inches(6.26), text_w - Inches(0.35), Inches(0.68)).text_frame
            f_tf.word_wrap = True
            f_tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            fp = f_tf.paragraphs[0]
            fp.text = f"{lang_meta['fact_label']}: {fact}"
            fp.font.size = Pt(13)
            fp.font.bold = True
            fp.font.color.rgb = palette["text_fg"]
        elif role in ("conclusion", "quiz") and include_thanks:
            t_tf = sl.shapes.add_textbox(Inches(0.7), Inches(6.3), Inches(11.9), Inches(0.6)).text_frame
            tp_end = t_tf.paragraphs[0]
            tp_end.text = lang_meta["thanks_default"]
            tp_end.alignment = PP_ALIGN.CENTER
            tp_end.font.size = Pt(20)
            tp_end.font.bold = True
            tp_end.font.color.rgb = palette["text_fg"]

        if use_side_photo and img_bytes:
            try:
                sl.shapes.add_picture(io.BytesIO(img_bytes), Inches(7.7), Inches(1.45), width=Inches(4.95))
            except Exception as exc:
                logger.warning("add_picture failed on slide %d: %s", idx, exc)

    out = io.BytesIO()
    prs.save(out)
    return out.getvalue()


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


async def main() -> None:
    bot_token = require_env("BOT_TOKEN")
    gemini_api_key = require_env("GEMINI_API_KEY")
    runner = await start_http_server()
    bot = Bot(token=bot_token)
    dp = Dispatcher()
    gate = GeminiGate(genai.Client(api_key=gemini_api_key))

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
        async with settings_locks[uid]:
            awaiting_input[uid] = "slides"
        await message.answer(f"Число слайдов ({MIN_SLIDES}–{MAX_SLIDES}):")

    @dp.message(Command("lang"))
    async def cmd_lang(message: Message) -> None:
        uid = message.from_user.id if message.from_user else 0
        async with settings_locks[uid]:
            awaiting_input[uid] = "lang"
        await message.answer("Напиши язык:")

    @dp.message(Command("details"))
    async def cmd_details(message: Message) -> None:
        uid = message.from_user.id if message.from_user else 0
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
        elif kb and callback.message:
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
        elif kb and callback.message:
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
                await message.answer(f"Слайдов: {user_slide_counts.get(uid, DEFAULT_SLIDES)}", reply_markup=build_controls_keyboard(uid))
                return
            if mode == "lang":
                if raw_text.lower() in LANG_META:
                    user_languages[uid] = raw_text.lower()
                    user_custom_languages.pop(uid, None)
                else:
                    user_custom_languages[uid] = raw_text[:MAX_CUSTOM_LANG_LEN]
                await message.answer("Язык сохранён.", reply_markup=build_controls_keyboard(uid))
                return
            if mode == "details":
                user_details[uid] = raw_text[:MAX_DETAILS_LEN]
                await message.answer("Детали сохранены.", reply_markup=build_controls_keyboard(uid))
                return
            topic, slide_count, lang_meta, details = parse_topic_count_lang_details(raw_text, uid)

        async with build_state_lock:
            if uid in active_builds:
                await message.answer("Уже собираю презентацию. Дождись завершения.")
                return
            active_builds.add(uid)

        budget_s = calc_deck_budget(slide_count, details)
        deadline = Deadline(started_at=time.monotonic(), budget_s=budget_s)
        wait_msg = await message.answer(f"Собираю презентацию: {topic} ({slide_count} {lang_meta['slides_word']})...")
        stop_hb = asyncio.Event()

        async def _hb() -> None:
            while not stop_hb.is_set():
                try:
                    await bot.send_chat_action(message.chat.id, "upload_document")
                except Exception:
                    pass
                try:
                    await asyncio.wait_for(stop_hb.wait(), timeout=6.0)
                except asyncio.TimeoutError:
                    pass

        hb_task = asyncio.create_task(_hb())
        try:
            directives = parse_details_directives(details)
            title, subtitle, slides = await asyncio.wait_for(
                generate_deck(gate, topic, slide_count, lang_meta, details, directives),
                timeout=budget_s,
            )
            enriched = await attach_images_simple(slides, slide_count, topic, deadline)
            pptx_bytes = await asyncio.to_thread(build_pptx, title, subtitle, enriched, lang_meta, directives)
            img_cnt = sum(1 for s in enriched if s.get("_image_bytes"))
            caption = f"{title} ({len(enriched) + 1} {lang_meta['slides_word']})" + (f" · фото: {img_cnt}" if img_cnt else "")
            await message.answer_document(
                BufferedInputFile(pptx_bytes, filename=f"{transliterate_filename(title)}.pptx"),
                caption=caption,
            )
        except Exception as exc:
            logger.exception("Build failed: %s", exc)
            await message.answer("Не удалось собрать презентацию с первого раза. Попробуй ещё раз или упрости тему.")
        finally:
            stop_hb.set()
            try:
                await hb_task
            except Exception:
                pass
            try:
                await wait_msg.delete()
            except TelegramBadRequest:
                pass
            async with build_state_lock:
                active_builds.discard(uid)

    polling_task = asyncio.create_task(dp.start_polling(bot, allowed_updates=dp.resolve_used_update_types()))
    try:
        await bot.delete_webhook(drop_pending_updates=False)
        stop_task = asyncio.create_task(stop_event.wait())
        done, _ = await asyncio.wait({polling_task, stop_task}, return_when=asyncio.FIRST_COMPLETED)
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
