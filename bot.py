"""Telegram-бот, который делает презентации .pptx с помощью Gemini.

Переменные окружения:
  BOT_TOKEN        - токен от @BotFather (обязательно)
  GEMINI_API_KEY   - ключ из Google AI Studio (обязательно)
  PIXABAY_API_KEY  - ключ Pixabay для фото (желательно)
  PEXELS_API_KEY   - ключ Pexels (необязательно)
  GEMINI_MODEL     - основная модель (необязательно)
  GEMINI_THINKING  - глубина размышления: low, medium (по умолчанию), high
  AI_EDITOR        - 0 выключает ИИ-редактора (на один запрос к Gemini меньше на каждую презентацию)
  GROQ_API_KEY, MISTRAL_API_KEY, OPENROUTER_API_KEY - запасные ИИ (необязательно)
"""

from __future__ import annotations

import asyncio
import colorsys
import zlib
import importlib
import io
import json
import logging
import math
import os
import random
import re
import subprocess
import sys
import tempfile
import time
import unicodedata
from collections import OrderedDict
from dataclasses import asdict, dataclass, fields
from pathlib import Path

from aiogram import Bot, Dispatcher, F
from aiogram.exceptions import (TelegramBadRequest, TelegramNetworkError, TelegramRetryAfter,
                                TelegramUnauthorizedError)
from aiogram.filters import Command, CommandStart
from aiogram.types import (
    BotCommand,
    BufferedInputFile,
    CallbackQuery,
    ErrorEvent,
    InlineKeyboardButton,
    InlineKeyboardMarkup,
    Message,
)
from aiohttp import ClientSession, ClientTimeout, web
from google import genai
from google.genai import types
from lxml import etree
from PIL import Image, ImageDraw, ImageEnhance, ImageFilter, ImageFont, ImageOps, ImageStat
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, MSO_SHAPE_TYPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt
from pydantic import BaseModel

logging.basicConfig(level=logging.INFO, stream=sys.stdout,
                    format="%(asctime)s | %(levelname)s | %(message)s")
log = logging.getLogger("pptx-bot")

# ───────────────────────── Настройки ─────────────────────────

MODELS = list(dict.fromkeys(m for m in (
    (os.getenv("GEMINI_MODEL") or "").strip(),
    "gemini-helium",
    "gemini-4-hydrogen",
    "gemini-3.8-flash",
    "gemini-3.5-flash-lite",
    "gemini-3.1-flash-lite",
) if m))
PIXABAY_API_KEY = (os.getenv("PIXABAY_API_KEY") or "").strip()
PEXELS_API_KEY = (os.getenv("PEXELS_API_KEY") or "").strip()
SETTINGS_FILE = Path(os.getenv("SETTINGS_FILE") or "user_settings.json")

VERSION = "24"
MIN_SLIDES, MAX_SLIDES, DEFAULT_SLIDES = 2, 25, 6
MAX_TOPIC_LEN, MAX_DETAILS_LEN, MAX_LANG_LEN = 500, 700, 50
BUILD_TIMEOUT = 480  # секунд на всю сборку
TEXT_TIMEOUT = 330   # из них на текст и проверку
CALL_TIMEOUT = 80    # на один ответ Gemini
MAX_PARALLEL = 2     # одновременных сборок (на бесплатном хостинге мало памяти)
MAX_REMEMBERED = 30  # для скольких людей помним последнюю презентацию
MAX_PHOTO_BYTES = 12_000_000
EDITOR = (os.getenv("AI_EDITOR") or "1").strip() != "0"  # второй проход: ИИ проверяет текст
THINKING = (os.getenv("GEMINI_THINKING") or "medium").strip().lower()

LANGS = {
    "uk": {"button": "🇺🇦 Укр", "prompt": "Ukrainian", "quiz": "Контрольні запитання",
           "fact": "Цікавий факт", "thanks": "Дякуємо за увагу!", "answers": "Відповіді",
           "intro": "Вступ", "conclusion": "Висновок: що ми зрозуміли", "facts": "Цікаві факти"},
    "ru": {"button": "🇷🇺 Рус", "prompt": "Russian", "quiz": "Контрольные вопросы",
           "fact": "Интересный факт", "thanks": "Спасибо за внимание!", "answers": "Ответы",
           "intro": "Введение", "conclusion": "Вывод: что мы поняли", "facts": "Интересные факты"},
    "en": {"button": "🇬🇧 EN", "prompt": "English", "quiz": "Review Questions",
           "fact": "Fun fact", "thanks": "Thank you for your attention!", "answers": "Answers",
           "intro": "Introduction", "conclusion": "Conclusion: what we learned", "facts": "Fun facts"},
}

# фон, карточка, акцент, текст, приглушённый текст, плашка факта
THEMES = {
    "bright": ("FFD84D", "FFFDF5", "E6007E", "1A1147", "4B3A8C", "D9F3FF"),
    "light": ("E8F0FE", "FFFFFF", "2F6FED", "101828", "475467", "E3ECFD"),
    "dark": ("0B1020", "151C33", "22D3EE", "F1F5F9", "A7B4C8", "22304F"),
    "green": ("DDF1E4", "FBFFFC", "0E9F6E", "0F2A1F", "3F6152", "D7F0E1"),
    "warm": ("FFF0DC", "FFFCF7", "EA7317", "33210F", "705640", "FFE8CC"),
    "pink": ("FDE7F1", "FFFBFD", "D6468B", "3A1327", "73475C", "FBDDEB"),
    "business": ("FFFFFF", "FFFFFF", "1F3A5F", "111827", "4B5563", "F3F4F6"),
}
# слова, после которых фон чистый: без рисунков и лишних цветов
STRICT_WORDS = (r"сдержан|стриман|делов|ділов|минимал|мінімал|строг|офиц|офіц|"
                r"без (лишн|зайв|рисунк|малюнк|фон)|business|minimal|formal|professional")

# спокойный стиль для «сдержанно»: цвет и оформление выбирает ИИ
CALM = {"green": "2F7D5B", "teal": "1F7575", "blue": "2D6090", "navy": "1F3A5F", "brown": "8C6239",
        "burgundy": "8A3B4A", "purple": "5E4B8B", "terracotta": "A4523A", "ochre": "80651C"}
CALM_STYLES = ("side", "wave", "band")


def calm_accent(value: str) -> str | None:
    """Любой цвет от ИИ делаем приглушённым и достаточно тёмным, чтобы всё читалось."""
    found = re.fullmatch(r"\s*#?([0-9a-fA-F]{6})\s*", value or "")
    if not found:
        return None
    r, g, b = (int(found[1][i:i + 2], 16) / 255 for i in (0, 2, 4))
    h, l, s = colorsys.rgb_to_hls(r, g, b)
    l, s = min(max(l, 0.22), 0.42), min(s, 0.6)
    while True:
        rgb = colorsys.hls_to_rgb(h, l, s)
        lin = [c / 12.92 if c <= 0.04045 else ((c + 0.055) / 1.055) ** 2.4 for c in rgb]
        if 1.05 / (0.2126 * lin[0] + 0.7152 * lin[1] + 0.0722 * lin[2] + 0.05) >= 4.5:
            return "".join(f"{round(c * 255):02X}" for c in rgb)
        l -= 0.02


def calm_palette(accent: str) -> tuple[str, str, str, str]:
    """(фон, акцент, мягкий оттенок, плашка факта) из одного цвета."""
    def tint(share: float) -> str:
        return "".join(f"{round(255 - (255 - int(accent[i:i + 2], 16)) * share):02X}" for i in (0, 2, 4))
    return tint(0.04), accent, tint(0.22), tint(0.12)


# цвет, который человек назвал сам
CALM_WORDS = {
    "green": r"зел[её]н|green", "teal": r"бирюз|бірюз|teal",
    "blue": r"голуб|блакит|\bсин(ий|яя|ее|ие|ем|ей|юю|ьому|ій|я|є|і)\b|\bblue", "navy": r"navy",
    "brown": r"коричн|бежев|brown|beige", "burgundy": r"бордо|burgundy",
    "purple": r"фиолет|фіолет|сирен|purple",
}
# цвет из меню или темы → спокойный цвет
CALM_FROM_THEME = {"green": "green", "light": "blue", "warm": "brown", "pink": "burgundy"}

# настроение фото: надпись на кнопке и слово для поиска
MOODS = {
    "": ("обычные", ""),
    "fun": ("Весёлые", "funny"),
    "cute": ("Милые", "cute"),
    "sad": ("Грустные", "sad"),
    "retro": ("Ностальгия", "vintage"),
}
MOOD_WORDS = {"fun": r"весел|весёл|смешн|funny", "cute": r"милы|мило|cute",
              "sad": r"груст|печал|сумн|sad", "retro": r"н[ао]ст[ао]ль?г|ретро|старин|vintage"}
BRIGHT_WORDS = r"ярк|насыщен|красочн|разноцвет|яскрав|барвист|bright|colou?rful|vivid"
BRIGHT_DOODLES = ("E6007E", "7B2FF7", "0077FF", "00A651", "FF6A00")

# что нарисовать на фоне, если человек попросил сам
BACKGROUNDS = {
    r"собак|собач|щен|цуцен|\bп[её]с|dog|pupp": ["dog", "paw", "bone", "heart"],
    r"кошк|кошеч|кошен|котик|котят|\bкот(ы|ов|ики)?\b|\bcats?\b|kitten": ["cat", "paw", "yarn", "fish"],
    r"космос|планет|space": ["planet", "rocket", "star"],
    r"\bцвет[ыо]|квіт|flower": ["flower", "leaf", "sun"],
    r"природ|дерев|\bлес|\bліс|nature|tree": ["tree", "leaf", "mountain", "sun"],
    r"море|океан|sea|ocean": ["wave", "fish", "drop", "sun"],
    r"спорт|футбол|sport": ["ball", "star", "crown"],
    r"музык|музик|music": ["music", "star", "heart"],
    r"школ|учеб|навчан|school": ["book", "pencil", "bulb"],
    r"зим|новый год|новий рік|winter": ["snowflake", "tree", "star"],
    r"сердеч|сердц|heart": ["heart"],
}


def find_mood(text: str) -> str:
    """Код настроения по русскому, украинскому или английскому слову."""
    return next((code for code, pattern in MOOD_WORDS.items() if re.search(pattern, text.lower())), "")


# ───────────────────────── Настройки пользователей ─────────────────────────


@dataclass
class Settings:
    slides: int = DEFAULT_SLIDES
    lang: str = "ru"          # код из LANGS или название другого языка
    details: str = ""
    background: str = ""      # "" = по теме, иначе слова пользователя
    mood: str = ""            # код из MOODS или свои слова
    theme: str = ""           # "" = по теме, иначе ключ из THEMES


class Store:
    def __init__(self, path: Path) -> None:
        self.path = path
        self.data: dict[int, Settings] = {}
        try:
            raw = json.loads(path.read_text(encoding="utf-8"))
            known = {f.name for f in fields(Settings)}
            for k, v in raw.items():  # одна битая запись не стирает настройки остальных
                try:
                    self.data[int(k)] = Settings(**{n: x for n, x in v.items() if n in known})
                except (ValueError, TypeError, AttributeError):
                    log.warning("Пропускаю повреждённую запись настроек")
        except FileNotFoundError:
            pass
        except Exception:
            log.warning("Файл настроек повреждён, начинаю с пустого")

    def get(self, uid: int) -> Settings:
        return self.data.setdefault(uid, Settings())

    def save(self) -> None:
        try:
            tmp = self.path.with_suffix(".tmp")
            tmp.write_text(json.dumps({k: asdict(v) for k, v in self.data.items()},
                                      ensure_ascii=False), encoding="utf-8")
            tmp.replace(self.path)
        except OSError as exc:
            log.warning("Не удалось сохранить настройки: %s", exc)


def lang_info(code: str) -> dict:
    if code in LANGS:
        return LANGS[code]
    # Другой язык: подписи переведёт Gemini
    return {"button": f"🌐 {code}", "prompt": code, "quiz": "", "fact": "", "thanks": "", "answers": "",
            "intro": "", "conclusion": "", "facts": ""}


# названия для меню
COLOR_NAMES = {"bright": "🌈 Яркие", "light": "🔵 Светлые", "dark": "🌙 Тёмные",
               "green": "🌿 Зелёные", "warm": "🧡 Тёплые", "pink": "🌸 Розовые",
               "business": "💼 Деловые"}
BACKGROUND_CHOICES = ("Собачки", "Котики", "Космос", "Цветы", "Природа", "Море", "Спорт", "Музыка")


def btn(text: str, data: str, on: bool = False) -> InlineKeyboardButton:
    return InlineKeyboardButton(text=f"✓ {text}" if on else text, callback_data=data)


def grid(buttons: list, per_row: int = 2) -> list:
    return [buttons[i:i + per_row] for i in range(0, len(buttons), per_row)]


def keyboard(s: Settings) -> InlineKeyboardMarkup:
    """Главное меню: на каждой кнопке видно, что сейчас выбрано."""
    presets = (4, 6, 8, 10)
    custom = s.lang not in LANGS
    color = COLOR_NAMES.get(s.theme, "по теме")
    background = s.background[:18] or "по теме"
    mood = MOODS[s.mood][0].lower() if s.mood in MOODS else s.mood[:18]
    return InlineKeyboardMarkup(inline_keyboard=[
        [btn(str(n), f"slides:{n}", s.slides == n) for n in presets]
        + [btn("Другое" if s.slides in presets else str(s.slides), "slides:custom", s.slides not in presets)],
        [btn(v["button"], f"lang:{k}", s.lang == k) for k, v in LANGS.items()]
        + [btn(f"🌐 {s.lang[:10]}" if custom else "🌐 Другое", "lang:custom", custom)],
        [btn(f"Цвета: {color}", "menu:color")],
        [btn(f"Рисунки на фоне: {background}", "menu:bg")],
        [btn(f"Фото: {mood}", "menu:mood")],
        [btn("📝 Пожелания", "details:set", bool(s.details)), btn("🗑 Очистить", "details:clear")],
    ])


def submenu(kind: str, s: Settings) -> tuple[str, InlineKeyboardMarkup]:
    if kind == "color":
        title = "Выбери цвета презентации:"
        items = [btn("По теме", "color:auto", not s.theme)]
        items += [btn(name, f"color:{key}", s.theme == key) for key, name in COLOR_NAMES.items()]
    elif kind == "bg":
        title = "Что нарисовать на фоне слайдов?"
        items = [btn("По теме", "bg:auto", not s.background)]
        items += [btn(name, f"bg:{name}", s.background == name) for name in BACKGROUND_CHOICES]
        items.append(btn("✏️ Своё", "bg:custom", bool(s.background) and s.background not in BACKGROUND_CHOICES))
    else:
        title = "Какие фотографии подбирать?"
        items = [btn(name.capitalize(), f"mood:{code or 'auto'}", s.mood == code)
                 for code, (name, _) in MOODS.items()]
        items.append(btn("✏️ Своё", "mood:custom", s.mood not in MOODS))
    return title, InlineKeyboardMarkup(inline_keyboard=grid(items) + [[btn("← Назад", "menu:main")]])


# ───────────────────────── Gemini ─────────────────────────


class SlideModel(BaseModel):
    heading: str
    lead: str
    bullets: list[str]
    fact: str
    image_query: str
    layout: str
    icon: str


class QuizItem(BaseModel):
    question: str
    answer: str


class DeckModel(BaseModel):
    title: str
    subtitle: str
    motif: str
    theme: str
    calm_color: str
    calm_style: str
    icons: list[str]
    background_match: bool
    background_query: str
    photo_mood: str
    quiz_heading: str
    fact_label: str
    answers_label: str
    thanks: str
    intro_label: str
    conclusion_label: str
    facts_label: str
    slides: list[SlideModel]
    quiz: list[QuizItem]


class UserError(Exception):
    """Ошибка, текст которой можно показать пользователю."""


def parse_json(raw: str) -> dict:
    raw = re.sub(r"^```(?:json)?\s*|\s*```$", "", raw.strip())
    start, end = raw.find("{"), raw.rfind("}")
    if start < 0 or end < start:
        raise ValueError("в ответе нет JSON")
    return json.loads(raw[start:end + 1])


# Запасные ИИ других компаний: работают, только если задан их ключ
BACKUPS = (
    ("GROQ_API_KEY", "https://api.groq.com/openai/v1/chat/completions",
     ("openai/gpt-oss-120b", "qwen/qwen3.8-27b", "openai/gpt-oss-20b")),
    ("MISTRAL_API_KEY", "https://api.mistral.ai/v1/chat/completions",
     ("mistral-small-latest",)),
    ("OPENROUTER_API_KEY", "https://openrouter.ai/api/v1/chat/completions",
     ("openrouter/free",)),
)


async def ask_backup(prompt: str, deadline: float) -> dict | None:
    """Пробует запасные ИИ по очереди. None, если никто не ответил."""
    system = ("Answer with one JSON object only, matching this JSON schema: "
              + json.dumps(DeckModel.model_json_schema()))
    async with ClientSession() as session:
        for env, url, models in BACKUPS:
            key = (os.getenv(env) or "").strip()
            if not key:
                continue
            for model in models:
                left = deadline - time.monotonic()
                if left < 5:
                    return None
                body = {"model": model, "response_format": {"type": "json_object"},
                        "messages": [{"role": "system", "content": system},
                                     {"role": "user", "content": prompt}]}
                if "groq.com" in url:
                    body["max_tokens"] = 6000  # у Groq маленький лимит токенов в минуту
                    if "gpt-oss" in model:
                        body["reasoning_effort"] = "low"
                try:
                    async with session.post(url, json=body, timeout=ClientTimeout(total=min(90, left)),
                                            headers={"Authorization": f"Bearer {key}"}) as r:
                        if r.status != 200:
                            log.warning("%s ответил %s: %s", model, r.status, (await r.text())[:300])
                            continue
                        data = await r.json(content_type=None)
                    result = parse_json(data["choices"][0]["message"]["content"] or "")
                    if normalize_slides(result):
                        log.info("Ответила запасная модель %s", model)
                        return result
                except Exception as exc:
                    log.warning("Запасная модель %s: %s", model, type(exc).__name__)
    return None


class Gemini:
    def __init__(self, api_key: str) -> None:
        self.client = genai.Client(api_key=api_key, # v1beta явно: в google-genai 3.x по умолчанию стоит v1
                                   http_options=types.HttpOptions(timeout=120_000, api_version="v1beta"))
        self.sem = asyncio.Semaphore(2)
        self.cooldown: dict[str, float] = {}  # модель → когда её можно пробовать снова

    async def discover(self) -> None:
        """Добавляет доступные модели в КОНЕЦ списка: запас, если старые отключат."""
        skip = ("image", "tts", "audio", "live", "embedding", "preview", "omni", "robotics", "computer",
                "transcribe", "translate", "decision")
        try:
            found = []
            async for m in await self.client.aio.models.list():
                name = (m.name or "").removeprefix("models/")
                if (name.startswith("gemini-") and "generateContent" in (m.supported_actions or [])
                        and not any(w in name for w in skip) and name not in MODELS):
                    found.append(name)
            # сначала лёгкие flash: у них обычно есть бесплатный лимит
            found.sort(key=lambda n: "flash" not in n)
            MODELS.extend(found[:6])
            log.info("Модели по порядку: %s", ", ".join(MODELS))
        except Exception as exc:
            log.warning("Не удалось получить список моделей: %s", type(exc).__name__)

    async def pick_photos(self, topic: str, queries: list[str], options: list[list[bytes]],
                          color: str = "") -> list[int]:
        """Номер лучшего фото для каждого слайда, -1 если не подходит ни одно. Не вышло: останется первое."""
        parts = [f"Presentation topic: {topic!r}. For each slide choose the candidate photo that shows the subject "
                 "best (sharp, clear main object, no unrelated computers, gadgets, logos, ads, watermarks or big text; "
                 f"calm and uncluttered{f', in tones that suit a {color} design' if color else ''}). "
                 "If every candidate is clearly unrelated to the slide, answer -1 for that slide. "
                 'Return JSON {"choices": [candidate number for each slide, in order]}.']
        options_ = {"response_mime_type": "application/json"}
        try:  # новые модели по умолчанию думают долго и могут не уложиться в 25 секунд
            options_["thinking_config"] = types.ThinkingConfig(thinking_level="low")
        except Exception:
            pass
        config = types.GenerateContentConfig(**options_)
        try:
            for n, (query, photos) in enumerate(zip(queries, options), 1):
                parts.append(f"Slide {n}: {query}")
                for k, photo in enumerate(photos):
                    small = io.BytesIO()
                    with Image.open(io.BytesIO(photo)) as img:
                        img.resize((230, 200)).save(small, "JPEG", quality=70)
                    parts += [f"candidate {k}:",
                              types.Part.from_bytes(data=small.getvalue(), mime_type="image/jpeg")]
            ready = [m for m in MODELS if self.cooldown.get(m, 0) <= time.monotonic()]
            for model in (ready or MODELS)[:2]:
                try:
                    async with self.sem:
                        resp = await asyncio.wait_for(self.client.aio.models.generate_content(
                            model=model, contents=parts, config=config), 25)
                    picks = parse_json(resp.text or "").get("choices") or []
                    return [p if isinstance(p, int) else 0 for p in picks]
                except Exception as exc:
                    log.warning("Выбор фото (%s): %s", model, type(exc).__name__)
        except Exception as exc:  # выбор фото не должен ронять всю презентацию
            log.warning("Выбор фото: %s", type(exc).__name__)
        return []

    async def ask(self, prompt: str, deadline: float) -> dict:
        try:
            return await self.ask_gemini(prompt, deadline)
        except UserError:
            result = await ask_backup(prompt, deadline)
            if result is None:
                raise
            return result

    @staticmethod
    def config(thinking: bool) -> types.GenerateContentConfig:
        options = {"response_mime_type": "application/json", "response_schema": DeckModel,
                   "max_output_tokens": 65536}
        if thinking and THINKING:
            try:  # в старых версиях google-genai этого параметра нет
                options["thinking_config"] = types.ThinkingConfig(thinking_level=THINKING)
            except Exception:
                pass
        return types.GenerateContentConfig(**options)

    async def ask_gemini(self, prompt: str, deadline: float) -> dict:
        errors: list[str] = []
        ready = [m for m in MODELS if self.cooldown.get(m, 0) <= time.monotonic()]
        for model in ready or list(MODELS):  # если отдыхают все, всё равно пробуем
            thinking = True
            for attempt in range(2):
                left = deadline - time.monotonic()
                if left < 5:
                    raise UserError("Gemini отвечает слишком долго. Попробуй ещё раз или меньше слайдов.")
                try:
                    async with self.sem:
                        resp = await asyncio.wait_for(self.client.aio.models.generate_content(
                            model=model, contents=prompt, config=self.config(thinking)),
                            min(CALL_TIMEOUT, left))
                    data = parse_json(resp.text or "")
                    if not normalize_slides(data):
                        raise ValueError("в ответе нет слайдов")
                    return data
                except Exception as exc:
                    text = f"{type(exc).__name__}: {exc}"
                    code = getattr(exc, "code", None)
                    log.warning("Gemini %s, попытка %d: %s", model, attempt + 1, text[:300])
                    errors.append(f"{code} {text}")
                    if "API_KEY_INVALID" in text or "API key not valid" in text:
                        raise UserError("Ключ Gemini не работает. Проверь GEMINI_API_KEY.") from exc
                    if code == 400 and "thinking" in text.lower():
                        thinking = False
                        continue
                    pause = {403: 3600, 404: 3600, 429: 90}.get(code)
                    if isinstance(exc, asyncio.TimeoutError):
                        # зависшую модель долго не трогаем, если ей дали полное время
                        pause = 600 if left >= CALL_TIMEOUT else 60
                    if pause:  # не долбим модель, которая сейчас не ответит
                        self.cooldown[model] = time.monotonic() + pause
                        break
                    if attempt:
                        if code in (500, 503):
                            self.cooldown[model] = time.monotonic() + 45
                    else:
                        await asyncio.sleep(2)
        joined = " ".join(errors)
        if "429" in joined:
            raise UserError("Закончился лимит запросов Gemini. Подожди несколько минут или до завтра.")
        if "503" in joined or "UNAVAILABLE" in joined:
            raise UserError("Серверы Gemini перегружены. Попробуй через пару минут.")
        raise UserError("Gemini не смог ответить. Подробности в логах сервера.")


# ───────────────────────── Обработка текста ─────────────────────────
# Три ступени: 1) чистка мусора от ИИ, 2) типографика, 3) проверка правил (lint).
# Всё, что находит проверка, уходит ИИ-редактору на исправление.

CONTROL_CHARS = re.compile(r"[\x00-\x08\x0b-\x1f\x7f\ud800-\udfff\ufffe\uffff]")
EMOJI = re.compile("[\U0001F000-\U0001FAFF\u2600-\u27BF\uFE0F\u200D]")
# латинские буквы, неотличимые на вид от кириллических
LOOKALIKES = str.maketrans("aceopxyABCEHKMOPTX", "асеорхуАВСЕНКМОРТХ")
LAYOUTS = ("photo", "steps", "cards", "text")


def scrub(value) -> str:
    """Убирает управляющие символы, эмодзи, markdown и лишние пробелы."""
    text = unicodedata.normalize("NFC", str(value or ""))
    text = EMOJI.sub("", CONTROL_CHARS.sub("", text))
    text = re.sub(r"\[([^\]]+)\]\(https?://[^)]*\)", r"\1", text)
    text = text.replace("**", "").replace("`", "")
    text = re.sub(r"^\s*#{1,6}\s+", "", text)
    return re.sub(r"\s+", " ", text).strip()


def clean(value, limit: int) -> str:
    """Чистит и при нужде сокращает: сначала по концу предложения, а не посреди мысли."""
    text = scrub(value)
    if len(text) <= limit:
        return text
    ends = [m.end() for m in re.finditer(r"[.!?。！？](?=\s)", text) if m.end() <= limit]
    if ends and ends[-1] >= limit * 0.4:
        return text[:ends[-1]]
    return text[:limit].rsplit(" ", 1)[0].rstrip(",;:—–- ") + "…"


def fix_lookalikes(text: str) -> str:
    """«сущеcтвует» с латинской c → всё кириллицей."""
    def fix(match):
        word = match[0]
        latin = re.findall(r"[A-Za-z]", word)
        if latin and len(word) - len(latin) > len(latin) and all(ch.translate(LOOKALIKES) != ch for ch in latin):
            return word.translate(LOOKALIKES)
        return word
    return re.sub(r"[A-Za-zА-Яа-яЁёІіЇїЄєҐґ]+", fix, text)


def typography(text: str, lang: str) -> str:
    """Пробелы у знаков, тире, кавычки-ёлочки."""
    if lang not in LANGS:  # в других языках свои правила, не трогаем
        return text
    text = re.sub(r"\s+([,;:!?…])|\s+(\.)(?=\s|$)", lambda m: m[1] or m[2], text)
    text = re.sub(r"\.{3,}", "…", text)
    text = re.sub(r"([,;:])\1+", r"\1", text)
    text = re.sub(r"(?<!\d) (?:-|--) (?!\d)", " — " if lang != "en" else " – ", text)
    if lang != "en":
        text = fix_lookalikes(text)
        text = re.sub(r'"([^"]+)"|“([^”]+)”|„([^“”]+)[“”]', lambda m: f"«{m[1] or m[2] or m[3]}»", text)
    return text


def capitalize(text: str) -> str:
    first = text.split(" ", 1)[0]
    if first and first[0].islower() and first[1:] == first[1:].lower():  # iPhone и pH не трогаем
        return text[0].upper() + text[1:]
    return text


def as_sentence(text: str, lang: str) -> str:
    text = capitalize(typography(text, lang).rstrip(" ,;:—–-"))
    if len(text.split()) > 3 and not re.search(r"[.!?…。！？؟][»\"”’)]*$", text):
        text += "."
    return text


def as_heading(text: str, lang: str) -> str:
    return capitalize(typography(text, lang).rstrip(" .,;:—–-"))


def normalize_slides(data: dict) -> list[dict]:
    result = []
    raw = data.get("slides") if isinstance(data, dict) else None
    for s in raw if isinstance(raw, list) else []:
        if not isinstance(s, dict):
            continue
        items = s.get("bullets") or []
        if isinstance(items, str):  # некоторые модели присылают пункты одной строкой
            items = re.split(r"\n+|\s*•\s*", items)
        if not isinstance(items, list):
            continue
        bullets = [clean(re.sub(r"^\s*(?:[•\-*]\s+|\d+[.)]\s+)", "", str(b)), 260) for b in items]
        bullets = [b for b in bullets if b][:5]
        if not bullets:
            continue  # пустой слайд лучше запросить заново, чем показать заглушку
        layout = str(s.get("layout") or "").lower()
        icon = str(s.get("icon") or "").lower()
        result.append({
            "heading": clean(s.get("heading"), 90),
            "lead": clean(s.get("lead"), 220),
            "bullets": bullets,
            "fact": clean(s.get("fact"), 230),
            "image_query": clean(s.get("image_query"), 60),
            "layout": layout if layout in LAYOUTS else "photo",
            "icon": icon if icon in ICONS else "",
        })
    return result


def normalize_quiz(data: dict) -> list[dict]:
    raw = data.get("quiz")
    result = []
    for item in raw if isinstance(raw, list) else []:
        if isinstance(item, dict) and clean(item.get("question"), 180):
            result.append({"question": clean(item["question"], 180), "answer": clean(item.get("answer"), 180)})
    return result[:4]


def fit_count(slides: list[dict], count: int) -> list[dict]:
    """Лишние слайды убираем из середины, чтобы не потерять вывод."""
    if len(slides) <= count:
        return slides
    return slides[:count - 1] + slides[-1:] if count >= 2 else slides[:count]


# ── проверка правил ──

# пунктов минимум, пунктов максимум, слов в пункте максимум
TEXT_RULES = {"kids": (2, 3, 12), "school": (3, 4, 18), "work": (3, 4, 19), "": (3, 4, 23)}
FILLERS = (r"игра\w+ (очень )?(важн|огромн|ключев)\w+ роль|в современном мире|в наше время|с давних врем[её]н|"
           r"как известно|ни для кого не секрет|трудно переоценить|у сучасному світі|в наш час|з давніх часів|"
           r"відіграє (дуже )?(важливу|велику|ключову) роль|важко переоцінити|як відомо|"
           r"plays? an? (very )?(important|key|crucial|vital) role|in today'?s world|since ancient times|"
           r"it is (well )?known that|needless to say")
DANGLING = (r"(?:…|[,:;—–-]|(?<!\w)(и|а|но|или|что|чтобы|в|на|с|к|по|для|из|та|і|або|що|щоб|з|до|"
            r"and|or|the|of|to|with|a|an))\s*\.?$")


def word_count(text: str) -> int:
    asian = sum(unicodedata.east_asian_width(ch) in "WF" for ch in text)
    rest = "".join(" " if unicodedata.east_asian_width(ch) in "WF" else ch for ch in text)
    return len(re.findall(r"\w+(?:[-’'.,]\w+)*", rest)) + asian // 2


def too_similar(a: str, b: str) -> bool:
    """Одна и та же мысль разными словами: сравниваем начала значимых слов."""
    x, y = ({w[:5] for w in re.findall(r"\w{4,}", t.lower())} for t in (a, b))
    return min(len(x), len(y)) >= 3 and len(x & y) / len(x | y) >= 0.6


def wrong_language(text: str, lang: str) -> str:
    if lang == "ru" and re.search(r"[іїєґ]", text, re.I):
        return "contains Ukrainian letters"
    if lang == "uk" and re.search(r"[ыэъё]", text, re.I):
        return "contains Russian letters"
    letters = re.findall(r"[^\W\d_]", text)
    if lang in ("ru", "uk") and len(letters) > 20 and sum(c.isascii() for c in letters) > len(letters) * 0.6:
        return "is not translated"
    if lang == "en" and len(re.findall(r"[а-яёіїєґ]", text, re.I)) > 2:
        return "is not in English"
    return ""


def lint(data: dict, lang: str, audience: str, count: int, facts: bool, quiz_on: bool) -> list[str]:
    """Список проблем в тексте. Пустой список = все правила соблюдены."""
    low_n, high_n, max_words = TEXT_RULES[audience]
    slides = data.get("slides") or []
    problems = []
    if len(slides) != count:
        problems.append(f"there are {len(slides)} slides, there must be exactly {count}")
    title = str(data.get("title") or "")
    if not title or len(title) > 80:
        problems.append("title: must be present and at most 80 characters")
    said: list[tuple[str, str]] = []  # уже сказанное: (где, текст)
    headings: set[str] = set()
    for n, s in enumerate(slides, 1):
        where = f"slide {n}"
        heading = s["heading"].lower()
        if 1 < n < len(slides):
            if not heading or word_count(heading) > 8:
                problems.append(f"{where}: heading must be present, at most 7 words")
            if heading in headings:
                problems.append(f"{where}: heading repeats an earlier slide")
            headings.add(heading)
        if not s["lead"]:
            problems.append(f"{where}: lead sentence is missing")
        elif word_count(s["lead"]) > 28:
            problems.append(f"{where}: lead is longer than 25 words")
        if not low_n <= len(s["bullets"]) <= high_n:
            problems.append(f"{where}: needs {low_n}-{high_n} bullets, has {len(s['bullets'])}")
        texts = [("lead", s["lead"])] + [(f"bullet {i}", b) for i, b in enumerate(s["bullets"], 1)]
        if facts:
            if not s["fact"]:
                problems.append(f"{where}: fact is missing")
            texts.append(("fact", s["fact"]))
        for name, text in texts:
            if not text:
                continue
            place = f"{where}, {name}"
            limit = 12 if s["layout"] == "cards" and name.startswith("bullet") else max_words
            if name.startswith("bullet") and word_count(text) > limit:
                problems.append(f"{place}: {word_count(text)} words, maximum is {limit}")
            if re.search(DANGLING, text.lower()):
                problems.append(f"{place}: sentence is unfinished")
            if re.search(FILLERS, text.lower()):
                problems.append(f"{place}: empty cliché, replace it with concrete information")
            if wrong_language(text, lang):
                problems.append(f"{place}: {wrong_language(text, lang)}")
            # вывод по смыслу повторяет основную часть, поэтому для него повторы ищем только внутри слайда
            pool = [x for x in said if n < len(slides) or x[0].startswith(where + ",")]
            twin = next((w for w, other in pool if too_similar(text, other)), "")
            if twin:
                problems.append(f"{place}: repeats the idea of {twin}")
            said.append((place, text))
    if quiz_on:
        quiz = data.get("quiz") or []
        if len(quiz) != 4:
            problems.append("quiz: there must be exactly 4 questions")
        for i, q in enumerate(quiz, 1):
            if not q["answer"]:
                problems.append(f"quiz question {i}: answer is missing")
    return problems


def serious(problems: list[str]) -> int:
    """Сколько замечаний по-настоящему портят текст."""
    return sum(bool(re.search(r"missing|unfinished|not translated|letters|not in English|needs \d|exactly", p))
               for p in problems)


def polish(data: dict, lang: str) -> dict:
    """Финальная чистовая обработка всех строк презентации."""
    data["title"] = as_heading(clean(data.get("title"), 100), lang)
    data["subtitle"] = as_heading(clean(data.get("subtitle"), 160), lang)
    for s in data["slides"]:
        s["heading"] = as_heading(s["heading"], lang)
        for key in ("lead", "fact"):
            s[key] = as_sentence(s[key], lang) if s[key] else ""
        s["bullets"] = [as_sentence(b, lang) for b in s["bullets"]]
    for q in data.get("quiz") or []:
        q["question"] = capitalize(typography(q["question"], lang))
        q["answer"] = capitalize(typography(q["answer"], lang))
    return data


QUIZ_WORD = (r"(?:вопрос(?:ы|а|ов|ам|ами|ах)?|запитан(?:ня|ь|нями|ням|нях)|питан(?:ня|ь|нями|ням|нях)|"
             r"тест(?:ы|и|а|ом|ов|ів|ами)?|викторин\w*|вікторин\w*|quiz(?:zes)?|questions?)(?!\w)")
NO_QUIZ = (r"(?:\bбез|\bне надо|\bне нужн\w*|\bне треба|\bне потрібн\w*|\bне пиши|\bне делай|\bне роби|"
           r"\bне добавляй|\bне додавай|\bне хочу|\bникаких|\bжодних|\bубери|\bприбери|\bудали|\bвидали|"
           r"\bno|\bwithout|\bdon'?t add|\bremove)\s+(?:(?!(?:и|і|та|а|но|але|and)\s)\w+\s+){0,2}" + QUIZ_WORD
           + "|" + QUIZ_WORD + r"\s+(?:\w+\s+)?(?:не (?:надо|нужн\w*|треба|потрібн\w*|добавляй|делай)|"
           r"убери|прибери|удали|видали)")
_AT_END = r"(?:в конц\w*|в кінц\w*|наприкінц\w*|at the end)"
_ANSWERS = r"(?:и|с|і|та|з|and|with)\s+(?:ответ|відповід|answer)"
ASK_QUIZ = "|".join((
    r"контрольн\w*\s+(?:вопрос|запитан|питан)",
    r"(?<!\w)(?:с|со|з|із|зі|with)\s+(?:(?!(?:и|та)\s)\w+\s+)?" + QUIZ_WORD
    + r"(?=\s*(?:$|[|,;.!)]|" + _AT_END + "|" + _ANSWERS + r"|(?:для|на|по|for)\s))",
    r"(?<!\w)(?:добавь\w*|додай\w*|add|сделай\w*|зроби\w*|дай|напиши|включи\w*|встав\w*|нужен|нужн\w*|потрібн\w*|"
    r"треба|хочу|можно|можна|поменяй\w*|поміняй\w*|измени\w*|переделай\w*|перепиши\w*|замени\w*|заміни\w*|include|change)\s+"
    r"(?:(?:мне|мені|ещ[её]|ще|пару|несколько|кілька|другие|інші|\d+|a|an|some)\s+){0,2}" + QUIZ_WORD,
    QUIZ_WORD + r"\s+(?:(?!(?:и|і|та)\s)\w+\s+){0,2}" + _AT_END,
    _AT_END + r"[\s,:—-]+(?:\w+\s+)?" + QUIZ_WORD,
    QUIZ_WORD + r"\s+(?:" + _ANSWERS + r"|(?:для|на)\s+(?:проверк|перевірк|закрепл|закріпл|самопроверк|логик|логік))",
    r"\d+\s+" + QUIZ_WORD,
    r"(?:review|control|проверочн\w*|перевірочн\w*|логическ\w*|логічн\w*)\s+" + QUIZ_WORD,
    r"(?:^|[|,;.!]\s*)(?:(?:интересн|цікав)\w*\s+)?" + QUIZ_WORD + r"\s*(?=$|[|,;.!])",
))


def wants_quiz(details: str) -> bool:
    """Вопросы в конце только по прямой просьбе: одно слово «вопрос» или «тест» её не означает."""
    low = details.lower()
    return not re.search(NO_QUIZ, low) and bool(re.search(ASK_QUIZ, low))


def wants_thanks(details: str) -> bool:
    """«Спасибо за внимание» только по просьбе."""
    low = details.lower()
    if re.search(r"(без|не надо|не нужно|не треба|no)\s+(спасибо|благодарност|подяк|дякую|thank)", low):
        return False
    return bool(re.search(r"спасибо|дякую|дякуємо|за увагу|за внимание|thank|danke", low))


def wants_answers(details: str) -> bool:
    """Отдельный слайд с ответами только по просьбе."""
    low = details.lower()
    if re.search(r"(без|не надо|не нужн\w*|не треба|no)\s+(ответ|відповід|answer)", low):
        return False
    return bool(re.search(r"(?<!\w)(?:ответ(?:ы|а|ов|ам|ами)?|відповід(?:ь|і|ей|ями)|answers?)(?!\w)", low))


# для кого презентация: проверяем по порядку
AUDIENCES = (
    ("kids", r"для\s+(маленьк|малюк|малыш|малят|діточ|діток|деток|дітей|детей|дошкіл|дошколь|"
             r"перш\w+\s+клас|перв\w+\s+класс|[1-4][\s-]*(го\s+|х\s+)?клас)|садоч|детск\w+\s+сад|for (little )?kids"),
    ("work", r"для\s+(роботи|работы|офіс|офис)|на\s+(роботу|работу|роботі|работе)\b|нарад|совещани|for work"),
    ("school", r"школ|шкіл|\bурок|\bклас(с)?(і|у|е|а|и|ы|ом|ів|ов)?\b|універ|универ|інститут|институт|коледж|колледж|school"),
)
AUDIENCE_PROMPTS = {
    "kids": "Little children. Very simple words, warm and playful tone, 2-3 bullets per slide, "
            "each at most 10 words. No hard terms.",
    "school": "A school student presenting to a class. Calm and neat, clear language a pupil would really say, "
              "3 bullets per slide, each at most 15 words.",
    "work": "Adults at work. Restrained, businesslike and concrete, no childish phrases, "
            "3 bullets per slide, each at most 16 words.",
    "": "General audience, clear language.",
}


def find_audience(text: str) -> str:
    low = text.lower()
    return next((kind for kind, pattern in AUDIENCES if re.search(pattern, low)), "")


def wants_background(details: str) -> bool:
    low = details.lower()
    if re.search(r"без\s+(\w+\s+)?(фон|малюнк|рисунк)", low):
        return False
    return bool(re.search(r"\b(був|була|был|была|с|з|із|зі|добав\w*|дода\w*|нужен|потрібен|сделай|зроби|хочу)"
                          r"\s+(\w+\s+)?(фон|малюнк|рисунк)", low))


# ── зміни в готовій презентації ──
# однозначные просьбы изменить (целым словом, чтобы тема «Добавки в еде» не считалась правкой)
CHANGE_CLEAR = (r"(поменяй(те)?|поміняй(те)?|измени(те)?|переделай(те)?|перероби(ти)?|переробіть|перепиши(те)?|"
                r"исправь(те)?|виправ(те|ити)?|виправи|добавь(те)?|добавить|додай(те)?|допиши(те)?|убери(те)?|"
                r"прибери|приберіть|удали(те)?|видали(ти)?|видаліть|замени(те)?|заміни(ти)?|замініть|"
                r"сократи(те)?|скороти(ти)?|скоротіть)(?!\w)")
# слова, которые бывают и темой («Зміни клімату»): нужна ещё деталь презентации
CHANGE_MAYBE = r"(зміни(ти)?|змініть|change|fix|add|remove|replace|сделай(те)?|зроби(ть)?)(?!\w)"
DECK_WORDS = (r"(слайд|slide|фото|картин|зображ|изображ|фон|цвет|колір|кольор|текст|заголов|назв|титул|вывод|"
              r"висновок|вступ|введени|вопрос|запитан|питан|тест|викторин|вікторин|quiz|question|факт|fact|"
              r"спасибо|дякую|рисун|малюн|шрифт|стиль|дизайн|photo|image|colou?r|background|title|text)")
ADJUSTMENTS = (r"(по)?(короч|коротш|прощ|простіш|ярч|яскравіш|светле|світліш|темне|темніш|интересне|цікавіш|"
               r"подробне|детальніш|серь[её]зне|серйозніш|красивее|гарніш|shorter|simpler|brighter|darker|more about)")


def is_change(text: str) -> bool:
    low = re.sub(r"^(а |и |ну |та )?((пожалуйста|будь ласка|please)[, ]+)?", "", text.lower().strip())
    if re.match(CHANGE_CLEAR, low) or re.fullmatch(rf"(?:{NO_QUIZ})[.!]*", low):
        return True
    match = re.match(CHANGE_MAYBE, low)
    if not match:
        return False
    rest = low[match.end():]
    if re.match(r"\s+(мне\s+|мені\s+)?(\w+\s+)?(презентац|доклад|доповід)", rest):
        return bool(re.search(ADJUSTMENTS, rest)) and not re.search(r"\b(про|на тему)\b", rest)
    if re.search(r"\d+\s*слайд\w*\s+(про|о|об)\b", rest):  # «сделай 10 слайдов про котов» = новая тема
        return False
    return bool(re.match(rf"\s+(\w+\s+){{0,2}}{DECK_WORDS}", rest)
                or re.match(rf"\s+(\w+\s+){{0,2}}{ADJUSTMENTS}", rest))


TOPICS_OF_WISH = (r"факт", r"вопрос|запитан|питан|тест|вікторин|викторин", r"спасибо|дякую|подяк",
                  r"ответ|відповід", r"голуб|блакит|син(ий|яя|юю|ій)|бордо|фиолет|фіолет|бирюз|бірюз|коричн|бежев|тёмн|темн|зел[её]н|розов|рожев|оранж|тепл|светл|світл|ярк|яскрав",
                  r"фон|малюнк|рисунк", r"школ|клас|робот|работ|деток|діток|дітей|детей")

NUMBER_WORDS = {"один": 1, "одну": 1, "одне": 1, "два": 2, "две": 2, "дві": 2, "три": 3, "четыре": 4, "чотири": 4}
AMOUNT = r"(\d{1,2}|" + "|".join(NUMBER_WORDS) + ")"


def slide_count_after(change: str, count: int) -> int | None:
    """Сколько слайдов просят после правки. None: про количество не говорили."""
    low = change.lower()
    # «3 слайд», «3-й слайд», «на слайд 2» — это номер слайда; «3 слайда», «5 слайдов» — количество
    for pattern, sign in ((r"(?:добав\w*|додай\w*|add)", 1), (r"(?:убери\w*|прибери\w*|удали\w*|видали\w*|remove)", -1)):
        found = re.search(rf"{pattern}\s+(?:(?:ещ[её]|ще|another)\s+)?(?:{AMOUNT}(-?[а-яіїє]{{1,3}})?\s+)?"
                          r"(?:(?!(?:на|в|во|к|ко|до|у|с|со|из|з|із|on|to|from|in)\s)\w+\s+)?(слайд\w*|slide\w*)", low)
        if found:
            amount, ordinal, word = found.groups()
            number = (NUMBER_WORDS.get(amount) or int(amount)) if amount else 1
            if amount and (ordinal or (word in ("слайд", "slide") and number > 1)):
                number = 1
            return count + sign * number
    # «сделай 8 слайдов» — это количество, а «переделай 3 слайд» — номер слайда
    total = (re.search(r"(?<!\w)(\d{1,2})\s*(слайдов|слайдів|slides)", low)
             or re.search(r"(?<!\w)(?:всего|всього|до|разом|нужно|треба|сделай|зроби|make it)\s+"
                          r"(\d{1,2})\s*(слайд[аиі]\b|slides)", low))
    return int(total[1]) if total else None


def merge_change(old_details: str, change: str, count: int) -> tuple[str, int]:
    """Нові побажання замінюють старі на ту саму тему."""
    new = re.sub(r"(?i)\b(убери|прибери|удали|видали|remove)\s+(?=(\w+\s+)?(факт|вопрос|запитан|питан|"
                 r"спасибо|дякую|подяк|ответ|відповід|фон|малюнк|рисунк))", "без ", change)
    old_parts = []
    for part in old_details.split(" | "):  # делим по запятым, но «без X, Y» не рвём
        negated = re.search(r"\b(без|не|no|without)\b", part.lower())
        old_parts += [part] if negated else re.split(r"\s*[,;.]\s*", part)
    parts = [part for part in old_parts if part and not any(
        re.search(t, part.lower()) and re.search(t, new.lower()) for t in TOPICS_OF_WISH)]
    details = " | ".join([new] + parts)[:MAX_DETAILS_LEN]
    old = " | ".join(part for part in old_details.split(" | ") if part)
    if wants_quiz(old) and not re.search(NO_QUIZ, new.lower()) and not wants_quiz(details):
        keep = "с вопросами и ответами" if wants_answers(old) else "с вопросами в конце"
        details = " | ".join([new, keep] + parts)[:MAX_DETAILS_LEN]
    asked = slide_count_after(change, count)
    if asked is not None:
        count = asked
    else:  # новий слайд із фактами чи питаннями не забирає місце в основної частини
        count += int(facts_mode(details) == "end") - int(facts_mode(old) == "end")
        count += int(wants_quiz(details)) - int(wants_quiz(old))
    return details, max(MIN_SLIDES, min(MAX_SLIDES, count))


def facts_mode(details: str) -> str:
    """"" = без фактов, "slides" = на слайдах, "end" = отдельным слайдом в конце."""
    low = details.lower()
    if not re.search(r"(?<!\w)факт(?:ы|и|а|у|ом|ов|ів|ам|ами|ах)?(?!\w)|\bfacts?\b", low):
        return ""
    if re.search(r"(\bбез|\bне надо|\bне нужн\w*|\bне треба|\bне потрібн\w*|\bне пиши|\bне добавляй|"
                 r"\bне додавай|\bno)\s+(\w+\s+)?(факт|\w*\s*fact)", low):
        return ""
    end = r"(в конц\w*|в кінц\w*|наприкінц\w*|at the end)"
    word = r"(факт|fact)"
    if re.search(f"{end}[^.,;|]*{word}|{word}[^.,;|]*{end}", low):
        return "end"
    return "slides"


def build_prompt(topic: str, count: int, lang: str, details: str, quiz: bool,
                 background: str, mood: str, facts: bool = False) -> str:
    return f"""You are an experienced author and art director of school-quality, engaging presentations.
Topic (may be written in any language, may contain typos): {json.dumps(topic, ensure_ascii=False)}
Wishes of the user: {json.dumps(details or "none", ensure_ascii=False)}

First plan the whole story and its look, then write.
Write ALL visible text in {lang}. Translate the topic if needed and give it a natural title.
If the topic contains a false premise, correct it instead of repeating it.
Return JSON with:
- title, subtitle
- motif: the one visual idea that ties all slides together (max 10 words); keep icons, colour and image_query consistent with it
- theme: one of {", ".join(THEMES)} (fit the topic)
- calm_color: a muted dark accent colour as hex RRGGBB that best matches the mood of THIS topic
  (any hue: blue, terracotta, purple, burgundy, ochre, teal, green...; do not default to green)
- calm_style: side (stripe on the left and circles), wave (soft waves at the bottom) or band
  (bands at the top and right); pick what suits the topic
- icons: 4-6 background drawings, only from: {", ".join(ICONS)}
  Requested background: {json.dumps(background or "none, fit the topic", ensure_ascii=False)}
- background_match: false only if a background was requested and these drawings cannot show it
- background_query: 1-3 ENGLISH words for the requested background, or empty
- photo_mood: ONE English word for the requested photo mood {json.dumps(mood or "none", ensure_ascii=False)}, or empty
- slides: EXACTLY {count} slides in a strict order: the FIRST is the introduction (what the topic is and why it matters),
  the middle ones are the main part in logical order from simple to complex, the LAST is the conclusion: its bullets sum
  up what we learned from the main part, with no new information. Never put anything after the conclusion.
  Each: heading (max 7 words, specific), lead (1 sentence), bullets (3-4 full informative sentences, max 20 words each),
  fact ({"1 surprising true fact, max 22 words" if facts else "empty string, no facts anywhere"}),
  image_query (2-3 ENGLISH words for a stock photo search),
  layout: how to show this slide: "photo" (default, bullets beside a photo), "steps" (a process, sequence or
  chronology), "cards" (3 short parallel items of at most 12 words each, good for the conclusion). Use "steps" and
  "cards" for at most one third of the slides,
  icon: one name from the drawings list that matches this slide.
- quiz: {"4 questions with short answers, based on the slides, in the style the user asked for (e.g. logic questions)" if quiz else "empty list, and no control questions on any slide"}
- quiz_heading, fact_label, answers_label, thanks: short labels in {lang}.
- intro_label ("Introduction"), conclusion_label ("Conclusion: what we learned"), facts_label ("Fun facts"), in {lang}.
Audience and style (this overrides the bullet counts and lengths above):
{AUDIENCE_PROMPTS[find_audience(topic + " | " + details)]}
image_query rules: show the OBJECT or PLACE the slide is about (for example "football ball grass",
"game controller desk"). Never ask for portraits or random people. For the introduction and conclusion
use the main subjects of the presentation, not words like "hobby" or "summary".
Avoid empty general phrases: on every main slide at least one bullet gives a concrete, everyday example.
Every sentence adds something new: never repeat an idea on another slide.
image_query must name things a camera can see, never abstract words like "management" or "strategy".
Do not overstate effects: write that something often helps, not that it always does.
The conclusion sums up briefly in new words instead of copying earlier bullets.
For feelings or other abstract topics, image_query names calm scenes (forest path, notebook pen, sunrise),
never laptops or phones unless the slide is about them.
Use only facts you are sure about. Write "always" or "never" only when there are no exceptions, and check that
each example really shows the rule. Put words and phrases given as examples in quotation marks. Every bullet must
belong to its slide heading. image_query never names computers, phones or logos unless the slide is about them.
No markdown, no emoji. Pictures and layout are handled by the program,
so never mention design wishes in the text."""


def build_review_prompt(draft: dict, problems: list[str], lang: str, topic: str, details: str,
                        audience: str, revision: bool) -> str:
    found = "\n".join(f"- {p}" for p in problems[:40]) or "- none"
    task = ("This is a revision of a presentation the user has already seen. Fix ONLY the problems listed below "
            "and keep every other string word for word." if revision else
            "Rewrite whatever is weak so that the text is flawless. Check every sentence:")
    return f"""You are a strict chief editor and fact checker. Below is a draft presentation in {lang} as JSON.
Topic: {json.dumps(topic, ensure_ascii=False)}
Wishes of the user: {json.dumps(details or "none", ensure_ascii=False)}
{task}
1. Facts: correct or delete anything false, doubtful or exaggerated. Never invent numbers, dates, names or quotes;
   when unsure, replace with a safer well-known statement. For school subjects check every definition, rule and
   example against the standard curriculum, including exceptions. Example words and phrases go in quotation marks.
2. Language: natural literate {lang}; grammar, spelling, punctuation, agreement; no word-for-word translation.
3. Content: concrete, no filler, no idea repeated between slides, one consistent terminology.
4. Logic: introduction, main part from simple to complex, conclusion that only sums up; each heading matches its slide.
5. Audience: {AUDIENCE_PROMPTS[audience]}
6. {"Quiz questions are answerable from the slides and the answers are correct." if draft.get("quiz") else "There is no quiz: keep the quiz list empty and add no questions for the audience."}
Automatic checks found these problems, fix every one:
{found}
Return the whole JSON with the same fields and exactly {len(draft["slides"])} slides. Keep layout and icon values.
Draft:
{json.dumps(draft, ensure_ascii=False)}"""


def merge_review(draft: dict, edited: dict) -> dict | None:
    """Берём у редактора только тексты: оформление остаётся от автора. None = правка негодная."""
    slides = normalize_slides(edited)
    if len(slides) != len(draft["slides"]):
        return None
    result = dict(draft)
    for key in ("title", "subtitle"):
        result[key] = clean(edited.get(key), 160) or draft.get(key)
    for new, old in zip(slides, draft["slides"]):
        new["layout"], new["icon"] = old["layout"], old["icon"]
        for key in ("heading", "lead", "fact", "image_query"):
            new[key] = new[key] or old[key]
    result["slides"] = slides
    draft_quiz = draft.get("quiz") or []
    quiz = normalize_quiz(edited)
    # редактор только исправляет вопросы: добавить их от себя он не может
    result["quiz"] = quiz if draft_quiz and len(quiz) >= len(draft_quiz) else draft_quiz
    return result


# что из прошлой версии сохраняем при правке, чтобы оформление не «прыгало»
DESIGN_KEYS = ("theme", "calm_color", "calm_style", "icons", "motif")


async def generate_deck(gemini: Gemini, topic: str, total: int, lang_code: str, details: str,
                        background: str = "", mood: str = "", color: str = "",
                        previous: str = "", change: str = "", progress=None) -> dict:
    lang = lang_info(lang_code)
    deadline = time.monotonic() + TEXT_TIMEOUT
    quiz_on = total >= 3 and wants_quiz(details)
    facts = facts_mode(details)
    # минус титульный и слайды в конце; вступление, основная часть и вывод есть всегда
    answers_on = quiz_on and wants_answers(details)
    count = max(total - 1 - int(quiz_on) - int(answers_on) - int(facts == "end"), min(3, total - 1))
    audience = find_audience(topic + " | " + details)

    async def stage(text: str) -> None:
        if progress:
            await progress(text)

    mood = mood or find_mood(details)
    prompt = build_prompt(topic, count, lang["prompt"], details, quiz_on,
                          background, MOODS[mood][1] if mood in MOODS else mood, bool(facts))
    old: dict = {}
    if change:
        try:
            old = json.loads(previous)
        except ValueError:
            old = {}
        prompt += f"""
This is a REVISION of an existing presentation. Previous version: {previous}
The user now asks: {json.dumps(change, ensure_ascii=False)}
Slide numbers in the request count the title slide as slide 1, so "slide 3" is the 2nd item of slides.
Apply exactly this change and include any information the user gives about it. Keep all other titles,
sentences, image_query, layout and icon values word for word."""

    await stage("✍️ Пишу план и текст…")
    draft_deadline = deadline - (90 if EDITOR else 0)  # последние 90 секунд — редактору
    data = await gemini.ask(prompt, draft_deadline)
    slides = normalize_slides(data)

    if len(slides) < count:  # одна повторная попытка, и берём лучший вариант
        log.info("Получено %d слайдов из %d, прошу ещё раз", len(slides), count)
        try:
            second = await gemini.ask(prompt, draft_deadline)
        except UserError:
            if not slides:
                raise
            second = {}
        second_slides = normalize_slides(second)
        if len(second_slides) > len(slides):
            data, slides = second, second_slides
    if not slides:
        raise UserError("Gemini вернул пустой ответ. Попробуй сформулировать тему по-другому.")

    data = dict(data, slides=fit_count(slides, count), quiz=normalize_quiz(data) if quiz_on else [])
    if change and not re.search(r"цвет|колір|кольор|фон|стил|тем[уаи]|дизайн|рисун|малюн|colou?r|design|ярк|светл|темн",
                                change, flags=re.I):
        data.update({k: old[k] for k in DESIGN_KEYS if old.get(k)})

    # ── двойной контроль: автопроверка правил + ИИ-редактор ──
    problems = lint(data, lang_code, audience, count, bool(facts), quiz_on)
    log.info("Автопроверка черновика: замечаний %d", len(problems))
    reviewed = False
    # при правке не переписываем то, что человек уже одобрил
    if EDITOR and (problems or not change) and deadline - time.monotonic() > 30:
        await stage("🔍 Редактор проверяет факты, язык и повторы…")
        try:
            review = build_review_prompt(data, problems, lang["prompt"], topic, details, audience, bool(change))
            edited = await gemini.ask(review, min(deadline, time.monotonic() + 120))
            merged = merge_review(data, edited)
            if merged:
                after = lint(merged, lang_code, audience, count, bool(facts), quiz_on)
                # длина или похожие фразы — не повод выбросить исправленные факты и ошибки
                if serious(after) <= serious(problems):
                    log.info("После редактора замечаний %d", len(after))
                    data, reviewed = merged, True
                else:
                    log.warning("Правку редактора не принял: %s", "; ".join(after)[:500])
            else:
                log.warning("Правку редактора не принял: другое число слайдов")
        except Exception as exc:
            log.warning("Редактор не ответил: %s", exc)
    data = polish(data, lang_code)
    slides = data["slides"]
    quiz = data["quiz"]

    theme = str(data.get("theme") or "").lower()
    low = details.lower()
    explicit = False  # человек сам назвал цвет
    colors_low = re.sub(r"\b(не|без|no|not)\s+(\w+\s+){0,2}?(зел[её]н|бирюз|бірюз|голуб|блакит|син|коричн|"
                        r"бежев|бордо|фиолет|фіолет|розов|рожев|оранж|green|blue|teal|pink|purple|brown)\w*",
                        " ", low)
    for name, words in {"dark": ("тёмн", "темн", "неон", "dark"), "green": ("зелён", "зелен", "green"),
                        "pink": ("розов", "рожев", "pink"), "warm": ("оранж", "тепл", "warm"),
                        "light": ("светл", "світл", "light")}.items():
        if any(w in colors_low for w in words):
            theme, explicit = name, True
            break
    bright = bool(re.search(BRIGHT_WORDS, low))
    if bright:
        theme = "bright"
    strict = bool(re.search(STRICT_WORDS, low))
    if strict:
        bright = False
        if not explicit:
            theme = "business"
    if audience in ("school", "work"):  # сдержанно, без детских рисунков
        strict = True
        if not explicit and not bright:
            theme = "business"
    elif audience == "kids" and not strict and not explicit:
        theme, bright = "bright", True
    if color in THEMES:  # выбор в меню важнее всего
        theme, bright = color, color == "bright"
    # рисунки, выбранные в меню или заказанные словами, оставляем и в сдержанном стиле
    drawings = bool(re.search(r"рисун|малюн|значк|doodle", low)) and not re.search(
        r"(без|убери|прибери|remove)\s+(\w+\s+)?(рисун|малюн|значк|doodle)", low)
    # «сдержанно» = спокойный цветной стиль: не белый лист и не сетка значков
    calm, calm_style = "", ""
    named = next((c for c, words in CALM_WORDS.items() if re.search(words, colors_low)), "")
    # «коричневый цвет на фоне»: нужен такой фон, а не белый с полоской (и без слова «сдержанно» тоже)
    filled = bool(named) and bool(re.search(r"фон|тло|тлі|background", low)) and not background and not drawings
    if filled or ((strict or theme == "business") and theme not in ("dark", "bright")
                  and not background and not drawings):
        chosen = color if color in THEMES else (theme if explicit else "")
        number = zlib.crc32(topic.encode())  # запас, если ИИ не назвал цвет или стиль
        calm = (CALM.get(named) or CALM.get(CALM_FROM_THEME.get(chosen, ""))
                or calm_accent(str(data.get("calm_color") or ""))
                or list(CALM.values())[number % len(CALM)])
        calm_style = str(data.get("calm_style") or "").lower()
        if calm_style not in CALM_STYLES:
            calm_style = CALM_STYLES[number % len(CALM_STYLES)]
    plain = strict and theme == "dark" and not background and not drawings and not filled

    raw_icons = data.get("icons") if isinstance(data.get("icons"), list) else []
    icons = [i for i in raw_icons if isinstance(i, str) and i in ICONS] or ["star", "book", "bulb", "pencil"]
    background_query = ""
    # собираем рисунки по ВСЕМ словам, а не только по первому
    known = list(dict.fromkeys(
        icon for pattern, names in BACKGROUNDS.items()
        if re.search(pattern, background.lower())
        for icon in names))
    if known:
        icons = known
    elif background and data.get("background_match") is False:
        # такого рисунка нет: поищем картинку для фона в интернете
        background_query = clean(data.get("background_query"), 60)

    # что сохраняем для будущих правок (до того, как уберём факты со слайдов)
    stored = {k: data.get(k) for k in ("title", "subtitle", "slides", "quiz") + DESIGN_KEYS}
    raw = json.dumps(stored, ensure_ascii=False)[:60000]

    end_facts = []
    if facts == "end":
        end_facts = [sl["fact"] for sl in slides if sl["fact"]][:5]
    if facts != "slides":
        for sl in slides:
            sl["fact"] = ""
    # ритм: вступление всегда с фото, «особых» макетов не больше трети
    special = max(2, len(slides) // 3)
    for n, sl in enumerate(slides):
        if sl["layout"] != "photo":
            special -= 1
            if n == 0 or special < 0:
                sl["layout"] = "photo"
        sl["icon"] = sl["icon"] or icons[n % len(icons)]
    if len(slides) > 1:
        slides[0]["heading"] = lang["intro"] or clean(data.get("intro_label"), 40) or "Introduction"
        slides[-1]["heading"] = lang["conclusion"] or clean(data.get("conclusion_label"), 60) or "Conclusion"

    return {
        "end_facts": end_facts,
        "raw": raw,
        "reviewed": reviewed,
        "lang": lang_code,
        "answers_slide": answers_on,
        "bright": bright,
        "plain": plain,
        "calm": calm,
        "calm_style": calm_style,
        "filled": filled,
        "color_hint": named if filled else "",
        "background_query": background_query,
        "mood": mood,
        "mood_word": MOODS[mood][1] if mood in MOODS else clean(data.get("photo_mood"), 30),
        "title": data["title"] or clean(topic, 100),
        "subtitle": data["subtitle"],
        "theme": theme if theme in THEMES else "light",
        "icons": icons,
        "slides": slides,
        "quiz": quiz[:4],
        "labels": {
            "facts": lang["facts"] or clean(data.get("facts_label"), 40) or "Fun facts",
            "quiz": lang["quiz"] or clean(data.get("quiz_heading"), 60) or "Quiz",
            "fact": lang["fact"] or clean(data.get("fact_label"), 30) or "Fact",
            "answers": lang["answers"] or clean(data.get("answers_label"), 30) or "Answers",
            "thanks": lang["thanks"] or clean(data.get("thanks"), 60),
        },
    }


# ───────────────────────── Рисунки для фона ─────────────────────────
# Все значки рисуются линиями на поле 100×100, поэтому не нужны картинки и интернет.


class Pen:
    def __init__(self, draw: ImageDraw.ImageDraw, color: tuple, k: float) -> None:
        self.d, self.c, self.k, self.w = draw, color, k, max(2, int(4 * k))

    def line(self, *p):
        self.d.line([v * self.k for v in p], fill=self.c, width=self.w, joint="curve")

    def poly(self, *p):
        self.line(*p, p[0], p[1])

    def oval(self, x1, y1, x2, y2, fill=False):
        box = [x1 * self.k, y1 * self.k, x2 * self.k, y2 * self.k]
        if fill:
            self.d.ellipse(box, fill=self.c)
        else:
            self.d.ellipse(box, outline=self.c, width=self.w)

    def arc(self, x1, y1, x2, y2, a, b):
        self.d.arc([x1 * self.k, y1 * self.k, x2 * self.k, y2 * self.k], a, b, fill=self.c, width=self.w)

    def rect(self, x1, y1, x2, y2, r=4):
        self.d.rounded_rectangle([x1 * self.k, y1 * self.k, x2 * self.k, y2 * self.k],
                                 radius=r * self.k, outline=self.c, width=self.w)


def ring(cx, cy, r1, r2, n):
    """Точки звезды или шестерёнки."""
    pts = []
    for i in range(n * 2):
        r, a = (r1 if i % 2 == 0 else r2), math.pi * i / n - math.pi / 2
        pts += [cx + r * math.cos(a), cy + r * math.sin(a)]
    return pts


def i_paw(p):
    p.oval(30, 48, 70, 85, True)
    for box in ((12, 34, 30, 56), (30, 14, 48, 40), (52, 14, 70, 40), (70, 34, 88, 56)):
        p.oval(*box, True)


def i_cat(p):
    p.oval(18, 28, 82, 86)
    p.line(23, 44, 20, 12, 41, 30)
    p.line(59, 30, 80, 12, 77, 44)
    p.oval(34, 48, 42, 58, True)
    p.oval(58, 48, 66, 58, True)
    p.poly(46, 64, 54, 64, 50, 70)
    for y in (62, 74):
        p.line(4, y, 30, 68)
        p.line(96, y, 70, 68)


def i_dog(p):
    p.oval(24, 20, 76, 84)
    p.oval(8, 18, 30, 66)
    p.oval(70, 18, 92, 66)
    p.oval(36, 40, 44, 50, True)
    p.oval(56, 40, 64, 50, True)
    p.oval(43, 58, 57, 68, True)
    p.arc(37, 60, 51, 76, 0, 150)
    p.arc(49, 60, 63, 76, 30, 180)


def i_bone(p):
    p.line(28, 43, 72, 43)
    p.line(28, 57, 72, 57)
    for x, a, b in ((10, 40, 320), (68, 220, 140)):
        p.arc(x, 24, x + 22, 46, 90 if a == 40 else 180, 360 if a == 40 else 90)
        p.arc(x, 54, x + 22, 76, 0 if a == 40 else 270, 270 if a == 40 else 180)


def i_fish(p):
    p.oval(10, 30, 72, 70)
    p.poly(70, 50, 92, 30, 92, 70)
    p.oval(24, 42, 32, 50, True)


def i_yarn(p):
    p.oval(16, 16, 76, 76)
    for a, b in ((200, 340), (20, 160)):
        p.arc(6, 30, 86, 90, a, b)
        p.arc(30, 4, 90, 66, a + 60, b + 60)
    p.line(66, 68, 78, 88, 96, 84)


def i_heart(p):
    p.arc(12, 18, 52, 58, 150, 360)
    p.arc(48, 18, 88, 58, 180, 390)
    p.line(15, 49, 50, 86, 85, 49)


def i_star(p):
    p.poly(*ring(50, 52, 42, 18, 5))


def i_book(p):
    p.poly(50, 28, 14, 18, 14, 74, 50, 84, 86, 74, 86, 18)
    p.line(50, 28, 50, 84)


def i_pencil(p):
    p.poly(18, 64, 64, 18, 82, 36, 36, 82, 12, 88)
    p.line(56, 26, 74, 44)


def i_leaf(p):
    p.arc(12, 12, 108, 108, 180, 270)
    p.arc(-48, -48, 60, 60, 0, 90)
    p.arc(12, 12, 108, 108, 180, 270)
    p.line(14, 60, 60, 14)
    p.line(14, 86, 58, 42)


def i_flower(p):
    for i in range(6):
        a = math.pi * i / 3
        x, y = 50 + 25 * math.cos(a), 50 + 25 * math.sin(a)
        p.oval(x - 14, y - 14, x + 14, y + 14)
    p.oval(39, 39, 61, 61, True)


def i_tree(p):
    p.poly(50, 8, 22, 44, 36, 44, 14, 74, 86, 74, 64, 44, 78, 44)
    p.line(50, 74, 50, 94)


def i_sun(p):
    p.oval(30, 30, 70, 70)
    for i in range(8):
        a = math.pi * i / 4
        p.line(50 + 28 * math.cos(a), 50 + 28 * math.sin(a), 50 + 44 * math.cos(a), 50 + 44 * math.sin(a))


def i_cloud(p):
    p.arc(10, 40, 46, 76, 90, 290)
    p.arc(28, 22, 72, 66, 185, 345)
    p.arc(56, 40, 92, 76, 250, 90)
    p.line(28, 76, 74, 76)


def i_planet(p):
    p.oval(26, 26, 74, 74)
    p.arc(4, 36, 96, 66, -20, 200)


def i_rocket(p):
    p.line(34, 68, 34, 40, 50, 8, 66, 40, 66, 68, 34, 68)
    p.oval(42, 36, 58, 52)
    p.line(34, 52, 18, 78, 34, 68)
    p.line(66, 52, 82, 78, 66, 68)
    p.line(42, 74, 50, 92, 58, 74)


def i_atom(p):
    p.oval(8, 36, 92, 64)
    p.oval(36, 8, 64, 92)
    p.oval(43, 43, 57, 57, True)


def i_gear(p):
    p.poly(*ring(50, 50, 42, 30, 8))
    p.oval(38, 38, 62, 62)


def i_bulb(p):
    p.arc(22, 10, 78, 66, 130, 50)
    p.line(32, 60, 40, 74, 60, 74, 68, 60)
    p.line(40, 82, 60, 82)
    p.line(44, 90, 56, 90)


def i_ball(p):
    p.oval(12, 12, 88, 88)
    p.poly(50, 34, 66, 46, 60, 64, 40, 64, 34, 46)
    for x1, y1, x2, y2 in ((50, 34, 50, 12), (66, 46, 86, 40), (60, 64, 72, 82),
                           (40, 64, 28, 82), (34, 46, 14, 40)):
        p.line(x1, y1, x2, y2)


def i_music(p):
    p.oval(14, 66, 38, 86, True)
    p.oval(60, 58, 84, 78, True)
    p.line(36, 76, 36, 22, 82, 12, 82, 68)


def i_globe(p):
    p.oval(12, 12, 88, 88)
    p.oval(32, 12, 68, 88)
    p.line(12, 50, 88, 50)


def i_mountain(p):
    p.line(4, 82, 34, 30, 52, 60, 66, 40, 96, 82, 4, 82)
    p.line(24, 47, 34, 52, 43, 46)


def i_wave(p):
    for y in (30, 52, 74):
        for x in (6, 50):
            p.arc(x, y - 11, x + 22, y + 11, 180, 360)
            p.arc(x + 22, y - 11, x + 44, y + 11, 0, 180)


def i_house(p):
    p.line(10, 48, 50, 14, 90, 48)
    p.line(20, 42, 20, 86, 80, 86, 80, 42)
    p.rect(42, 60, 58, 86)


def i_car(p):
    p.line(8, 68, 8, 52, 24, 48, 36, 30, 68, 30, 80, 48, 92, 54, 92, 68, 8, 68)
    p.oval(20, 58, 40, 78)
    p.oval(62, 58, 82, 78)


def i_computer(p):
    p.rect(16, 20, 84, 68)
    p.line(6, 80, 94, 80)
    p.line(16, 68, 6, 80)
    p.line(84, 68, 94, 80)


def i_crown(p):
    p.poly(14, 76, 10, 30, 32, 50, 50, 18, 68, 50, 90, 30, 86, 76)
    p.line(16, 86, 84, 86)


def i_drop(p):
    p.line(27, 52, 50, 10, 73, 52)
    p.arc(24, 36, 76, 88, -25, 205)


def i_apple(p):
    p.arc(14, 28, 60, 90, 60, 300)
    p.arc(40, 28, 86, 90, 240, 120)
    p.line(50, 36, 54, 12)
    p.arc(54, 6, 80, 28, 180, 320)


def i_snowflake(p):
    for i in range(6):
        a = math.pi * i / 3
        x, y = 50 + 40 * math.cos(a), 50 + 40 * math.sin(a)
        p.line(50, 50, x, y)
        bx, by = 50 + 26 * math.cos(a), 50 + 26 * math.sin(a)
        for d in (-0.7, 0.7):
            p.line(bx, by, bx + 12 * math.cos(a + d), by + 12 * math.sin(a + d))


def i_question(p):
    p.arc(28, 12, 72, 54, 180, 90)
    p.line(50, 54, 50, 66)
    p.oval(44, 78, 56, 90, True)


ICONS = {name[2:]: fn for name, fn in list(globals().items()) if name.startswith("i_")}


def hex_rgb(value: str) -> tuple[int, int, int]:
    return tuple(int(value[i:i + 2], 16) for i in (0, 2, 4))


def make_background(theme: str, icons: list[str], seed: int, card: tuple,
                    photo: bytes | None = None) -> bytes:
    """Картинка 1600×900: цвет + рисунки по теме + полупрозрачная карточка под текст."""
    bg, card_color, accent = (hex_rgb(c) for c in THEMES[theme][:3])
    rnd = random.Random(seed)
    img = Image.new("RGBA", (1600, 900), bg + (255,))
    order = 0
    if photo:
        with Image.open(io.BytesIO(photo)) as source:
            img = ImageOps.fit(source.convert("RGB"), (1600, 900)).convert("RGBA")
    for row in range(0 if photo else 7):
        for col in range(12):
            size = rnd.randint(72, 100)
            tile = Image.new("RGBA", (size, size), (0, 0, 0, 0))
            color = accent + (70 if theme == "business" else 125,)
            if theme == "bright":  # разноцветные и насыщенные рисунки
                color = hex_rgb(BRIGHT_DOODLES[order % len(BRIGHT_DOODLES)]) + (235,)
            ICONS[icons[order % len(icons)]](Pen(ImageDraw.Draw(tile), color, size / 100))
            order += 1
            tile = tile.rotate(rnd.uniform(-25, 25), expand=True, resample=Image.Resampling.BICUBIC)
            x = col * 138 + (row % 2) * 60 - 30 + rnd.randint(-12, 12)
            y = row * 134 - 10 + rnd.randint(-12, 12)
            img.alpha_composite(tile, (max(0, x), max(0, y)))
    overlay = Image.new("RGBA", img.size, (0, 0, 0, 0))
    ImageDraw.Draw(overlay).rounded_rectangle(
        [int(v * 120) for v in card], radius=36, fill=card_color + (218 if photo else 232,))
    img.alpha_composite(overlay)
    out = io.BytesIO()
    img.convert("RGB").resize((1280, 720), Image.Resampling.LANCZOS).save(out, "JPEG", quality=80, optimize=True)
    return out.getvalue()


def make_calm_background(color: str, style: str, filled: bool = False) -> bytes:
    """Сдержанный фон в одном из трёх оформлений, украшения не залезают на текст и фото."""
    bg, accent, soft, _ = (hex_rgb(c) for c in calm_palette(color))
    if filled:  # человек просил цветной фон: фон этого цвета и тёплая светлая панель под текст
        base = hex_rgb(color)
        shade = Image.linear_gradient("L").resize((3200, 1800))
        img = Image.composite(Image.new("RGB", shade.size, base),
                              Image.new("RGB", shade.size, tuple(round(c * 0.68) for c in base)), shade)
        panel = tuple(round(255 - (255 - c) * 0.14) for c in base)
        ImageDraw.Draw(img).rounded_rectangle([132, 96, 3067, 1704], radius=72, fill=panel)
        out = io.BytesIO()
        img.resize((1280, 720), Image.Resampling.LANCZOS).save(out, "JPEG", quality=92, optimize=True)
        return out.getvalue()
    img = Image.new("RGBA", (3200, 1800), bg + (255,))  # вдвое крупнее: края гладкие
    layer = Image.new("RGBA", img.size, (0, 0, 0, 0))
    draw = ImageDraw.Draw(layer)
    solid, light = accent + (255,), soft + (170,)
    if style == "wave":
        for base, amp, fill in ((1695, 30, light), (1755, 22, solid)):
            top = [(x, base + amp * math.sin(x / 260 + base)) for x in range(0, 3217, 16)]
            draw.polygon(top + [(3216, 1800), (0, 1800)], fill=fill)
        draw.rectangle([0, 0, 3200, 28], fill=solid)
    elif style == "band":
        draw.rectangle([0, 0, 3200, 64], fill=solid)
        draw.rectangle([0, 64, 3200, 100], fill=light)
        draw.rectangle([3076, 100, 3200, 1800], fill=light)
        draw.rectangle([228, 1724, 700, 1740], fill=solid)
    else:
        for x, y, r, ring in ((3200, 1800, 390, 480), (3200, 0, 200, 260)):
            draw.ellipse([x - r, y - r, x + r, y + r], fill=light)
            draw.ellipse([x - ring, y - ring, x + ring, y + ring], outline=accent + (60,), width=6)
        draw.rectangle([0, 0, 88, 1800], fill=solid)
        draw.rectangle([88, 0, 128, 1800], fill=soft + (255,))
    img.alpha_composite(layer)
    out = io.BytesIO()
    img.convert("RGB").resize((1280, 720), Image.Resampling.LANCZOS).save(out, "JPEG", quality=90, optimize=True)
    return out.getvalue()


# ───────────────────────── Фото ─────────────────────────


async def search_photos(session: ClientSession, query: str, kind: str = "photo") -> list[str]:
    """Ссылки на фото: Pixabay, затем Pexels, затем Wikimedia."""

    async def get_json(url: str, **kw) -> dict:
        try:
            async with session.get(url, **kw) as r:
                if r.status == 200:
                    return await r.json(content_type=None)
                log.warning("Поиск фото: %s ответил %s", r.url.host, r.status)
        except Exception as exc:  # текст ошибки не пишем: в нём может быть ключ
            log.warning("Поиск фото не удался: %s", type(exc).__name__)
        return {}

    if PIXABAY_API_KEY:
        data = await get_json("https://pixabay.com/api/", params={
            "key": PIXABAY_API_KEY, "q": query[:100], "image_type": kind,
            "orientation": "horizontal", "safesearch": "true", "per_page": "8"})
        bad = ["mockup", "mock up", "blank", "template", "empty frame", "lettering", "quote",
               "calendar", "new year", "2021", "2022", "2023"]
        if not re.search(r"money|dollar|cash|coin|bank", query, flags=re.I):
            bad += ["dollar", "money", "cash"]
        hits = [h for h in data.get("hits", []) if h.get("largeImageURL")]
        good = [h for h in hits if not any(w in str(h.get("tags", "")).lower() for w in bad)]
        urls = [h["largeImageURL"] for h in good or hits]
        if urls:
            return urls
    if PEXELS_API_KEY:
        data = await get_json("https://api.pexels.com/v1/search",
                              params={"query": query, "per_page": "8", "orientation": "landscape"},
                              headers={"Authorization": PEXELS_API_KEY})
        urls = [p["src"]["large"] for p in data.get("photos", []) if p.get("src", {}).get("large")]
        if urls:
            return urls
    data = await get_json("https://commons.wikimedia.org/w/api.php", params={
        "action": "query", "format": "json", "generator": "search", "gsrnamespace": "6",
        "gsrsearch": f"filetype:bitmap {query}", "gsrlimit": "8",
        "prop": "imageinfo", "iiprop": "url|mime", "iiurlwidth": "1280"})
    urls = []
    for page in data.get("query", {}).get("pages", {}).values():
        info = (page.get("imageinfo") or [{}])[0]
        if info.get("mime") in ("image/jpeg", "image/png") and info.get("thumburl"):
            urls.append(info["thumburl"])
    return urls


async def check_pixabay() -> str:
    if not PIXABAY_API_KEY:
        return "Pixabay: ключ не задан. Добавь переменную PIXABAY_API_KEY и перезапусти бота."
    try:
        async with ClientSession(timeout=ClientTimeout(total=15)) as session:
            async with session.get("https://pixabay.com/api/",
                                   params={"key": PIXABAY_API_KEY, "q": "cat"}) as r:
                if r.status != 200:
                    return f"Pixabay: ошибка {r.status}. Проверь, что ключ скопирован полностью."
                url = (await r.json(content_type=None))["hits"][0]["webformatURL"]
            async with session.get(url) as r:
                if r.status != 200:
                    return f"Pixabay: ключ работает, но фото не скачивается (ошибка {r.status})."
        return "Pixabay: всё работает, фото скачиваются."
    except Exception as exc:  # без текста ошибки: в нём может быть ключ
        return f"Pixabay: нет связи ({type(exc).__name__})."


def smart_fit(img: Image.Image, size: tuple[int, int]) -> Image.Image:
    """Обрезка под рамку так, чтобы главный объект остался в кадре (ищем, где больше деталей)."""
    w, h = img.size
    ratio = size[0] / size[1]
    cw, ch = min(w, round(h * ratio)), min(h, round(w / ratio))
    scale = 240 / max(w, h)
    edges = img.convert("L").resize((max(8, round(w * scale)), max(8, round(h * scale)))).filter(
        ImageFilter.FIND_EDGES)
    edges = ImageOps.expand(ImageOps.crop(edges, 2), 2, 0)  # рамка фильтра не считается деталью
    best, box = -1.0, (0, 0)
    for k in range(9):
        f = k / 8
        x, y = round(f * (w - cw)), round(f * (h - ch))
        window = edges.crop((round(x * scale), round(y * scale), round((x + cw) * scale), round((y + ch) * scale)))
        score = ImageStat.Stat(window).sum[0] * (1 - 0.3 * abs(f - 0.5))  # центр в приоритете
        if score > best:
            best, box = score, (x, y)
    return img.resize(size, Image.Resampling.LANCZOS, box=(box[0], box[1], box[0] + cw, box[1] + ch))


def prepare_photo(raw: bytes, mood: str = "", size=(900, 782), bright: bool = False) -> bytes | None:
    """Обрезает фото ровно под рамку на слайде (без растягивания)."""
    try:
        with Image.open(io.BytesIO(raw)) as img:
            if img.width < 480 or img.height < 320 or img.width * img.height > 40_000_000:
                return None  # мелкое фото на слайде будет мутным
            fitted = smart_fit(ImageOps.exif_transpose(img).convert("RGB"), size)
            if mood == "retro":  # сепия, как на старых снимках
                sepia = ImageOps.colorize(ImageOps.grayscale(fitted), "#2b1d0e", "#f5e6c8")
                # вместе с "яркими цветами" сепия только лёгкая
                fitted = Image.blend(fitted, sepia, 0.35 if bright else 1.0)
            elif mood == "sad":  # приглушённые цвета
                fitted = ImageEnhance.Color(fitted).enhance(0.35)
            if bright:
                fitted = ImageEnhance.Color(fitted).enhance(1.35)
            out = io.BytesIO()
            fitted.save(out, "JPEG", quality=82, optimize=True)
            return out.getvalue()
    except Exception:
        return None


def tone(photo: bytes, color: str) -> bytes:
    """Чуть приглушает фото и подкрашивает в цвет оформления, чтобы оно не спорило с фоном."""
    with Image.open(io.BytesIO(photo)) as img:
        calmer = ImageEnhance.Color(img.convert("RGB")).enhance(0.7)
    out = io.BytesIO()
    Image.blend(calmer, Image.new("RGB", calmer.size, hex_rgb(color)), 0.1).save(out, "JPEG", quality=85)
    return out.getvalue()


async def fetch_photos(queries: list[str], mood_word: str = "", mood: str = "",
                       kind: str = "photo", size=(900, 782),
                       bright: bool = False, skip: set | None = None, chooser=None) -> list[bytes | None]:
    """По одному разному фото на слайд. Если фото нет, слайд просто будет без него."""
    options: list[list[bytes]] = [[] for _ in queries]
    want = 3 if chooser else 1
    used: set[str] = set()
    headers = {"User-Agent": "PresentationBot/2.0 (Telegram pptx generator)"}

    async with ClientSession(timeout=ClientTimeout(total=15), headers=headers) as session:
        async def one(i: int, query: str) -> None:
            words = re.findall(r"[A-Za-z0-9-]+", query)
            variants = [" ".join(words[:3]), " ".join(words[-1:])]
            if mood_word:  # сначала с настроением, потом без него
                variants = [f"{' '.join(words[-2:])} {mood_word}", f"{' '.join(words[-1:])} {mood_word}"] + variants
            for q in dict.fromkeys(v.strip() for v in variants):
                if not q:
                    continue
                for url in await search_photos(session, q, kind):
                    if url in used:
                        continue
                    used.add(url)
                    try:
                        async with session.get(url) as r:
                            if r.status != 200:
                                log.warning("Фото не скачалось: %s ответил %s", r.url.host, r.status)
                                continue
                            if (r.content_length or 0) > MAX_PHOTO_BYTES:
                                continue
                            raw = await r.content.read(MAX_PHOTO_BYTES + 1)
                            while len(raw) <= MAX_PHOTO_BYTES:  # read(n) отдаёт данные частями
                                chunk = await r.content.read(MAX_PHOTO_BYTES + 1 - len(raw))
                                if not chunk:
                                    break
                                raw += chunk
                            if len(raw) > MAX_PHOTO_BYTES:  # огромные файлы съедают память хостинга
                                continue
                    except Exception as exc:
                        log.warning("Фото не скачалось: %s", type(exc).__name__)
                        continue
                    photo = await asyncio.to_thread(prepare_photo, raw, mood, size, bright)
                    if photo and not (skip and photo in skip):  # skip: просили інші фото
                        options[i].append(photo)
                        if len(options[i]) >= want:
                            return
                if options[i]:
                    return

        # по очереди: меньше шанс упереться в лимиты фотосервисов
        deadline = time.monotonic() + 60
        for i, query in enumerate(queries):
            left = deadline - time.monotonic()
            if left <= 0:
                break
            try:
                await asyncio.wait_for(one(i, query), left)
            except asyncio.TimeoutError:
                break
            except Exception as exc:  # одно неудачное фото не должно ронять сборку
                log.warning("Фото для «%s»: %s", query, type(exc).__name__)

    picks: dict[int, int] = {}
    if chooser and any(found for found in options):
        filled = [i for i, found in enumerate(options) if found]
        chosen = await chooser([queries[i] for i in filled], [options[i] for i in filled])
        picks = dict(zip(filled, chosen))
    result = []
    for i, found in enumerate(options):
        k = picks.get(i, 0)
        result.append(None if not found or k == -1 else found[k if 0 <= k < len(found) else 0])
    return result


# ───────────────────────── Сборка pptx ─────────────────────────
# Каждый слайд сначала рассчитывается: текст измеряется настоящим шрифтом,
# подбирается макет и кегль, и только потом всё расставляется.

CONTENT_X, CONTENT_W, CONTENT_TOP = 0.95, 11.45, 1.68  # дюймы
COLUMN_W = 6.6                                         # колонка текста рядом с фото
PHOTO_W, PHOTO_H = 4.5, 3.91
ARIAL_WIDTH = {False: 1.04, True: 1.08}                # Arial чуть шире Roboto, плюс запас
METERS: dict[bool, ImageFont.FreeTypeFont] = {}


def text_width(text: str, size: float, bold: bool = False) -> float:
    """Ширина строки в дюймах."""
    asian = sum(unicodedata.east_asian_width(ch) in "WF" for ch in text)
    if asian:
        text = "".join(ch for ch in text if unicodedata.east_asian_width(ch) not in "WF")
    if FONTS:
        if bold not in METERS:
            METERS[bold] = ImageFont.truetype(FONTS[int(bold)], 200)
        em = METERS[bold].getlength(text) / 200 * ARIAL_WIDTH[bold]
    else:
        em = len(text) * 0.58
    return (em + asian) * size / 72


def wrap_by(text: str, measure, width: float) -> list[str]:
    """Перенос по словам. Неразрывный пробел не рвётся."""
    lines, line = [], ""
    for word in re.split(r"[ \t\n]+", text.strip(" \t\n")):
        candidate = f"{line} {word}" if line else word
        if measure(candidate) <= width:
            line = candidate
            continue
        if line:
            lines.append(line)
        line = word
        while len(line) > 1 and measure(line) > width:  # очень длинное слово режем
            cut = len(line) - 1
            while cut > 1 and measure(line[:cut]) > width:
                cut -= 1
            lines.append(line[:cut])
            line = line[cut:]
    return lines + [line] if line else lines


def block_height(texts: list[str], width: float, size: float, bold: bool = False, gap: float = 0) -> float:
    """Высота абзацев в дюймах. width: место под сами буквы, gap: пунктов между абзацами."""
    lines = sum(len(wrap_by(t, lambda s: text_width(s, size, bold), width)) or 1 for t in texts)
    return lines * size * 1.2 / 72 + gap * max(0, len(texts) - 1) / 72


def fit_size(texts: list[str], width: float, height: float, biggest: int, smallest: int,
             gap: int = 0, bold: bool = False) -> int:
    """Самый крупный кегль, при котором текст помещается в рамку."""
    for size in range(biggest, smallest - 1, -1):
        if block_height(texts, width, size, bold, gap) <= height - 0.1:
            return size
    return smallest


def glue(text: str, lang: str) -> str:
    """Предлоги и тире не остаются одни на краю строки."""
    if lang not in ("ru", "uk"):
        return text
    text = re.sub(r"(?i)(?<![^\s(«\u00a0])(в|и|к|о|с|у|я|а|на|по|из|за|от|до|не|но|ни|со|во|ко|об|і|й|з|є|та|що|із|зі) ",
                  "\\1\u00a0", text)
    text = re.sub(r" (?=[^\s\u00a0]{1,4}$)", "\u00a0", text)
    return text.replace(" —", "\u00a0—")


def rows_height(bullets: list[str], width: float, size: int, layout: str) -> float:
    if layout == "steps":
        return sum(max(0.55, block_height([b], width - 0.85, size) + 0.1) for b in bullets) + 0.14 * (len(bullets) - 1)
    return block_height(bullets, width - 0.2 - size * 1.1 / 72, size, gap=10) + 0.1


def plan_slide(item: dict, has_photo: bool, bottom: float, lang: str) -> dict:
    """Решает, как показать слайд, чтобы текст был крупным и ничего не вылезало."""
    lead = glue(item["lead"], lang)
    bullets = [glue(b, lang) for b in item["bullets"]]
    layout = item.get("layout") or "photo"
    moved: list[str] = []  # то, что не поместилось, уходит в заметки докладчика
    while True:
        cards = layout == "cards" and 2 <= len(bullets) <= 4
        width = COLUMN_W if has_photo and not cards else CONTENT_W
        lead_size = fit_size([lead], width - 0.2, 0.8, 20, 15) if lead else 0
        lead_h = block_height([lead], width - 0.2, lead_size) + 0.12 if lead else 0
        top = CONTENT_TOP + (lead_h + 0.18 if lead else 0)
        area = bottom - top
        plan = {"layout": "cards" if cards else layout if layout in ("steps",) else "bullets",
                "photo": has_photo and not cards, "width": width, "lead": lead, "lead_size": lead_size,
                "lead_h": lead_h, "top": top, "area": area, "bullets": bullets, "moved": moved}
        if cards:
            card_w = (CONTENT_W - 0.25 * (len(bullets) - 1)) / len(bullets)
            for size in range(22, 15, -1):
                if max(block_height([b], card_w - 0.4, size) for b in bullets) + 1.15 <= area:
                    return dict(plan, size=size)
            layout = "photo"
            continue
        for size in range(24, 15, -1):
            if rows_height(bullets, width, size, plan["layout"]) <= area:
                return dict(plan, size=size)
        # не помещается: освобождаем место по шагам, не уменьшая шрифт до нечитаемого
        if has_photo:
            has_photo = False
        elif layout == "steps":
            layout = "photo"
        else:
            for size in (15, 14):
                if rows_height(bullets, width, size, plan["layout"]) <= area:
                    return dict(plan, size=size)
            if lead:
                moved.append(lead)
                lead = ""
            elif len(bullets) > 2:
                moved.append(bullets[-1])
                bullets = bullets[:-1]
            else:
                return dict(plan, size=14)


def set_bullet(para, size: int, color: str) -> None:
    """Настоящий маркер с выступом: переносы строк ровные."""
    pPr = para._p.get_or_add_pPr()
    indent = int(Pt(size * 1.1))
    pPr.set("marL", str(indent))
    pPr.set("indent", str(-indent))
    fill = etree.SubElement(etree.SubElement(pPr, qn("a:buClr")), qn("a:srgbClr"))
    fill.set("val", color)
    etree.SubElement(pPr, qn("a:buChar")).set("char", "•")


def add_text(slide, x, y, w, h, texts, size, color, bold=False, italic=False,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, gap=0, bullet=""):
    frame = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h)).text_frame
    frame.word_wrap = True
    frame.vertical_anchor = anchor
    for i, text in enumerate(texts):
        para = frame.paragraphs[0] if i == 0 else frame.add_paragraph()
        para.alignment = align
        para.space_after = Pt(gap)
        if bullet:
            set_bullet(para, size, bullet)
        run = para.add_run()
        # управляющие символы ломают XML презентации
        run.text = CONTROL_CHARS.sub("", text)
        run.font.size = Pt(size)
        run.font.bold = bold
        run.font.italic = italic
        run.font.name = "Arial"
        run.font.color.rgb = RGBColor.from_string(color)


def add_box(slide, x, y, w, h, color, kind=MSO_SHAPE.RECTANGLE):
    shape = slide.shapes.add_shape(kind, Inches(x), Inches(y), Inches(w), Inches(h))
    shape.fill.solid()
    shape.fill.fore_color.rgb = RGBColor.from_string(color)
    shape.line.fill.background()
    # без стиля темы нет и тени (иначе часть просмотрщиков всё равно её рисует)
    style = shape._element.find(qn("p:style"))
    if style is not None:
        shape._element.remove(style)
    if kind == MSO_SHAPE.ROUNDED_RECTANGLE:
        shape.adjustments[0] = 0.08


def make_badge(icon: str, color: str) -> bytes:
    """Значок слайда: цветной круг с белым рисунком — сквозной мотив презентации."""
    big = Image.new("RGBA", (480, 480), (0, 0, 0, 0))
    ImageDraw.Draw(big).ellipse([0, 0, 479, 479], fill=hex_rgb(color) + (255,))
    mark = Image.new("RGBA", (300, 300), (0, 0, 0, 0))
    ICONS[icon](Pen(ImageDraw.Draw(mark), (255, 255, 255, 255), 3.0))
    big.alpha_composite(mark, (90, 90))
    out = io.BytesIO()
    big.resize((160, 160), Image.Resampling.LANCZOS).save(out, "PNG")
    return out.getvalue()


def number_badge(slide, x, y, number: int, color: str):
    add_box(slide, x, y, 0.46, 0.46, color, MSO_SHAPE.OVAL)
    add_text(slide, x - 0.12, y, 0.7, 0.46, [str(number)], 16, "FFFFFF", bold=True,
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)


def build_pptx(deck: dict, photos: list[bytes | None], details: str,
               background: bytes | None = None) -> bytes:
    theme, labels = deck["theme"], deck["labels"]
    lang = deck.get("lang", "")
    _, card_color, accent, fg, muted, soft = THEMES[theme]
    calm = deck.get("calm")
    if calm:
        _, accent, _, soft = calm_palette(calm)
        fg, muted = THEMES["business"][3:5]
    filled = bool(calm) and deck.get("filled", False)
    if filled:
        soft = calm_palette(calm)[0]  # светлые карточки на бежевой панели
        photos = [tone(photo, calm) if photo else None for photo in photos]
    on_accent = THEMES["dark"][0] if theme == "dark" and not calm else "FFFFFF"
    thanks = wants_thanks(details)

    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    end_facts = deck.get("end_facts") or []
    answers_slide = bool(deck["quiz"]) and deck.get("answers_slide", False)
    total = 1 + len(deck["slides"]) + int(bool(end_facts)) + int(bool(deck["quiz"])) + int(answers_slide)
    seed = random.randrange(10**6)

    backgrounds: dict[tuple, bytes] = {}
    badges: dict[str, bytes] = {}

    def new_slide(card=(0.55, 0.4, 12.78, 7.1)):
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        if deck.get("plain"):  # ровный фон без рисунков (прямоугольник виден и в PDF)
            add_box(slide, 0, 0, 13.333, 7.5, THEMES[theme][0])
            return slide
        key = ("calm",) if calm else card
        if key not in backgrounds:
            backgrounds[key] = (make_calm_background(calm, deck.get("calm_style", "side"), filled) if calm else
                                make_background(theme, deck["icons"], seed, card, background))
        picture = backgrounds[key]
        slide.shapes.add_picture(io.BytesIO(picture), 0, 0, prs.slide_width, prs.slide_height)
        return slide

    def picture(slide, data: bytes, x, y, w, h):
        slide.shapes.add_picture(io.BytesIO(data), Inches(x), Inches(y), Inches(w), Inches(h))

    # Титульный слайд: блок заголовка точно по центру
    s = new_slide((0.9, 1.3, 12.4, 6.2))
    count = len(deck["slides"])
    cover = photos[count] if len(photos) > count else None
    wide = 6.1 if cover else 10.5
    title, subtitle = glue(deck["title"], lang), glue(deck["subtitle"], lang)
    title_size = fit_size([title], wide - 0.2, 2.5, 48, 26, bold=True)
    title_h = block_height([title], wide - 0.2, title_size, bold=True) + 0.15
    sub_size = fit_size([subtitle], wide - 0.2, 1.2, 22, 15)
    sub_h = block_height([subtitle], wide - 0.2, sub_size) + 0.15 if subtitle else 0
    top = (7.5 - (0.35 + title_h + (sub_h + 0.15 if subtitle else 0))) / 2
    add_box(s, 1.5, top, 1.5, 0.1, accent)
    add_text(s, 1.4, top + 0.3, wide, title_h, [title], title_size, fg, bold=True)
    if subtitle:
        add_text(s, 1.4, top + 0.45 + title_h, wide, sub_h, [subtitle], sub_size, muted)
    if cover:
        add_box(s, 7.86, 1.94, PHOTO_W, PHOTO_H, accent)
        picture(s, cover, 7.7, 1.8, PHOTO_W, PHOTO_H)

    def header(slide, number: int, heading: str, icon: str):
        if icon not in badges:
            badges[icon] = make_badge(icon, accent)
        picture(slide, badges[icon], 0.9, 0.67, 0.76, 0.76)
        heading = glue(heading, lang)
        add_text(slide, 1.82, 0.57, 9.4, 0.98, [heading],
                 fit_size([heading], 9.2, 0.98, 30, 20, bold=True), fg, bold=True, anchor=MSO_ANCHOR.MIDDLE)
        add_text(slide, 11.3, 0.72, 1.15, 0.5, [f"{number}/{total}"], 16, muted, align=PP_ALIGN.RIGHT)

    # Сначала рассчитываем все слайды, потом выравниваем кегль, чтобы он не «прыгал»
    plans = []
    for i, item in enumerate(deck["slides"]):
        photo = photos[i] if i < len(photos) else None
        last_thanks = thanks and not deck["quiz"] and not end_facts and i == len(deck["slides"]) - 1
        fact = glue(f"{labels['fact']}: {item['fact']}", lang) if item["fact"] else ""
        fact_size, fact_h, bottom = 0, 0.0, 6.9
        if fact:
            fact_size = fit_size([fact], CONTENT_W - 0.55, 1.0, 18, 14)
            fact_h = max(0.75, block_height([fact], CONTENT_W - 0.55, fact_size) + 0.24)
            bottom = 6.85 - fact_h - 0.18
        elif last_thanks:
            bottom = 6.4
        plan = plan_slide(item, bool(photo), bottom, lang)
        plan.update(fact=fact, fact_size=fact_size, fact_h=fact_h, bottom=bottom, last_thanks=last_thanks)
        plans.append(plan)
    sizes = [p["size"] for p in plans if p["layout"] != "cards"]
    cap = max(18, min(sizes)) if sizes else 24

    for i, (item, plan) in enumerate(zip(deck["slides"], plans)):
        number = i + 2
        s = new_slide()
        header(s, number, item["heading"] or deck["title"], item.get("icon") or deck["icons"][0])
        bottom, top, bullets = plan["bottom"], plan["top"], plan["bullets"]
        side_left = plan["photo"] and i % 2 == 1  # фото чередуются: справа, слева
        x = CONTENT_X + CONTENT_W - COLUMN_W if side_left else CONTENT_X
        width = plan["width"]
        # без фото места больше, поэтому кегль может быть чуть крупнее общего
        size = min(plan["size"], cap if plan["photo"] else cap + 2) if plan["layout"] != "cards" else plan["size"]
        if plan["lead"]:
            add_text(s, x, CONTENT_TOP, width, plan["lead_h"], [plan["lead"]], plan["lead_size"], muted, italic=True)

        if plan["layout"] == "cards":
            n = len(bullets)
            card_w = (CONTENT_W - 0.25 * (n - 1)) / n
            text_h = max(block_height([b], card_w - 0.4, size) for b in bullets)
            card_h = min(bottom - top, max(2.4, text_h + 1.35))
            card_y = top + (bottom - top - card_h) / 3
            for k, text in enumerate(bullets):
                cx = CONTENT_X + k * (card_w + 0.25)
                add_box(s, cx, card_y, card_w, card_h, soft, MSO_SHAPE.ROUNDED_RECTANGLE)
                number_badge(s, cx + 0.2, card_y + 0.22, k + 1, accent) if on_accent == "FFFFFF" else \
                    add_box(s, cx + 0.2, card_y + 0.22, 0.6, 0.09, accent)
                add_text(s, cx + 0.1, card_y + 0.85, card_w - 0.2, card_h - 0.95, [text], size, fg)
        elif plan["layout"] == "steps":
            heights = [max(0.55, block_height([b], width - 0.85, size) + 0.1) for b in bullets]
            free = bottom - top - sum(heights) - 0.14 * (len(bullets) - 1)
            step = 0.14 + max(0.0, min(0.3, free / len(bullets)))
            y = top
            for k, (text, height) in enumerate(zip(bullets, heights)):
                add_box(s, x + 0.05, y + 0.02, 0.46, 0.46, accent, MSO_SHAPE.OVAL)
                add_text(s, x - 0.07, y + 0.02, 0.7, 0.46, [str(k + 1)], 16, on_accent, bold=True,
                         align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
                add_text(s, x + 0.65, y, width - 0.65, height, [text], size, fg)
                y += height + step
        else:
            used = rows_height(bullets, width, size, "bullets")
            free = max(0.0, bottom - top - used)
            gap = round(10 + min(20.0, free * 72 / max(1, len(bullets)) * 0.6))
            add_text(s, x, top, width, bottom - top, bullets, size, fg, gap=gap, bullet=accent)

        if plan["photo"]:
            px = CONTENT_X if side_left else CONTENT_X + CONTENT_W - PHOTO_W
            py = CONTENT_TOP + max(0.0, (bottom - CONTENT_TOP - PHOTO_H) / 2)
            add_box(s, px + (-0.13 if side_left else 0.13), py + 0.13, PHOTO_W, PHOTO_H, soft)
            picture(s, photos[i], px, py, PHOTO_W, PHOTO_H)
        if plan["fact"]:
            fy = 6.85 - plan["fact_h"]
            add_box(s, CONTENT_X, fy, CONTENT_W, plan["fact_h"], soft, MSO_SHAPE.ROUNDED_RECTANGLE)
            add_box(s, CONTENT_X, fy + 0.12, 0.09, plan["fact_h"] - 0.24, accent)
            add_text(s, CONTENT_X + 0.22, fy, CONTENT_W - 0.35, plan["fact_h"], [plan["fact"]],
                     plan["fact_size"], fg, anchor=MSO_ANCHOR.MIDDLE)
        if plan["last_thanks"] and labels["thanks"]:
            add_text(s, CONTENT_X, 6.45, CONTENT_W, 0.45, [labels["thanks"]], 18, accent, bold=True,
                     align=PP_ALIGN.CENTER)
        if plan["moved"]:
            s.notes_slide.notes_text_frame.text = "\n".join(plan["moved"])

    def list_slide(number: int, heading: str, lines: list[str], icon: str, biggest: int, bullet: str = ""):
        s = new_slide()
        header(s, number, heading, icon)
        lines = [glue(line, lang) for line in lines]
        room = CONTENT_W - 0.2 - (biggest * 1.1 / 72 if bullet else 0)
        size = fit_size(lines, room, 4.35, biggest, 13, gap=16)
        free = max(0.0, 4.25 - block_height(lines, room, size, gap=16))
        gap = round(16 + min(24.0, free * 72 / max(1, len(lines)) * 0.6))
        add_text(s, 1.0, 1.85, 11.3, 4.35, lines, size, fg, gap=gap, bullet=bullet)
        return s

    def add_thanks(slide):
        if thanks and labels["thanks"]:
            add_text(slide, 1.0, 6.3, 11.3, 0.6, [labels["thanks"]], 22, accent, bold=True, align=PP_ALIGN.CENTER)

    if end_facts:
        s = list_slide(total - int(bool(deck["quiz"])) - int(answers_slide), labels["facts"], end_facts,
                       "bulb", 24, bullet=accent)
        if not deck["quiz"]:
            add_thanks(s)

    # Контрольные вопросы и отдельный слайд с ответами
    if deck["quiz"]:
        questions = [f"{n}. {q['question']}" for n, q in enumerate(deck["quiz"], 1)]
        answers = [f"{n}. {q['answer']}" for n, q in enumerate(deck["quiz"], 1)]
        s = list_slide(total - int(answers_slide), labels["quiz"], questions, "question", 26)
        if answers_slide:
            add_thanks(list_slide(total, labels["answers"], answers, "bulb", 26))
        else:  # ответы только в заметках докладчика
            add_thanks(s)
            s.notes_slide.notes_text_frame.text = labels["answers"] + ":\n" + "\n".join(answers)

    out = io.BytesIO()
    prs.save(out)
    return out.getvalue()


# ───────────────────────── PDF для просмотра ─────────────────────────
# Просмотрщик на iPad/iPhone иногда зависает на «Загрузка…» в pptx, а PDF открывает сразу.
# Страницы рисуются прямо из готовой презентации, поэтому выглядят так же.

PX = 120          # пикселей на дюйм: слайд 13.333×7.5" → 1600×900
EMU = 914400      # единиц pptx в дюйме


def load_fonts() -> tuple[str, str] | None:
    """Шрифты для PDF. Если их нет в requirements.txt, бот ставит их сам."""
    for attempt in range(2):
        try:
            from font_roboto import Roboto, RobotoBold
            return Roboto, RobotoBold
        except ImportError:
            if attempt:
                break
            try:
                subprocess.run([sys.executable, "-m", "pip", "install", "fonts", "font-roboto"],
                               check=True, timeout=180)
                importlib.invalidate_caches()
            except Exception as exc:
                log.warning("Не удалось установить шрифты: %s", exc)
                break
    log.warning("Шрифтов нет: PDF отправляться не будет, pptx работает")
    return None


FONTS = load_fonts()


# шрифт Roboto не знает эти письменности (армянская, арабская, иероглифы…): PDF был бы из квадратиков
NO_PDF_CHARS = re.compile("[\u0530-\u1dff\u2e80-\U0010ffff]")


def draw_textbox(page: Image.Image, shape, box: tuple) -> None:
    x, y, w, h = box
    pad_x, pad_y = 0.1 * PX, 0.05 * PX
    rows = []  # [строка, шрифт, цвет, выравнивание, высота, отступ, маркер, цвет маркера]
    for para in shape.text_frame.paragraphs:
        if not para.runs:
            continue
        style = para.runs[0].font
        size = style.size.pt * PX / 72
        font = ImageFont.truetype(FONTS[1 if style.bold else 0], round(size))
        color = hex_rgb(str(style.color.rgb))
        indent, mark, mark_color = 0.0, "", color
        pPr = para._p.pPr
        if pPr is not None and pPr.find(qn("a:buChar")) is not None:
            indent = int(pPr.get("marL", "0")) * PX / EMU
            mark = pPr.find(qn("a:buChar")).get("char")
            picked = pPr.find(f"{qn('a:buClr')}/{qn('a:srgbClr')}")
            mark_color = hex_rgb(picked.get("val")) if picked is not None else color
        for n, line in enumerate(wrap_by(para.text, font.getlength, w - 2 * pad_x - indent)):
            rows.append([line, font, color, para.alignment, size * 1.2, indent, "" if n else mark, mark_color])
        if rows and para.space_after:
            rows[-1][4] += para.space_after.pt * PX / 72
    total = sum(row[4] for row in rows)
    anchor = shape.text_frame.vertical_anchor
    top = y + (max(0, (h - total) / 2) if anchor == MSO_ANCHOR.MIDDLE else pad_y)
    draw = ImageDraw.Draw(page)
    for line, font, color, align, height, indent, mark, mark_color in rows:
        length = font.getlength(line)
        if align == PP_ALIGN.CENTER:
            left = x + (w - length) / 2
        elif align == PP_ALIGN.RIGHT:
            left = x + w - pad_x - length
        else:
            left = x + pad_x + indent
        if mark:
            draw.text((x + pad_x, top), mark, font=font, fill=mark_color)
        draw.text((left, top), line, font=font, fill=color)
        top += height


def draw_shape(page: Image.Image, shape, box: tuple) -> None:
    x, y, w, h = box
    color = hex_rgb(str(shape.fill.fore_color.rgb))
    if shape.auto_shape_type == MSO_SHAPE.RECTANGLE:
        ImageDraw.Draw(page).rectangle([x, y, x + w, y + h], fill=color)
        return
    mask = Image.new("L", (w * 3, h * 3), 0)  # втрое крупнее: гладкие края
    pen = ImageDraw.Draw(mask)
    if shape.auto_shape_type == MSO_SHAPE.OVAL:
        pen.ellipse([0, 0, w * 3 - 1, h * 3 - 1], fill=255)
    else:
        pen.rounded_rectangle([0, 0, w * 3 - 1, h * 3 - 1], radius=shape.adjustments[0] * min(w, h) * 3, fill=255)
    page.paste(color, (x, y), mask.resize((w, h), Image.Resampling.LANCZOS))


def build_pdf(pptx_data: bytes) -> bytes | None:
    prs = Presentation(io.BytesIO(pptx_data))
    if any(NO_PDF_CHARS.search(shape.text_frame.text)
           for slide in prs.slides for shape in slide.shapes if shape.has_text_frame):
        log.info("PDF пропущен: в шрифте нет нужных букв")
        return None
    size = (round(prs.slide_width * PX / EMU), round(prs.slide_height * PX / EMU))
    # страницы пишем в файл по одной: все сразу занимают слишком много памяти для бесплатного Render
    folder = tempfile.TemporaryDirectory()
    path = Path(folder.name) / "deck.pdf"
    for n, slide in enumerate(prs.slides):
        page = Image.new("RGB", size, "white")
        for shape in slide.shapes:
            box = tuple(round(v * PX / EMU) for v in (shape.left, shape.top, shape.width, shape.height))
            x, y, w, h = box
            if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
                with Image.open(io.BytesIO(shape.image.blob)) as source:
                    image = source.convert("RGBA").resize((w, h), Image.Resampling.LANCZOS)
                    page.paste(image, (x, y), image)
            elif shape.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE:
                draw_shape(page, shape, box)
            elif shape.has_text_frame:
                draw_textbox(page, shape, box)
        page.save(path, "PDF", resolution=PX, quality=85, append=n > 0)
    data = path.read_bytes()
    folder.cleanup()
    return data


# ───────────────────────── Бот ─────────────────────────


def split_wishes(main: str) -> tuple[str, str]:
    """Отделяет просьбу о фактах и вопросах, написанную вместе с темой."""
    start = (r"[,;.]\s*|\s+(?=(?:и|та|а|также|також|с|со|з|із|зі|без|добавь|додай|with|without|and|add|"
             r"в конце|в кінці|наприкінці|интересн\w*|цікав\w*|спасибо|дякую)\b"
             r"|(?:контрольн\w*\s+)?(?:вопрос|запитан|питанн)\w*\s+(?:в конц|в кінц|наприкінц))")
    wish = (r"(?:(?:и|та|а|также|також|с|со|з|із|зі|with|and|в конце|в кінці|наприкінці|at the end)\s+)*"
            r"(?:(?:добавь|додай|add|без|without)\s+(?:\w+\s+)?(?:факт|fact)"
            r"|(?:интересн|цікав|interesting|fun)\w*\s+(?:факт|fact)"
            r"|(?:факт\w*|facts?)\s+(?:в конце|в кінці|наприкінці|at the end)"
            r"|(?:спасибо|дякую)\s+за\s+(?:внимание|увагу)"
            r"|(?:(?:добавь|додай|add|без|without|не надо|не нужн\w*|не треба)\s+)?(?:a\s+)?"
            r"(?:(?:контрольн|проверочн|перевірочн|review|control)\w*\s+)?"
            r"(?:вопрос\w*|запитан\w*|питанн\w*|питань|викторин\w*|вікторин\w*|тестом|тест(?=\s+в)|quiz|questions?)"
            r"(?=\s*(?:$|[,.;!]|в конц|в кінц|наприкінц|at the end|(?:и|с|і|та|з|and|with)\s+(?:ответ|відповід|answer)|"
            r"для\s+(?:детей|класса|проверки|дітей|класу|перевірки))))")
    for m in re.finditer(start, main, flags=re.I):
        head, tail = main[:m.start()], main[m.end():]
        if head.strip() and re.match(wish, tail, flags=re.I):
            return head, tail
    return main, ""


def parse_request(text: str, s: Settings) -> tuple[str, int, str]:
    """«Коты на 8 слайдов | коротко» → тема, число слайдов, пожелания."""
    main, _, inline = text[:MAX_TOPIC_LEN].partition("|")
    count = s.slides
    pattern = r"(?:\b(?:на|по)\s+)?\b(\d{1,2})\s*(?:слайд\w*|slides?)\b"
    match = re.search(pattern, main, flags=re.I)
    if match:
        count = int(match.group(1))
        main = main[:match.start()] + " " + main[match.end():]
    main, extra = split_wishes(main)
    topic = re.sub(r"\s+", " ", main).strip(" .,!?;:-")
    details = " | ".join(p for p in (s.details, extra.strip(), inline.strip()) if p)[:MAX_DETAILS_LEN]
    return topic, max(MIN_SLIDES, min(MAX_SLIDES, count)), details


def file_name(title: str) -> str:
    name = re.sub(r"[^\w-]+", "_", title).strip("_")[:50]
    return f"{name or 'presentation'}.pptx"


GREETING = (
    "👋 Привет! Я делаю презентации.\n\n"
    "📝 Просто напиши тему, например: Космос\n"
    "⚙️ Кнопками ниже выбери количество слайдов, язык, цвета, фон и фото.\n\n"
    "📚 Структура: вступление → основная часть → вывод.\n"
    "💡 Нужны факты? Напиши: Космос, в конце интересные факты\n"
    "❓ Нужны вопросы? Напиши: Космос | с вопросами в конце\n"
    "✅ Нужен слайд с ответами? Напиши: Космос | с вопросами и ответами\n"
    "🙏 Нужна благодарность? Напиши: Космос, спасибо за внимание\n"
    "🎯 Для кого? Добавь: для школы, для работы или для маленьких деток\n\n"
    "✏️ Чтобы изменить готовую: ответь на файл или напиши: поменяй …, добавь …, убери …\n\n"
    "Жду твою тему! 🚀"
)


def build_dispatcher(gemini: Gemini, store: Store) -> Dispatcher:
    dp = Dispatcher()
    awaiting: dict[int, str] = {}
    busy: set[int] = set()
    last: OrderedDict[int, dict] = OrderedDict()  # остання презентація (тільки MAX_REMEMBERED людей)
    slots = asyncio.Semaphore(MAX_PARALLEL)       # одновременные сборки: бережём память хостинга
    prompts = {
        "slides": f"Напиши число слайдов ({MIN_SLIDES}–{MAX_SLIDES}):",
        "lang": "Напиши язык:",
        "details": "Напиши пожелания для всех следующих презентаций (например: коротко, для школы):",
        "bg": "Что нарисовать на фоне? Например: собачки, космос, цветы. Или напиши «авто».",
        "mood": "Какие фото хочешь? Например: грустные, уютные, ностальгия. Или «авто».",
    }

    async def send(call):
        """Повторяет отправку, если Telegram на секунду недоступен: готовая работа не пропадает."""
        for attempt in range(3):
            try:
                return await call()
            except TelegramRetryAfter as exc:
                await asyncio.sleep(exc.retry_after + 1)
            except TelegramNetworkError:
                await asyncio.sleep(3 * (attempt + 1))
        return await call()

    @dp.errors()
    async def on_error(event: ErrorEvent):
        log.error("Необработанная ошибка: %s", event.exception, exc_info=event.exception)
        return True

    @dp.message(CommandStart())
    @dp.message(Command("help"))
    async def start(message: Message):
        uid = message.from_user.id
        awaiting.pop(uid, None)
        await message.answer(f"{GREETING}\n\nВерсия {VERSION}",
                             reply_markup=keyboard(store.get(uid)))

    @dp.message(Command("check"))
    async def check(message: Message):
        editor = "включён" if EDITOR else "выключен"
        await message.answer(f"Версия бота: {VERSION}\nИИ-редактор: {editor}\n{await check_pixabay()}")

    @dp.message(Command("cancel"))
    async def cancel(message: Message):
        awaiting.pop(message.from_user.id, None)
        await message.answer("Отменено. Отправь тему.")

    async def apply_value(message: Message, mode: str, text: str):
        """Сохраняет значение, которое человек ввёл текстом."""
        uid = message.from_user.id
        s = store.get(uid)
        if mode == "slides":
            number = re.search(r"\d+", text)
            if not number:
                awaiting[uid] = mode
                await message.answer(prompts[mode])
                return
            s.slides = max(MIN_SLIDES, min(MAX_SLIDES, int(number.group())))
            reply = f"Слайдов: {s.slides}"
        elif mode == "lang":
            aliases = {"ru": "русский", "uk": "українська украинский", "en": "english английский"}
            low = text.lower()
            s.lang = next((code for code, names in aliases.items() if low == code or low in names.split()),
                          text[:MAX_LANG_LEN])
            reply = "Язык сохранён."
        elif mode in ("bg", "mood"):
            value = "" if text.lower() in ("авто", "auto", "нет") else text[:MAX_LANG_LEN]
            if mode == "bg":
                s.background = value
                reply = "Фон сохранён."
            else:
                s.mood = find_mood(value) or value
                reply = "Настроение фото сохранено."
        else:
            s.details = text[:MAX_DETAILS_LEN]
            reply = "Пожелания сохранены и действуют на все презентации, пока не нажмёшь «🗑 Очистить». Теперь отправь тему."
        store.save()
        await message.answer(reply, reply_markup=keyboard(s))

    @dp.message(Command("slides", "lang", "details", "bg", "mood"))
    async def ask_value(message: Message):
        command, *rest = message.text.split(maxsplit=1)  # «/details» и текст с новой строки тоже
        value = rest[0] if rest else ""
        mode = command[1:].split("@")[0].lower()
        if value.strip():  # «/slides 8» сразу применяет значение
            awaiting.pop(message.from_user.id, None)
            await apply_value(message, mode, value.strip())
            return
        awaiting[message.from_user.id] = mode
        await message.answer(prompts[mode])

    async def show(callback: CallbackQuery, text: str, markup: InlineKeyboardMarkup):
        """Меняет то же самое сообщение, чтобы не засорять чат."""
        try:
            await callback.message.edit_text(text, reply_markup=markup)
        except (TelegramBadRequest, AttributeError):  # не изменилось или сообщение слишком старое
            pass

    @dp.callback_query(F.data.regexp(r"^(menu|slides|lang|details|color|bg|mood):"))
    async def buttons(callback: CallbackQuery):
        uid = callback.from_user.id
        kind, value = callback.data.split(":", 1)
        s = store.get(uid)
        try:
            await callback.answer()
        except TelegramBadRequest:
            pass  # кнопку нажали, пока бот перезапускался
        awaiting.pop(uid, None)
        if value in ("custom", "set"):
            awaiting[uid] = kind
            await callback.bot.send_message(callback.message.chat.id if callback.message else uid, prompts[kind])
            return
        if kind == "menu" and value != "main":
            await show(callback, *submenu(value, s))
            return
        if kind == "slides":
            s.slides = int(value)
        elif kind == "lang":
            s.lang = value
        elif kind == "details":
            s.details = ""
        elif kind == "color":
            s.theme = value if value in THEMES else ""
        elif kind == "bg":
            s.background = "" if value == "auto" else value
        elif kind == "mood":
            s.mood = "" if value == "auto" else value
        store.save()
        await show(callback, "Выбери параметры или отправь тему.", keyboard(s))

    @dp.message(F.text)
    async def text_message(message: Message):
        uid, text = message.from_user.id, message.text.strip()
        if text.startswith("/"):
            await message.answer("Такой команды нет. Отправь тему или /start.")
            return
        mode = awaiting.pop(uid, None)
        if mode:
            await apply_value(message, mode, text)
        else:
            await make_presentation(message, text, store.get(uid))

    @dp.message(F.chat.type == "private")
    async def not_text(message: Message):  # голосовые, фото, стикеры: раньше бот молчал
        await message.answer("Я понимаю только текст. Напиши тему презентации.")

    async def make_presentation(message: Message, text: str, s: Settings):
        uid = message.from_user.id
        if uid in busy:
            await message.answer("Уже собираю презентацию. Дождись завершения.")
            return
        prev = last.get(uid)
        reply = message.reply_to_message
        replied = bool(reply and reply.document and reply.from_user and reply.from_user.id == message.bot.id)
        wants_change = replied or is_change(text)
        if wants_change and not prev:
            if replied or re.search(DECK_WORDS, text.lower()):
                await message.answer("Я не помню прошлую презентацию (бот мог перезапуститься). "
                                     "Отправь тему заново вместе с пожеланиями.")
                return
            wants_change = False
        change = text[:1500] if wants_change else ""
        if change:
            topic = prev["topic"]
            details, count = merge_change(prev["details"], change, prev["count"])
        else:
            topic, count, details = parse_request(text, s)
        if not topic:
            await message.answer("Напиши тему презентации.")
            return
        busy.add(uid)
        lang_code, bg_wish, mood, color = s.lang, s.background, s.mood, s.theme  # фиксируем настройки
        status = None
        title = f"Собираю презентацию: {topic[:200]} (слайдов: {count})"

        async def progress(stage: str):
            try:
                await status.edit_text(f"{title}\n{stage}")
            except Exception:
                pass  # статус не важнее презентации

        async def heartbeat():
            while True:
                try:
                    await message.bot.send_chat_action(message.chat.id, "upload_document")
                except Exception:
                    pass
                await asyncio.sleep(5)

        async def build():
            deck = await generate_deck(gemini, topic, count, lang_code, details, bg_wish, mood, color,
                                       prev["raw"] if change else "", change, progress)
            await progress("🖼 Подбираю фон и фотографии…")
            picture = None
            if deck["background_query"]:
                picture = (await fetch_photos([deck["background_query"]], kind="illustration",
                                              size=(1600, 900)))[0]
            slides = deck["slides"]
            queries = [sl["image_query"] for sl in slides]
            queries += queries[1:2] or queries[:1]  # останнє фото для титулу
            need = [sl["layout"] != "cards" for sl in slides] + [True]
            new_photos = bool(re.search(r"фото|картин|зображен|изображен|photo", change, flags=re.I))
            # «поменяй фото на 3 слайде» меняет только это фото; слайд 1 = титульный
            numbers = {int(n) for n in re.findall(r"(?<!\d)\d{1,2}(?!\d)", change)} if new_photos else set()
            replace = {len(slides) if n == 1 else n - 2 for n in numbers} or set(range(len(queries)))
            old = list(prev["photos"]) if change else []
            photos, skip = [], set()
            for i, query in enumerate(queries):  # незмінні слайди зберігають свої фото
                found = next((item for item in old if item[0] == query and item[1]), None)
                if found:
                    old.remove(found)
                    if new_photos and i in replace:
                        skip.add(found[1])
                        found = None
                photos.append(found[1] if found else None)
            missing = [i for i, photo in enumerate(photos) if photo is None and need[i]]
            if missing:
                fetched = await fetch_photos([queries[i] for i in missing], deck["mood_word"],
                                             deck["mood"], bright=deck["bright"], skip=skip,
                                             chooser=lambda q, o: gemini.pick_photos(deck["title"], q, o, deck["color_hint"]))
                for i, photo in zip(missing, fetched):
                    photos[i] = photo
            deck["photo_cache"] = list(zip(queries, photos))
            await progress("📐 Рассчитываю каждый слайд и собираю файл…")
            data = await asyncio.to_thread(build_pptx, deck, photos, details, picture)
            pdf = None
            if FONTS:
                try:
                    pdf = await asyncio.to_thread(build_pdf, data)
                except Exception:
                    log.exception("PDF не получился, отправляю только pptx")
            return deck, photos, data, pdf

        beat = asyncio.create_task(heartbeat())
        try:
            status = await message.answer(f"{title}…")
            if slots.locked():
                await progress("⏳ В очереди: сейчас собираются другие презентации…")
            async with slots:
                deck, photos, data, pdf = await asyncio.wait_for(build(), BUILD_TIMEOUT)
            slides_total = 1 + len(deck["slides"]) + int(bool(deck["end_facts"])) + int(bool(deck["quiz"])) + int(bool(deck["quiz"]) and deck["answers_slide"])
            got = sum(p is not None for p in photos)
            checked = ("Текст проверен автоматически и ИИ-редактором" if deck["reviewed"] else
                       "⚠️ Вторая проверка не прошла: перепроверь факты и знаки" if not change else "Правка внесена")
            if pdf:
                await send(lambda: message.answer_document(
                    BufferedInputFile(pdf, filename=file_name(deck["title"])[:-5] + ".pdf"),
                    caption="PDF для просмотра: открывается сразу"))
            await send(lambda: message.answer_document(
                BufferedInputFile(data, filename=file_name(deck["title"])),
                caption=f"{deck['title']}\nСлайдов: {slides_total} · фото: {got}\n{checked}\n"
                        + ("Слайдов больше выбранного: вопросы и доп. слайды добавлены отдельно\n"
                           if slides_total > count else "")
                        + "Хочешь изменить? Ответь на этот файл или напиши: добавь слайд про … / поменяй фото"))
            last[uid] = {"topic": topic, "count": count, "details": details, "raw": deck["raw"],
                         "photos": deck["photo_cache"]}
            last.move_to_end(uid)
            while len(last) > MAX_REMEMBERED:
                last.popitem(last=False)
        except UserError as exc:
            await message.answer(str(exc))
        except asyncio.TimeoutError:
            await message.answer("Сборка заняла слишком много времени. Попробуй меньше слайдов.")
        except Exception:
            log.exception("Ошибка сборки")
            await message.answer("Не удалось собрать или отправить презентацию. Попробуй ещё раз.")
        finally:
            beat.cancel()
            busy.discard(uid)
            if status:
                try:
                    await status.delete()
                except Exception:
                    pass

    return dp


async def start_web_server() -> web.AppRunner:
    """Нужен хостингам вроде Render: они проверяют, что открыт порт."""
    app = web.Application()
    app.router.add_get("/", _ok)
    app.router.add_get("/health", _ok)
    runner = web.AppRunner(app, access_log=None)
    await runner.setup()
    await web.TCPSite(runner, "0.0.0.0", int(os.getenv("PORT") or 10000)).start()
    return runner


async def _ok(_: web.Request | None = None) -> web.Response:
    return web.Response(text="ok")


async def keep_awake() -> None:
    """Пингует свой же адрес, чтобы бесплатный Render не усыплял бота."""
    url = (os.getenv("RENDER_EXTERNAL_URL") or "").rstrip("/")  # Render задаёт сам
    if not url:
        log.warning("RENDER_EXTERNAL_URL не задан: самопинг выключен")
        return
    async with ClientSession(timeout=ClientTimeout(total=30)) as session:
        while True:
            await asyncio.sleep(600)
            try:
                async with session.get(f"{url}/health") as r:
                    log.info("Самопинг: %s", r.status)
            except Exception as exc:
                log.warning("Самопинг не удался: %s", type(exc).__name__)


async def main() -> None:
    missing = [n for n in ("BOT_TOKEN", "GEMINI_API_KEY") if not (os.getenv(n) or "").strip()]
    if missing:
        raise SystemExit(f"Не заданы переменные окружения: {', '.join(missing)}")
    if not PIXABAY_API_KEY and not PEXELS_API_KEY:
        log.warning("Нет ключей Pixabay/Pexels: фото будут только из Wikimedia")

    runner = await start_web_server()
    pinger = asyncio.create_task(keep_awake())
    bot = Bot(os.environ["BOT_TOKEN"].strip())
    gemini = Gemini(os.environ["GEMINI_API_KEY"].strip())
    await gemini.discover()
    dp = build_dispatcher(gemini, Store(SETTINGS_FILE))
    try:
        while True:
            try:
                await bot.delete_webhook(drop_pending_updates=False)
                await bot.set_my_commands([
                    BotCommand(command="start", description="Меню"),
                    BotCommand(command="slides", description="Число слайдов"),
                    BotCommand(command="lang", description="Язык"),
                    BotCommand(command="details", description="Пожелания"),
                    BotCommand(command="bg", description="Фон"),
                    BotCommand(command="mood", description="Настроение фото"),
                    BotCommand(command="check", description="Проверить фото"),
                    BotCommand(command="cancel", description="Отмена"),
                ])
                await dp.start_polling(bot, close_bot_session=False)
                break  # обычная остановка по SIGINT/SIGTERM
            except TelegramUnauthorizedError:
                raise SystemExit("Неверный BOT_TOKEN")
            except Exception:
                log.exception("Бот упал, перезапуск через 10 секунд")
                await asyncio.sleep(10)
    finally:
        pinger.cancel()
        await bot.session.close()
        await runner.cleanup()


if __name__ == "__main__":
    asyncio.run(main())
