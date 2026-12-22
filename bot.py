"""Telegram-бот, который делает презентации .pptx с помощью Gemini.

Переменные окружения:
  BOT_TOKEN        - токен от @BotFather (обязательно)
  GEMINI_API_KEY   - ключ из Google AI Studio (обязательно)
  PIXABAY_API_KEY  - ключ Pixabay для фото (желательно)
  PEXELS_API_KEY   - ключ Pexels (необязательно)
  GEMINI_MODEL     - основная модель (необязательно)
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
import time
import unicodedata
from dataclasses import asdict, dataclass
from pathlib import Path

from aiogram import Bot, Dispatcher, F
from aiogram.exceptions import TelegramBadRequest, TelegramUnauthorizedError
from aiogram.filters import Command, CommandStart
from aiogram.types import (
    BotCommand,
    BufferedInputFile,
    CallbackQuery,
    InlineKeyboardButton,
    InlineKeyboardMarkup,
    Message,
)
from aiohttp import ClientSession, ClientTimeout, web
from google import genai
from google.genai import types
from PIL import Image, ImageDraw, ImageEnhance, ImageFont, ImageOps
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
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

VERSION = "20"
MIN_SLIDES, MAX_SLIDES, DEFAULT_SLIDES = 2, 25, 6
MAX_TOPIC_LEN, MAX_DETAILS_LEN, MAX_LANG_LEN = 500, 700, 50
BUILD_TIMEOUT = 300  # секунд на всю сборку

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
    r"цвет[ыо]|квіт|flower": ["flower", "leaf", "sun"],
    r"природ|дерев|лес|ліс|nature|tree": ["tree", "leaf", "mountain", "sun"],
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
            self.data = {int(k): Settings(**v) for k, v in raw.items()}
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


class QuizItem(BaseModel):
    question: str
    answer: str


class DeckModel(BaseModel):
    title: str
    subtitle: str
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


async def ask_backup(prompt: str) -> dict | None:
    """Пробует запасные ИИ по очереди. None, если никто не ответил."""
    system = ("Answer with one JSON object only, matching this JSON schema: "
              + json.dumps(DeckModel.model_json_schema()))
    async with ClientSession(timeout=ClientTimeout(total=90)) as session:
        for env, url, models in BACKUPS:
            key = (os.getenv(env) or "").strip()
            if not key:
                continue
            for model in models:
                body = {"model": model, "response_format": {"type": "json_object"},
                        "messages": [{"role": "system", "content": system},
                                     {"role": "user", "content": prompt}]}
                if "groq.com" in url:
                    body["max_tokens"] = 6000  # у Groq маленький лимит токенов в минуту
                    if "gpt-oss" in model:
                        body["reasoning_effort"] = "low"
                try:
                    async with session.post(url, json=body,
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
        self.client = genai.Client(api_key=api_key, http_options=types.HttpOptions(timeout=120_000))
        self.sem = asyncio.Semaphore(2)

    async def discover(self) -> None:
        """Добавляет доступные модели в КОНЕЦ списка: запас, если старые отключат."""
        skip = ("image", "tts", "audio", "live", "embedding", "preview", "omni", "robotics", "computer")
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

    async def pick_photos(self, topic: str, queries: list[str], options: list[list[bytes]]) -> list[int]:
        """Выбирает номер подходящего фото для каждого слайда. Не вышло: останется первое."""
        parts = [f"Presentation topic: {topic!r}. For each slide choose the candidate photo that fits best "
                 "(no unrelated gadgets, screens, ads or big text). "
                 'Return JSON {"choices": [candidate number for each slide, in order]}.']
        for n, (query, photos) in enumerate(zip(queries, options), 1):
            parts.append(f"Slide {n}: {query}")
            for k, photo in enumerate(photos):
                small = io.BytesIO()
                with Image.open(io.BytesIO(photo)) as img:
                    img.resize((230, 200)).save(small, "JPEG", quality=70)
                parts += [f"candidate {k}:",
                          types.Part.from_bytes(data=small.getvalue(), mime_type="image/jpeg")]
        config = types.GenerateContentConfig(response_mime_type="application/json")
        for model in MODELS[:2]:
            try:
                async with self.sem:
                    resp = await asyncio.wait_for(self.client.aio.models.generate_content(
                        model=model, contents=parts, config=config), 25)
                picks = parse_json(resp.text or "").get("choices") or []
                return [p if isinstance(p, int) else 0 for p in picks]
            except Exception as exc:
                log.warning("Выбор фото (%s): %s", model, type(exc).__name__)
        return []

    async def ask(self, prompt: str) -> dict:
        try:
            return await self.ask_gemini(prompt)
        except UserError:
            result = await ask_backup(prompt)
            if result is None:
                raise
            return result

    async def ask_gemini(self, prompt: str) -> dict:
        config = types.GenerateContentConfig(
            response_mime_type="application/json",
            response_schema=DeckModel,
            max_output_tokens=32768,
        )
        errors: list[str] = []
        for model in MODELS:
            for attempt in range(2):
                try:
                    async with self.sem:
                        resp = await self.client.aio.models.generate_content(
                            model=model, contents=prompt, config=config)
                    return parse_json(resp.text or "")
                except Exception as exc:
                    text = str(exc)
                    log.warning("Gemini %s, попытка %d: %s", model, attempt + 1, text[:300])
                    errors.append(text)
                    if "API_KEY_INVALID" in text or "API key not valid" in text:
                        raise UserError("Ключ Gemini не работает. Проверь GEMINI_API_KEY.") from exc
                    if "403" in text or "404" in text or "429" in text:
                        break  # сразу следующая модель
                    await asyncio.sleep(2 * (attempt + 1))
        joined = " ".join(errors)
        if "429" in joined:
            raise UserError("Закончился лимит запросов Gemini. Подожди несколько минут или до завтра.")
        if "503" in joined or "UNAVAILABLE" in joined:
            raise UserError("Серверы Gemini перегружены. Попробуй через пару минут.")
        raise UserError("Gemini не смог ответить. Подробности в логах сервера.")


def clean(value, limit: int) -> str:
    text = re.sub(r"\s+", " ", str(value or "").replace("**", "")).strip()
    if len(text) <= limit:
        return text
    return text[:limit].rsplit(" ", 1)[0].rstrip(",;:-") + "…"


def normalize_slides(data: dict) -> list[dict]:
    result = []
    for s in data.get("slides") or []:
        if not isinstance(s, dict):
            continue
        bullets = [clean(re.sub(r"^\s*(?:[•\-*]|\d+[.)])\s+", "", str(b)), 190)
                   for b in s.get("bullets") or []]
        bullets = [b for b in bullets if b][:5]
        if not bullets:
            continue  # пустой слайд лучше запросить заново, чем показать заглушку
        result.append({
            "heading": clean(s.get("heading"), 90),
            "lead": clean(s.get("lead"), 180),
            "bullets": bullets,
            "fact": clean(s.get("fact"), 190),
            "image_query": clean(s.get("image_query"), 60),
        })
    return result


def wants_quiz(details: str, topic: str = "") -> bool:
    """Вопросы в конце только по просьбе."""
    low = details.lower()
    if re.search(r"(\bбез|\bне надо|\bне нужн\w*|\bне треба|\bне потрібн\w*|\bне пиши|\bне делай|"
                 r"\bне добавляй|\bno)\s+(\w+\s+)?(вопрос|тест|запитан|питан|викторин|вікторин|quiz|question)", low):
        return False
    asked = r"вопрос|запитан|питанн|\bтест|викторин|вікторин|quiz|question"
    in_topic = r"(с вопросами|з запитаннями|з питаннями|вопросы в конце|запитання в кінці)"
    return bool(re.search(asked, low) or re.search(in_topic, topic.lower()))


def wants_thanks(details: str) -> bool:
    """«Спасибо за внимание» только по просьбе."""
    low = details.lower()
    if re.search(r"(без|не надо|не нужно|не треба|no)\s+(спасибо|благодарност|подяк|дякую|thank)", low):
        return False
    return bool(re.search(r"спасибо|дякую|увагу|за внимание|thank|danke", low))


def wants_answers(details: str) -> bool:
    """Отдельный слайд с ответами только по просьбе."""
    low = details.lower()
    if re.search(r"(без|не надо|не нужн\w*|не треба|no)\s+(ответ|відповід|answer)", low):
        return False
    return bool(re.search(r"ответ|відповід|answer", low))


# для кого презентация: проверяем по порядку
AUDIENCES = (
    ("kids", r"для\s+(маленьк|малюк|малыш|малят|діточ|діток|деток|дітей|детей|дошкіл|дошколь|"
             r"перш\w+\s+клас|перв\w+\s+класс|[1-4][\s-]*(го\s+|х\s+)?клас)|садоч|детск\w+\s+сад|for (little )?kids"),
    ("work", r"для\s+(роботи|работы|офіс|офис)|на\s+(роботу|работу|роботі|работе)\b|нарад|совещани|for work"),
    ("school", r"школ|шкіл|урок|\bклас(с)?(і|у|е|а|и|ы|ом|ів|ов)?\b|універ|универ|інститут|институт|коледж|колледж|school"),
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
CHANGE_WORDS = (r"^\s*(поменя|помін|измени|зміни|передела|перероби|переделай|исправ|виправ|добав|додай|дописа|"
                r"допиши|убери|прибери|удали|видали|замени|заміни|сократи|скороти|change|add|remove|replace|"
                r"(сделай|зроби)(?!\s+(\w+\s+)?презентац))")
TOPICS_OF_WISH = (r"факт", r"вопрос|запитан|питан|тест|вікторин|викторин", r"спасибо|дякую|подяк",
                  r"ответ|відповід", r"голуб|блакит|син(ий|яя|юю|ій)|бордо|фиолет|фіолет|бирюз|бірюз|коричн|бежев|тёмн|темн|зел[её]н|розов|рожев|оранж|тепл|светл|світл|ярк|яскрав",
                  r"фон|малюнк|рисунк", r"школ|клас|робот|работ|деток|діток|дітей|детей")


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
    number = re.search(r"(\d{1,2})\s*(слайд|slide)", change, flags=re.I)
    if number:
        count = int(number.group(1))
    else:
        low = change.lower()
        if re.search(r"(добав|додай|add)[^.,;]*(слайд|slide)", low):
            count += 1
        elif re.search(r"(убери|прибери|удали|видали|remove)[^.,;]*(слайд|slide)", low):
            count -= 1
        else:  # новий слайд із фактами чи питаннями не забирає місце в основної частини
            old = " | ".join(part for part in old_details.split(" | ") if part)
            count += int(facts_mode(details) == "end") - int(facts_mode(old) == "end")
            count += int(wants_quiz(details)) - int(wants_quiz(old))
    return details, max(MIN_SLIDES, min(MAX_SLIDES, count))


def facts_mode(details: str) -> str:
    """"" = без фактов, "slides" = на слайдах, "end" = отдельным слайдом в конце."""
    low = details.lower()
    if not re.search(r"факт(?!ор)|\bfacts?\b", low):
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
    return f"""You write school-quality, engaging presentations.
Topic (may be written in any language, may contain typos): {json.dumps(topic, ensure_ascii=False)}
Wishes of the user: {json.dumps(details or "none", ensure_ascii=False)}

Write ALL visible text in {lang}. Translate the topic if needed and give it a natural title.
If the topic contains a false premise, correct it instead of repeating it.
Return JSON with:
- title, subtitle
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
  the middle ones are the main part in logical order, the LAST is the conclusion: its bullets sum up what we learned
  from the main part, with no new information. Never put anything after the conclusion.
  Each: heading (max 7 words), lead (1 sentence), bullets (3-4 full informative sentences, max 20 words each),
  fact ({"1 surprising true fact, max 22 words" if facts else "empty string, no facts anywhere"}), image_query (2-3 ENGLISH words for a stock photo search).
- quiz: {"4 questions with short answers, based on the slides, in the style the user asked for (e.g. logic questions)" if quiz else "empty list"}
- quiz_heading, fact_label, answers_label, thanks: short labels in {lang}.
- intro_label ("Introduction"), conclusion_label ("Conclusion: what we learned"), facts_label ("Fun facts"), in {lang}.
Audience and style (this overrides the bullet counts and lengths above):
{AUDIENCE_PROMPTS[find_audience(topic + " | " + details)]}
image_query rules: show the OBJECT or PLACE the slide is about (for example "football ball grass",
"game controller desk"). Never ask for portraits or random people. For the introduction and conclusion
use the main subjects of the presentation, not words like "hobby" or "summary".
Avoid empty general phrases: on every main slide at least one bullet gives a concrete, everyday example.
image_query must name things a camera can see, never abstract words like "management" or "strategy".
Do not overstate effects: write that something often helps, not that it always does.
The conclusion sums up briefly in new words instead of copying earlier bullets.
For feelings or other abstract topics, image_query names calm scenes (forest path, notebook pen, sunrise),
never laptops or phones unless the slide is about them.
Use only facts you are sure about. No markdown. Pictures and layout are handled by the program,
so never mention design wishes in the text."""


async def generate_deck(gemini: Gemini, topic: str, total: int, lang_code: str, details: str,
                        background: str = "", mood: str = "", color: str = "",
                        previous: str = "", change: str = "") -> dict:
    lang = lang_info(lang_code)
    quiz_on = total >= 3 and wants_quiz(details, topic)
    facts = facts_mode(details)
    # минус титульный и слайды в конце; вступление, основная часть и вывод есть всегда
    answers_on = quiz_on and wants_answers(details)
    count = max(total - 1 - int(quiz_on) - int(answers_on) - int(facts == "end"), min(3, total - 1))

    mood = mood or find_mood(details)
    prompt = build_prompt(topic, count, lang["prompt"], details, quiz_on,
                          background, MOODS[mood][1] if mood in MOODS else mood, bool(facts))
    if change:
        prompt += f"""
This is a REVISION of an existing presentation. Previous version: {previous}
The user now asks: {json.dumps(change, ensure_ascii=False)}
Apply exactly this change and include any information the user gives about it. Keep all other titles,
sentences, image_query values, calm_color and calm_style word for word."""
    data = await gemini.ask(prompt)
    slides = normalize_slides(data)

    if len(slides) < count:  # одна повторная попытка, и берём лучший вариант
        log.info("Получено %d слайдов из %d, прошу ещё раз", len(slides), count)
        try:
            second = await gemini.ask(prompt)
        except UserError:
            if not slides:
                raise
            second = {}
        second_slides = normalize_slides(second)
        if len(second_slides) > len(slides):
            data, slides = second, second_slides
    if not slides:
        raise UserError("Gemini вернул пустой ответ. Попробуй сформулировать тему по-другому.")

    quiz = []
    if quiz_on:
        for item in data.get("quiz") or []:
            if isinstance(item, dict) and clean(item.get("question"), 160):
                quiz.append({"question": clean(item["question"], 160), "answer": clean(item.get("answer"), 160)})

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
    audience = find_audience(topic + " | " + details)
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
    if (strict or theme == "business") and theme not in ("dark", "bright") and not background and not drawings:
        named = next((c for c, words in CALM_WORDS.items() if re.search(words, colors_low)), "")
        chosen = color if color in THEMES else (theme if explicit else "")
        number = zlib.crc32(topic.encode())  # запас, если ИИ не назвал цвет или стиль
        calm = (CALM.get(named) or CALM.get(CALM_FROM_THEME.get(chosen, ""))
                or calm_accent(str(data.get("calm_color") or ""))
                or list(CALM.values())[number % len(CALM)])
        calm_style = str(data.get("calm_style") or "").lower()
        if calm_style not in CALM_STYLES:
            calm_style = CALM_STYLES[number % len(CALM_STYLES)]
    plain = strict and theme == "dark" and not background and not drawings

    icons = [i for i in data.get("icons") or [] if i in ICONS] or ["star", "book", "bulb", "pencil"]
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

    slides = slides[:count]
    end_facts = []
    if facts == "end":
        end_facts = [sl["fact"] for sl in slides if sl["fact"]][:5]
    if facts != "slides":
        for sl in slides:
            sl["fact"] = ""
    if len(slides) > 1:
        slides[0]["heading"] = lang["intro"] or clean(data.get("intro_label"), 40) or "Introduction"
        slides[-1]["heading"] = lang["conclusion"] or clean(data.get("conclusion_label"), 60) or "Conclusion"

    return {
        "end_facts": end_facts,
        "raw": json.dumps({k: data.get(k) for k in ("title", "subtitle", "slides", "quiz", "calm_color", "calm_style")},
                          ensure_ascii=False)[:20000],
        "answers_slide": answers_on,
        "bright": bright,
        "plain": plain,
        "calm": calm,
        "calm_style": calm_style,
        "background_query": background_query,
        "mood": mood,
        "mood_word": MOODS[mood][1] if mood in MOODS else clean(data.get("photo_mood"), 30),
        "title": clean(data.get("title") or topic, 100),
        "subtitle": clean(data.get("subtitle"), 160),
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


def make_calm_background(color: str, style: str) -> bytes:
    """Сдержанный фон в одном из трёх оформлений, украшения не залезают на текст и фото."""
    bg, accent, soft, _ = (hex_rgb(c) for c in calm_palette(color))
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


def prepare_photo(raw: bytes, mood: str = "", size=(690, 600), bright: bool = False) -> bytes | None:
    """Обрезает фото ровно под рамку на слайде (без растягивания)."""
    try:
        with Image.open(io.BytesIO(raw)) as img:
            if img.width < 320 or img.height < 220 or img.width * img.height > 40_000_000:
                return None
            fitted = ImageOps.fit(ImageOps.exif_transpose(img).convert("RGB"), size)
            if mood == "retro":  # сепия, как на старых снимках
                sepia = ImageOps.colorize(ImageOps.grayscale(fitted), "#2b1d0e", "#f5e6c8")
                # вместе с "яркими цветами" сепия только лёгкая
                fitted = Image.blend(fitted, sepia, 0.35 if bright else 1.0)
            elif mood == "sad":  # приглушённые цвета
                fitted = ImageEnhance.Color(fitted).enhance(0.35)
            if bright:
                fitted = ImageEnhance.Color(fitted).enhance(1.35)
            out = io.BytesIO()
            fitted.save(out, "JPEG", quality=80, optimize=True)
            return out.getvalue()
    except Exception:
        return None


async def fetch_photos(queries: list[str], mood_word: str = "", mood: str = "",
                       kind: str = "photo", size=(690, 600),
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
                            raw = await r.read()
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

    picks: dict[int, int] = {}
    if chooser and any(len(found) > 1 for found in options):
        filled = [i for i, found in enumerate(options) if found]
        chosen = await chooser([queries[i] for i in filled], [options[i] for i in filled])
        picks = dict(zip(filled, chosen))
    return [found[picks.get(i, 0) if 0 <= picks.get(i, 0) < len(found) else 0] if found else None
            for i, found in enumerate(options)]


# ───────────────────────── Сборка pptx ─────────────────────────


def fit_size(texts: list[str], width: float, height: float, biggest: int, smallest: int,
             gap: int = 0) -> int:
    """Подбирает кегль, чтобы текст не вылезал за рамку (ширина и высота в дюймах)."""
    for size in range(biggest, smallest - 1, -1):
        per_line = width * 72 / size
        total = 0.0
        for text in texts:
            units = sum(1.0 if unicodedata.east_asian_width(ch) in "WF" else 0.55 for ch in text)
            total += math.ceil(units / (per_line * 0.95) or 1) * size * 1.2 + gap
        if total <= height * 72:
            return size
    return smallest


def add_text(slide, x, y, w, h, texts, size, color, bold=False, italic=False,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, gap=0):
    frame = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h)).text_frame
    frame.word_wrap = True
    frame.vertical_anchor = anchor
    for i, text in enumerate(texts):
        para = frame.paragraphs[0] if i == 0 else frame.add_paragraph()
        para.alignment = align
        para.space_after = Pt(gap)
        run = para.add_run()
        # управляющие символы ломают XML презентации
        run.text = re.sub(r"[\x00-\x08\x0b-\x1f\ud800-\udfff\ufffe\uffff]", "", text)
        run.font.size = Pt(size)
        run.font.bold = bold
        run.font.italic = italic
        run.font.name = "Arial"
        run.font.color.rgb = RGBColor.from_string(color)


def add_box(slide, x, y, w, h, color):
    shape = slide.shapes.add_shape(1, Inches(x), Inches(y), Inches(w), Inches(h))
    shape.fill.solid()
    shape.fill.fore_color.rgb = RGBColor.from_string(color)
    shape.line.fill.background()


def build_pptx(deck: dict, photos: list[bytes | None], details: str,
               background: bytes | None = None) -> bytes:
    theme, labels = deck["theme"], deck["labels"]
    _, _, accent, fg, muted, fact_bg = THEMES[theme]
    calm = deck.get("calm")
    if calm:
        _, accent, _, fact_bg = calm_palette(calm)
        fg, muted = THEMES["business"][3:5]
    thanks = wants_thanks(details)

    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    end_facts = deck.get("end_facts") or []
    answers_slide = bool(deck["quiz"]) and deck.get("answers_slide", False)
    total = 1 + len(deck["slides"]) + int(bool(end_facts)) + int(bool(deck["quiz"])) + int(answers_slide)
    seed = random.randrange(10**6)

    backgrounds: dict[tuple, bytes] = {}

    def new_slide(card=(0.55, 0.4, 12.78, 7.1)):
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        if deck.get("plain"):  # ровный фон без рисунков (прямоугольник виден и в PDF)
            add_box(slide, 0, 0, 13.333, 7.5, THEMES[theme][0])
            return slide
        key = ("calm",) if calm else card
        if key not in backgrounds:
            backgrounds[key] = (make_calm_background(calm, deck.get("calm_style", "side")) if calm else
                                make_background(theme, deck["icons"], seed, card, background))
        picture = backgrounds[key]
        slide.shapes.add_picture(io.BytesIO(picture), 0, 0, prs.slide_width, prs.slide_height)
        return slide

    # Титульный слайд
    s = new_slide((0.9, 1.3, 12.4, 6.2))
    add_box(s, 1.5, 1.9, 1.5, 0.1, accent)
    count = len(deck["slides"])
    cover = photos[count] if len(photos) > count else None
    wide = 6.1 if cover else 10.5
    add_text(s, 1.4, 2.15, wide, 2.3, [deck["title"]],
             fit_size([deck["title"]], wide - 0.2, 2.2, 48, 24), fg, bold=True, anchor=MSO_ANCHOR.MIDDLE)
    if deck["subtitle"]:
        add_text(s, 1.4, 4.6, wide, 1.2, [deck["subtitle"]],
                 fit_size([deck["subtitle"]], wide - 0.2, 1.1, 22, 14), muted)
    if cover:
        s.shapes.add_picture(io.BytesIO(cover), Inches(7.7), Inches(1.8), Inches(4.5), Inches(3.91))

    def header(slide, number: int, heading: str):
        add_box(slide, 0.95, 0.72, 0.12, 0.72, accent)
        add_text(slide, 1.2, 0.62, 9.9, 0.95, [heading],
                 fit_size([heading], 9.7, 0.85, 30, 20), fg, bold=True, anchor=MSO_ANCHOR.MIDDLE)
        add_text(slide, 11.3, 0.72, 1.15, 0.5, [f"{number}/{total}"], 16, muted, align=PP_ALIGN.RIGHT)

    for i, item in enumerate(deck["slides"]):
        number = i + 2
        s = new_slide()
        header(s, number, item["heading"] or deck["title"])
        photo = photos[i] if i < len(photos) else None
        width = 6.6 if photo else 11.3
        y = 1.7
        if item["lead"]:
            add_text(s, 0.95, y, width, 0.85, [item["lead"]],
                     fit_size([item["lead"]], width - 0.2, 0.75, 20, 13), muted, italic=True)
            y += 0.95
        last_thanks = thanks and not deck["quiz"] and not end_facts and i == len(deck["slides"]) - 1
        bottom = 5.55 if item["fact"] or last_thanks else 6.8
        bullets = [f"• {b}" for b in item["bullets"]]
        add_text(s, 0.95, y, width, bottom - y, bullets,
                 fit_size(bullets, width - 0.2, bottom - y - 0.1, 28, 12, gap=14), fg, gap=14)
        if photo:
            s.shapes.add_picture(io.BytesIO(photo), Inches(7.85), Inches(1.75), Inches(4.5), Inches(3.91))
        if item["fact"]:
            fact = f"{labels['fact']}: {item['fact']}"
            add_box(s, 0.95, 5.8, 11.45, 0.85, fact_bg)
            add_text(s, 1.1, 5.82, 11.15, 0.8, [fact], fit_size([fact], 10.9, 0.7, 17, 12), fg,
                     bold=True, anchor=MSO_ANCHOR.MIDDLE)
        if last_thanks:
            add_text(s, 0.95, 6.65, 11.45, 0.4, [labels["thanks"]], 16, accent, bold=True, align=PP_ALIGN.CENTER)

    if end_facts:
        s = new_slide()
        header(s, total - int(bool(deck["quiz"])) - int(answers_slide), labels["facts"])
        lines = [f"• {f}" for f in end_facts]
        add_text(s, 1.0, 1.9, 11.3, 4.2, lines, fit_size(lines, 11.1, 4.0, 24, 14, gap=16), fg, gap=16)
        if thanks and labels["thanks"] and not deck["quiz"]:
            add_text(s, 1.0, 6.25, 11.3, 0.6, [labels["thanks"]], 22, accent, bold=True, align=PP_ALIGN.CENTER)

    # Контрольные вопросы и отдельный слайд с ответами
    if deck["quiz"]:
        s = new_slide()
        header(s, total - int(answers_slide), labels["quiz"])
        questions = [f"{n}. {q['question']}" for n, q in enumerate(deck["quiz"], 1)]
        add_text(s, 1.0, 1.9, 11.3, 4.2, questions,
                 fit_size(questions, 11.1, 4.0, 26, 15, gap=18), fg, gap=18)

        if answers_slide:
            s = new_slide()
            header(s, total, labels["answers"])
            answers = [f"{n}. {q['answer']}" for n, q in enumerate(deck["quiz"], 1)]
            add_text(s, 1.0, 1.9, 11.3, 4.2, answers,
                     fit_size(answers, 11.1, 4.0, 26, 15, gap=18), fg, gap=18)
            if thanks and labels["thanks"]:
                add_text(s, 1.0, 6.25, 11.3, 0.6, [labels["thanks"]], 22, accent, bold=True, align=PP_ALIGN.CENTER)
        else:  # ответы только в заметках докладчика
            if thanks and labels["thanks"]:
                add_text(s, 1.0, 6.25, 11.3, 0.6, [labels["thanks"]], 22, accent, bold=True, align=PP_ALIGN.CENTER)
            s.notes_slide.notes_text_frame.text = labels["answers"] + ":\n" + "\n".join(
                f"{n}. {q['answer']}" for n, q in enumerate(deck["quiz"], 1))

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


def wrap_text(text: str, font: ImageFont.FreeTypeFont, width: float) -> list[str]:
    lines, line = [], ""
    for word in text.split():
        candidate = f"{line} {word}".strip()
        if font.getlength(candidate) <= width:
            line = candidate
            continue
        if line:
            lines.append(line)
        line = word
        while len(line) > 1 and font.getlength(line) > width:  # очень длинное слово режем
            cut = len(line) - 1
            while cut > 1 and font.getlength(line[:cut]) > width:
                cut -= 1
            lines.append(line[:cut])
            line = line[cut:]
    return lines + [line] if line else lines


def draw_textbox(page: Image.Image, shape, box: tuple) -> None:
    x, y, w, h = box
    pad_x, pad_y = 0.1 * PX, 0.05 * PX
    rows = []  # (строка, шрифт, цвет, выравнивание, высота)
    for para in shape.text_frame.paragraphs:
        if not para.runs:
            continue
        style = para.runs[0].font
        size = style.size.pt * PX / 72
        font = ImageFont.truetype(FONTS[1 if style.bold else 0], round(size))
        color = hex_rgb(str(style.color.rgb))
        for line in wrap_text(para.text, font, w - 2 * pad_x):
            rows.append([line, font, color, para.alignment, size * 1.2])
        if rows and para.space_after:
            rows[-1][4] += para.space_after.pt * PX / 72
    total = sum(row[4] for row in rows)
    anchor = shape.text_frame.vertical_anchor
    top = y + (max(0, (h - total) / 2) if anchor == MSO_ANCHOR.MIDDLE else pad_y)
    draw = ImageDraw.Draw(page)
    for line, font, color, align, height in rows:
        length = font.getlength(line)
        if align == PP_ALIGN.CENTER:
            left = x + (w - length) / 2
        elif align == PP_ALIGN.RIGHT:
            left = x + w - pad_x - length
        else:
            left = x + pad_x
        draw.text((left, top), line, font=font, fill=color)
        top += height


def build_pdf(pptx_data: bytes) -> bytes:
    prs = Presentation(io.BytesIO(pptx_data))
    size = (round(prs.slide_width * PX / EMU), round(prs.slide_height * PX / EMU))
    pages = []
    for slide in prs.slides:
        page = Image.new("RGB", size, "white")
        for shape in slide.shapes:
            box = tuple(round(v * PX / EMU) for v in (shape.left, shape.top, shape.width, shape.height))
            x, y, w, h = box
            if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
                with Image.open(io.BytesIO(shape.image.blob)) as picture:
                    page.paste(picture.convert("RGB").resize((w, h), Image.Resampling.LANCZOS), (x, y))
            elif shape.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE:
                ImageDraw.Draw(page).rectangle([x, y, x + w, y + h],
                                               fill=hex_rgb(str(shape.fill.fore_color.rgb)))
            elif shape.has_text_frame:
                draw_textbox(page, shape, box)
        pages.append(page)
    out = io.BytesIO()
    pages[0].save(out, "PDF", save_all=True, append_images=pages[1:], resolution=PX, quality=85)
    return out.getvalue()


# ───────────────────────── Бот ─────────────────────────


def split_wishes(main: str) -> tuple[str, str]:
    """Отделяет просьбу о фактах, написанную вместе с темой."""
    start = (r"[,;.]\s*|\s+(?=(?:и|та|а|также|також|с|со|з|із|зі|без|добавь|додай|with|without|and|add|"
             r"в конце|в кінці|наприкінці|интересн\w*|цікав\w*|спасибо|дякую)\b)")
    wish = (r"(?:(?:и|та|а|также|також|с|со|з|із|зі|with|and|в конце|в кінці|наприкінці|at the end)\s+)*"
            r"(?:(?:добавь|додай|add|без|without)\s+(?:\w+\s+)?(?:факт|fact)"
            r"|(?:интересн|цікав|interesting|fun)\w*\s+(?:факт|fact)"
            r"|(?:факт\w*|facts?)\s+(?:в конце|в кінці|наприкінці|at the end)"
            r"|(?:спасибо|дякую)\s+за\s+(?:внимание|увагу))")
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
    "✏️ После отправки можно написать: поменяй …, добавь …, убери …\n\n"
    "Жду твою тему! 🚀"
)


def build_dispatcher(gemini: Gemini, store: Store) -> Dispatcher:
    dp = Dispatcher()
    awaiting: dict[int, str] = {}
    busy: set[int] = set()
    last: dict[int, dict] = {}  # остання презентація кожного користувача
    prompts = {
        "slides": f"Напиши число слайдов ({MIN_SLIDES}–{MAX_SLIDES}):",
        "lang": "Напиши язык:",
        "details": "Напиши пожелания (например: интересно, с вопросами в конце):",
        "bg": "Что нарисовать на фоне? Например: собачки, космос, цветы. Или напиши «авто».",
        "mood": "Какие фото хочешь? Например: грустные, уютные, ностальгия. Или «авто».",
    }

    @dp.message(CommandStart())
    @dp.message(Command("help"))
    async def start(message: Message):
        uid = message.from_user.id
        awaiting.pop(uid, None)
        await message.answer(f"{GREETING}\n\nВерсия {VERSION}",
                             reply_markup=keyboard(store.get(uid)))

    @dp.message(Command("check"))
    async def check(message: Message):
        await message.answer(f"Версия бота: {VERSION}\n{await check_pixabay()}")

    @dp.message(Command("cancel"))
    async def cancel(message: Message):
        awaiting.pop(message.from_user.id, None)
        await message.answer("Отменено. Отправь тему.")

    @dp.message(Command("slides", "lang", "details", "bg", "mood"))
    async def ask_value(message: Message):
        mode = message.text.split()[0][1:].split("@")[0].lower()
        awaiting[message.from_user.id] = mode
        await message.answer(prompts[mode])

    async def show(callback: CallbackQuery, text: str, markup: InlineKeyboardMarkup):
        """Меняет то же самое сообщение, чтобы не засорять чат."""
        try:
            await callback.message.edit_text(text, reply_markup=markup)
        except TelegramBadRequest:
            pass  # ничего не изменилось

    @dp.callback_query(F.data.regexp(r"^(menu|slides|lang|details|color|bg|mood):"))
    async def buttons(callback: CallbackQuery):
        uid = callback.from_user.id
        kind, value = callback.data.split(":", 1)
        s = store.get(uid)
        await callback.answer()
        awaiting.pop(uid, None)
        if value in ("custom", "set"):
            awaiting[uid] = kind
            await callback.message.answer(prompts[kind])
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
        s = store.get(uid)
        mode = awaiting.pop(uid, None)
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
        elif mode == "details":
            s.details = text[:MAX_DETAILS_LEN]
            reply = "Пожелания сохранены. Теперь отправь тему."
        else:
            await make_presentation(message, text, s)
            return
        store.save()
        await message.answer(reply, reply_markup=keyboard(s))

    async def make_presentation(message: Message, text: str, s: Settings):
        uid = message.from_user.id
        prev = last.get(uid)
        change = text[:1500] if prev and re.match(CHANGE_WORDS, text, flags=re.I) else ""
        if change:
            topic = prev["topic"]
            details, count = merge_change(prev["details"], change, prev["count"])
        else:
            topic, count, details = parse_request(text, s)
        if not topic:
            await message.answer("Напиши тему презентации.")
            return
        if uid in busy:
            await message.answer("Уже собираю презентацию. Дождись завершения.")
            return
        busy.add(uid)
        lang_code, bg_wish, mood, color = s.lang, s.background, s.mood, s.theme  # фиксируем настройки
        status = None

        async def heartbeat():
            while True:
                try:
                    await message.bot.send_chat_action(message.chat.id, "upload_document")
                except Exception:
                    pass
                await asyncio.sleep(5)

        async def build():
            deck = await generate_deck(gemini, topic, count, lang_code, details, bg_wish, mood, color,
                                       prev["raw"] if change else "", change)
            picture = None
            if deck["background_query"]:
                picture = (await fetch_photos([deck["background_query"]], kind="illustration",
                                              size=(1600, 900)))[0]
            queries = [sl["image_query"] for sl in deck["slides"]]
            queries += queries[1:2] or queries[:1]  # останнє фото для титулу
            new_photos = bool(re.search(r"фото|картин|зображен|изображен|photo", change, flags=re.I))
            old = list(prev["photos"]) if change and not new_photos else []
            photos = []
            for query in queries:  # незмінні слайди зберігають свої фото
                found = next((item for item in old if item[0] == query and item[1]), None)
                if found:
                    old.remove(found)
                photos.append(found[1] if found else None)
            missing = [i for i, photo in enumerate(photos) if photo is None]
            if missing:
                skip = {item[1] for item in prev["photos"]} if new_photos and prev else set()
                fetched = await fetch_photos([queries[i] for i in missing], deck["mood_word"],
                                             deck["mood"], bright=deck["bright"], skip=skip,
                                             chooser=lambda q, o: gemini.pick_photos(deck["title"], q, o))
                for i, photo in zip(missing, fetched):
                    photos[i] = photo
            deck["photo_cache"] = list(zip(queries, photos))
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
            status = await message.answer(f"Собираю презентацию: {topic[:200]} (слайдов: {count})…")
            deck, photos, data, pdf = await asyncio.wait_for(build(), BUILD_TIMEOUT)
            slides_total = 1 + len(deck["slides"]) + int(bool(deck["end_facts"])) + int(bool(deck["quiz"])) + int(bool(deck["quiz"]) and deck["answers_slide"])
            got = sum(p is not None for p in photos)
            if pdf:
                await message.answer_document(
                    BufferedInputFile(pdf, filename=file_name(deck["title"])[:-5] + ".pdf"),
                    caption="PDF для просмотра: открывается сразу")
            await message.answer_document(
                BufferedInputFile(data, filename=file_name(deck["title"])),
                caption=f"{deck['title']}\nСлайдов: {slides_total} · фото: {got}\n"
                        + ("Слайдов больше выбранного: вопросы и доп. слайды добавлены отдельно\n"
                           if slides_total > count else "")
                        + "Хочешь изменить? Напиши, например: добавь слайд про … / поменяй фото / убери факты")
            last[uid] = {"topic": topic, "count": count, "details": details, "raw": deck["raw"],
                         "photos": deck["photo_cache"]}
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
                except TelegramBadRequest:
                    pass

    return dp


async def start_web_server() -> web.AppRunner:
    """Нужен хостингам вроде Render: они проверяют, что открыт порт."""
    app = web.Application()
    app.router.add_get("/", lambda _: _ok())
    app.router.add_get("/health", lambda _: _ok())
    runner = web.AppRunner(app, access_log=None)
    await runner.setup()
    await web.TCPSite(runner, "0.0.0.0", int(os.getenv("PORT") or 10000)).start()
    return runner


async def _ok() -> web.Response:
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
