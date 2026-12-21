import asyncio
import io
import json
import logging
import os
import re
import sys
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
from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.util import Inches, Pt

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)s | %(name)s | %(message)s",
    stream=sys.stdout,
)
logger = logging.getLogger("pptx-bot")

MODEL_NAME = "gemini-3.5-flash-lite"
DEFAULT_SLIDES = 6
DEFAULT_LANG = "ru"
MIN_SLIDES = 4
MAX_SLIDES = 12

LANG_META: dict[str, dict[str, str]] = {
    "uk": {
        "flag": "🇺🇦",
        "name": "Українська",
        "prompt_lang": "українською мовою",
        "default_title": "Презентація",
        "default_subtitle": "Ключові ідеї, приклади та факти",
        "default_bullet": "Ключові деталі та приклади за темою.",
        "fact_label": "Цікавий факт",
        "intro_heading": "Вступ",
        "facts_heading": "Цікаві факти",
        "conclusion_heading": "Висновок",
        "details_label": "Додаткові деталі",
        "slides_word": "слайдів",
    },
    "ru": {
        "flag": "🇷🇺",
        "name": "Русский",
        "prompt_lang": "на русском языке",
        "default_title": "Презентация",
        "default_subtitle": "Ключевые идеи, примеры и факты",
        "default_bullet": "Ключевые детали и примеры по теме.",
        "fact_label": "Интересный факт",
        "intro_heading": "Вступление",
        "facts_heading": "Интересные факты",
        "conclusion_heading": "Вывод",
        "details_label": "Дополнительные детали",
        "slides_word": "слайдов",
    },
    "en": {
        "flag": "🇬🇧",
        "name": "English",
        "prompt_lang": "in English",
        "default_title": "Presentation",
        "default_subtitle": "Key ideas, examples, and facts",
        "default_bullet": "Key details and examples on the topic.",
        "fact_label": "Fun fact",
        "intro_heading": "Introduction",
        "facts_heading": "Interesting Facts",
        "conclusion_heading": "Conclusion",
        "details_label": "Additional Details",
        "slides_word": "slides",
    },
}

user_slide_counts: dict[int, int] = {}
user_languages: dict[int, str] = {}
user_details: dict[int, str] = {}
awaiting_details_users: set[int] = set()


def require_env(name: str) -> str:
    value = (os.getenv(name) or "").strip()
    if not value:
        raise RuntimeError(f"Missing required environment variable: {name}")
    return value


def clamp_slides(count: int) -> int:
    return max(MIN_SLIDES, min(MAX_SLIDES, count))


def normalize_lang(lang: str | None) -> str:
    code = (lang or "").strip().lower()
    if code in LANG_META:
        return code
    return DEFAULT_LANG


def build_controls_keyboard(
    selected_slides: int, selected_lang: str, has_details: bool
) -> InlineKeyboardMarkup:
    lang_code = normalize_lang(selected_lang)
    slide_options = [4, 6, 8, 10]
    slide_row = [
        InlineKeyboardButton(
            text=f"✓ {n}" if n == selected_slides else f"{n}",
            callback_data=f"slides:{n}",
        )
        for n in slide_options
    ]
    lang_row = [
        InlineKeyboardButton(
            text=f"✓ {meta['flag']} {meta['name']}" if code == lang_code else f"{meta['flag']} {meta['name']}",
            callback_data=f"lang:{code}",
        )
        for code, meta in LANG_META.items()
    ]
    details_row = [
        InlineKeyboardButton(
            text="✓ Детали заданы (изменить)" if has_details else "+ Добавить детали",
            callback_data="details:set",
        ),
        InlineKeyboardButton(text="Сбросить детали", callback_data="details:clear"),
    ]
    return InlineKeyboardMarkup(inline_keyboard=[slide_row, lang_row, details_row])


def parse_topic_count_lang_details(raw_text: str, user_id: int) -> tuple[str, int, str, str]:
    text = raw_text.strip()
    default_count = clamp_slides(user_slide_counts.get(user_id, DEFAULT_SLIDES))
    default_lang = normalize_lang(user_languages.get(user_id, DEFAULT_LANG))
    saved_details = (user_details.get(user_id) or "").strip()

    inline_details = ""
    main_part = text

    # Поддержка формата: "Тема 6 слайдов | детали..." или "Тема; детали: ..."
    if "|" in text:
        main_part, inline_details = text.split("|", maxsplit=1)
    else:
        m_det = re.search(r"(?:^|[\n;])\s*(?:детал[іиь]|details?)\s*[:=-]\s*(.+)$", text, flags=re.IGNORECASE | re.DOTALL)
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

    lang_patterns = [
        (r"\b(?:українськ(?:а|ою|ий|ому)?|укр|uk|ua)\b", "uk"),
        (r"\b(?:русск(?:ий|ая|ом|ому)?|русс|rus|ru)\b", "ru"),
        (r"\b(?:англійськ(?:а|ою|ий)?|англ|английск(?:ий|ая|ом|ому)?|english|eng|en)\b", "en"),
    ]
    found_lang: str | None = None
    for pat, code in lang_patterns:
        if re.search(pat, cleaned, flags=re.IGNORECASE):
            found_lang = code
            cleaned = re.sub(pat, " ", cleaned, flags=re.IGNORECASE)
            break

    cleaned = re.sub(r"\s*[-–—:,()\[\]]+\s*", " ", cleaned)
    cleaned = re.sub(r"\s+", " ", cleaned).strip(" .,!?;:-")

    topic = cleaned if cleaned else main_part.strip()
    slide_count = found_count if found_count is not None else default_count
    lang_code = found_lang if found_lang is not None else default_lang

    parts_details = [p.strip() for p in (saved_details, inline_details.strip()) if p.strip()]
    details = " | ".join(parts_details)[:500]
    return topic, slide_count, lang_code, details


def _sanitize_query(query: str) -> str:
    q = re.sub(r"[^\w\s-]", " ", query or "", flags=re.UNICODE)
    q = re.sub(r"\s+", " ", q).strip()
    return " ".join(q.split()[:5])


def _prepare_image_bytes(raw_bytes: bytes) -> io.BytesIO | None:
    try:
        with Image.open(io.BytesIO(raw_bytes)) as img:
            w, h = img.size
            if w < 180 or h < 120:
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


async def _download_and_prepare(session: ClientSession, img_url: str) -> io.BytesIO | None:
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
    except Exception as exc:
        logger.warning("Image download failed (%s): %s", img_url[:90], exc)
        return None


async def _fetch_commons_image(session: ClientSession, query: str) -> io.BytesIO | None:
    url = (
        "https://commons.wikimedia.org/w/api.php"
        "?action=query&generator=search&gsrnamespace=6&gsrlimit=6"
        "&prop=imageinfo&iiprop=url|mime&format=json&origin=*"
        f"&gsrsearch={quote(query)}"
    )
    async with session.get(url) as resp:
        if resp.status != 200:
            logger.warning("Wikimedia status %s for query=%r", resp.status, query)
            return None
        data = await resp.json(content_type=None)

    pages = (data.get("query") or {}).get("pages") or {}
    candidates: list[str] = []
    for page in pages.values():
        infos = page.get("imageinfo") or []
        if not infos:
            continue
        info = infos[0]
        mime = (info.get("mime") or "").lower()
        img_url = info.get("url") or ""
        if mime in ("image/jpeg", "image/png", "image/webp") and img_url:
            candidates.append(img_url)

    for img_url in candidates[:4]:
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

    results = ((data.get("query") or {}).get("search")) or []
    for item in results:
        title = (item.get("title") or "").strip()
        if not title:
            continue
        summary_url = f"https://en.wikipedia.org/api/rest_v1/page/summary/{quote(title)}"
        try:
            async with session.get(summary_url) as s_resp:
                if s_resp.status != 200:
                    continue
                s_data = await s_resp.json(content_type=None)
                thumb = ((s_data.get("thumbnail") or {}).get("source")) or ""
                orig = ((s_data.get("originalimage") or {}).get("source")) or ""
                for candidate in (thumb, orig):
                    if candidate:
                        prepared = await _download_and_prepare(session, candidate)
                        if prepared is not None:
                            return prepared
        except Exception:
            continue
    return None


async def fetch_image_for_query(session: ClientSession, query: str) -> io.BytesIO | None:
    q = _sanitize_query(query)
    if not q:
        return None

    try:
        stream = await _fetch_commons_image(session, q)
        if stream is not None:
            logger.info("Image found on Wikimedia Commons for query=%r", q)
            return stream

        stream = await _fetch_wikipedia_fallback_image(session, q)
        if stream is not None:
            logger.info("Image found on Wikipedia fallback for query=%r", q)
            return stream

        logger.warning("No usable image found for query=%r", q)
    except Exception as exc:
        logger.warning("Image search error for query=%r: %s", q, exc)
    return None


async def attach_images_to_slides(slides_data: list[dict], max_images: int) -> list[dict]:
    timeout = ClientTimeout(total=15)
    headers = {
        "User-Agent": "pptx-telegram-bot/1.4 (https://github.com/fw2r565dgg-creator/pptx-bot)"
    }
    enriched: list[dict] = []
    images_added = 0
    limit_images = max(2, min(8, (max_images * 2 + 2) // 3))

    async with ClientSession(timeout=timeout, headers=headers) as session:
        for idx, item in enumerate((slides_data or [])[:MAX_SLIDES], start=1):
            if not isinstance(item, dict):
                continue
            copy_item = dict(item)
            raw_query = str(copy_item.get("image_query") or "").strip()
            fallback_query = str(copy_item.get("heading") or "").strip()
            query = raw_query or (fallback_query if images_added < 2 else "")
            copy_item["_image_stream"] = None

            if query and images_added < limit_images:
                stream = await fetch_image_for_query(session, query)
                if stream is None and raw_query and fallback_query:
                    stream = await fetch_image_for_query(session, fallback_query)
                if stream is not None:
                    copy_item["_image_stream"] = stream
                    images_added += 1
            else:
                logger.info(
                    "Slide %d skipped image (query=%r, added=%d/%d)",
                    idx,
                    query,
                    images_added,
                    limit_images,
                )

            enriched.append(copy_item)

    logger.info("Total images attached: %d of %d slides", images_added, len(enriched))
    return enriched


def _normalize_strict_order(slides: list[dict], lang_code: str, details: str) -> list[dict]:
    meta = LANG_META[normalize_lang(lang_code)]
    normalized: list[dict] = []

    intro_slide: dict | None = None
    facts_slide: dict | None = None
    conclusion_slide: dict | None = None
    body_slides: list[dict] = []

    for item in slides:
        if not isinstance(item, dict):
            continue
        role = str(item.get("role") or "content").strip().lower()
        if role in ("intro", "introduction") and intro_slide is None:
            intro_slide = dict(item)
            intro_slide["role"] = "intro"
            intro_slide["heading"] = str(intro_slide.get("heading") or meta["intro_heading"]).strip()
        elif role in ("facts", "interesting_facts") and facts_slide is None:
            facts_slide = dict(item)
            facts_slide["role"] = "facts"
            facts_slide["heading"] = str(facts_slide.get("heading") or meta["facts_heading"]).strip()
        elif role in ("conclusion", "outro", "summary") and conclusion_slide is None:
            conclusion_slide = dict(item)
            conclusion_slide["role"] = "conclusion"
            conclusion_slide["heading"] = str(
                conclusion_slide.get("heading") or meta["conclusion_heading"]
            ).strip()
        else:
            body = dict(item)
            body["role"] = "content"
            body_slides.append(body)

    if intro_slide is None:
        intro_slide = {
            "role": "intro",
            "heading": meta["intro_heading"],
            "lead": meta["default_subtitle"],
            "bullets": [meta["default_bullet"]],
            "fact": "",
            "image_query": "",
        }

    if facts_slide is None:
        collected_facts = [
            str(s.get("fact") or "").strip()
            for s in body_slides
            if str(s.get("fact") or "").strip()
        ][:4]
        facts_slide = {
            "role": "facts",
            "heading": meta["facts_heading"],
            "lead": "",
            "bullets": collected_facts or [meta["default_bullet"]],
            "fact": "",
            "image_query": "",
        }

    if conclusion_slide is None:
        conclusion_bullets = [meta["default_bullet"]]
        if details:
            conclusion_bullets.append(f"{meta['details_label']}: {details}")
        conclusion_slide = {
            "role": "conclusion",
            "heading": meta["conclusion_heading"],
            "lead": "",
            "bullets": conclusion_bullets,
            "fact": "",
            "image_query": "",
        }
    elif details:
        c_bullets = list(conclusion_slide.get("bullets") or [])
        marker = f"{meta['details_label']}: {details}"
        if marker not in c_bullets:
            c_bullets.append(marker)
        conclusion_slide["bullets"] = c_bullets[:5]

    normalized.append(intro_slide)
    normalized.extend(body_slides)
    normalized.append(facts_slide)
    normalized.append(conclusion_slide)
    return normalized[:MAX_SLIDES]


def build_pptx(
    title: str, subtitle: str, slides_data: list[dict], lang_code: str, details: str = ""
) -> bytes:
    meta = LANG_META[normalize_lang(lang_code)]
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    dark_bg = RGBColor(18, 24, 38)
    light_bg = RGBColor(248, 250, 252)
    accent = RGBColor(59, 130, 246)
    text_dark = RGBColor(15, 23, 42)
    text_muted = RGBColor(71, 85, 105)
    fact_bg = RGBColor(226, 232, 240)

    safe_title = (title or meta["default_title"]).strip()[:120]
    safe_subtitle = (subtitle or meta["default_subtitle"]).strip()[:180]

    # Титульный слайд
    slide = prs.slides.add_slide(blank)
    bg = slide.shapes.add_shape(1, Inches(0), Inches(0), Inches(13.333), Inches(7.5))
    bg.fill.solid()
    bg.fill.fore_color.rgb = dark_bg
    bg.line.fill.background()

    bar = slide.shapes.add_shape(1, Inches(0.9), Inches(2.05), Inches(1.4), Inches(0.1))
    bar.fill.solid()
    bar.fill.fore_color.rgb = accent
    bar.line.fill.background()

    box = slide.shapes.add_textbox(Inches(0.9), Inches(2.35), Inches(11.5), Inches(2.3))
    tf = box.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = safe_title
    p.font.size = Pt(44)
    p.font.bold = True
    p.font.color.rgb = RGBColor(255, 255, 255)

    sub_box = slide.shapes.add_textbox(Inches(0.9), Inches(4.55), Inches(10.8), Inches(1.3))
    stf = sub_box.text_frame
    stf.word_wrap = True
    sp = stf.paragraphs[0]
    sp.text = safe_subtitle
    sp.font.size = Pt(22)
    sp.font.color.rgb = RGBColor(191, 219, 254)

    if details:
        det_box = slide.shapes.add_textbox(Inches(0.9), Inches(6.0), Inches(11.2), Inches(0.9))
        dtf = det_box.text_frame
        dtf.word_wrap = True
        dp = dtf.paragraphs[0]
        dp.text = f"{meta['details_label']}: {details[:200]}"
        dp.font.size = Pt(15)
        dp.font.color.rgb = RGBColor(148, 163, 184)

    total_slides = len(slides_data or [])
    for idx, item in enumerate((slides_data or [])[:MAX_SLIDES], start=1):
        if not isinstance(item, dict):
            continue
        heading = str(item.get("heading") or f"{idx}").strip()[:120]
        lead = str(item.get("lead") or "").strip()[:240]
        fact = str(item.get("fact") or "").strip()[:220]
        bullets = item.get("bullets")
        if not isinstance(bullets, list):
            bullets = []

        slide = prs.slides.add_slide(blank)
        s_bg = slide.shapes.add_shape(1, Inches(0), Inches(0), Inches(13.333), Inches(7.5))
        s_bg.fill.solid()
        s_bg.fill.fore_color.rgb = light_bg
        s_bg.line.fill.background()

        top_bar = slide.shapes.add_shape(1, Inches(0.7), Inches(0.42), Inches(0.12), Inches(0.72))
        top_bar.fill.solid()
        top_bar.fill.fore_color.rgb = accent
        top_bar.line.fill.background()

        t_box = slide.shapes.add_textbox(Inches(0.98), Inches(0.35), Inches(10.6), Inches(0.9))
        t_tf = t_box.text_frame
        t_tf.word_wrap = True
        tp = t_tf.paragraphs[0]
        tp.text = heading
        tp.font.size = Pt(29)
        tp.font.bold = True
        tp.font.color.rgb = text_dark

        num_box = slide.shapes.add_textbox(Inches(11.6), Inches(0.45), Inches(1.1), Inches(0.5))
        np = num_box.text_frame.paragraphs[0]
        np.text = f"{idx + 1}/{total_slides + 1}"
        np.font.size = Pt(16)
        np.font.color.rgb = text_muted

        img_stream: io.BytesIO | None = item.get("_image_stream")
        clean_bullets = [str(b).strip()[:280] for b in bullets if str(b).strip()][:5]
        if not clean_bullets:
            clean_bullets = [meta["default_bullet"]]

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
            lp.font.color.rgb = text_muted
            y_cursor += Inches(0.72)

        bullets_height = Inches(3.45 if fact else 4.55) if lead else Inches(4.15 if fact else 5.2)
        b_box = slide.shapes.add_textbox(Inches(0.7), y_cursor, text_width, bullets_height)
        b_tf = b_box.text_frame
        b_tf.word_wrap = True
        bullet_size = Pt(18 if img_stream is not None else 20)
        for b_idx, bullet in enumerate(clean_bullets):
            bp = b_tf.paragraphs[0] if b_idx == 0 else b_tf.add_paragraph()
            bp.text = f"▪ {bullet}"
            bp.font.size = bullet_size
            bp.font.color.rgb = text_dark
            bp.space_after = Pt(11)

        if fact:
            f_card = slide.shapes.add_shape(1, Inches(0.7), Inches(6.28), text_width, Inches(0.78))
            f_card.fill.solid()
            f_card.fill.fore_color.rgb = fact_bg
            f_card.line.fill.background()

            f_box = slide.shapes.add_textbox(
                Inches(0.88), Inches(6.35), text_width - Inches(0.35), Inches(0.65)
            )
            f_tf = f_box.text_frame
            f_tf.word_wrap = True
            fp = f_tf.paragraphs[0]
            fp.text = f"{meta['fact_label']}: {fact}"
            fp.font.size = Pt(14)
            fp.font.bold = True
            fp.font.color.rgb = text_dark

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


async def generate_deck(
    client: genai.Client, topic: str, slide_count: int, lang_code: str, details: str = ""
) -> tuple[str, str, list[dict]]:
    meta = LANG_META[normalize_lang(lang_code)]
    content_slides = max(1, slide_count - 4)
    image_hint_slides = max(2, min(8, (slide_count * 2 + 2) // 3))

    details_block = (
        f"User extra details / requirements (MUST be incorporated into the deck and conclusion): {details}.\n"
        if details
        else ""
    )

    prompt = (
        f"You are an editor creating engaging presentations. Create a deep, vivid, clear presentation "
        f"about: «{topic}». Write ALL text fields (title, subtitle, heading, lead, bullets, fact) "
        f"{meta['prompt_lang']}. Avoid generic filler; include concrete examples, comparisons, and cause-and-effect.\n"
        f"{details_block}"
        "Follow this STRICT slide order in `slides`:\n"
        f"1) 1 slide with role='intro' (heading='{meta['intro_heading']}' or localized intro).\n"
        f"2) {content_slides} slides with role='content' (main sections, examples, comparisons).\n"
        f"3) 1 slide with role='facts' (heading='{meta['facts_heading']}' with 4-5 standout facts).\n"
        f"4) 1 slide with role='conclusion' (heading='{meta['conclusion_heading']}' with final takeaway and extra details if provided).\n"
        "Return ONLY valid JSON without markdown fences or explanations:\n"
        '{"title": "Catchy title", "subtitle": "Short 1-line subtitle", '
        '"slides": [{"role": "intro", "heading": "...", "lead": "...", '
        '"bullets": ["..."], "fact": "...", "image_query": "2-4 english words"}]} '
        "Provide 4-5 substantive bullets per slide (12-22 words each). "
        f"For {image_hint_slides} slides, set image_query to short English keywords (2-4 words for Wikimedia), "
        "and leave image_query empty for the rest."
    )

    def _call() -> str:
        try:
            cfg = types.GenerateContentConfig(
                response_mime_type="application/json",
                temperature=0.65,
            )
            resp = client.models.generate_content(
                model=MODEL_NAME,
                contents=prompt,
                config=cfg,
            )
        except Exception:
            resp = client.models.generate_content(
                model=MODEL_NAME,
                contents=prompt,
            )
        return getattr(resp, "text", "") or ""

    raw = await asyncio.to_thread(_call)
    title, subtitle, raw_slides = _parse_deck_json(raw, topic)
    ordered = _normalize_strict_order(raw_slides, lang_code, details)
    return title, subtitle, ordered


async def start_http_server() -> web.AppRunner:
    port_raw = (os.getenv("PORT") or "10000").strip()
    try:
        port = int(port_raw)
    except ValueError:
        port = 10000

    async def health(_request: web.Request) -> web.Response:
        return web.Response(text="ok")

    app = web.Application()
    app.router.add_get("/", health)
    app.router.add_get("/health", health)
    app.router.add_head("/", health)
    app.router.add_head("/health", health)

    runner = web.AppRunner(app, access_log=None)
    await runner.setup()
    site = web.TCPSite(runner, host="0.0.0.0", port=port)
    await site.start()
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
        l_code = normalize_lang(user_languages.get(uid, DEFAULT_LANG))
        l_name = LANG_META[l_code]["name"]
        det = (user_details.get(uid) or "").strip()
        det_line = f"Детали: {det}" if det else "Детали: не заданы"
        return (
            f"Настройки: {s} слайдов · {l_name}\n"
            f"{det_line}\n"
            "Порядок: Титул → Вступление → Темы → Интересные факты → Вывод.\n"
            "Команды: /slides 7, /lang uk|ru|en, /details <текст> или /details clear.\n"
            "Можно писать: «Космос 7 слайдов | добавить вопросы в конце»."
        )

    @dp.message(CommandStart())
    async def cmd_start(message: Message) -> None:
        uid = message.from_user.id if message.from_user else 0
        s = clamp_slides(user_slide_counts.get(uid, DEFAULT_SLIDES))
        l_code = normalize_lang(user_languages.get(uid, DEFAULT_LANG))
        has_det = bool((user_details.get(uid) or "").strip())
        await message.answer(
            _status_text(uid),
            reply_markup=build_controls_keyboard(s, l_code, has_det),
        )

    @dp.message(Command("slides"))
    async def cmd_slides(message: Message) -> None:
        uid = message.from_user.id if message.from_user else 0
        parts = (message.text or "").split(maxsplit=1)
        l_code = normalize_lang(user_languages.get(uid, DEFAULT_LANG))
        if len(parts) == 2 and parts[1].strip().isdigit():
            count = clamp_slides(int(parts[1].strip()))
            user_slide_counts[uid] = count
        has_det = bool((user_details.get(uid) or "").strip())
        await message.answer(
            _status_text(uid),
            reply_markup=build_controls_keyboard(
                clamp_slides(user_slide_counts.get(uid, DEFAULT_SLIDES)), l_code, has_det
            ),
        )

    @dp.message(Command("lang"))
    async def cmd_lang(message: Message) -> None:
        uid = message.from_user.id if message.from_user else 0
        parts = (message.text or "").split(maxsplit=1)
        if len(parts) == 2:
            raw_code = parts[1].strip().lower()
            mapped = {"ua": "uk", "ukr": "uk", "rus": "ru", "eng": "en"}.get(raw_code, raw_code)
            if mapped in LANG_META:
                user_languages[uid] = mapped
        s = clamp_slides(user_slide_counts.get(uid, DEFAULT_SLIDES))
        l_code = normalize_lang(user_languages.get(uid, DEFAULT_LANG))
        has_det = bool((user_details.get(uid) or "").strip())
        await message.answer(
            _status_text(uid),
            reply_markup=build_controls_keyboard(s, l_code, has_det),
        )

    @dp.message(Command("details"))
    async def cmd_details(message: Message) -> None:
        uid = message.from_user.id if message.from_user else 0
        parts = (message.text or "").split(maxsplit=1)
        if len(parts) == 2:
            val = parts[1].strip()
            if val.lower() in ("clear", "reset", "off", "сброс"):
                user_details.pop(uid, None)
                awaiting_details_users.discard(uid)
            else:
                user_details[uid] = val[:500]
                awaiting_details_users.discard(uid)
        else:
            awaiting_details_users.add(uid)
        s = clamp_slides(user_slide_counts.get(uid, DEFAULT_SLIDES))
        l_code = normalize_lang(user_languages.get(uid, DEFAULT_LANG))
        has_det = bool((user_details.get(uid) or "").strip())
        await message.answer(
            _status_text(uid) + ("\nНапиши следующим сообщением детали для презентации." if uid in awaiting_details_users else ""),
            reply_markup=build_controls_keyboard(s, l_code, has_det),
        )

    @dp.callback_query(F.data.startswith("slides:"))
    async def on_slides_callback(callback: CallbackQuery) -> None:
        uid = callback.from_user.id if callback.from_user else 0
        raw_val = (callback.data or "").split(":", maxsplit=1)[-1]
        if not raw_val.isdigit():
            await callback.answer()
            return
        count = clamp_slides(int(raw_val))
        user_slide_counts[uid] = count
        l_code = normalize_lang(user_languages.get(uid, DEFAULT_LANG))
        has_det = bool((user_details.get(uid) or "").strip())
        if callback.message:
            try:
                await callback.message.edit_reply_markup(
                    reply_markup=build_controls_keyboard(count, l_code, has_det)
                )
            except TelegramBadRequest:
                pass
            await callback.message.answer(f"Ок, {count} слайдов. Теперь отправь тему.")
        await callback.answer(f"{count} слайдов")

    @dp.callback_query(F.data.startswith("lang:"))
    async def on_lang_callback(callback: CallbackQuery) -> None:
        uid = callback.from_user.id if callback.from_user else 0
        raw_code = (callback.data or "").split(":", maxsplit=1)[-1]
        if raw_code not in LANG_META:
            await callback.answer()
            return
        user_languages[uid] = raw_code
        count = clamp_slides(user_slide_counts.get(uid, DEFAULT_SLIDES))
        has_det = bool((user_details.get(uid) or "").strip())
        if callback.message:
            try:
                await callback.message.edit_reply_markup(
                    reply_markup=build_controls_keyboard(count, raw_code, has_det)
                )
            except TelegramBadRequest:
                pass
            await callback.message.answer(
                f"Язык: {LANG_META[raw_code]['name']}. Теперь отправь тему."
            )
        await callback.answer(LANG_META[raw_code]["name"])

    @dp.callback_query(F.data.startswith("details:"))
    async def on_details_callback(callback: CallbackQuery) -> None:
        uid = callback.from_user.id if callback.from_user else 0
        action = (callback.data or "").split(":", maxsplit=1)[-1]
        count = clamp_slides(user_slide_counts.get(uid, DEFAULT_SLIDES))
        l_code = normalize_lang(user_languages.get(uid, DEFAULT_LANG))
        if action == "clear":
            user_details.pop(uid, None)
            awaiting_details_users.discard(uid)
            msg = "Детали сброшены."
        else:
            awaiting_details_users.add(uid)
            msg = "Напиши, какие детали добавить (например: «в конце вопросы и список книг»)."
        has_det = bool((user_details.get(uid) or "").strip())
        if callback.message:
            try:
                await callback.message.edit_reply_markup(
                    reply_markup=build_controls_keyboard(count, l_code, has_det)
                )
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
        if uid in awaiting_details_users:
            awaiting_details_users.discard(uid)
            user_details[uid] = raw_text[:500]
            s = clamp_slides(user_slide_counts.get(uid, DEFAULT_SLIDES))
            l_code = normalize_lang(user_languages.get(uid, DEFAULT_SLIDES))
            await message.answer(
                f"Детали сохранены: {user_details[uid]}\nТеперь отправь тему презентации.",
                reply_markup=build_controls_keyboard(s, l_code, True),
            )
            return

        topic, slide_count, lang_code, details = parse_topic_count_lang_details(raw_text, uid)
        lang_meta = LANG_META[lang_code]

        wait_msg = await message.answer(
            f"Генерирую презентацию ({slide_count} {lang_meta['slides_word']}, {lang_meta['name']})..."
        )
        try:
            title, subtitle, slides = await generate_deck(
                client, topic[:500], slide_count, lang_code, details
            )
            enriched_slides = await attach_images_to_slides(slides, slide_count)
            pptx_bytes = await asyncio.to_thread(
                build_pptx, title, subtitle, enriched_slides, lang_code, details
            )
            safe_name = re.sub(r"[^a-zA-Z0-9_-]+", "_", title).strip("_")[:40] or "presentation"
            doc = BufferedInputFile(pptx_bytes, filename=f"{safe_name}_{lang_code}.pptx")
            await message.answer_document(
                doc, caption=f"{title} ({len(enriched_slides) + 1} {lang_meta['slides_word']})"
            )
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
        logger.info("Starting polling with model %s", MODEL_NAME)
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
