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
MIN_SLIDES = 3
MAX_SLIDES = 12

user_slide_counts: dict[int, int] = {}
awaiting_topic_users: set[int] = set()


def require_env(name: str) -> str:
    value = (os.getenv(name) or "").strip()
    if not value:
        raise RuntimeError(f"Missing required environment variable: {name}")
    return value


def clamp_slides(count: int) -> int:
    return max(MIN_SLIDES, min(MAX_SLIDES, count))


def build_slides_keyboard(selected: int) -> InlineKeyboardMarkup:
    options = [4, 6, 8, 10]
    buttons = [
        InlineKeyboardButton(
            text=f"✓ {n} слайдов" if n == selected else f"{n} слайдов",
            callback_data=f"slides:{n}",
        )
        for n in options
    ]
    return InlineKeyboardMarkup(inline_keyboard=[buttons[:2], buttons[2:]])


def parse_topic_and_count(raw_text: str, user_id: int) -> tuple[str, int]:
    text = raw_text.strip()
    default_count = clamp_slides(user_slide_counts.get(user_id, DEFAULT_SLIDES))

    patterns = [
        r"(?:на\s+)?(\d{1,2})\s*(?:слайд(?:а|ов|ы)?|slides?)\b",
        r"\b(\d{1,2})\s*сл\.?\b",
    ]
    found_count: int | None = None
    cleaned = text

    for pat in patterns:
        match = re.search(pat, cleaned, flags=re.IGNORECASE)
        if match:
            found_count = clamp_slides(int(match.group(1)))
            cleaned = re.sub(pat, " ", cleaned, count=1, flags=re.IGNORECASE)
            break

    cleaned = re.sub(r"\s*[-–—:,]+\s*", " ", cleaned)
    cleaned = re.sub(r"\s+", " ", cleaned).strip(" .,!?;:-")

    topic = cleaned if cleaned else text
    slide_count = found_count if found_count is not None else default_count
    return topic, slide_count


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
        "User-Agent": "pptx-telegram-bot/1.2 (https://github.com/fw2r565dgg-creator/pptx-bot)"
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
                logger.info("Slide %d skipped image (query=%r, added=%d/%d)", idx, query, images_added, limit_images)

            enriched.append(copy_item)

    logger.info("Total images attached: %d of %d slides", images_added, len(enriched))
    return enriched


def build_pptx(title: str, subtitle: str, slides_data: list[dict]) -> bytes:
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

    safe_title = (title or "Презентация").strip()[:120]
    safe_subtitle = (subtitle or "Ключевые идеи, примеры и факты").strip()[:180]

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

    # Слайды контента
    total_slides = len(slides_data or [])
    for idx, item in enumerate((slides_data or [])[:MAX_SLIDES], start=1):
        if not isinstance(item, dict):
            continue
        heading = str(item.get("heading") or f"Слайд {idx}").strip()[:120]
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

        # Верхняя полоса и номер слайда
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
            clean_bullets = ["Ключевые детали и примеры по теме."]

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

            f_box = slide.shapes.add_textbox(Inches(0.88), Inches(6.35), text_width - Inches(0.35), Inches(0.65))
            f_tf = f_box.text_frame
            f_tf.word_wrap = True
            fp = f_tf.paragraphs[0]
            fp.text = f"Интересный факт: {fact}"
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
    client: genai.Client, topic: str, slide_count: int
) -> tuple[str, str, list[dict]]:
    content_slides = max(2, slide_count - 1)
    image_hint_slides = max(2, min(8, (slide_count * 2 + 2) // 3))

    prompt = (
        f"Ты — редактор и автор увлекательных презентаций. Создай глубокую, живую и понятную "
        f"презентацию на тему: «{topic}». Избегай общих фраз и канцелярита — добавляй конкретику, "
        f"сравнения, примеры из жизни и причинно-следственные связи.\n"
        "Верни строго валидный JSON без пояснений и markdown-разметки в формате:\n"
        '{"title": "Цепляющее название", "subtitle": "Короткий подзаголовок на 1 строку", '
        '"slides": [{"heading": "Живой заголовок", "lead": "Короткая вводная фраза (1 предложение)", '
        '"bullets": ["Развёрнутый тезис с примером или цифрой", "Ещё тезис"], '
        '"fact": "Короткий увлекательный факт по теме слайда", "image_query": "2-4 english words"}]} '
        f"Сделай ровно {content_slides} содержательных слайдов контента (вместе с титульным будет {slide_count} слайдов) на русском языке. "
        "На каждом слайде дай 4-5 содержательных тезисов (12-22 слова каждый). "
        f"Для {image_hint_slides} слайдов укажи простой image_query на английском (2-4 слова для поиска фото на Wikimedia), для остальных оставь пустую строку."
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
    title, subtitle, slides = _parse_deck_json(raw, topic)
    return title, subtitle, slides[:content_slides]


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

    @dp.message(CommandStart())
    async def cmd_start(message: Message) -> None:
        uid = message.from_user.id if message.from_user else 0
        selected = clamp_slides(user_slide_counts.get(uid, DEFAULT_SLIDES))
        await message.answer(
            "Привет! Выбери число слайдов кнопками или командой /slides 7.\n"
            "Также можно написать прямо в теме: «Космос 8 слайдов».",
            reply_markup=build_slides_keyboard(selected),
        )

    @dp.message(Command("slides"))
    async def cmd_slides(message: Message) -> None:
        uid = message.from_user.id if message.from_user else 0
        parts = (message.text or "").split(maxsplit=1)
        if len(parts) == 2 and parts[1].strip().isdigit():
            count = clamp_slides(int(parts[1].strip()))
            user_slide_counts[uid] = count
            await message.answer(
                f"Установлено: {count} слайдов (диапазон {MIN_SLIDES}–{MAX_SLIDES}).",
                reply_markup=build_slides_keyboard(count),
            )
            return

        selected = clamp_slides(user_slide_counts.get(uid, DEFAULT_SLIDES))
        await message.answer(
            f"Выбери число слайдов ({MIN_SLIDES}–{MAX_SLIDES}):",
            reply_markup=build_slides_keyboard(selected),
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
        awaiting_topic_users.add(uid)

        if callback.message:
            try:
                await callback.message.edit_reply_markup(reply_markup=build_slides_keyboard(count))
            except TelegramBadRequest:
                pass
            await callback.message.answer(f"Ок, сделаю {count} слайдов. Теперь отправь тему.")
        await callback.answer(f"{count} слайдов")

    @dp.message(F.text)
    async def handle_topic(message: Message) -> None:
        raw_text = (message.text or "").strip()
        if not raw_text or raw_text.startswith("/"):
            return

        uid = message.from_user.id if message.from_user else 0
        topic, slide_count = parse_topic_and_count(raw_text, uid)
        awaiting_topic_users.discard(uid)

        wait_msg = await message.answer(
            f"Генерирую презентацию ({slide_count} слайдов) и подбираю картинки..."
        )
        try:
            title, subtitle, slides = await generate_deck(client, topic[:500], slide_count)
            enriched_slides = await attach_images_to_slides(slides, slide_count)
            pptx_bytes = await asyncio.to_thread(build_pptx, title, subtitle, enriched_slides)
            safe_name = re.sub(r"[^a-zA-Z0-9_-]+", "_", title).strip("_")[:40] or "presentation"
            doc = BufferedInputFile(pptx_bytes, filename=f"{safe_name}.pptx")
            await message.answer_document(doc, caption=f"{title} ({len(enriched_slides) + 1} слайдов)")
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
