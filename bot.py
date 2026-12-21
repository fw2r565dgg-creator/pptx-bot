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


def _prepare_image_bytes(raw_bytes: bytes) -> io.BytesIO | None:
    try:
        with Image.open(io.BytesIO(raw_bytes)) as img:
            img = img.convert("RGB")
            img.thumbnail((1280, 720))
            out = io.BytesIO()
            img.save(out, format="JPEG", quality=85)
            out.seek(0)
            return out
    except Exception:
        return None


async def fetch_image_for_query(session: ClientSession, query: str) -> io.BytesIO | None:
    q = (query or "").strip()
    if not q:
        return None

    url = (
        "https://commons.wikimedia.org/w/api.php"
        f"?action=query&generator=search&gsrnamespace=6&gsrlimit=5"
        f"&prop=imageinfo&iiprop=url|mime&format=json&gsrsearch={quote(q)}"
    )
    try:
        async with session.get(url) as resp:
            if resp.status != 200:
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

        for img_url in candidates[:3]:
            try:
                async with session.get(img_url) as img_resp:
                    if img_resp.status != 200:
                        continue
                    raw = await img_resp.read()
                    if len(raw) > 8_000_000:
                        continue
                    prepared = await asyncio.to_thread(_prepare_image_bytes, raw)
                    if prepared is not None:
                        return prepared
            except Exception:
                continue
    except Exception:
        return None
    return None


async def attach_images_to_slides(slides_data: list[dict], max_images: int) -> list[dict]:
    timeout = ClientTimeout(total=12)
    headers = {"User-Agent": "pptx-telegram-bot/1.1 (Render)"}
    enriched: list[dict] = []
    images_added = 0
    limit_images = max(2, min(6, (max_images + 1) // 2))

    async with ClientSession(timeout=timeout, headers=headers) as session:
        for item in (slides_data or [])[:MAX_SLIDES]:
            if not isinstance(item, dict):
                continue
            copy_item = dict(item)
            query = str(copy_item.get("image_query") or "").strip()
            copy_item["_image_stream"] = None

            if query and images_added < limit_images:
                stream = await fetch_image_for_query(session, query)
                if stream is not None:
                    copy_item["_image_stream"] = stream
                    images_added += 1

            enriched.append(copy_item)

    return enriched


def build_pptx(title: str, slides_data: list[dict]) -> bytes:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    safe_title = (title or "Презентация").strip()[:120]

    slide = prs.slides.add_slide(blank)
    box = slide.shapes.add_textbox(Inches(0.9), Inches(2.2), Inches(11.5), Inches(2.6))
    tf = box.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = safe_title
    p.font.size = Pt(42)
    p.font.bold = True

    for item in (slides_data or [])[:MAX_SLIDES]:
        if not isinstance(item, dict):
            continue
        heading = str(item.get("heading") or "Слайд").strip()[:120]
        bullets = item.get("bullets")
        if not isinstance(bullets, list):
            bullets = []

        slide = prs.slides.add_slide(blank)

        t_box = slide.shapes.add_textbox(Inches(0.7), Inches(0.45), Inches(11.9), Inches(1.0))
        t_tf = t_box.text_frame
        t_tf.word_wrap = True
        tp = t_tf.paragraphs[0]
        tp.text = heading
        tp.font.size = Pt(28)
        tp.font.bold = True

        img_stream: io.BytesIO | None = item.get("_image_stream")
        clean_bullets = [str(b).strip()[:220] for b in bullets if str(b).strip()][:5]
        if not clean_bullets:
            clean_bullets = ["Ключевые тезисы по теме"]

        if img_stream is not None:
            b_box = slide.shapes.add_textbox(Inches(0.7), Inches(1.7), Inches(6.6), Inches(5.1))
            b_tf = b_box.text_frame
            b_tf.word_wrap = True
            for idx, bullet in enumerate(clean_bullets):
                bp = b_tf.paragraphs[0] if idx == 0 else b_tf.add_paragraph()
                bp.text = f"• {bullet}"
                bp.font.size = Pt(19)
                bp.space_after = Pt(10)

            try:
                img_stream.seek(0)
                slide.shapes.add_picture(img_stream, Inches(7.6), Inches(1.7), width=Inches(5.0))
            except Exception:
                pass
        else:
            b_box = slide.shapes.add_textbox(Inches(0.7), Inches(1.7), Inches(11.9), Inches(5.1))
            b_tf = b_box.text_frame
            b_tf.word_wrap = True
            for idx, bullet in enumerate(clean_bullets):
                bp = b_tf.paragraphs[0] if idx == 0 else b_tf.add_paragraph()
                bp.text = f"• {bullet}"
                bp.font.size = Pt(21)
                bp.space_after = Pt(10)

    out = io.BytesIO()
    prs.save(out)
    return out.getvalue()


def _parse_deck_json(raw_text: str, fallback_topic: str) -> tuple[str, list[dict]]:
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
    slides = data.get("slides")
    if not isinstance(slides, list) or not slides:
        raise ValueError("Gemini JSON has no slides")

    return title, slides


async def generate_deck(
    client: genai.Client, topic: str, slide_count: int
) -> tuple[str, list[dict]]:
    content_slides = max(2, slide_count - 1)
    image_hint_slides = max(2, min(6, (slide_count + 1) // 2))

    prompt = (
        f"Создай структуру презентации на тему: {topic}. "
        "Верни строго валидный JSON без пояснений и markdown-разметки в формате:\n"
        '{"title": "Название", "slides": [{"heading": "Заголовок", "bullets": ["Тезис 1", "Тезис 2"], "image_query": "short english keywords"}]} '
        f"Сделай ровно {content_slides} содержательных слайдов контента (вместе с титульным будет около {slide_count} слайдов) на русском языке. "
        f"Для {image_hint_slides} слайдов укажи короткий image_query на английском (2-4 слова для поиска фото), для остальных оставь пустую строку."
    )

    def _call() -> str:
        try:
            cfg = types.GenerateContentConfig(
                response_mime_type="application/json",
                temperature=0.4,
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
    title, slides = _parse_deck_json(raw, topic)
    return title, slides[:content_slides]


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
            title, slides = await generate_deck(client, topic[:500], slide_count)
            enriched_slides = await attach_images_to_slides(slides, slide_count)
            pptx_bytes = await asyncio.to_thread(build_pptx, title, enriched_slides)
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
