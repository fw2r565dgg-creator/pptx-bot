import asyncio
import io
import json
import logging
import os
import re
import sys

from aiogram import Bot, Dispatcher, F
from aiogram.exceptions import TelegramBadRequest
from aiogram.filters import CommandStart
from aiogram.types import BufferedInputFile, Message
from aiohttp import web
from google import genai
from google.genai import types
from pptx import Presentation
from pptx.util import Inches, Pt

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)s | %(name)s | %(message)s",
    stream=sys.stdout,
)
logger = logging.getLogger("pptx-bot")

MODEL_NAME = "gemini-3.5-flash-lite"


def require_env(name: str) -> str:
    value = (os.getenv(name) or "").strip()
    if not value:
        raise RuntimeError(f"Missing required environment variable: {name}")
    return value


def build_pptx(title: str, slides_data: list[dict]) -> bytes:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    safe_title = (title or "Презентация").strip()[:120]

    # Титульный слайд
    slide = prs.slides.add_slide(blank)
    box = slide.shapes.add_textbox(Inches(0.9), Inches(2.3), Inches(11.5), Inches(2.4))
    tf = box.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = safe_title
    p.font.size = Pt(42)
    p.font.bold = True

    # Слайды контента
    for item in (slides_data or [])[:12]:
        if not isinstance(item, dict):
            continue
        heading = str(item.get("heading") or "Слайд").strip()[:120]
        bullets = item.get("bullets")
        if not isinstance(bullets, list):
            bullets = []

        slide = prs.slides.add_slide(blank)

        t_box = slide.shapes.add_textbox(Inches(0.9), Inches(0.6), Inches(11.5), Inches(1.1))
        t_tf = t_box.text_frame
        t_tf.word_wrap = True
        tp = t_tf.paragraphs[0]
        tp.text = heading
        tp.font.size = Pt(30)
        tp.font.bold = True

        b_box = slide.shapes.add_textbox(Inches(0.9), Inches(1.9), Inches(11.5), Inches(4.9))
        b_tf = b_box.text_frame
        b_tf.word_wrap = True

        clean_bullets = [str(b).strip()[:240] for b in bullets if str(b).strip()][:6]
        if not clean_bullets:
            clean_bullets = ["Ключевые тезисы по теме"]

        for idx, bullet in enumerate(clean_bullets):
            bp = b_tf.paragraphs[0] if idx == 0 else b_tf.add_paragraph()
            bp.text = f"• {bullet}"
            bp.font.size = Pt(20)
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


async def generate_deck(client: genai.Client, topic: str) -> tuple[str, list[dict]]:
    prompt = (
        f"Создай структуру презентации на тему: {topic}. "
        "Верни строго валидный JSON без пояснений и markdown-разметки в формате:\n"
        '{"title": "Название", "slides": [{"heading": "Заголовок", "bullets": ["Тезис 1", "Тезис 2"]}]} '
        "Сделай 5-6 содержательных слайдов на русском языке."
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
    return _parse_deck_json(raw, topic)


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
        await message.answer(
            "Привет! Отправь тему презентации текстом — я сгенерирую и пришлю файл .pptx."
        )

    @dp.message(F.text)
    async def handle_topic(message: Message) -> None:
        topic = (message.text or "").strip()
        if not topic:
            return
        if topic.startswith("/"):
            return

        wait_msg = await message.answer("Генерирую презентацию, подожди немного...")
        try:
            title, slides = await generate_deck(client, topic[:500])
            pptx_bytes = await asyncio.to_thread(build_pptx, title, slides)
            safe_name = re.sub(r"[^a-zA-Z0-9_-]+", "_", title).strip("_")[:40] or "presentation"
            doc = BufferedInputFile(pptx_bytes, filename=f"{safe_name}.pptx")
            await message.answer_document(doc, caption=title)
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
