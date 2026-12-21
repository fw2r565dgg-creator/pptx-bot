import asyncio
import logging
import os
import tempfile

from aiohttp import web
from aiogram import Bot, Dispatcher, types
from aiogram.filters import CommandStart
from aiogram.types import FSInputFile
from google import genai
from pptx import Presentation

logging.basicConfig(level=logging.INFO)

BOT_TOKEN = os.getenv("BOT_TOKEN")
GEMINI_API_KEY = os.getenv("GEMINI_API_KEY")
RENDER_EXTERNAL_URL = os.getenv("RENDER_EXTERNAL_URL")
PORT = int(os.getenv("PORT", "10000"))

if not BOT_TOKEN or not GEMINI_API_KEY:
    raise RuntimeError("Добавь BOT_TOKEN и GEMINI_API_KEY в Environment на Render")

bot = Bot(token=BOT_TOKEN)
dp = Dispatcher()
client = genai.Client(api_key=GEMINI_API_KEY)


@dp.message(CommandStart())
async def cmd_start(message: types.Message):
    await message.answer("Привет! Напиши тему — соберу презентацию (.pptx).")


@dp.message()
async def make_presentation(message: types.Message):
    topic = (message.text or "").strip()
    if not topic:
        await message.answer("Отправь текстовую тему.")
        return

    status = await message.answer("Генерирую презентацию...")
    prompt = (
        f"Сделай структуру презентации на тему: '{topic}'. "
        "Ровно 5 слайдов. Для каждого: короткий заголовок и 3 кратких тезиса."
    )

    pptx_path = None
    try:
        response = await asyncio.to_thread(
            client.models.generate_content,
            model="gemini-2.5-flash",
            contents=prompt,
        )
        text = (response.text or "").strip() or topic

        prs = Presentation()
        slide = prs.slides.add_slide(prs.slide_layouts[1])
        slide.shapes.title.text = topic[:120]
        slide.placeholders[1].text = text[:2000]

        with tempfile.NamedTemporaryFile(suffix=".pptx", delete=False) as tmp:
            pptx_path = tmp.name
        prs.save(pptx_path)

        await message.answer_document(
            FSInputFile(pptx_path, filename="presentation.pptx")
        )
    except Exception as exc:
        logging.exception("Ошибка генерации")
        await message.answer(f"Ошибка: {exc}")
    finally:
        if pptx_path and os.path.exists(pptx_path):
            os.remove(pptx_path)
        try:
            await status.delete()
        except Exception:
            pass


async def handle_webhook(request: web.Request) -> web.Response:
    data = await request.json()
    update = types.Update.model_validate(data)
    await dp.feed_update(bot, update)
    return web.Response(text="ok")


async def health(request: web.Request) -> web.Response:
    return web.Response(text="alive")


async def main():
    if RENDER_EXTERNAL_URL:
        webhook_url = f"{RENDER_EXTERNAL_URL.rstrip('/')}/webhook"
        await bot.set_webhook(webhook_url)
        logging.info("Webhook установлен: %s", webhook_url)

    app = web.Application()
    app.router.add_get("/", health)
    app.router.add_post("/webhook", handle_webhook)

    runner = web.AppRunner(app)
    await runner.setup()
    site = web.TCPSite(runner, "0.0.0.0", PORT)
    await site.start()

    while True:
        await asyncio.sleep(3600)


if __name__ == "__main__":
    asyncio.run(main())
