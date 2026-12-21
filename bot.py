import asyncio
import io
import json
import os
import re

from aiogram import Bot, Dispatcher, F
from aiogram.filters import CommandStart
from aiogram.types import BufferedInputFile, Message
from google import genai
from pptx import Presentation
from pptx.util import Inches, Pt

BOT_TOKEN = os.environ["BOT_TOKEN"]
GEMINI_API_KEY = os.environ["GEMINI_API_KEY"]
MODEL_NAME = "gemini-3.5-flash-lite"

bot = Bot(token=BOT_TOKEN)
dp = Dispatcher()
client = genai.Client(api_key=GEMINI_API_KEY)


def _extract_json(text: str) -> dict:
    cleaned = text.strip()
    cleaned = re.sub(r"^```(?:json)?\s*", "", cleaned)
    cleaned = re.sub(r"\s*```$", "", cleaned)
    return json.loads(cleaned)


def _build_pptx(data: dict) -> bytes:
    prs = Presentation()
    title_layout = prs.slide_layouts[0]
    content_layout = prs.slide_layouts[1]

    slide = prs.slides.add_slide(title_layout)
    slide.shapes.title.text = str(data.get("title") or "Презентация")
    if slide.placeholders[1]:
        slide.placeholders[1].text = str(data.get("subtitle") or "Сгенерировано ботом")

    for item in data.get("slides", [])[:10]:
        s = prs.slides.add_slide(content_layout)
        s.shapes.title.text = str(item.get("heading") or "Слайд")
        body = s.placeholders[1].text_frame
        body.clear()
        bullets = item.get("bullets") or []
        for idx, bullet in enumerate(bullets[:6]):
            p = body.paragraphs[0] if idx == 0 else body.add_paragraph()
            p.text = str(bullet)
            p.font.size = Pt(20)

    out = io.BytesIO()
    prs.save(out)
    return out.getvalue()


@dp.message(CommandStart())
async def cmd_start(message: Message) -> None:
    await message.answer("Привет! Напиши тему — соберу презентацию (.pptx).")


@dp.message(F.text)
async def handle_topic(message: Message) -> None:
    topic = message.text.strip()
    status_msg = await message.answer("Собираю презентацию...")

    prompt = (
        f"Создай структуру презентации на тему: «{topic}». "
        "Верни ТОЛЬКО валидный JSON без пояснений по схеме: "
        '{"title": "...", "subtitle": "...", "slides": [{"heading": "...", "bullets": ["...", "..."]}]} '
        "Сделай 5–7 содержательных слайдов на русском языке."
    )

    try:
        response = await asyncio.to_thread(
            client.models.generate_content,
            model=MODEL_NAME,
            contents=prompt,
        )
        raw_text = response.text or ""
        data = _extract_json(raw_text)
        pptx_bytes = await asyncio.to_thread(_build_pptx, data)

        safe_name = re.sub(r"[^a-zA-Z0-9_-]+", "_", topic).strip("_")[:30] or "presentation"
        doc = BufferedInputFile(pptx_bytes, filename=f"{safe_name}.pptx")
        await message.answer_document(doc, caption=f"Готово: {data.get('title') or topic}")
    except Exception as exc:
        await message.answer(f"Ошибка: {exc}")
    finally:
        try:
            await status_msg.delete()
        except Exception:
            pass


async def main() -> None:
    await bot.delete_webhook(drop_pending_updates=True)
    await dp.start_polling(bot)


if __name__ == "__main__":
    asyncio.run(main())
