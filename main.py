import os
import asyncio
import logging
from datetime import datetime
from uuid import uuid4

from dotenv import load_dotenv
from aiogram import Bot, Dispatcher, types
from aiogram.filters import Command
from aiogram.types import InputFile
from pptx import Presentation
from pptx.util import Pt
import openai

# .env faylni yuklaymiz
load_dotenv()

TELEGRAM_TOKEN = os.getenv("TELEGRAM_TOKEN")
OPENAI_API_KEY = os.getenv("OPENAI_API_KEY")
CHANNEL_ID = os.getenv("CHANNEL_ID", "")
MAX_WORKERS = int(os.getenv("MAX_WORKERS", "3"))

if not TELEGRAM_TOKEN or not OPENAI_API_KEY:
    raise SystemExit("TELEGRAM_TOKEN va OPENAI_API_KEY .env faylda to'g'ri yozilganini tekshiring.")

openai.api_key = OPENAI_API_KEY

logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)

bot = Bot(token=TELEGRAM_TOKEN)
dp = Dispatcher()

task_queue = asyncio.Queue()


def build_prompt(topic: str, slides_estimate: int = 15) -> str:
    return (
        f"Create a structured presentation on the topic: '{topic}'. "
        f"Make around {slides_estimate} slides. For each slide provide a title and 3-6 bullet points. "
        "Return the response in plain text with slide separators like '--- SLIDE n ---'."
    )


async def call_openai(prompt: str) -> str:
    def sync_call():
        response = openai.ChatCompletion.create(
            model="gpt-4o-mini",
            messages=[{"role": "user", "content": prompt}],
            max_tokens=2500,
            temperature=0.6,
        )
        return response["choices"][0]["message"]["content"]

    return await asyncio.to_thread(sync_call)


def create_pptx_from_text(topic: str, ai_text: str, filename: str):
    prs = Presentation()

    title_slide_layout = prs.slide_layouts[0]
    slide = prs.slides.add_slide(title_slide_layout)
    title = slide.shapes.title
    subtitle = slide.placeholders[1]
    title.text = topic
    subtitle.text = f"Generated: {datetime.utcnow().strftime('%Y-%m-%d %H:%M UTC')}"

    parts = [p.strip() for p in ai_text.split('---') if p.strip()]
    slides = []

    if not parts:
        lines = ai_text.splitlines()
        chunk_size = max(5, len(lines) // 15 or 1)
        for i in range(0, len(lines), chunk_size):
            slides.append("\n".join(lines[i:i + chunk_size]))
    else:
        slides = parts

    for block in slides:
        lines = [l.strip() for l in block.splitlines() if l.strip()]
        if not lines:
            continue

        slide_layout = prs.slide_layouts[1]
        s = prs.slides.add_slide(slide_layout)
        s.shapes.title.text = lines[0][:80]
        body = s.shapes.placeholders[1].text_frame

        first = True
        for ln in lines[1:]:
            if first:
                body.text = ln[:200]
                body.paragraphs[0].font.size = Pt(18)
                first = False
            else:
                p = body.add_paragraph()
                p.text = ln[:200]
                p.level = 0
                p.font.size = Pt(18)

    prs.save(filename)


async def worker(name: int):
    logger.info(f"Worker-{name} started")
    while True:
        task = await task_queue.get()
        try:
            user_id = task["user_id"]
            topic = task["topic"]
            slides_est = task.get("slides_est", 15)
            logger.info(f"Worker-{name}: topic='{topic}' user={user_id}")

            await bot.send_message(
                user_id,
                f"📥 Mavzu qabul qilindi: *{topic}*\n🔄 Taqdimot tayyorlanmoqda...",
                parse_mode="Markdown",
            )

            prompt = build_prompt(topic, slides_est)
            ai_output = await call_openai(prompt)

            uid = uuid4().hex
            filename = f"presentation_{uid}.pptx"

            await asyncio.to_thread(create_pptx_from_text, topic, ai_output, filename)

            await bot.send_document(
                user_id,
                InputFile(filename),
                caption=f"Taqdimot: {topic}",
            )

            if CHANNEL_ID:
                try:
                    await bot.send_document(
                        CHANNEL_ID,
                        InputFile(filename),
                        caption=f"Auto-post: {topic}",
                    )
                except Exception as e:
                    logger.warning(f"Kanalga yuborishda xatolik: {e}")

            try:
                os.remove(filename)
            except OSError:
                pass

            await bot.send_message(user_id, "✅ Taqdimot tayyor bo'ldi.")

        except Exception as e:
            logger.exception("Xatolik worker ichida")
            try:
                await bot.send_message(
                    task.get("user_id"),
                    "⚠️ Taqdimot yaratishda xatolik yuz berdi. Keyinroq qayta urinib ko'ring.",
                )
            except Exception:
                pass
        finally:
            task_queue.task_done()


@dp.message(Command(commands=["start", "help"]))
async def cmd_start(message: types.Message):
    await message.answer(
        "Salom! Menga taqdimot mavzusini yuboring.\n"
        "Men 12–20 betlik PPT tayyorlab beraman va agar sozlangan bo'lsa kanalga ham joylayman."
    )


@dp.message()
async def handle_text(message: types.Message):
    topic = message.text.strip()
    if len(topic) < 3:
        await message.answer("Iltimos mavzuni aniqroq yozing.")
        return

    task_id = uuid4().hex[:8]
    await task_queue.put(
        {
            "user_id": message.from_user.id,
            "topic": topic,
            "slides_est": 15,
        }
    )
    await message.answer(
        f"✅ Mavzu qabul qilindi.\nNavbat ID: `{task_id}`\n"
        f"Taqdimot tayyor bo'lgach, bu yerga fayl sifatida yuboraman.",
        parse_mode="Markdown",
    )


async def main():
    # workerlarni ishga tushiramiz
    for i in range(MAX_WORKERS):
        asyncio.create_task(worker(i + 1))
    logger.info("Bot ishga tushdi, workerlar start oldi.")
    await dp.start_polling(bot)


if __name__ == "__main__":
    asyncio.run(main())
