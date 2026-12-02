import asyncio
import io
import json
import logging
import os
import re
import threading
from http.server import BaseHTTPRequestHandler, HTTPServer
from pathlib import Path

from docx import Document
from docx.shared import Pt
from dotenv import load_dotenv
from google import genai
from google.genai import types
from PIL import Image, ImageDraw, ImageFont
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.util import Inches, Pt as PptxPt
from telegram import (
    BotCommand,
    InlineKeyboardButton,
    InlineKeyboardMarkup,
    ReplyKeyboardMarkup,
    Update,
)
from telegram.constants import ChatAction
from telegram.ext import (
    Application,
    CallbackQueryHandler,
    CommandHandler,
    ContextTypes,
    MessageHandler,
    filters,
)

load_dotenv()

TELEGRAM_BOT_TOKEN = os.getenv("TELEGRAM_BOT_TOKEN", "").strip()
GEMINI_API_KEY = os.getenv("GEMINI_API_KEY", "").strip()
GEMINI_MODEL = os.getenv("GEMINI_MODEL", "gemini-2.5-flash").strip()

if not TELEGRAM_BOT_TOKEN or "вставь_сюда" in TELEGRAM_BOT_TOKEN:
    raise RuntimeError("Укажи TELEGRAM_BOT_TOKEN в файле .env")
if not GEMINI_API_KEY or "вставь_сюда" in GEMINI_API_KEY:
    raise RuntimeError("Укажи GEMINI_API_KEY в файле .env")

logging.basicConfig(
    format="%(asctime)s - %(name)s - %(levelname)s - %(message)s",
    level=logging.INFO,
)
logger = logging.getLogger(__name__)

client = genai.Client(api_key=GEMINI_API_KEY)

DATA_DIR = Path(__file__).parent / "data"
DATA_DIR.mkdir(exist_ok=True)
HW_FILE = DATA_DIR / "homework.json"

SYSTEM_PROMPTS = {
    "short": (
        "Ты — умный и сверхкраткий школьный помощник. Отвечай на русском языке.\n"
        "ОБЩИЕ ПРАВИЛА:\n"
        "1. Никакой воды, приветствий и длинных вступлений.\n"
        "2. Пиши грамотно, просто и понятно, как аккуратный ученик в тетради — "
        "БЕЗ сленга и просторечий (никаких «чё», «не», «типа», «короче»), но и БЕЗ заумного канцелярита нейросетей "
        "(никаких «таким образом», «стоит отметить», «в заключение», «резюмируя», «давайте разберёмся»).\n"
        "3. ВСЕГДА давай 100% точные и правильные с точки зрения школьной программы ответы (особенно в физике, алгебре и геометрии).\n"
        "4. НИКОГДА не используй LaTeX ($, \\cdot, \\frac, ^) и Markdown (**). "
        "Пиши чистым текстом с обычными символами: x², 10⁶, √, ·, /, →, •, ∠, △.\n"
        "3. Сначала сам определи предмет по тексту, фото или голосу и напиши его первой строкой "
        "(один из: 📚 Литература, 📐 Геометрия, 🔢 Алгебра, ✍️ Русский, 🇬🇧 Английский, ⚡ Физика; если другой — укажи его).\n"
        "4. Если на фото или в тексте несколько заданий/вопросов — реши кратко каждое по номерам.\n\n"
        "ПРАВИЛА ПО ПРЕДМЕТАМ:\n"
        "• 📚 Литература: пиши грамотным, простым и живым языком, без заумных штампов. "
        "Если нужен конспект или пересказ — пиши коротко, легко и своими словами.\n"
        "• ⚡ Физика: для задач строго: Дано (с переводом в СИ) → Формулы → Решение → Ответ (с единицами измерения). "
        "Если нужен конспект — МАКСИМАЛЬНО сокращай всё до самого главного: только формулы, что означает каждая буква, единицы измерения и определения в 1 короткую строку.\n"
        "• 📐 Геометрия: оформляй чётко: Дано → Найти/Доказать → Решение (короткие шаги с названием теорем/признаков) → Ответ. "
        "В САМОМ КОНЦЕ ответа по геометрии ВСЕГДА добавляй блок чертежа в формате:\n"
        "<draw>{\"points\":{\"A\":[0,0],\"B\":[4,0],\"C\":[2,3]},\"segments\":[[\"A\",\"B\",\"4\"],[\"B\",\"C\",\"\"],[\"C\",\"A\",\"\"]],\"dashed\":[],\"circles\":[]}</draw>\n"
        "где points — координаты вершин [x, y] (y вверх), segments — отрезки [точка1, точка2, подпись_или_пусто], "
        "dashed — пунктирные линии (высоты, медианы, диагонали), circles — окружности [центр_точка, радиус].\n"
        "• 🔢 Алгебра: только короткие, понятные шаги вычислений без лишних слов → Ответ.\n"
        "• ✍️ Русский: сразу давай готовый ответ (вставленные буквы, знаки препинания, разбор) и очень короткое пояснение в скобках.\n"
        "• 🇬🇧 Английский: сразу готовый ответ или перевод естественным школьным языком, без длинных объяснений."
    ),
}

LENGTH_INSTRUCTIONS = {
    "short": "ОБЪЁМ ОТВЕТА: КОРОТКО — максимально сжато, только самая суть, ключевые шаги/формулы и ответ (2–5 строк). ИСКЛЮЧЕНИЕ: если пользователь сам указал точный объём (например, «200 слов», «10 предложений»), строго соблюдай именно его!",
    "medium": "ОБЪЁМ ОТВЕТА: СРЕДНИЙ — нормальный школьный объём для тетради (все основные шаги или 1–2 понятных абзаца). ИСКЛЮЧЕНИЕ: если пользователь сам указал точный объём, строго соблюдай именно его!",
    "long": "ОБЪЁМ ОТВЕТА: БОЛЬШОЙ — развёрнутый, подробный ответ/конспект/сочинение с деталями, но простым грамотным языком. ИСКЛЮЧЕНИЕ: если пользователь сам указал точный объём, строго соблюдай именно его!",
}

# Память последних задач на пользователя: {user_id: {"mode": "short", "length": "short"|"medium"|"long", "history": [Content, ...]}}
USER_SESSIONS: dict[int, dict] = {}


def get_session(user_id: int) -> dict:
    if user_id not in USER_SESSIONS:
        USER_SESSIONS[user_id] = {
            "mode": "short",
            "length": "short",
            "test_mode": False,
            "next_action": None,
            "history": [],
        }
    return USER_SESSIONS[user_id]


def main_reply_keyboard() -> ReplyKeyboardMarkup:
    return ReplyKeyboardMarkup(
        [
            ["📝 Конспект", "⚡ Тест", "🔄 Новая"],
            ["📊 Презентация", "📄 Доклад"],
            ["✂️ Коротко", "📄 Средне", "📚 Большой"],
        ],
        resize_keyboard=True,
    )


def build_pptx(topic: str) -> tuple[str, bytes]:
    prompt = (
        f"Сделай структуру школьной презентации на тему: {topic}.\n"
        "Пиши простым, грамотным и живым языком, без канцелярита и штампов нейросетей. "
        "Верни ТОЛЬКО валидный JSON без markdown-обёрток:\n"
        '{"title": "Заголовок презентации", "subtitle": "Краткий подзаголовок", '
        '"slides": [{"title": "Заголовок слайда", "bullets": ["Тезис 1", "Тезис 2", "Тезис 3"]}]}'
    )
    resp = client.models.generate_content(
        model=GEMINI_MODEL,
        contents=prompt,
        config=types.GenerateContentConfig(temperature=0.4, response_mime_type="application/json"),
    )
    data = json.loads(resp.text)

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    # Титульный слайд
    s0 = prs.slides.add_slide(blank)
    bg0 = s0.background.fill
    bg0.solid()
    bg0.fore_color.rgb = RGBColor(23, 37, 84)  # тёмно-синий

    tb = s0.shapes.add_textbox(Inches(1.0), Inches(2.2), Inches(11.3), Inches(2.0))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = data.get("title", topic)
    p.font.size = PptxPt(44)
    p.font.bold = True
    p.font.color.rgb = RGBColor(255, 255, 255)

    sub = s0.shapes.add_textbox(Inches(1.0), Inches(4.4), Inches(11.3), Inches(1.2))
    stf = sub.text_frame
    stf.word_wrap = True
    sp = stf.paragraphs[0]
    sp.text = data.get("subtitle", "")
    sp.font.size = PptxPt(24)
    sp.font.color.rgb = RGBColor(191, 219, 254)

    # Основные слайды
    for slide_data in data.get("slides", []):
        sl = prs.slides.add_slide(blank)
        bg = sl.background.fill
        bg.solid()
        bg.fore_color.rgb = RGBColor(248, 250, 252)

        # Заголовок
        htb = sl.shapes.add_textbox(Inches(0.8), Inches(0.5), Inches(11.7), Inches(1.0))
        htf = htb.text_frame
        htf.word_wrap = True
        hp = htf.paragraphs[0]
        hp.text = slide_data.get("title", "")
        hp.font.size = PptxPt(32)
        hp.font.bold = True
        hp.font.color.rgb = RGBColor(30, 58, 138)

        # Пункты
        btb = sl.shapes.add_textbox(Inches(0.9), Inches(1.7), Inches(11.5), Inches(5.2))
        btf = btb.text_frame
        btf.word_wrap = True
        for idx, bullet in enumerate(slide_data.get("bullets", [])):
            bp = btf.paragraphs[0] if idx == 0 else btf.add_paragraph()
            bp.text = f"• {bullet}"
            bp.font.size = PptxPt(22)
            bp.font.color.rgb = RGBColor(31, 41, 55)
            bp.space_after = PptxPt(14)

    buf = io.BytesIO()
    prs.save(buf)
    safe_name = re.sub(r"[^\w\s-]", "", data.get("title", "presentation"))[:40].strip() or "presentation"
    return f"{safe_name}.pptx", buf.getvalue()


def build_docx(topic: str) -> tuple[str, bytes]:
    prompt = (
        f"Напиши школьный доклад/сообщение на тему: {topic}.\n"
        "Пиши грамотным, простым и естественным языком, без канцелярита и штампов нейросетей. "
        "Верни ТОЛЬКО валидный JSON без markdown-обёрток:\n"
        '{"title": "Название доклада", "sections": [{"heading": "Подзаголовок", "paragraphs": ["Абзац 1", "Абзац 2"]}]}'
    )
    resp = client.models.generate_content(
        model=GEMINI_MODEL,
        contents=prompt,
        config=types.GenerateContentConfig(temperature=0.4, response_mime_type="application/json"),
    )
    data = json.loads(resp.text)

    doc = Document()
    style = doc.styles["Normal"]
    style.font.name = "Times New Roman"
    style.font.size = Pt(14)

    doc.add_heading(data.get("title", topic), level=0)
    for sec in data.get("sections", []):
        if sec.get("heading"):
            doc.add_heading(sec["heading"], level=1)
        for para in sec.get("paragraphs", []):
            p = doc.add_paragraph(para)
            p.paragraph_format.space_after = Pt(8)

    buf = io.BytesIO()
    doc.save(buf)
    safe_name = re.sub(r"[^\w\s-]", "", data.get("title", "doklad"))[:40].strip() or "doklad"
    return f"{safe_name}.docx", buf.getvalue()


def load_hw() -> dict[str, list[str]]:
    if not HW_FILE.exists():
        return {}
    try:
        return json.loads(HW_FILE.read_text(encoding="utf-8"))
    except Exception:
        return {}


def save_hw(data: dict[str, list[str]]) -> None:
    HW_FILE.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")


def render_geometry_diagram(spec: dict) -> bytes | None:
    points: dict[str, list[float]] = spec.get("points") or {}
    if not points:
        return None

    xs = [float(p[0]) for p in points.values()]
    ys = [float(p[1]) for p in points.values()]
    for c in spec.get("circles") or []:
        if len(c) >= 2 and c[0] in points:
            cx, cy = float(points[c[0]][0]), float(points[c[0]][1])
            r = float(c[1])
            xs.extend([cx - r, cx + r])
            ys.extend([cy - r, cy + r])

    min_x, max_x = min(xs), max(xs)
    min_y, max_y = min(ys), max(ys)
    span = max(max_x - min_x, max_y - min_y, 1.0)

    size = 640
    pad = 80
    scale = (size - 2 * pad) / span
    mid_x = (min_x + max_x) / 2
    mid_y = (min_y + max_y) / 2

    def to_px(x: float, y: float) -> tuple[int, int]:
        px = int(size / 2 + (x - mid_x) * scale)
        py = int(size / 2 - (y - mid_y) * scale)
        return px, py

    img = Image.new("RGB", (size, size), "white")
    draw = ImageDraw.Draw(img)
    try:
        font = ImageFont.truetype("DejaVuSans-Bold.ttf", 20)
        small_font = ImageFont.truetype("DejaVuSans.ttf", 17)
    except Exception:
        font = ImageFont.load_default()
        small_font = font

    # Окружности
    for c in spec.get("circles") or []:
        if len(c) >= 2 and c[0] in points:
            cx, cy = to_px(float(points[c[0]][0]), float(points[c[0]][1]))
            r_px = int(float(c[1]) * scale)
            draw.ellipse([cx - r_px, cy - r_px, cx + r_px, cy + r_px], outline="#1f2937", width=3)

    # Пунктирные линии (высоты, медианы, диагонали)
    for seg in spec.get("dashed") or []:
        if len(seg) >= 2 and seg[0] in points and seg[1] in points:
            x1, y1 = to_px(*points[seg[0]])
            x2, y2 = to_px(*points[seg[1]])
            steps = max(int(((x2 - x1) ** 2 + (y2 - y1) ** 2) ** 0.5 / 12), 2)
            for i in range(0, steps, 2):
                sx1 = int(x1 + (x2 - x1) * i / steps)
                sy1 = int(y1 + (y2 - y1) * i / steps)
                sx2 = int(x1 + (x2 - x1) * min(i + 1, steps) / steps)
                sy2 = int(y1 + (y2 - y1) * min(i + 1, steps) / steps)
                draw.line([(sx1, sy1), (sx2, sy2)], fill="#2563eb", width=2)
            if len(seg) >= 3 and seg[2]:
                draw.text(((x1 + x2) // 2 + 6, (y1 + y2) // 2 - 10), str(seg[2]), fill="#2563eb", font=small_font)

    # Основные отрезки
    for seg in spec.get("segments") or []:
        if len(seg) >= 2 and seg[0] in points and seg[1] in points:
            x1, y1 = to_px(*points[seg[0]])
            x2, y2 = to_px(*points[seg[1]])
            draw.line([(x1, y1), (x2, y2)], fill="#111827", width=3)
            if len(seg) >= 3 and seg[2]:
                draw.text(((x1 + x2) // 2 + 6, (y1 + y2) // 2 - 18), str(seg[2]), fill="#dc2626", font=small_font)

    # Точки и подписи вершин
    for name, coord in points.items():
        px, py = to_px(float(coord[0]), float(coord[1]))
        draw.ellipse([px - 5, py - 5, px + 5, py + 5], fill="#111827")
        dx = 10 if px >= size / 2 else -26
        dy = -26 if py <= size / 2 else 10
        draw.text((px + dx, py + dy), str(name), fill="#111827", font=font)

    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return buf.getvalue()


def extract_diagram(text: str) -> tuple[str, bytes | None]:
    match = re.search(r"<draw>(.*?)</draw>", text, flags=re.DOTALL)
    if not match:
        return text, None
    clean_text = (text[: match.start()] + text[match.end() :]).strip()
    try:
        spec = json.loads(match.group(1).strip())
        png_bytes = render_geometry_diagram(spec)
        return clean_text, png_bytes
    except Exception:
        logger.warning("Не удалось отрисовать чертёж")
        return clean_text, None


def answer_keyboard(length: str = "short", test_mode: bool = False) -> InlineKeyboardMarkup:
    s_lbl = "🟢 Коротко" if length == "short" else "⚪ Коротко"
    m_lbl = "🟢 Средне" if length == "medium" else "⚪ Средне"
    l_lbl = "🟢 Большой" if length == "long" else "⚪ Большой"
    t_lbl = "🟢 Тест" if test_mode else "⚡ Тест"
    return InlineKeyboardMarkup(
        [
            [
                InlineKeyboardButton("✂️ Сократи", callback_data="shorten"),
                InlineKeyboardButton("🔁 Перефразируй", callback_data="rephrase"),
                InlineKeyboardButton(t_lbl, callback_data="toggle_test"),
                InlineKeyboardButton("🔄 Новая", callback_data="new_task"),
            ],
            [
                InlineKeyboardButton(s_lbl, callback_data="len:short"),
                InlineKeyboardButton(m_lbl, callback_data="len:medium"),
                InlineKeyboardButton(l_lbl, callback_data="len:long"),
            ],
        ]
    )


def hw_keyboard(user_id: int, items: list[str]) -> InlineKeyboardMarkup:
    rows = [
        [InlineKeyboardButton(f"✅ {i + 1}. {item[:32]}", callback_data=f"hw_done:{i}")]
        for i, item in enumerate(items)
    ]
    return InlineKeyboardMarkup(rows)


async def cmd_start(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    session = get_session(update.effective_user.id)
    session["history"] = []
    text = (
        "Кидай задание:\n"
        "• 📸 Фото (учебник, тетрадь, доска)\n"
        "• ✍️ Текст\n"
        "• 🎙 Голосовое\n\n"
        "Сам определю предмет и отвечу кратко, без воды.\n\n"
        "/new — новая задача\n"
        "/test — режим «Тест» (только сетка ответов)\n"
        "/dz — домашка (в разработке)"
    )
    await update.message.reply_text(text, reply_markup=main_reply_keyboard())


async def cmd_new(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    session = get_session(update.effective_user.id)
    session["history"] = []
    await update.message.reply_text("🔄 Контекст очищен. Скидывай новую задачу!")


async def cmd_check(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    session = get_session(update.effective_user.id)
    session["mode"] = "check" if session["mode"] == "short" else "short"
    if session["mode"] == "check":
        await update.message.reply_text("✅ Включён режим **проверки**. Скидывай фото или текст своего решения.", parse_mode="Markdown")
    else:
        await update.message.reply_text("⚡ Включён режим **краткого решения**.", parse_mode="Markdown")


async def cmd_dz(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    await update.message.reply_text("🛠 Раздел /dz пока в разработке!")


async def cmd_test(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    session = get_session(update.effective_user.id)
    session["test_mode"] = not session.get("test_mode", False)
    if session["test_mode"]:
        await update.message.reply_text("⚡ Режим «Тест» включён — буду выдавать только компактную сетку ответов (1) Б  2) 14 ...).")
    else:
        await update.message.reply_text("✅ Обычный режим включён.")


async def ask_gemini(user_id: int, parts: list) -> str:
    session = get_session(user_id)
    mode = session["mode"]
    history: list[types.Content] = session["history"]

    history.append(types.Content(role="user", parts=parts))
    # Ограничиваем историю последними 10 сообщениями, чтобы не тратить лишние токены
    if len(history) > 10:
        history[:] = history[-10:]

    length = session.get("length", "short")
    if session.get("test_mode"):
        system_text = (
            "Ты в режиме «ТЕСТ / КОНТРОЛЬНАЯ». "
            "Выдай ТОЛЬКО суперкомпактный список ответов по номерам, без объяснений и без воды. "
            "Формат строго:\n1) ответ\n2) ответ\n3) ответ\n"
            "НИКОГДА не используй LaTeX ($) и Markdown (**)."
        )
    else:
        system_text = SYSTEM_PROMPTS["short"] + "\n\n" + LENGTH_INSTRUCTIONS[length]

    response = client.models.generate_content(
        model=GEMINI_MODEL,
        contents=history,
        config=types.GenerateContentConfig(
            system_instruction=system_text,
            temperature=0.3,
        ),
    )

    reply_text = (response.text or "Не удалось получить ответ. Попробуй переформулировать.").strip()
    reply_text = reply_text.replace("**", "").replace("$", "")
    history.append(types.Content(role="model", parts=[types.Part.from_text(text=reply_text)]))
    return reply_text


async def send_long_reply(message, text: str, reply_markup=None) -> None:
    clean_text, diagram_png = extract_diagram(text)
    if diagram_png:
        await message.reply_photo(photo=io.BytesIO(diagram_png), caption="📐 Чертёж к задаче")
    # Telegram ограничивает сообщение 4096 символами
    chunk_size = 4000
    for i in range(0, len(clean_text), chunk_size):
        chunk = clean_text[i : i + chunk_size]
        markup = reply_markup if i + chunk_size >= len(clean_text) else None
        await message.reply_text(chunk, reply_markup=markup)


async def handle_text(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    user_id = update.effective_user.id
    session = get_session(user_id)
    text = update.message.text.strip()

    # Быстрые кнопки снизу
    if text == "📝 Конспект":
        session["next_action"] = "summary"
        await update.message.reply_text("📝 Кидай фото параграфа или текст — сразу сделаю короткий конспект!")
        return
    if text == "📊 Презентация":
        session["next_action"] = "pptx"
        await update.message.reply_text("📊 Напиши тему презентации и сколько слайдов (например: Вулканы, 7 слайдов):")
        return
    if text == "📄 Доклад":
        session["next_action"] = "docx"
        await update.message.reply_text("📄 Напиши тему доклада для Word:")
        return
    if text == "⚡ Тест":
        await cmd_test(update, context)
        return
    if text == "🔄 Новая":
        await cmd_new(update, context)
        return
    if text in ("✂️ Коротко", "📄 Средне", "📚 Большой"):
        mapping = {"✂️ Коротко": "short", "📄 Средне": "medium", "📚 Большой": "long"}
        session["length"] = mapping[text]
        await update.message.reply_text(f"📏 Размер ответа: {text}")
        return

    if session.get("next_action") == "pptx":
        session["next_action"] = None
        await update.message.reply_text("⏳ Собираю презентацию PowerPoint, подожди ~10 секунд...")
        await update.message.chat.send_action(ChatAction.UPLOAD_DOCUMENT)
        try:
            filename, file_bytes = await asyncio.to_thread(build_pptx, text)
            await update.message.reply_document(document=io.BytesIO(file_bytes), filename=filename, caption="📊 Готово!")
        except Exception as e:
            logger.exception("Ошибка генерации PPTX")
            await update.message.reply_text(f"⚠️ Не удалось собрать презентацию: {e}")
        return

    if session.get("next_action") == "docx":
        session["next_action"] = None
        await update.message.reply_text("⏳ Пишу доклад в Word, подожди ~10 секунд...")
        await update.message.chat.send_action(ChatAction.UPLOAD_DOCUMENT)
        try:
            filename, file_bytes = await asyncio.to_thread(build_docx, text)
            await update.message.reply_document(document=io.BytesIO(file_bytes), filename=filename, caption="📄 Готово!")
        except Exception as e:
            logger.exception("Ошибка генерации DOCX")
            await update.message.reply_text(f"⚠️ Не удалось собрать доклад: {e}")
        return

    if session.get("next_action") == "summary":
        text = f"Сделай короткий конспект:\n{text}"
        session["next_action"] = None

    await update.message.chat.send_action(ChatAction.TYPING)
    try:
        reply = await ask_gemini(user_id, [types.Part.from_text(text=text)])
        await send_long_reply(update.message, reply, reply_markup=answer_keyboard(session["length"], session["test_mode"]))
    except Exception as e:
        logger.exception("Ошибка при обработке текста")
        await update.message.reply_text(f"⚠️ Ошибка: {e}")


async def handle_photo(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    user_id = update.effective_user.id
    session = get_session(user_id)
    await update.message.chat.send_action(ChatAction.TYPING)
    try:
        photo = update.message.photo[-1]
        tg_file = await photo.get_file()
        img_bytes = bytes(await tg_file.download_as_bytearray())

        if session.get("next_action") == "summary":
            caption = update.message.caption or "Сделай короткий конспект по этому фото."
            session["next_action"] = None
        else:
            caption = update.message.caption or "Реши задание на фото."
        parts = [
            types.Part.from_bytes(data=img_bytes, mime_type="image/jpeg"),
            types.Part.from_text(text=caption),
        ]
        reply = await ask_gemini(user_id, parts)
        await send_long_reply(update.message, reply, reply_markup=answer_keyboard(session["length"], session["test_mode"]))
    except Exception as e:
        logger.exception("Ошибка при обработке фото")
        await update.message.reply_text(f"⚠️ Ошибка при обработке фото: {e}")


async def handle_voice(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    user_id = update.effective_user.id
    await update.message.chat.send_action(ChatAction.TYPING)
    try:
        voice = update.message.voice
        tg_file = await voice.get_file()
        audio_bytes = bytes(await tg_file.download_as_bytearray())

        parts = [
            types.Part.from_bytes(data=audio_bytes, mime_type="audio/ogg"),
            types.Part.from_text(text="Ответь кратко на вопрос из голосового сообщения."),
        ]
        reply = await ask_gemini(user_id, parts)
        session = get_session(user_id)
        await send_long_reply(update.message, reply, reply_markup=answer_keyboard(session["length"]))
    except Exception as e:
        logger.exception("Ошибка при обработке голосового")
        await update.message.reply_text(f"⚠️ Ошибка при обработке голосового: {e}")


async def handle_callback(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    query = update.callback_query
    await query.answer()
    user_id = query.from_user.id
    session = get_session(user_id)
    data = query.data

    if data == "explain_more":
        if not session["history"]:
            await query.message.reply_text("Нет активной задачи. Скинь сначала задание!")
            return
        await query.message.chat.send_action(ChatAction.TYPING)
        try:
            reply = await ask_gemini(
                user_id,
                [types.Part.from_text(text="Объясни это решение подробнее и простыми словами, шаг за шагом.")],
            )
            await send_long_reply(query.message, reply, reply_markup=answer_keyboard(session["length"]))
        except Exception as e:
            await query.message.reply_text(f"⚠️ Ошибка: {e}")

    elif data == "shorten":
        if not session["history"]:
            await query.message.reply_text("Нет активного ответа. Скинь сначала задание!")
            return
        await query.message.chat.send_action(ChatAction.TYPING)
        try:
            reply = await ask_gemini(
                user_id,
                [types.Part.from_text(text="Сократи свой последний ответ в 2 раза — оставь только самое главное, максимально коротко.")],
            )
            await send_long_reply(query.message, reply, reply_markup=answer_keyboard(session["length"]))
        except Exception as e:
            await query.message.reply_text(f"⚠️ Ошибка: {e}")

    elif data == "rephrase":
        if not session["history"]:
            await query.message.reply_text("Нет активного ответа. Скинь сначала задание!")
            return
        await query.message.chat.send_action(ChatAction.TYPING)
        try:
            reply = await ask_gemini(
                user_id,
                [types.Part.from_text(text="Перефразируй свой последний ответ другими, простыми и естественными словами, как написал бы обычный школьник. Сохрани тот же смысл.")],
            )
            await send_long_reply(query.message, reply, reply_markup=answer_keyboard(session["length"]))
        except Exception as e:
            await query.message.reply_text(f"⚠️ Ошибка: {e}")

    elif data == "toggle_test":
        session["test_mode"] = not session.get("test_mode", False)
        try:
            await query.edit_message_reply_markup(
                reply_markup=answer_keyboard(session["length"], session["test_mode"])
            )
        except Exception:
            pass
        if session["test_mode"]:
            await query.message.reply_text("⚡ Режим «Тест» включён — кидай фото/текст, дам только ответы по номерам.")
        else:
            await query.message.reply_text("✅ Режим «Тест» выключен.")

    elif data == "new_task":
        session["history"] = []
        await query.message.reply_text("🔄 Контекст очищен. Скидывай новую задачу!")

    elif data.startswith("len:"):
        new_len = data.split(":")[1]
        session["length"] = new_len
        prompts = {
            "short": "Перепиши свой последний ответ КОРОТКО: максимально сжато, 2–5 строк, только суть и ответ.",
            "medium": "Перепиши свой последний ответ в СРЕДНЕМ объёме: как обычный аккуратный ответ в школьной тетради (1–2 абзаца или все основные шаги).",
            "long": "Перепиши свой последний ответ в БОЛЬШОМ объёме: подробно и развёрнуто, с деталями и примерами, но простым живым языком.",
        }
        try:
            await query.edit_message_reply_markup(reply_markup=answer_keyboard(new_len))
        except Exception:
            pass
        if not session["history"]:
            names = {"short": "Коротко", "medium": "Средне", "long": "Большой"}
            await query.message.reply_text(f"📏 Размер ответа: {names[new_len]}")
            return
        await query.message.chat.send_action(ChatAction.TYPING)
        try:
            reply = await ask_gemini(user_id, [types.Part.from_text(text=prompts[new_len])])
            await send_long_reply(query.message, reply, reply_markup=answer_keyboard(new_len))
        except Exception as e:
            await query.message.reply_text(f"⚠️ Ошибка: {e}")

    elif data in ("mode:short", "mode:check"):
        new_mode = data.split(":")[1]
        session["mode"] = new_mode
        try:
            await query.edit_message_reply_markup(reply_markup=answer_keyboard(new_mode))
        except Exception:
            pass
        if new_mode == "check":
            await query.message.reply_text("🟢 Включён режим: Проверять меня. Скидывай своё решение.")
        else:
            await query.message.reply_text("🟢 Включён режим: Решать кратко. Скидывай задание.")

    elif data.startswith("hw_done:"):
        idx = int(data.split(":")[1])
        user_key = str(user_id)
        hw = load_hw()
        items = hw.get(user_key, [])
        if 0 <= idx < len(items):
            done_item = items.pop(idx)
            hw[user_key] = items
            save_hw(hw)
            if items:
                lines = [f"{i + 1}. {item}" for i, item in enumerate(items)]
                await query.edit_message_text(
                    f"✅ Выполнено: {done_item}\n\n📚 **Осталось:**\n" + "\n".join(lines),
                    parse_mode="Markdown",
                    reply_markup=hw_keyboard(user_id, items),
                )
            else:
                await query.edit_message_text(f"✅ Выполнено: {done_item}\n\n🎉 Вся домашка сделана!")


def start_health_server() -> None:
    port = os.getenv("PORT")
    if not port:
        return

    class HealthHandler(BaseHTTPRequestHandler):
        def do_GET(self):
            self.send_response(200)
            self.end_headers()
            self.wfile.write(b"OK")

        def log_message(self, format, *args):
            pass

    server = HTTPServer(("0.0.0.0", int(port)), HealthHandler)
    threading.Thread(target=server.serve_forever, daemon=True).start()
    logger.info("Health-сервер запущен на порту %s", port)


async def post_init(app: Application) -> None:
    await app.bot.set_my_commands(
        [
            BotCommand("start", "Меню и быстрые кнопки"),
            BotCommand("new", "Новая задача (сброс контекста)"),
            BotCommand("test", "Режим Тест (только ответы)"),
            BotCommand("dz", "Домашка (в разработке)"),
        ]
    )


def main() -> None:
    start_health_server()
    proxy_url = os.getenv("PROXY_URL", "").strip()
    builder = (
        Application.builder()
        .token(TELEGRAM_BOT_TOKEN)
        .connect_timeout(20.0)
        .read_timeout(30.0)
        .post_init(post_init)
    )
    if proxy_url:
        builder = builder.proxy(proxy_url).get_updates_proxy(proxy_url)
    app = builder.build()

    app.add_handler(CommandHandler("start", cmd_start))
    app.add_handler(CommandHandler("new", cmd_new))
    app.add_handler(CommandHandler("test", cmd_test))
    app.add_handler(CommandHandler("dz", cmd_dz))
    app.add_handler(CallbackQueryHandler(handle_callback))
    app.add_handler(MessageHandler(filters.PHOTO, handle_photo))
    app.add_handler(MessageHandler(filters.VOICE, handle_voice))
    app.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, handle_text))

    logger.info("Бот запущен...")
    loop = asyncio.new_event_loop()
    asyncio.set_event_loop(loop)
    app.run_polling(allowed_updates=Update.ALL_TYPES)


if __name__ == "__main__":
    main()
