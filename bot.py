import asyncio
import io
import json
import logging
import os
import re
import sqlite3
import threading
from datetime import datetime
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
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt as PptxPt
import requests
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
STATS_DB = DATA_DIR / "stats.db"


def init_db() -> None:
    with sqlite3.connect(STATS_DB) as conn:
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS users (
                user_id INTEGER PRIMARY KEY,
                username TEXT,
                full_name TEXT,
                requests INTEGER DEFAULT 0,
                pptx_count INTEGER DEFAULT 0,
                docx_count INTEGER DEFAULT 0,
                last_seen TEXT
            )
            """
        )


def log_usage(user, kind: str = "req") -> None:
    if not user:
        return
    now = datetime.now().strftime("%d.%m %H:%M")
    username = f"@{user.username}" if user.username else ""
    full_name = user.full_name or "Без имени"
    inc_req = 1 if kind == "req" else 0
    inc_pptx = 1 if kind == "pptx" else 0
    inc_docx = 1 if kind == "docx" else 0
    try:
        with sqlite3.connect(STATS_DB) as conn:
            conn.execute(
                """
                INSERT INTO users (user_id, username, full_name, requests, pptx_count, docx_count, last_seen)
                VALUES (?, ?, ?, ?, ?, ?, ?)
                ON CONFLICT(user_id) DO UPDATE SET
                    username = excluded.username,
                    full_name = excluded.full_name,
                    requests = users.requests + excluded.requests,
                    pptx_count = users.pptx_count + excluded.pptx_count,
                    docx_count = users.docx_count + excluded.docx_count,
                    last_seen = excluded.last_seen
                """,
                (user.id, username, full_name, inc_req, inc_pptx, inc_docx, now),
            )
    except Exception:
        logger.warning("Не удалось записать статистику")


init_db()

SYSTEM_PROMPTS = {
    "short": (
        "Ты — умный и сверхкраткий школьный помощник. Отвечай на русском языке.\n"
        "ОБЩИЕ ПРАВИЛА:\n"
        "1. Никакой воды, приветствий и длинных вступлений.\n"
        "2. Пиши грамотно, просто и понятно, как аккуратный ученик в тетради — "
        "БЕЗ сленга и просторечий (никаких «чё», «не», «типа», «короче»), но и БЕЗ заумного канцелярита нейросетей "
        "(никаких «таким образом», «стоит отметить», «в заключение», «резюмируя», «давайте разберёмся»).\n"
        "3. ВСЕГДА давай 100% точные и правильные с точки зрения школьной программы ответы (особенно в физике, алгебре и геометрии). "
        "Используй ТОЛЬКО школьные формулы, теоремы и термины — никакой высшей математики или вузовской физики.\n"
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
        "• 📐 Геометрия: оформляй СТРОГО в школьном стиле (8 класс, Атанасян):\n"
        "  Дано: (коротко, например: ABCD — пар-м, AD = 8 см, ∠B = 150°)\n"
        "  Найти: (например: S_ABCD — ?)\n"
        "  Решение: строго по пронумерованным пунктам 1), 2), 3)...:\n"
        "  - пиши «Рассмотрим △... — прямоугольный:», указывай свойства прямо в строке через тире "
        "(например: «BK = 1/2 · AB = 6 (см) — катет, лежащий напротив угла в 30°, равен половине гипотенузы», "
        "«В пар-м сумма соседних углов равна 180°», «противоположные стороны и углы равны»);\n"
        "  - в теореме Пифагора сначала пиши формулу буквами (AB² = AC² + BC²), потом подставляй числа и упрощай корень (например, √136 = 2√34);\n"
        "  - единицы измерения в действиях пиши в скобках: 6 (см), 48 (см²).\n"
        "  Ответ: (например: S_ABCD = 48 см²).\n"
        "  В САМОМ КОНЦЕ ответа по геометрии ВСЕГДА добавляй блок чертежа <draw>...</draw> ДЛЯ КАЖДОЙ задачи (даже если на фото уже есть рисунок) в формате:\n"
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


PPTX_THEMES = {
    "dark": {
        "name": "🌌 Тёмная",
        "title_bg": RGBColor(15, 23, 42),
        "slide_bg": RGBColor(15, 23, 42),
        "accent": RGBColor(56, 189, 248),
        "title_fg": RGBColor(255, 255, 255),
        "sub_fg": RGBColor(148, 163, 184),
        "head_fg": RGBColor(56, 189, 248),
        "body_fg": RGBColor(226, 232, 240),
    },
    "light": {
        "name": "🌿 Светлая",
        "title_bg": RGBColor(6, 78, 59),
        "slide_bg": RGBColor(248, 250, 252),
        "accent": RGBColor(16, 185, 129),
        "title_fg": RGBColor(255, 255, 255),
        "sub_fg": RGBColor(167, 243, 208),
        "head_fg": RGBColor(6, 78, 59),
        "body_fg": RGBColor(30, 41, 59),
    },
    "classic": {
        "name": "🏛 Классика",
        "title_bg": RGBColor(30, 58, 138),
        "slide_bg": RGBColor(255, 251, 235),
        "accent": RGBColor(180, 83, 9),
        "title_fg": RGBColor(255, 255, 255),
        "sub_fg": RGBColor(219, 234, 254),
        "head_fg": RGBColor(30, 58, 138),
        "body_fg": RGBColor(41, 37, 36),
    },
    "vibrant": {
        "name": "🔥 Яркая",
        "title_bg": RGBColor(88, 28, 135),
        "slide_bg": RGBColor(250, 245, 255),
        "accent": RGBColor(244, 63, 94),
        "title_fg": RGBColor(255, 255, 255),
        "sub_fg": RGBColor(233, 213, 255),
        "head_fg": RGBColor(88, 28, 135),
        "body_fg": RGBColor(31, 41, 55),
    },
}


def pptx_theme_keyboard() -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup(
        [
            [
                InlineKeyboardButton("🌌 Тёмная", callback_data="pptx_theme:dark"),
                InlineKeyboardButton("🌿 Светлая", callback_data="pptx_theme:light"),
            ],
            [
                InlineKeyboardButton("🏛 Классика", callback_data="pptx_theme:classic"),
                InlineKeyboardButton("🔥 Яркая", callback_data="pptx_theme:vibrant"),
            ],
        ]
    )


def fetch_slide_image(query: str) -> bytes | None:
    if not query:
        return None
    try:
        headers = {"User-Agent": "SchoolBot/1.0 (https://github.com/stepansrbn-prog/destr)"}
        r = requests.get(
            "https://commons.wikimedia.org/w/api.php",
            params={
                "action": "query",
                "generator": "search",
                "gsrsearch": f"filetype:bitmap {query}",
                "gsrnamespace": 6,
                "gsrlimit": 3,
                "prop": "imageinfo",
                "iiprop": "url|mime",
                "iiurlwidth": 800,
                "format": "json",
            },
            headers=headers,
            timeout=6,
        )
        pages = (r.json().get("query") or {}).get("pages") or {}
        for page in pages.values():
            info = (page.get("imageinfo") or [{}])[0]
            mime = info.get("mime", "")
            img_url = info.get("thumburl") or info.get("url")
            if img_url and ("jpeg" in mime or "png" in mime):
                img_resp = requests.get(img_url, headers=headers, timeout=8)
                if img_resp.status_code == 200 and len(img_resp.content) > 2000:
                    return img_resp.content
    except Exception:
        pass
    return None


def build_pptx(topic: str, theme_key: str = "dark") -> tuple[str, bytes]:
    theme = PPTX_THEMES.get(theme_key, PPTX_THEMES["dark"])
    prompt = (
        f"Сделай структуру школьной презентации на тему: {topic}.\n"
        "Пиши простым, грамотным и живым языком, без канцелярита и штампов нейросетей. "
        "Для КАЖДОГО слайда обязательно укажи image_query — 2–3 ключевых слова на АНГЛИЙСКОМ для поиска фото в энциклопедии. "
        "Верни ТОЛЬКО валидный JSON без markdown-обёрток:\n"
        '{"title": "Заголовок презентации", "subtitle": "Краткий подзаголовок", '
        '"slides": [{"title": "Заголовок слайда", "bullets": ["Тезис 1", "Тезис 2", "Тезис 3"], "image_query": "volcano eruption"}]}'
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
    bg0.fore_color.rgb = theme["title_bg"]

    # Акцентная полоса слева
    bar0 = s0.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(0.35), Inches(7.5))
    bar0.fill.solid()
    bar0.fill.fore_color.rgb = theme["accent"]
    bar0.line.fill.background()

    tb = s0.shapes.add_textbox(Inches(1.1), Inches(2.0), Inches(11.2), Inches(2.2))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    run = p.add_run()
    run.text = data.get("title", topic)
    run.font.size = PptxPt(48)
    run.font.bold = True
    run.font.color.rgb = theme["title_fg"]

    sub = s0.shapes.add_textbox(Inches(1.1), Inches(4.4), Inches(11.2), Inches(1.4))
    stf = sub.text_frame
    stf.word_wrap = True
    sp = stf.paragraphs[0]
    srun = sp.add_run()
    srun.text = data.get("subtitle", "")
    srun.font.size = PptxPt(28)
    srun.font.color.rgb = theme["sub_fg"]

    # Основные слайды
    slides_list = data.get("slides", [])
    for slide_idx, slide_data in enumerate(slides_list, start=1):
        sl = prs.slides.add_slide(blank)
        bg = sl.background.fill
        bg.solid()
        bg.fore_color.rgb = theme["slide_bg"]

        # Верхняя акцентная полоска
        top_bar = sl.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(0.15))
        top_bar.fill.solid()
        top_bar.fill.fore_color.rgb = theme["accent"]
        top_bar.line.fill.background()

        # Заголовок
        htb = sl.shapes.add_textbox(Inches(0.7), Inches(0.4), Inches(11.9), Inches(1.05))
        htf = htb.text_frame
        htf.word_wrap = True
        hp = htf.paragraphs[0]
        hrun = hp.add_run()
        hrun.text = slide_data.get("title", "")
        hrun.font.size = PptxPt(36)
        hrun.font.bold = True
        hrun.font.color.rgb = theme["head_fg"]

        # Тонкая линия под заголовком
        line = sl.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.7), Inches(1.45), Inches(2.8), Inches(0.07))
        line.fill.solid()
        line.fill.fore_color.rgb = theme["accent"]
        line.line.fill.background()

        # Фотка справа (если нашлась)
        img_bytes = fetch_slide_image(slide_data.get("image_query", ""))
        text_width = Inches(7.3) if img_bytes else Inches(11.9)

        if img_bytes:
            try:
                pil_img = Image.open(io.BytesIO(img_bytes))
                w, h = pil_img.size
                box_w, box_h = 4.5, 4.8
                ratio = min(box_w / w, box_h / h)
                final_w, final_h = w * ratio, h * ratio
                left = 8.2 + (box_w - final_w) / 2
                top = 1.75 + (box_h - final_h) / 2
                sl.shapes.add_picture(io.BytesIO(img_bytes), Inches(left), Inches(top), Inches(final_w), Inches(final_h))
            except Exception:
                text_width = Inches(11.9)

        # Пункты слева
        btb = sl.shapes.add_textbox(Inches(0.7), Inches(1.75), text_width, Inches(5.1))
        btf = btb.text_frame
        btf.word_wrap = True
        for idx, bullet in enumerate(slide_data.get("bullets", [])):
            bp = btf.paragraphs[0] if idx == 0 else btf.add_paragraph()
            brun = bp.add_run()
            brun.text = f"• {bullet}"
            brun.font.size = PptxPt(25)
            brun.font.color.rgb = theme["body_fg"]
            bp.space_after = PptxPt(16)

        # Номер слайда
        num_tb = sl.shapes.add_textbox(Inches(12.1), Inches(6.9), Inches(0.9), Inches(0.4))
        np = num_tb.text_frame.paragraphs[0]
        nrun = np.add_run()
        nrun.text = f"{slide_idx}/{len(slides_list)}"
        nrun.font.size = PptxPt(15)
        nrun.font.color.rgb = theme["head_fg"]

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


def extract_diagrams(text: str) -> tuple[str, list[bytes]]:
    matches = re.findall(r"<draw>(.*?)</draw>", text, flags=re.DOTALL)
    if not matches:
        return text, []
    clean_text = re.sub(r"<draw>.*?</draw>", "", text, flags=re.DOTALL).strip()
    diagrams: list[bytes] = []
    for raw in matches:
        try:
            spec = json.loads(raw.strip())
            png_bytes = render_geometry_diagram(spec)
            if png_bytes:
                diagrams.append(png_bytes)
        except Exception:
            logger.warning("Не удалось отрисовать чертёж")
    return clean_text, diagrams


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


async def cmd_stats(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    if (update.effective_user.username or "").lower() != "destrolm":
        return
    with sqlite3.connect(STATS_DB) as conn:
        rows = conn.execute(
            "SELECT full_name, username, requests, pptx_count, docx_count, last_seen "
            "FROM users ORDER BY (requests + pptx_count + docx_count) DESC LIMIT 30"
        ).fetchall()
    if not rows:
        await update.message.reply_text("📊 Пока никто не пользовался ботом.")
        return
    total_req = sum(r[2] for r in rows)
    total_files = sum(r[3] + r[4] for r in rows)
    lines = [f"📊 Статистика класса (учеников: {len(rows)}, запросов: {total_req}, файлов: {total_files}):\n"]
    for i, (name, uname, req, pptx_c, docx_c, seen) in enumerate(rows, start=1):
        tag = f" ({uname})" if uname else ""
        extra = ""
        if pptx_c or docx_c:
            extra = f" | 📊{pptx_c} 📄{docx_c}"
        lines.append(f"{i}. {name}{tag} — {req} запр.{extra} [{seen}]")
    await update.message.reply_text("\n".join(lines))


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
    clean_text, diagrams = extract_diagrams(text)
    for idx, png in enumerate(diagrams, start=1):
        cap = f"📐 Чертёж к задаче {idx}" if len(diagrams) > 1 else "📐 Чертёж к задаче"
        await message.reply_photo(photo=io.BytesIO(png), caption=cap)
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
        await update.message.reply_text("🎨 Выбери оформление презентации:", reply_markup=pptx_theme_keyboard())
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
        theme_key = session.get("pptx_theme", "dark")
        await update.message.reply_text("⏳ Собираю презентацию с фотками и оформлением, подожди ~15–20 секунд...")
        await update.message.chat.send_action(ChatAction.UPLOAD_DOCUMENT)
        try:
            filename, file_bytes = await asyncio.to_thread(build_pptx, text, theme_key)
            log_usage(update.effective_user, "pptx")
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
            log_usage(update.effective_user, "docx")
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
        log_usage(update.effective_user, "req")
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
        log_usage(update.effective_user, "req")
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
        log_usage(update.effective_user, "req")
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
                [
                    types.Part.from_text(
                        text=(
                            "Аккуратно сократи свой последний ответ примерно на 30–40%: "
                            "убери только лишние слова и повторы, но ОБЯЗАТЕЛЬНО сохрани все ключевые факты, "
                            "формулы, даты, важные шаги решения и точный ответ. "
                            "Текст должен остаться полным, связным и понятным, не выкидывай главное."
                        )
                    )
                ],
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

    elif data.startswith("pptx_theme:"):
        theme_key = data.split(":")[1]
        session["pptx_theme"] = theme_key
        session["next_action"] = "pptx"
        theme_name = PPTX_THEMES.get(theme_key, {}).get("name", theme_key)
        await query.message.reply_text(
            f"🎨 Выбрана тема: {theme_name}\n\nТеперь напиши тему презентации и сколько слайдов (например: Вулканы, 7 слайдов):"
        )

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
    app.add_handler(CommandHandler("stats", cmd_stats))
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
