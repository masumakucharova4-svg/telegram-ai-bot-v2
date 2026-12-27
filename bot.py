import ast
from collections import defaultdict, deque
from concurrent.futures import ThreadPoolExecutor
import fcntl
import io
import math
import operator
import os
import re
import signal
import sys
import tempfile
import time

from docx import Document
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor
from google import genai
from google.genai import types
from matplotlib import pyplot as plt
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Font, PatternFill
from PIL import Image, ImageDraw, ImageFont
from pptx import Presentation
from pptx.util import Inches as PptInches
import telebot
from telebot.apihelper import ApiTelegramException
from telebot.types import InlineKeyboardButton, InlineKeyboardMarkup

# =========================================================
# 1. KONFIGURATSIYA (TOKEN VA API KALIT)
# =========================================================
DEFAULT_BOT_TOKEN = os.getenv("TELEGRAM_BOT_TOKEN", "").strip()
DEFAULT_GEMINI_API_KEY = os.getenv("GEMINI_API_KEY", "").strip()

BOT_TOKEN = (os.getenv("TELEGRAM_BOT_TOKEN") or DEFAULT_BOT_TOKEN).strip()
GEMINI_API_KEY = (os.getenv("GEMINI_API_KEY") or DEFAULT_GEMINI_API_KEY).strip()

LOCK_FILE_PATH = os.path.join(tempfile.gettempdir(), "ai_hujjat_yordamchi_bot.lock")
STOP_EVENT_ACTIVE = False

CREATOR_ANSWER = "Meni Anvarov Timur Anvarovich yaratgan — u 2013-yilda tug'ilgan."

bot = telebot.TeleBot(BOT_TOKEN, threaded=True, num_threads=20)
client = genai.Client(api_key=GEMINI_API_KEY)
executor = ThreadPoolExecutor(max_workers=16)

MODEL_NAME = "gemini-3.5-flash-lite"
FALLBACK_MODELS = [
    MODEL_NAME,
    "gemini-2.5-flash-lite",
    "gemini-2.5-flash",
]

FACTUAL_SYSTEM_INSTRUCTION = (
    "Siz tezkor, aniq va halol o'zbek tilidagi AI yordamchisiz. "
    f"Sizni kim yaratgani, muallifingiz yoki kim ishlab chiqqani so'ralsa, faqat shunday deng: '{CREATOR_ANSWER}' "
    "Agar boshqa fakt, sana, narx, versiya yoki texnik reytingga ishonchingiz komil bo'lmasa, "
    "taxmin qilmang — buni qisqa va ochiq ayting. "
    "Suhbat tarixidagi mavzuni yo'qotmang. "
    "LaTeX ($, $$) va qalin belgi (**) ishlatmang."
)

CREATOR_PATTERNS = [
    r"\bsizni\s+kim\s+yarat",
    r"\bsenni\s+kim\s+yarat",
    r"\bkim\s+yaratgan\b",
    r"\bkim\s+yaratdi\b",
    r"\bmuallifing\s+kim\b",
    r"\bkim\s+ishlab\s+chiq",
    r"\bcreator\b",
    r"\bwho\s+created\s+you\b",
]

LAST_PHOTO_CONTEXT: dict[int, dict] = {}
CHAT_HISTORY: dict[int, deque[tuple[str, str]]] = defaultdict(lambda: deque(maxlen=8))

# =========================================================
# 2. XAVFSIZ MATEMATIKA SOZLAMALARI
# =========================================================
_SAFE_OPS = {
    ast.Add: operator.add,
    ast.Sub: operator.sub,
    ast.Mult: operator.mul,
    ast.Div: operator.truediv,
    ast.FloorDiv: operator.floordiv,
    ast.Mod: operator.mod,
    ast.Pow: operator.pow,
    ast.USub: operator.neg,
    ast.UAdd: operator.pos,
}

_SAFE_FUNCS = {
    "sqrt": math.sqrt,
    "sin": math.sin,
    "cos": math.cos,
    "tan": math.tan,
    "log": math.log10,
    "ln": math.log,
    "abs": abs,
    "round": round,
    "factorial": math.factorial,
}


# =========================================================
# 3. YORDAMCHI FUNKSIYALAR
# =========================================================
def _acquire_single_instance_lock():
    lock_fh = open(LOCK_FILE_PATH, "w", encoding="utf-8")
    try:
        fcntl.flock(lock_fh.fileno(), fcntl.LOCK_EX | fcntl.LOCK_NB)
    except BlockingIOError:
        lock_fh.close()
        raise RuntimeError(
            f"Botning boshqa nusxasi allaqachon ishlayapti ({LOCK_FILE_PATH}). "
            "Avval eskini to'xtating."
        )
    lock_fh.write(str(os.getpid()))
    lock_fh.flush()
    return lock_fh


def _install_signal_handlers() -> None:
    def _handle_exit(signum, frame):
        global STOP_EVENT_ACTIVE
        STOP_EVENT_ACTIVE = True
        print(f"\nSignal {signum} olindi, bot to'xtatilmoqda...")
        try:
            bot.stop_polling()
        except Exception:
            pass
        try:
            executor.shutdown(wait=False, cancel_futures=True)
        except Exception:
            pass
        sys.exit(0)

    signal.signal(signal.SIGINT, _handle_exit)
    signal.signal(signal.SIGTERM, _handle_exit)


def _extract_topic(text: str, command: str) -> str:
    cleaned = re.sub(rf"^/{command}(@\w+)?\s*", "", (text or "").strip(), flags=re.IGNORECASE)
    return cleaned.strip() or "Umumiy mavzu"


def _safe_filename(topic: str, ext: str) -> str:
    slug = re.sub(r"[^a-zA-Z0-9_-]+", "_", (topic or "").strip()).strip("_")
    return f"{slug[:40] or 'natija'}.{ext}"


def _send_status(chat_id: int, text: str, action: str = "typing"):
    try:
        bot.send_chat_action(chat_id, action)
    except Exception:
        pass
    try:
        return bot.send_message(chat_id, text)
    except Exception:
        return None


def _delete_status(chat_id: int, status_msg) -> None:
    if not status_msg:
        return
    try:
        bot.delete_message(chat_id, status_msg.message_id)
    except Exception:
        pass


def _clean_markdown(text: str) -> str:
    text = re.sub(r"^#{1,6}\s*", "", text, flags=re.MULTILINE)
    text = text.replace("**", "").replace("__", "")
    return text.strip()


def _clean_telegram_text(text: str) -> str:
    text = _clean_markdown(text)
    text = text.replace("$$", "").replace("$", "")
    text = re.sub(r"\\mathbf\{([^}]*)\}", r"\1", text)
    text = re.sub(r"\\frac\{([^}]*)\}\{([^}]*)\}", r"(\1/\2)", text)
    text = text.replace("\\times", "×").replace("\\div", "÷").replace("\\cdot", "·")
    return text.strip()


def _is_creator_question(text: str) -> bool:
    low = (text or "").lower().strip()
    return any(re.search(pat, low) for pat in CREATOR_PATTERNS)


def _compress_image_bytes(data: bytes, max_side: int = 896) -> bytes:
    try:
        img = Image.open(io.BytesIO(data)).convert("RGB")
        img.thumbnail((max_side, max_side))
        buf = io.BytesIO()
        img.save(buf, format="JPEG", quality=78, optimize=True)
        return buf.getvalue()
    except Exception:
        return data


def _generate_ai_text(
    prompt: str,
    max_tokens: int = 550,
    chat_id: int | None = None,
    system_instruction: str | None = FACTUAL_SYSTEM_INSTRUCTION,
) -> str:
    last_err = None
    cfg = types.GenerateContentConfig(
        max_output_tokens=max_tokens,
        temperature=0.2,
        system_instruction=system_instruction,
    )

    contents: list | str = prompt
    if chat_id is not None and CHAT_HISTORY[chat_id]:
        built = []
        for role, msg_text in CHAT_HISTORY[chat_id]:
            built.append(types.Content(role=role, parts=[types.Part.from_text(text=msg_text)]))
        built.append(types.Content(role="user", parts=[types.Part.from_text(text=prompt)]))
        contents = built

    for model_name in FALLBACK_MODELS:
        for attempt in range(2):
            try:
                resp = client.models.generate_content(
                    model=model_name,
                    contents=contents,
                    config=cfg,
                )
                text = (resp.text or "").strip()
                if text:
                    if chat_id is not None:
                        CHAT_HISTORY[chat_id].append(("user", prompt))
                        CHAT_HISTORY[chat_id].append(("model", text))
                    return text
            except Exception as e:
                last_err = e
                msg = str(e)
                if "503" in msg or "UNAVAILABLE" in msg or "429" in msg:
                    time.sleep(0.25 * (attempt + 1))
                    continue
                break
    if last_err is not None:
        raise last_err
    return ""


def _generate_from_image(image_bytes: bytes, mime_type: str, prompt: str, max_tokens: int = 650) -> str:
    last_err = None
    fast_bytes = _compress_image_bytes(image_bytes)
    part = types.Part.from_bytes(data=fast_bytes, mime_type=mime_type or "image/jpeg")
    cfg = types.GenerateContentConfig(
        max_output_tokens=max_tokens,
        temperature=0.2,
        system_instruction=FACTUAL_SYSTEM_INSTRUCTION,
    )
    for model_name in FALLBACK_MODELS:
        for attempt in range(2):
            try:
                resp = client.models.generate_content(
                    model=model_name,
                    contents=[part, prompt],
                    config=cfg,
                )
                text = (resp.text or "").strip()
                if text:
                    return text
            except Exception as e:
                last_err = e
                msg = str(e)
                if "503" in msg or "UNAVAILABLE" in msg or "429" in msg:
                    time.sleep(0.25 * (attempt + 1))
                    continue
                break
    if last_err is not None:
        raise last_err
    return ""


def _safe_eval_math(expr: str):
    cleaned = expr.strip().replace("^", "**").replace("×", "*").replace("÷", "/")
    node = ast.parse(cleaned, mode="eval")

    def _eval(n):
        if isinstance(n, ast.Expression):
            return _eval(n.body)
        if isinstance(n, ast.Constant) and isinstance(n.value, (int, float)):
            return n.value
        if isinstance(n, ast.BinOp) and type(n.op) in _SAFE_OPS:
            left = _eval(n.left)
            right = _eval(n.right)
            if isinstance(n.op, ast.Pow) and isinstance(right, (int, float)) and abs(right) > 10000:
                raise ValueError("Daraja juda katta")
            return _SAFE_OPS[type(n.op)](left, right)
        if isinstance(n, ast.UnaryOp) and type(n.op) in _SAFE_OPS:
            return _SAFE_OPS[type(n.op)](_eval(n.operand))
        if isinstance(n, ast.Call) and isinstance(n.func, ast.Name) and n.func.id in _SAFE_FUNCS:
            args = [_eval(a) for a in n.args]
            return _SAFE_FUNCS[n.func.id](*args)
        if isinstance(n, ast.Name) and n.id in ("pi", "e"):
            return math.pi if n.id == "pi" else math.e
        raise ValueError("Ruxsat etilmagan ifoda")

    return _eval(node)


def _looks_like_math_expr(text: str) -> bool:
    t = (text or "").strip()
    if not t or len(t) > 180:
        return False
    if re.search(r"[a-zA-Zа-яА-ЯёЁўғқҳ]{4,}", t.replace("sqrt", "").replace("factorial", "")):
        return False
    return bool(re.fullmatch(r"[\d\s\+\-\*\/\^\%\(\)\.,×÷=a-zA-Z_]+", t)) and bool(
        re.search(r"[\+\-\*\/\^\%×÷]", t)
    )


# =========================================================
# 4. GRAFIK VA MUQOVA RASMLARI
# =========================================================
def _load_font(size: int) -> ImageFont.ImageFont:
    for path in (
        "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
    ):
        if os.path.exists(path):
            try:
                return ImageFont.truetype(path, size=size)
            except Exception:
                pass
    return ImageFont.load_default()


def _make_cover_image(topic: str, out_path: str) -> str:
    img = Image.new("RGB", (1000, 350), (24, 52, 92))
    draw = ImageDraw.Draw(img)

    draw.rectangle([16, 16, 984, 334], outline=(212, 175, 55), width=3)
    draw.rectangle([0, 0, 1000, 14], fill=(212, 175, 55))
    draw.ellipse([800, -70, 1100, 230], fill=(38, 82, 140))

    font_label = _load_font(20)
    font_title = _load_font(36)
    font_sub = _load_font(22)

    draw.text((50, 95), "MAVZU / HISOBOT", fill=(212, 175, 55), font=font_label)
    draw.text((50, 140), topic[:48].upper(), fill=(255, 255, 255), font=font_title)
    draw.text((50, 225), "AI Yordamchi tomonidan tayyorlandi", fill=(210, 225, 245), font=font_sub)

    img.save(out_path, optimize=True)
    return out_path


def _make_chart_image(topic: str, out_path: str) -> str:
    labels = ["Tarix", "Boshqaruv", "Madaniyat", "Iqtisod", "Meros"]
    values = [88, 95, 90, 84, 92]

    fig, ax = plt.subplots(figsize=(7.0, 3.3))
    bars = ax.bar(labels, values, color=["#18345C", "#2B5B84", "#D4AF37", "#3B7A57", "#5C4B8A"])
    ax.set_ylim(0, 110)
    ax.set_title(f"{topic[:36]} — Ko'rsatkichlar", fontsize=10, fontweight="bold")
    ax.grid(axis="y", linestyle="--", alpha=0.4)
    for bar, val in zip(bars, values):
        ax.text(bar.get_x() + bar.get_width() / 2, val + 2, f"{val}%", ha="center", fontsize=8)
    fig.tight_layout()
    fig.savefig(out_path, dpi=120)
    plt.close(fig)
    return out_path


def _add_page_border(doc: Document) -> None:
    section = doc.sections[0]
    sectPr = section._sectPr
    pgBorders = OxmlElement("w:pgBorders")
    pgBorders.set(qn("w:offset"), "24")
    for side in ("top", "left", "bottom", "right"):
        border = OxmlElement(f"w:{side}")
        border.set(qn("w:val"), "single")
        border.set(qn("w:sz"), "12")
        border.set(qn("w:space"), "16")
        border.set(qn("w:color"), "18345C")
        pgBorders.append(border)
    sectPr.append(pgBorders)


def _set_cell_bg(cell, hex_color: str) -> None:
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


# =========================================================
# 5. HUJJAT GENERATORLAR (WORD, SLAYD, EXCEL)
# =========================================================
def _build_docx(topic: str, out_path: str, extra_photo_path: str | None = None) -> None:
    raw = _generate_ai_text(
        f"«{topic}» mavzusida rasmiy Word hujjati uchun 3-4 qisqa bo'lim yoz. "
        f"Har bo'limda sarlavha va 2-3 qisqa punkt bo'lsin. Markdown (#, **) ishlatma.",
        max_tokens=750,
    )
    clean_text = _clean_markdown(raw or topic)

    doc = Document()
    _add_page_border(doc)
    doc.sections[0].header.paragraphs[0].text = f"📄 {topic} — Rasmiy hujjat"
    doc.sections[0].footer.paragraphs[0].text = "✨ Shaxsiy AI Yordamchi"

    with tempfile.TemporaryDirectory() as tmp:
        cover_img = os.path.join(tmp, "cover.png")
        chart_img = os.path.join(tmp, "chart.png")

        try:
            _make_cover_image(topic, cover_img)
            doc.add_picture(cover_img, width=Inches(6.3))
        except Exception:
            pass

        if extra_photo_path and os.path.exists(extra_photo_path):
            try:
                doc.add_paragraph("")
                doc.add_picture(extra_photo_path, width=Inches(5.6))
            except Exception:
                pass

        title = doc.add_heading(topic.title(), level=1)
        for run in title.runs:
            run.font.color.rgb = RGBColor(24, 52, 92)
            run.font.size = Pt(20)

        blocks = [b.strip() for b in clean_text.split("\n\n") if b.strip()]
        for block in blocks:
            lines = [ln.strip() for ln in block.splitlines() if ln.strip()]
            if not lines:
                continue
            h = doc.add_heading(lines[0], level=2)
            for run in h.runs:
                run.font.color.rgb = RGBColor(43, 91, 132)
            for line in lines[1:]:
                p = doc.add_paragraph(line.lstrip("•-* "))
                p.paragraph_format.space_after = Pt(3)

        table = doc.add_table(rows=2, cols=3)
        for i, text in enumerate(["Bo'lim", "Holat", "Izoh"]):
            cell = table.rows[0].cells[i]
            cell.text = text
            _set_cell_bg(cell, "18345C")
            for run in cell.paragraphs[0].runs:
                run.font.color.rgb = RGBColor(255, 255, 255)
                run.bold = True
        table.rows[1].cells[0].text = topic
        table.rows[1].cells[1].text = "Tayyor"
        table.rows[1].cells[2].text = "Avtomatik tayyorlandi"

        try:
            _make_chart_image(topic, chart_img)
            doc.add_paragraph("")
            doc.add_picture(chart_img, width=Inches(5.9))
        except Exception:
            pass

        doc.save(out_path)


def _build_pptx(topic: str, out_path: str, extra_photo_path: str | None = None) -> None:
    raw = _generate_ai_text(
        f"«{topic}» mavzusida 4-5 slaydli qisqa taqdimot yoz. "
        f"Har slaydni bo'sh qator bilan ajrat: 1-qator sarlavha, 2-3 qator qisqa tezis. Markdown (#, **) ishlatma.",
        max_tokens=700,
    )
    clean_text = _clean_markdown(raw or topic)

    prs = Presentation()
    slide0 = prs.slides.add_slide(prs.slide_layouts[0])
    slide0.shapes.title.text = f"✨ {topic.title()}"
    if len(slide0.placeholders) > 1:
        slide0.placeholders[1].text = "AI Yordamchi — Taqdimot"

    with tempfile.TemporaryDirectory() as tmp:
        cover_img = os.path.join(tmp, "slide_cover.png")
        try:
            _make_cover_image(topic, cover_img)
            s_img = prs.slides.add_slide(prs.slide_layouts[6])
            s_img.shapes.add_picture(cover_img, PptInches(0.6), PptInches(1.5), width=PptInches(8.8))
        except Exception:
            pass

        if extra_photo_path and os.path.exists(extra_photo_path):
            try:
                s_user = prs.slides.add_slide(prs.slide_layouts[6])
                s_user.shapes.add_picture(extra_photo_path, PptInches(1.2), PptInches(1.2), width=PptInches(7.5))
            except Exception:
                pass

        sections = [s.strip() for s in clean_text.split("\n\n") if s.strip()][:5]
        for sec in sections:
            slide = prs.slides.add_slide(prs.slide_layouts[1])
            lines = [ln.strip("•-* ") for ln in sec.splitlines() if ln.strip()]
            slide.shapes.title.text = lines[0][:80] if lines else topic
            body = slide.placeholders[1].text_frame
            body.text = "\n".join(f"• {x}" for x in lines[1:5]) if len(lines) > 1 else sec

        prs.save(out_path)


def _build_xlsx(topic: str, out_path: str) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Hisobot"

    ws.merge_cells("A1:D1")
    ws["A1"] = f"📊 {topic.title()} — Tahliliy Jadval"
    ws["A1"].font = Font(size=14, bold=True, color="FFFFFF")
    ws["A1"].fill = PatternFill("solid", fgColor="18345C")
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 30

    headers = ["№", "Yo'nalish", "Ball / Ko'rsatkich", "Baholash"]
    ws.append(headers)
    for col in range(1, 5):
        cell = ws.cell(row=2, column=col)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="2B5B84")
        cell.alignment = Alignment(horizontal="center")

    rows = [
        (1, "Tarixiy asos", 88, "Yuqori"),
        (2, "Boshqaruv", 95, "A'lo"),
        (3, "Madaniyat", 90, "Yuqori"),
        (4, "Iqtisodiyot", 84, "Yaxshi"),
        (5, "Meros", 92, "A'lo"),
    ]
    for r in rows:
        ws.append(list(r))

    ws["B8"] = "O'rtacha"
    ws["B8"].font = Font(bold=True)
    ws["C8"] = "=AVERAGE(C3:C7)"
    ws["C8"].font = Font(bold=True)

    chart = BarChart()
    chart.title = f"{topic[:30]} — Ko'rsatkichlar"
    chart.y_axis.title = "Ball"
    data = Reference(ws, min_col=3, min_row=2, max_row=7)
    cats = Reference(ws, min_col=2, min_row=3, max_row=7)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    ws.add_chart(chart, "F2")

    for col_letter, width in [("A", 8), ("B", 24), ("C", 18), ("D", 16)]:
        ws.column_dimensions[col_letter].width = width

    wb.save(out_path)


def _send_doc_worker(chat_id: int, doc_type: str, topic: str, photo_path: str | None = None) -> None:
    labels = {
        "word": "📄 Word tayyorlayapman...",
        "excel": "📊 Excel tayyorlayapman...",
        "slide": "📽 Slayd tayyorlayapman...",
    }
    status_msg = _send_status(chat_id, labels.get(doc_type, "⚙️ Hujjat tayyorlayapman..."), "upload_document")
    ext = {"word": "docx", "slide": "pptx", "excel": "xlsx"}[doc_type]
    filename = os.path.join(tempfile.gettempdir(), _safe_filename(topic, ext))
    try:
        if doc_type == "word":
            _build_docx(topic, filename, extra_photo_path=photo_path)
        elif doc_type == "slide":
            _build_pptx(topic, filename, extra_photo_path=photo_path)
        else:
            _build_xlsx(topic, filename)

        with open(filename, "rb") as f:
            bot.send_document(
                chat_id,
                f,
                visible_file_name=os.path.basename(filename),
                caption=f"✅ Tayyor: {topic} (.{ext})",
            )
    except Exception as e:
        bot.send_message(chat_id, f"⚠️ Hujjat yaratishda xatolik: {e}")
    finally:
        _delete_status(chat_id, status_msg)
        if os.path.exists(filename):
            try:
                os.remove(filename)
            except Exception:
                pass


def _send_doc_by_type(chat_id: int, doc_type: str, topic: str, photo_path: str | None = None) -> None:
    executor.submit(_send_doc_worker, chat_id, doc_type, topic, photo_path)


def _photo_actions_keyboard() -> InlineKeyboardMarkup:
    kb = InlineKeyboardMarkup(row_width=2)
    kb.add(
        InlineKeyboardButton("📄 Word", callback_data="doc:word"),
        InlineKeyboardButton("📈 Excel", callback_data="doc:excel"),
        InlineKeyboardButton("📊 Slayd", callback_data="doc:slide"),
        InlineKeyboardButton("🧮 Masala yech", callback_data="doc:math"),
    )
    return kb


# =========================================================
# 6. TELEGRAM HANDLERLAR
# =========================================================
@bot.message_handler(commands=["start", "help"])
def start_cmd(message):
    bot.reply_to(
        message,
        "✨ Salom! Shaxsiy AI Yordamchingiz tayyor! 🚀\n\n"
        "• /clear — suhbat tarixini tozalash\n"
        "• /word <mavzu> — ramkali, rasmli va diagrammali Word (.docx)\n"
        "• /slide <mavzu> — dizaynli Slayd (.pptx)\n"
        "• /excel <mavzu> — jadval, formula va grafikli Excel (.xlsx)\n"
        "• /math <masala> — bosqichma-bosqich matematika va aniq tekshiruv\n"
        "• 📸 Rasm yuboring — masalani yechaman yoki rasm asosida Word/Excel/Slayd tayyorlayman!",
    )


@bot.message_handler(commands=["clear"])
def clear_cmd(message):
    CHAT_HISTORY.pop(message.chat.id, None)
    bot.reply_to(message, "🧹 Suhbat tarixi tozalandi.")


@bot.message_handler(commands=["word"])
def word_cmd(message):
    topic = _extract_topic(message.text, "word")
    _send_doc_by_type(message.chat.id, "word", topic)


@bot.message_handler(commands=["slide"])
def slide_cmd(message):
    topic = _extract_topic(message.text, "slide")
    _send_doc_by_type(message.chat.id, "slide", topic)


@bot.message_handler(commands=["excel"])
def excel_cmd(message):
    topic = _extract_topic(message.text, "excel")
    _send_doc_by_type(message.chat.id, "excel", topic)


def _math_worker(message, problem: str) -> None:
    status_msg = _send_status(message.chat.id, "🧮 Masalani yechyapman...", "typing")
    try:
        exact_val = None
        exact_header = ""
        expr = problem.split("=", 1)[0].strip()
        if _looks_like_math_expr(expr):
            try:
                exact_val = _safe_eval_math(expr)
                exact_header = f"✅ Python aniq javobi: {exact_val}\n\n"
            except Exception:
                pass

        prompt = (
            "Qisqa va aniq bosqichma-bosqich yeching. "
            + (f"Aniq javob: {exact_val}. " if exact_val is not None else "")
            + f"Masala: {problem}"
        )
        try:
            ai_text = _clean_telegram_text(_generate_ai_text(prompt, max_tokens=550) or "🤔 Javob qaytarilmadi.")
            reply = exact_header + ai_text
        except Exception as e:
            if exact_val is not None:
                reply = f"{exact_header}ℹ️ Tushuntirish vaqtincha mavjud emas."
            else:
                raise e

        for i in range(0, len(reply), 4000):
            bot.reply_to(message, reply[i : i + 4000])
    except Exception as e:
        bot.reply_to(message, f"⚠️ Xatolik: {e}")
    finally:
        _delete_status(message.chat.id, status_msg)


@bot.message_handler(commands=["math"])
def math_cmd(message):
    problem = _extract_topic(message.text, "math")
    executor.submit(_math_worker, message, problem)


def _photo_worker(message, caption: str) -> None:
    lower = caption.lower()
    status_msg = _send_status(message.chat.id, "📸 Rasmni ko'ryapman...", "typing")
    photo_path = os.path.join(
        tempfile.gettempdir(), _safe_filename(f"photo_{message.chat.id}_{message.message_id}", "jpg")
    )
    try:
        file_info = bot.get_file(message.photo[-1].file_id)
        data = bot.download_file(file_info.file_path)
        with open(photo_path, "wb") as f:
            f.write(data)

        solve_prompt = (
            "Rasmni qisqa va aniq tahlil qil; misol bo'lsa bosqichma-bosqich yech. "
            "Oxirgi qatorda 'MAVZU: <5 so'zgacha>' yoz."
            + (f"\nIzoh: {caption}" if caption else "")
        )
        raw_ans = _clean_telegram_text(
            _generate_from_image(data, "image/jpeg", solve_prompt, max_tokens=650) or "🤔 Tahlil qilinmadi."
        )

        topic = caption or "Rasm mavzusi"
        m = re.search(r"MAVZU:\s*(.+)$", raw_ans, flags=re.MULTILINE | re.IGNORECASE)
        if m:
            topic = m.group(1).strip()[:60]
            answer = re.sub(r"\n?MAVZU:\s*.+$", "", raw_ans, flags=re.MULTILINE | re.IGNORECASE).strip()
        else:
            answer = raw_ans

        LAST_PHOTO_CONTEXT[message.chat.id] = {
            "path": photo_path,
            "topic": topic,
            "data": data,
        }

        if any(k in lower for k in ["word", "vord", "docx"]):
            _send_doc_by_type(message.chat.id, "word", topic, photo_path=photo_path)
            return
        if any(k in lower for k in ["excel", "xlsx", "jadval"]):
            _send_doc_by_type(message.chat.id, "excel", topic, photo_path=photo_path)
            return
        if any(k in lower for k in ["slayd", "pptx", "prezentatsiya"]):
            _send_doc_by_type(message.chat.id, "slide", topic, photo_path=photo_path)
            return

        for i in range(0, len(answer), 4000):
            bot.reply_to(message, answer[i : i + 4000])

        bot.send_message(
            message.chat.id,
            f"📌 Mavzu: {topic} — shu rasm asosida hujjat ham tayyorlaymi?",
            reply_markup=_photo_actions_keyboard(),
        )
    except Exception as e:
        bot.reply_to(message, f"⚠️ Rasmni ishlashda xatolik: {e}")
    finally:
        _delete_status(message.chat.id, status_msg)


@bot.message_handler(content_types=["photo"])
def photo_cmd(message):
    caption = (message.caption or "").strip()
    executor.submit(_photo_worker, message, caption)


@bot.callback_query_handler(func=lambda call: call.data and call.data.startswith("doc:"))
def doc_callback(call):
    action = call.data.split(":", 1)[1]
    ctx = LAST_PHOTO_CONTEXT.get(call.message.chat.id)
    try:
        bot.answer_callback_query(call.id)
    except Exception:
        pass

    if not ctx:
        bot.send_message(call.message.chat.id, "ℹ️ Avval rasm yuboring.")
        return

    topic = ctx["topic"]
    photo_path = ctx.get("path")
    data = ctx.get("data")

    if action in ("word", "excel", "slide"):
        _send_doc_by_type(call.message.chat.id, action, topic, photo_path=photo_path)
    elif action == "math" and data:
        def _re_math() -> None:
            status_msg = _send_status(call.message.chat.id, "🧮 Masalani yechyapman...", "typing")
            try:
                ans = _clean_telegram_text(
                    _generate_from_image(
                        data,
                        "image/jpeg",
                        "Rasm ichidagi matematik masalani qisqa va aniq yech.",
                        max_tokens=550,
                    )
                )
                bot.send_message(call.message.chat.id, ans[:4000])
            except Exception as e:
                bot.send_message(call.message.chat.id, f"⚠️ Xatolik: {e}")
            finally:
                _delete_status(call.message.chat.id, status_msg)

        executor.submit(_re_math)


def _chat_worker(message, text: str) -> None:
    if _is_creator_question(text):
        bot.reply_to(message, CREATOR_ANSWER)
        return

    status_msg = _send_status(message.chat.id, "💭 O'ylayapman... ✨", "typing")
    try:
        raw_reply = _generate_ai_text(
            text,
            max_tokens=550,
            chat_id=message.chat.id,
        )
        reply = _clean_telegram_text(raw_reply or "🤔 Javob qaytarilmadi.")
        for i in range(0, len(reply), 4000):
            bot.reply_to(message, reply[i : i + 4000])
    except Exception as e:
        bot.reply_to(message, f"⚠️ Xatolik: {e}")
    finally:
        _delete_status(message.chat.id, status_msg)


@bot.message_handler(func=lambda m: True)
def chat_cmd(message):
    text = (message.text or "").strip()
    lower = text.lower()

    if _is_creator_question(text):
        bot.reply_to(message, CREATOR_ANSWER)
        return

    if re.search(r"\b(excel|xlsx|jadval)\b", lower) and any(k in lower for k in ["qilib", "yasa", "tayyorla", "chiqar"]):
        topic = re.sub(r"(excel|xlsx|jadval)\s*(qilib\s*ber|yasa|tayyorla|chiqar)?", "", lower).strip(" :-")
        message.text = f"/excel {topic or text}"
        excel_cmd(message)
        return

    if re.search(r"\b(word|vord|docx)\b", lower) and any(k in lower for k in ["qilib", "yasa", "tayyorla", "chiqar"]):
        topic = re.sub(r"(word|vord|docx)\s*(qilib\s*ber|yasa|tayyorla|chiqar)?", "", lower).strip(" :-")
        message.text = f"/word {topic or text}"
        word_cmd(message)
        return

    if re.search(r"\b(slayd|pptx|prezentatsiya)\b", lower) and any(k in lower for k in ["qilib", "yasa", "tayyorla", "chiqar"]):
        topic = re.sub(r"(slayd|pptx|prezentatsiya)\s*(qilib\s*ber|yasa|tayyorla|chiqar)?", "", lower).strip(" :-")
        message.text = f"/slide {topic or text}"
        slide_cmd(message)
        return

    if _looks_like_math_expr(text) or any(
        k in lower for k in ["integral", "hosila", "tenglama", "logarifm", "ehtimollik", "hisobla"]
    ):
        message.text = f"/math {text}"
        math_cmd(message)
        return

    executor.submit(_chat_worker, message, text)


if __name__ == "__main__":
    _install_signal_handlers()
    lock_fh = _acquire_single_instance_lock()
    try:
        try:
            bot.remove_webhook()
        except Exception:
            pass

        print("Bot ishga tushdi (tezkor va doimiy rejim)...")
        conflict_delay = 10
        while not STOP_EVENT_ACTIVE:
            try:
                bot.infinity_polling(
                    skip_pending=False,
                    timeout=25,
                    long_polling_timeout=25,
                    allowed_updates=["message", "callback_query"],
                )
                conflict_delay = 10
            except ApiTelegramException as exc:
                if exc.error_code == 409:
                    print(f"409 Conflict (boshqa nusxa faol), {conflict_delay}s da qayta urinib ko'riladi...")
                    time.sleep(conflict_delay)
                    conflict_delay = min(60, conflict_delay + 5)
                else:
                    print(f"Telegram API xatosi ({exc.error_code}), 2s da qayta ulanadi...")
                    time.sleep(2)
            except Exception as exc:
                print(f"Polling uzildi, 1s da qayta ulanadi: {exc}")
                time.sleep(1)
    finally:
        try:
            fcntl.flock(lock_fh.fileno(), fcntl.LOCK_UN)
            lock_fh.close()
        except Exception:
            pass