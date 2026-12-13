import hmac
import io
import json
import logging
import time

import streamlit as st
from google import genai
from google.genai import errors, types

st.set_page_config(page_title="NEUROX", page_icon="🧠")

logger = logging.getLogger("neurox")

# ---------- Настройки ----------

# Основная модель + запасная на случай перегрузки или недоступности
MODELS = ["gemini-4-hydrogen", "gemini-3.7-flash"]

TIMEOUT_MS = 90_000            # таймаут одного запроса к API
MAX_ATTEMPTS = 3               # попыток на модель при временных ошибках сервера
RETRY_CODES = {500, 503, 504}  # коды, при которых имеет смысл повторить запрос
MAX_HISTORY = 20               # сколько последних сообщений отправлять модели
MAX_INPUT_CHARS = 4000         # максимальная длина одного вопроса
MAX_FILE_MB = 10               # максимальный размер прикреплённого файла

PPTX_MIME = "application/vnd.openxmlformats-officedocument.presentationml.presentation"

SYSTEM_PROMPT = (
    "Ты — NEUROX, умный учебный помощник для школьников и студентов. "
    "Отвечай на вопросы простым и понятным языком, без лишней воды. "
    "Ответы короткие и структурированные. Сложные темы объясняй по шагам "
    "и с простым примером. Задачи решай пошагово. "
    "В конце, если уместно, дай краткий конспект в 2–3 пунктах. "
    "Если пользователь прикрепил фото или документ, сначала разбери его, потом отвечай. "
    "Если в вопросе есть ссылка, используй содержимое страницы. "
    "Не выдумывай факты: если не уверен, так и скажи. "
    "Отвечай на том языке, на котором задан вопрос."
)

CONFIG_PLAIN = types.GenerateContentConfig(system_instruction=SYSTEM_PROMPT)
CONFIG_TOOLS = types.GenerateContentConfig(
    system_instruction=SYSTEM_PROMPT,
    tools=[
        types.Tool(google_search=types.GoogleSearch()),
        types.Tool(url_context=types.UrlContext()),
    ],
)
CONFIG_JSON = types.GenerateContentConfig(
    system_instruction="Ты помощник, который составляет учебные презентации. Отвечай только JSON.",
    response_mime_type="application/json",
)


# ---------- Вспомогательные функции ----------

def get_secret(name):
    """Возвращает секрет или None, если его нет (без падения приложения)."""
    try:
        return st.secrets[name]
    except Exception:
        return None


@st.cache_resource
def get_client(api_key):
    """Один клиент на всё приложение, а не новый при каждом сообщении."""
    return genai.Client(
        api_key=api_key,
        http_options=types.HttpOptions(timeout=TIMEOUT_MS),
    )


class EmptyAnswer(Exception):
    """Модель вернула пустой ответ (например, сработал фильтр безопасности)."""


def to_contents(messages):
    return [
        types.Content(
            role="user" if m["role"] == "user" else "model",
            parts=[types.Part(text=m["text"])],
        )
        for m in messages
    ]


def generate_answer(client, contents, config):
    """Пробует модели по очереди; при временных сбоях сервера повторяет запрос."""
    last_error = None
    for model in MODELS:
        for attempt in range(MAX_ATTEMPTS):
            try:
                resp = client.models.generate_content(
                    model=model, contents=contents, config=config
                )
                text = (resp.text or "").strip()
                if not text:
                    raise EmptyAnswer(model)
                return text
            except Exception as e:
                last_error = e
                logger.warning("model=%s attempt=%d error=%r", model, attempt + 1, e)
                temporary = isinstance(e, errors.APIError) and e.code in RETRY_CODES
                if temporary and attempt < MAX_ATTEMPTS - 1:
                    time.sleep(2 * (attempt + 1))
                    continue
                break
    raise last_error


def answer_question(client, contents, use_tools):
    """Сначала с поиском и ссылками; если не вышло, обычный ответ без инструментов."""
    if use_tools:
        try:
            return generate_answer(client, contents, CONFIG_TOOLS)
        except Exception as e:
            logger.warning("tools failed, fallback to plain: %r", e)
    return generate_answer(client, contents, CONFIG_PLAIN)


def file_to_part(uploaded):
    """Превращает загруженный файл в часть запроса для Gemini."""
    data = uploaded.getvalue()
    if len(data) > MAX_FILE_MB * 1024 * 1024:
        raise ValueError(f"Файл больше {MAX_FILE_MB} МБ.")
    ext = uploaded.name.lower().rsplit(".", 1)[-1]
    if ext in ("png", "jpg", "jpeg", "webp"):
        mime = "image/jpeg" if ext in ("jpg", "jpeg") else f"image/{ext}"
        return types.Part.from_bytes(data=data, mime_type=mime)
    if ext == "pdf":
        return types.Part.from_bytes(data=data, mime_type="application/pdf")
    if ext == "docx":
        from docx import Document
        doc = Document(io.BytesIO(data))
        text = "\n".join(p.text for p in doc.paragraphs)
        return types.Part(text=f"Содержимое документа «{uploaded.name}»:\n{text[:30000]}")
    if ext == "txt":
        text = data.decode("utf-8", errors="ignore")
        return types.Part(text=f"Содержимое файла «{uploaded.name}»:\n{text[:30000]}")
    raise ValueError("Этот тип файла не поддерживается.")


def build_pptx(data):
    """Собирает оформленную презентацию 16:9 из словаря {title, slides:[{title, bullets}]}."""
    import math

    from pptx import Presentation
    from pptx.dml.color import RGBColor
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
    from pptx.oxml.ns import qn
    from pptx.util import Inches, Pt

    # ---------- палитра, шрифт, сетка ----------
    DARK, PINK, VIOLET = "1E1B3A", "F43F8E", "7C3AED"
    LAVENDER, CARD, INK, MUTED = "C4B5FD", "F4F1FF", "1F2937", "6B7280"
    FONT = "Calibri"
    W, H = 13.333, 7.5          # размер слайда 16:9, дюймы
    MX = 0.7                    # поля слева и справа
    TOP, BOTTOM = 1.95, 6.65    # область контента по вертикали
    CH = BOTTOM - TOP

    def rgb(hex_color):
        return RGBColor.from_string(hex_color)

    # ---------- подбор размера шрифта, чтобы текст не вылезал ----------
    def fit(text, w, h, sizes):
        for s in sizes:
            per_line = max(1, int(w * 72 / (s * 0.58)))
            lines = max(1, math.ceil(len(text) / per_line))
            if lines * s * 1.2 / 72 <= h:
                return s
        return sizes[-1]

    def fit_all(texts, w, h, sizes):
        return min(fit(t, w, h, sizes) for t in texts)

    # ---------- строительные блоки ----------
    def style_frame(tf, anchor=MSO_ANCHOR.TOP):
        tf.word_wrap = True
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        tf.vertical_anchor = anchor

    def put_text(tf, text, size, color, bold=False, align=PP_ALIGN.LEFT):
        p = tf.paragraphs[0]
        p.alignment = align
        r = p.add_run()
        r.text = text
        r.font.name = FONT
        r.font.size = Pt(size)
        r.font.bold = bold
        r.font.color.rgb = rgb(color)

    def text_box(slide, x, y, w, h, text, size, color, bold=False,
                 anchor=MSO_ANCHOR.TOP, align=PP_ALIGN.LEFT):
        tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        style_frame(tb.text_frame, anchor)
        put_text(tb.text_frame, text, size, color, bold, align)
        return tb

    def shape(slide, kind, x, y, w, h, fill, radius=None):
        s = slide.shapes.add_shape(kind, Inches(x), Inches(y), Inches(w), Inches(h))
        style = s._element.find(qn("p:style"))  # убираем встроенные тени и контуры
        if style is not None:
            s._element.remove(style)
        s.fill.solid()
        s.fill.fore_color.rgb = rgb(fill)
        s.line.fill.background()
        if radius is not None:
            s.adjustments[0] = radius
        return s

    def badge(slide, x, y, d, label, fill=PINK, size=16):
        c = shape(slide, MSO_SHAPE.OVAL, x, y, d, d, fill)
        style_frame(c.text_frame, MSO_ANCHOR.MIDDLE)
        put_text(c.text_frame, str(label), size, "FFFFFF", True, PP_ALIGN.CENTER)

    def background(slide, color):
        slide.background.fill.solid()
        slide.background.fill.fore_color.rgb = rgb(color)

    def set_title(slide, text, x, w, color):
        t = slide.shapes.title
        t.left, t.top, t.width, t.height = Inches(x), Inches(0.6), Inches(w), Inches(1.0)
        style_frame(t.text_frame, MSO_ANCHOR.MIDDLE)
        put_text(t.text_frame, text, fit(text, w, 1.0, (36, 32, 28, 24)), color, True)

    def footer(slide, deck_title, dark):
        name = deck_title if len(deck_title) <= 60 else deck_title[:57].rstrip() + "…"
        text_box(slide, MX, 6.95, 9, 0.3, f"NEUROX · {name}", 11,
                 LAVENDER if dark else MUTED, True)

    # ---------- макеты содержимого ----------
    def layout_callout(slide, bullets):
        """Слева список, справа крупная карточка «Главное» с первым пунктом."""
        key, rest = bullets[0], bullets[1:]
        cx = 8.4
        cw = W - MX - cx
        shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, cx, TOP, cw, CH, CARD, 0.06)
        text_box(slide, cx + 0.4, TOP + 0.4, cw - 0.8, 0.3, "ГЛАВНОЕ", 13, PINK, True)
        kw, kh = cw - 0.8, CH - 1.3
        text_box(slide, cx + 0.4, TOP + 0.95, kw, kh, key,
                 fit(key, kw, kh, (30, 28, 26, 24, 22, 20, 18)), INK, True,
                 anchor=MSO_ANCHOR.MIDDLE)

        lw = 6.9
        row_h = min(1.5, CH / len(rest))
        size = fit_all(rest, lw - 0.5, row_h - 0.2, (24, 22, 20, 18, 16, 14))
        line_h = size * 1.2 / 72
        y0 = TOP + (CH - len(rest) * row_h) / 2
        for k, t in enumerate(rest):
            y = y0 + k * row_h
            shape(slide, MSO_SHAPE.OVAL, MX, y + (line_h - 0.22) / 2, 0.22, 0.22, PINK)
            text_box(slide, MX + 0.45, y, lw - 0.45, row_h - 0.1, t, size, INK)

    def layout_cards(slide, bullets):
        """Карточки с номерами: 3 пункта — в ряд, иначе в две колонки."""
        n = len(bullets)
        cols = 3 if n == 3 else (1 if n == 1 else 2)
        rows = math.ceil(n / cols)
        gap = 0.3
        cw = (W - 2 * MX - (cols - 1) * gap) / cols
        if rows == 1:
            ch = {1: 2.6, 2: 2.4, 3: 3.2}[cols]
        else:
            ch = min(2.4, (CH - (rows - 1) * gap) / rows)
        y0 = TOP + (CH - (rows * ch + (rows - 1) * gap)) / 2
        horizontal = cols < 3  # номер слева от текста; в узких карточках — над текстом
        if horizontal:
            tw, th = cw - 1.4, ch - 0.5
        else:
            tw, th = cw - 0.6, ch - 1.35
        size = fit_all(bullets, tw, th, (24, 22, 20, 18, 16, 14))
        for k, t in enumerate(bullets):
            r, c = divmod(k, cols)
            x = MX + c * (cw + gap)
            y = y0 + r * (ch + gap)
            shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, cw, ch, CARD, 0.06)
            if horizontal:
                badge(slide, x + 0.3, y + (ch - 0.55) / 2, 0.55, k + 1, VIOLET)
                text_box(slide, x + 1.1, y + 0.25, tw, th, t, size, INK, anchor=MSO_ANCHOR.MIDDLE)
            else:
                badge(slide, x + 0.3, y + 0.3, 0.55, k + 1, VIOLET)
                text_box(slide, x + 0.3, y + 1.05, tw, th, t, size, INK)

    def layout_closing(slide, bullets):
        """Тёмный итоговый слайд: нумерованный список на всю ширину."""
        k = len(bullets)
        row_h = min(1.1, CH / k)
        lw = W - 2 * MX - 0.9
        size = fit_all(bullets, lw, row_h - 0.15, (26, 24, 22, 20, 18, 16, 14))
        text_off = max(0.0, (0.55 - size * 1.2 / 72) / 2)
        y0 = TOP + (CH - k * row_h) / 2
        for j, t in enumerate(bullets):
            y = y0 + j * row_h
            badge(slide, MX, y + 0.05, 0.55, j + 1, PINK)
            text_box(slide, MX + 0.9, y + 0.05 + text_off, lw, row_h - 0.15, t, size, "FFFFFF")

    # ---------- сборка презентации ----------
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(W), Inches(H)
    deck_title = str(data["title"]).strip()
    prs.core_properties.title = deck_title
    prs.core_properties.author = "NEUROX"

    # титульный слайд
    s = prs.slides.add_slide(prs.slide_layouts[0])
    background(s, DARK)
    shape(s, MSO_SHAPE.OVAL, 8.1, 0.9, 5.2, 5.2, PINK)
    shape(s, MSO_SHAPE.OVAL, 6.9, 4.1, 2.8, 2.8, VIOLET)
    text_box(s, 0.9, 1.9, 6.0, 0.4, "NEUROX · УЧЕБНАЯ ПРЕЗЕНТАЦИЯ", 14, PINK, True)
    t = s.shapes.title
    t.left, t.top, t.width, t.height = Inches(0.9), Inches(2.5), Inches(6.0), Inches(2.6)
    style_frame(t.text_frame)
    put_text(t.text_frame, deck_title, fit(deck_title, 6.0, 2.6, (54, 48, 44, 40, 36)), "FFFFFF", True)
    sub = s.placeholders[1]
    sub.left, sub.top, sub.width, sub.height = Inches(0.9), Inches(5.4), Inches(6.0), Inches(0.6)
    style_frame(sub.text_frame)
    put_text(sub.text_frame, "Создано в NEUROX", 20, LAVENDER)

    # слайды с содержимым
    slides = data["slides"]
    for i, sl in enumerate(slides, 1):
        title = str(sl.get("title", "")).strip().rstrip(".")
        bullets = [str(b).strip() for b in sl.get("bullets", []) if str(b).strip()] or [" "]
        is_last = i == len(slides) and len(slides) >= 3

        slide = prs.slides.add_slide(prs.slide_layouts[5])
        background(slide, DARK if is_last else "FFFFFF")
        badge(slide, MX, 0.75, 0.7, f"{i + 1:02d}", PINK, 18)
        set_title(slide, title, MX + 0.95, W - 2 * MX - 0.95, "FFFFFF" if is_last else DARK)

        if is_last:
            layout_closing(slide, bullets)
        elif i % 2 == 1 and len(bullets) >= 3:
            layout_callout(slide, bullets)
        else:
            layout_cards(slide, bullets)
        footer(slide, deck_title, is_last)

    buf = io.BytesIO()
    prs.save(buf)
    return buf.getvalue()


def make_presentation(client, topic):
    prompt = (
        f"Составь учебную презентацию на тему: {topic}\n"
        "Верни ТОЛЬКО JSON такого вида:\n"
        '{"title": "название", "slides": [{"title": "заголовок слайда", '
        '"bullets": ["короткий пункт", "короткий пункт"]}]}\n'
        "6–8 слайдов, на каждом 3–5 коротких пунктов (не длиннее 12 слов каждый). "
        "Язык презентации — язык темы."
    )
    raw = generate_answer(
        client,
        [types.Content(role="user", parts=[types.Part(text=prompt)])],
        CONFIG_JSON,
    )
    raw = raw.strip().removeprefix("```json").removeprefix("```").removesuffix("```").strip()
    data = json.loads(raw)
    return data, build_pptx(data)


def friendly_error(e):
    """Понятное сообщение для пользователя вместо сырого текста исключения."""
    if isinstance(e, ValueError):
        return str(e)
    if isinstance(e, EmptyAnswer):
        return "Модель не вернула ответ (возможно, сработал фильтр). Попробуйте переформулировать вопрос."
    if "Timeout" in type(e).__name__:
        return "Сервер слишком долго не отвечает. Попробуйте ещё раз через минуту."
    if isinstance(e, errors.APIError):
        if e.code == 429:
            return "Превышен лимит запросов. Подождите минуту и повторите."
        if e.code in RETRY_CODES:
            return "Сервер Gemini сейчас перегружен. Повторите через минуту."
        if e.code in (401, 403):
            return "Нет доступа к API. Проверьте ключ и его настройки."
    return "Не удалось получить ответ. Попробуйте ещё раз."


# ---------- Интерфейс ----------

st.title("🧠 NEUROX")
st.caption("ИИ-помощник для учёбы: вопросы, фото, документы, ссылки и презентации")

api_key = get_secret("GEMINI_API_KEY")
if not api_key:
    st.error("Не задан GEMINI_API_KEY: добавьте его в Settings → Secrets или в .streamlit/secrets.toml")
    st.stop()

# Необязательный код доступа: включается, только если задан секрет ACCESS_CODE.
access_code = get_secret("ACCESS_CODE")
if access_code and not st.session_state.get("authed"):
    code = st.text_input("Код доступа", type="password")
    if code:
        if hmac.compare_digest(code.encode(), str(access_code).encode()):
            st.session_state.authed = True
            st.rerun()
        else:
            st.error("Неверный код.")
    st.stop()

client = get_client(api_key)

if "messages" not in st.session_state:
    st.session_state.messages = []

with st.sidebar:
    st.header("Настройки")
    mode = st.radio("Режим", ["💬 Вопрос-ответ", "📊 Создать презентацию"])
    use_tools = st.checkbox("🔎 Поиск в интернете и анализ ссылок", value=True)
    uploaded = st.file_uploader(
        "📎 Фото или документ (png, jpg, pdf, docx, txt)",
        type=["png", "jpg", "jpeg", "webp", "pdf", "docx", "txt"],
    )
    st.caption("Файл прикреплён к вопросам, пока вы его не удалите. Ссылку просто вставьте в вопрос.")
    if st.button("🗑️ Очистить чат"):
        st.session_state.messages = []
        st.rerun()

for i, m in enumerate(st.session_state.messages):
    with st.chat_message(m["role"]):
        st.markdown(m["text"])
        if m.get("pptx"):
            st.download_button(
                "⬇️ Скачать презентацию (.pptx)",
                m["pptx"],
                file_name=m["pptx_name"],
                mime=PPTX_MIME,
                key=f"dl{i}",
            )

presentation_mode = mode.startswith("📊")
placeholder = "Тема презентации..." if presentation_mode else "Введите учебный вопрос..."
question = st.chat_input(placeholder)

if question and question.strip():
    question = question.strip()

    if len(question) > MAX_INPUT_CHARS:
        st.warning(f"Вопрос слишком длинный ({len(question)} символов). Максимум — {MAX_INPUT_CHARS}.")
        st.stop()

    with st.chat_message("user"):
        st.markdown(question)

    answer, pptx_bytes, pptx_name = None, None, None
    with st.chat_message("assistant"):
        try:
            if presentation_mode:
                with st.spinner("NEUROX составляет презентацию..."):
                    data, pptx_bytes = make_presentation(client, question)
                pptx_name = "NEUROX_presentation.pptx"
                outline = "\n".join(
                    f"{n}. **{s.get('title', '')}**" for n, s in enumerate(data["slides"], 1)
                )
                answer = f"Презентация «{data['title']}» готова ({len(data['slides'])} слайдов):\n\n{outline}"
            else:
                parts = []
                if uploaded is not None:
                    parts.append(file_to_part(uploaded))
                parts.append(types.Part(text=question))
                current = types.Content(role="user", parts=parts)
                contents = to_contents(st.session_state.messages[-MAX_HISTORY:]) + [current]
                with st.spinner("NEUROX думает..."):
                    answer = answer_question(client, contents, use_tools)
        except (json.JSONDecodeError, KeyError, TypeError):
            st.error("Не удалось составить презентацию. Уточните тему и попробуйте ещё раз.")
        except Exception as e:
            logger.warning("request failed: %r", e)
            st.error(friendly_error(e))

        if answer:
            st.markdown(answer)
            if pptx_bytes:
                st.download_button(
                    "⬇️ Скачать презентацию (.pptx)",
                    pptx_bytes,
                    file_name=pptx_name,
                    mime=PPTX_MIME,
                    key="dl_new",
                )

    if answer:
        saved_question = question
        if uploaded is not None and not presentation_mode:
            saved_question += f"\n\n[Прикреплён файл: {uploaded.name}]"
        st.session_state.messages += [
            {"role": "user", "text": saved_question},
            {"role": "assistant", "text": answer, "pptx": pptx_bytes, "pptx_name": pptx_name},
        ]
