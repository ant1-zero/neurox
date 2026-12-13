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
    system_instruction=(
        "Ты арт-директор и методист учебных презентаций. "
        "Составляй структурированный, визуально разнообразный контент строго в формате JSON."
    ),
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
    """Собирает современную презентацию 16:9 с адаптивной палитрой и 5 макетами."""
    import math

    from pptx import Presentation
    from pptx.dml.color import RGBColor
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
    from pptx.oxml.ns import qn
    from pptx.util import Inches, Pt

    # ---------- тематические палитры ----------
    THEMES = {
        "tech": {
            "dark": "0F172A", "dark_card": "1E293B",
            "primary": "2563EB", "accent": "06B6D4",
            "bg": "F8FAFC", "card": "FFFFFF", "border": "E2E8F0",
            "tint": "EFF6FF", "ink": "0F172A", "muted": "475569", "light_muted": "94A3B8",
        },
        "nature": {
            "dark": "064E3B", "dark_card": "065F46",
            "primary": "059669", "accent": "0D9488",
            "bg": "F4FBF7", "card": "FFFFFF", "border": "D1FAE5",
            "tint": "ECFDF5", "ink": "064E3B", "muted": "374151", "light_muted": "A7F3D0",
        },
        "history": {
            "dark": "1C1917", "dark_card": "292524",
            "primary": "B45309", "accent": "D97706",
            "bg": "FAF8F5", "card": "FFFFFF", "border": "E7E5E4",
            "tint": "FEF3C7", "ink": "1C1917", "muted": "57534E", "light_muted": "D6D3D1",
        },
        "royal": {
            "dark": "1E1B4B", "dark_card": "312E81",
            "primary": "4F46E5", "accent": "E11D48",
            "bg": "F8F7FF", "card": "FFFFFF", "border": "E0E7FF",
            "tint": "EEF2FF", "ink": "1E1B4B", "muted": "4B5563", "light_muted": "C7D2FE",
        },
        "crimson": {
            "dark": "18181B", "dark_card": "27272A",
            "primary": "DC2626", "accent": "EA580C",
            "bg": "FAFAFA", "card": "FFFFFF", "border": "E4E4E7",
            "tint": "FEF2F2", "ink": "18181B", "muted": "52525B", "light_muted": "A1A1AA",
        },
    }

    theme_key = str(data.get("theme", "royal")).lower().strip()
    T = THEMES.get(theme_key, THEMES["royal"])

    FONT = "Segoe UI"
    W, H = 13.333, 7.5
    MX = 0.7
    CW = W - 2 * MX
    TOP, BOTTOM = 1.78, 6.68
    CH = BOTTOM - TOP

    def rgb(hex_color):
        return RGBColor.from_string(hex_color)

    # ---------- расчёт кегля без выхода за рамки ----------
    def estimate_lines(text, w, size):
        if not text:
            return 0
        per_line = max(1, int(w * 72 / (size * 0.60)))
        lines = 0
        for raw_line in text.split("\n"):
            lines += max(1, math.ceil(len(raw_line) / per_line))
        return lines

    def fit(text, w, h, sizes):
        for s in sizes:
            lines = estimate_lines(text, w, s)
            if lines * s * 1.25 / 72 <= h:
                return s
        return sizes[-1]

    def fit_item(head, body, w, h, pairs):
        for hs, bs in pairs:
            h_lines = estimate_lines(head, w, hs)
            b_lines = estimate_lines(body, w, bs)
            total_h = (h_lines * hs * 1.2 + b_lines * bs * 1.22 + (6 if head and body else 0)) / 72
            if total_h <= h:
                return hs, bs
        return pairs[-1]

    # ---------- базовые примитивы ----------
    def style_frame(tf, anchor=MSO_ANCHOR.TOP):
        tf.word_wrap = True
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        tf.vertical_anchor = anchor

    def add_para(tf, text, size, color, bold=False, align=PP_ALIGN.LEFT,
                 space_after=0, line_spacing=1.18, first=False):
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        p.alignment = align
        p.space_after = Pt(space_after)
        p.line_spacing = line_spacing
        r = p.add_run()
        r.text = text
        r.font.name = FONT
        r.font.size = Pt(size)
        r.font.bold = bold
        r.font.color.rgb = rgb(color)

    def text_box(slide, x, y, w, h, text, size, color, bold=False,
                 anchor=MSO_ANCHOR.TOP, align=PP_ALIGN.LEFT, line_spacing=1.18):
        tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        style_frame(tb.text_frame, anchor)
        add_para(tb.text_frame, text, size, color, bold, align, line_spacing=line_spacing, first=True)
        return tb

    def item_box(slide, x, y, w, h, head, body, head_size, body_size,
                 head_color, body_color, anchor=MSO_ANCHOR.TOP, align=PP_ALIGN.LEFT):
        tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        style_frame(tb.text_frame, anchor)
        first = True
        if head:
            add_para(
                tb.text_frame, head, head_size, head_color, bold=True,
                align=align, space_after=4 if body else 0, line_spacing=1.15, first=first
            )
            first = False
        if body:
            add_para(
                tb.text_frame, body, body_size, body_color, bold=False,
                align=align, space_after=0, line_spacing=1.2, first=first
            )
        return tb

    def shape(slide, kind, x, y, w, h, fill, border=None, radius=None):
        s = slide.shapes.add_shape(kind, Inches(x), Inches(y), Inches(w), Inches(h))
        style = s._element.find(qn("p:style"))
        if style is not None:
            s._element.remove(style)
        s.fill.solid()
        s.fill.fore_color.rgb = rgb(fill)
        if border:
            s.line.color.rgb = rgb(border)
            s.line.width = Pt(1)
        else:
            s.line.fill.background()
        if radius is not None and kind == MSO_SHAPE.ROUNDED_RECTANGLE:
            s.adjustments[0] = radius
        return s

    def badge(slide, x, y, d, label, fill, text_color="FFFFFF", size=14):
        c = shape(slide, MSO_SHAPE.OVAL, x, y, d, d, fill)
        style_frame(c.text_frame, MSO_ANCHOR.MIDDLE)
        add_para(c.text_frame, str(label), size, text_color, bold=True, align=PP_ALIGN.CENTER, first=True)

    def background(slide, color):
        slide.background.fill.solid()
        slide.background.fill.fore_color.rgb = rgb(color)

    def normalize_items(sl):
        raw = sl.get("items") or sl.get("bullets") or []
        out = []
        for entry in raw:
            if isinstance(entry, dict):
                head = str(entry.get("head", "")).strip()
                text = str(entry.get("text", "")).strip()
                val = str(entry.get("value", "")).strip()
                side = str(entry.get("side", "")).strip().lower()
                if head or text or val:
                    out.append({"head": head, "text": text, "value": val, "side": side})
            else:
                s = str(entry).strip()
                if not s:
                    continue
                if " — " in s and len(s.split(" — ", 1)[0]) <= 40:
                    h, b = s.split(" — ", 1)
                    out.append({"head": h.strip(), "text": b.strip(), "value": "", "side": ""})
                elif ": " in s and len(s.split(": ", 1)[0]) <= 35:
                    h, b = s.split(": ", 1)
                    out.append({"head": h.strip(), "text": b.strip(), "value": "", "side": ""})
                else:
                    out.append({"head": "", "text": s, "value": "", "side": ""})
        return out or [{"head": "Ключевой тезис", "text": "Основной материал по теме слайда.", "value": "", "side": ""}]

    # ---------- шапка и подвал контентного слайда ----------
    def draw_header_footer(slide, idx, total, title, deck_title, dark=False):
        # верхняя акцентная линия
        shape(slide, MSO_SHAPE.RECTANGLE, 0, 0, W, 0.07, T["accent"] if dark else T["primary"])
        # номер слайда
        pill = shape(
            slide, MSO_SHAPE.ROUNDED_RECTANGLE, MX, 0.48, 0.68, 0.42,
            T["accent"] if dark else T["primary"], radius=0.25
        )
        style_frame(pill.text_frame, MSO_ANCHOR.MIDDLE)
        add_para(pill.text_frame, f"{idx:02d}", 14, "FFFFFF", bold=True, align=PP_ALIGN.CENTER, first=True)

        # заголовок
        tx = MX + 0.88
        tw = CW - 0.88
        tsize = fit(title, tw, 0.85, (30, 27, 24, 21))
        text_box(
            slide, tx, 0.36, tw, 0.85, title, tsize,
            "FFFFFF" if dark else T["ink"], bold=True, anchor=MSO_ANCHOR.MIDDLE
        )
        # тонкий разделитель под шапкой
        shape(slide, MSO_SHAPE.RECTANGLE, MX, 1.42, CW, 0.015, T["dark_card"] if dark else T["border"])

        # футер
        short_deck = deck_title if len(deck_title) <= 65 else deck_title[:62].rstrip() + "…"
        f_color = T["light_muted"] if dark else T["muted"]
        text_box(slide, MX, 6.96, 9.5, 0.3, f"NEUROX  ·  {short_deck}", 10, f_color, bold=False)
        text_box(slide, W - MX - 1.5, 6.96, 1.5, 0.3, f"{idx} / {total}", 10, f_color, bold=True, align=PP_ALIGN.RIGHT)

    # ---------- 5 макетов содержимого ----------
    def layout_cards(slide, items):
        n = min(len(items), 6)
        items = items[:n]
        cols = 3 if n == 3 else (1 if n == 1 else 2)
        rows = math.ceil(n / cols)
        gap = 0.32
        cw = (CW - (cols - 1) * gap) / cols
        ch = min(3.7, CH) if rows == 1 else (CH - (rows - 1) * gap) / rows
        y0 = TOP + (CH - (rows * ch + (rows - 1) * gap)) / 2

        pairs = [(18, 14), (16, 13), (15, 12), (14, 11)]
        hs, bs = min(
            fit_item(it["head"], it["text"], cw - 0.65, ch - 0.95, pairs)
            for it in items
        )

        for k, it in enumerate(items):
            r, c = divmod(k, cols)
            x = MX + c * (cw + gap)
            y = y0 + r * (ch + gap)
            shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, cw, ch, T["card"], border=T["border"], radius=0.04)
            # цветная полоска сверху карточки
            shape(slide, MSO_SHAPE.RECTANGLE, x + 0.28, y + 0.24, 0.55, 0.07,
                  T["primary"] if k % 2 == 0 else T["accent"])
            item_box(
                slide, x + 0.28, y + 0.45, cw - 0.56, ch - 0.65,
                it["head"], it["text"], hs, bs, T["ink"], T["muted"]
            )

    def layout_split(slide, items):
        lead = items[0]
        rest = items[1:5] or items[:1]

        # левая акцентная карточка
        lw = 4.45
        shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, MX, TOP, lw, CH, T["dark"], radius=0.04)
        shape(slide, MSO_SHAPE.RECTANGLE, MX + 0.38, TOP + 0.38, 0.7, 0.08, T["accent"])
        text_box(slide, MX + 0.38, TOP + 0.58, lw - 0.76, 0.32, "КЛЮЧЕВОЙ ФОКУС", 11, T["accent"], bold=True)
        lhs, lbs = fit_item(lead["head"], lead["text"], lw - 0.76, CH - 1.35, [(24, 16), (21, 15), (19, 14), (17, 13)])
        item_box(
            slide, MX + 0.38, TOP + 1.05, lw - 0.76, CH - 1.4,
            lead["head"], lead["text"], lhs, lbs, "FFFFFF", T["light_muted"], anchor=MSO_ANCHOR.MIDDLE
        )

        # правый список плашек
        rx = MX + lw + 0.35
        rw = CW - lw - 0.35
        gap = 0.22
        row_h = min(1.45, (CH - (len(rest) - 1) * gap) / len(rest))
        y0 = TOP + (CH - (len(rest) * row_h + (len(rest) - 1) * gap)) / 2
        hs, bs = min(fit_item(it["head"], it["text"], rw - 0.65, row_h - 0.3, [(17, 13.5), (15, 12.5), (14, 11.5)]) for it in rest)

        for k, it in enumerate(rest):
            y = y0 + k * (row_h + gap)
            shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, rx, y, rw, row_h, T["card"], border=T["border"], radius=0.04)
            shape(slide, MSO_SHAPE.RECTANGLE, rx + 0.22, y + 0.24, 0.08, row_h - 0.48,
                  T["primary"] if k % 2 == 0 else T["accent"])
            item_box(
                slide, rx + 0.46, y + 0.16, rw - 0.66, row_h - 0.32,
                it["head"], it["text"], hs, bs, T["ink"], T["muted"], anchor=MSO_ANCHOR.MIDDLE
            )

    def layout_stats(slide, items):
        items = items[:4]
        n = len(items)
        gap = 0.3
        cw = (CW - (n - 1) * gap) / n
        ch = 4.2
        y0 = TOP + (CH - ch) / 2

        hs, bs = min(fit_item(it["head"], it["text"], cw - 0.5, ch - 1.85, [(17, 13.5), (15, 12.5), (14, 11.5)]) for it in items)
        for k, it in enumerate(items):
            x = MX + k * (cw + gap)
            color = T["primary"] if k % 2 == 0 else T["accent"]
            shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, y0, cw, ch, T["card"], border=T["border"], radius=0.04)
            shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x + 0.25, y0 + 0.25, cw - 0.5, 1.15, T["tint"], radius=0.06)

            val = it["value"] or f"0{k + 1}"
            vsize = fit(val, cw - 0.7, 0.95, (34, 28, 24, 20))
            text_box(
                slide, x + 0.35, y0 + 0.33, cw - 0.7, 0.98, val, vsize,
                color, bold=True, anchor=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.CENTER
            )
            item_box(
                slide, x + 0.28, y0 + 1.62, cw - 0.56, ch - 1.85,
                it["head"], it["text"], hs, bs, T["ink"], T["muted"]
            )

    def layout_compare(slide, sl, items):
        left_title = str(sl.get("left_title", "")).strip() or "Аспект А"
        right_title = str(sl.get("right_title", "")).strip() or "Аспект Б"

        left_items = [it for it in items if it["side"] == "left"]
        right_items = [it for it in items if it["side"] == "right"]
        if not left_items or not right_items:
            mid = max(1, len(items) // 2)
            left_items, right_items = items[:mid], items[mid:] or items[:1]

        gap = 0.38
        cw = (CW - gap) / 2
        cols_data = [
            (MX, left_title, left_items[:3], T["primary"]),
            (MX + cw + gap, right_title, right_items[:3], T["accent"]),
        ]

        for cx, col_title, col_items, color in cols_data:
            shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, cx, TOP, cw, CH, T["card"], border=T["border"], radius=0.04)
            hdr = shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, cx + 0.22, TOP + 0.22, cw - 0.44, 0.58, color, radius=0.08)
            style_frame(hdr.text_frame, MSO_ANCHOR.MIDDLE)
            ct_size = fit(col_title, cw - 0.65, 0.52, (16, 14, 13))
            add_para(hdr.text_frame, col_title, ct_size, "FFFFFF", bold=True, align=PP_ALIGN.CENTER, first=True)

            avail_h = CH - 1.05
            row_h = avail_h / len(col_items)
            hs, bs = min(fit_item(it["head"], it["text"], cw - 0.6, row_h - 0.22, [(16, 13), (15, 12), (13.5, 11)]) for it in col_items)
            for j, it in enumerate(col_items):
                ry = TOP + 0.95 + j * row_h
                if j > 0:
                    shape(slide, MSO_SHAPE.RECTANGLE, cx + 0.28, ry - 0.04, cw - 0.56, 0.012, T["border"])
                item_box(
                    slide, cx + 0.28, ry + 0.06, cw - 0.56, row_h - 0.16,
                    it["head"], it["text"], hs, bs, T["ink"], T["muted"], anchor=MSO_ANCHOR.MIDDLE
                )

    def layout_steps(slide, items):
        items = items[:5]
        n = len(items)
        gap = 0.24
        cw = (CW - (n - 1) * gap) / n
        line_y = TOP + 0.34
        # соединительная линия этапов
        if n > 1:
            shape(slide, MSO_SHAPE.RECTANGLE, MX + cw / 2, line_y, CW - cw, 0.04, T["border"])

        card_y = TOP + 0.9
        card_h = CH - 0.95
        hs, bs = min(fit_item(it["head"], it["text"], cw - 0.44, card_h - 0.4, [(16, 13), (14.5, 12), (13, 11)]) for it in items)

        for k, it in enumerate(items):
            x = MX + k * (cw + gap)
            color = T["primary"] if k % 2 == 0 else T["accent"]
            badge(slide, x + cw / 2 - 0.32, TOP + 0.02, 0.64, f"{k + 1}", color, size=15)
            shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, card_y, cw, card_h, T["card"], border=T["border"], radius=0.04)
            item_box(
                slide, x + 0.22, card_y + 0.22, cw - 0.44, card_h - 0.44,
                it["head"], it["text"], hs, bs, T["ink"], T["muted"]
            )

    def layout_closing(slide, items):
        items = items[:4]
        n = len(items)
        cols = 2 if n >= 2 else 1
        rows = math.ceil(n / cols)
        gap = 0.3
        cw = (CW - (cols - 1) * gap) / cols
        ch = min(2.3, (CH - (rows - 1) * gap) / rows)
        y0 = TOP + (CH - (rows * ch + (rows - 1) * gap)) / 2
        hs, bs = min(fit_item(it["head"], it["text"], cw - 1.15, ch - 0.4, [(17, 13.5), (15.5, 12.5), (14, 11.5)]) for it in items)

        for k, it in enumerate(items):
            r, c = divmod(k, cols)
            x = MX + c * (cw + gap)
            y = y0 + r * (ch + gap)
            shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, cw, ch, T["dark_card"], radius=0.04)
            badge(slide, x + 0.28, y + (ch - 0.52) / 2, 0.52, k + 1, T["accent"], size=14)
            item_box(
                slide, x + 0.98, y + 0.2, cw - 1.22, ch - 0.4,
                it["head"], it["text"], hs, bs, "FFFFFF", T["light_muted"], anchor=MSO_ANCHOR.MIDDLE
            )

    # ---------- сборка презентации ----------
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(W), Inches(H)
    deck_title = str(data.get("title", "Учебная презентация")).strip()
    subtitle = str(data.get("subtitle", "")).strip() or "Структурированный конспект и ключевые выводы"
    prs.core_properties.title = deck_title
    prs.core_properties.author = "NEUROX"

    # 1. Титульный слайд (пустой макет без стандартных заглушек PowerPoint)
    cover = prs.slides.add_slide(prs.slide_layouts[6])
    background(cover, T["dark"])
    # геометрический декор справа
    shape(cover, MSO_SHAPE.RECTANGLE, 9.55, 0, 3.783, H, T["dark_card"])
    shape(cover, MSO_SHAPE.RECTANGLE, 9.55, 0, 0.12, H, T["primary"])
    shape(cover, MSO_SHAPE.ROUNDED_RECTANGLE, 10.15, 1.35, 2.55, 1.45, T["primary"], radius=0.08)
    shape(cover, MSO_SHAPE.ROUNDED_RECTANGLE, 10.15, 3.1, 2.55, 1.45, T["accent"], radius=0.08)
    shape(cover, MSO_SHAPE.ROUNDED_RECTANGLE, 10.15, 4.85, 2.55, 1.3, T["dark"], radius=0.08)

    # плашка сверху
    tag = shape(cover, MSO_SHAPE.ROUNDED_RECTANGLE, 0.85, 1.25, 3.35, 0.42, T["dark_card"], radius=0.25)
    style_frame(tag.text_frame, MSO_ANCHOR.MIDDLE)
    add_para(tag.text_frame, "NEUROX  ·  УЧЕБНЫЙ МАТЕРИАЛ", 11, T["accent"], bold=True, align=PP_ALIGN.CENTER, first=True)

    # заголовок и подзаголовок
    title_size = fit(deck_title, 8.1, 2.5, (46, 40, 36, 32, 28))
    text_box(cover, 0.85, 1.95, 8.1, 2.5, deck_title, title_size, "FFFFFF", bold=True, anchor=MSO_ANCHOR.MIDDLE)
    shape(cover, MSO_SHAPE.RECTANGLE, 0.85, 4.68, 1.4, 0.07, T["accent"])
    sub_size = fit(subtitle, 8.0, 1.1, (19, 17, 15))
    text_box(cover, 0.85, 4.95, 8.0, 1.1, subtitle, sub_size, T["light_muted"], bold=False)

    # 2. Контентные слайды
    slides = [s for s in (data.get("slides") or []) if isinstance(s, dict)]
    total_slides = len(slides) + 1
    fallback_cycle = ["split", "cards", "stats", "compare", "steps"]

    for i, sl in enumerate(slides, 1):
        slide_num = i + 1
        title = str(sl.get("title", f"Раздел {i}")).strip().rstrip(".")
        items = normalize_items(sl)
        is_last = i == len(slides) and len(slides) >= 3

        slide = prs.slides.add_slide(prs.slide_layouts[6])
        background(slide, T["dark"] if is_last else T["bg"])
        draw_header_footer(slide, slide_num, total_slides, title, deck_title, dark=is_last)

        if is_last:
            layout_closing(slide, items)
        else:
            kind = str(sl.get("layout", "")).lower().strip()
            if kind not in fallback_cycle:
                kind = fallback_cycle[(i - 1) % len(fallback_cycle)]

            if kind == "split" and len(items) >= 2:
                layout_split(slide, items)
            elif kind == "stats":
                layout_stats(slide, items)
            elif kind == "compare" and len(items) >= 2:
                layout_compare(slide, sl, items)
            elif kind == "steps" and len(items) >= 2:
                layout_steps(slide, items)
            else:
                layout_cards(slide, items)

    buf = io.BytesIO()
    prs.save(buf)
    return buf.getvalue()


def make_presentation(client, topic):
    prompt = (
        f"Составь учебную презентацию на тему: {topic}\n"
        "Верни ТОЛЬКО валидный JSON по схеме:\n"
        "{\n"
        '  "title": "яркий заголовок презентации",\n'
        '  "subtitle": "краткий подзаголовок в 1 предложение",\n'
        '  "theme": "tech | nature | history | royal | crimson",\n'
        '  "slides": [\n'
        "    {\n"
        '      "title": "заголовок слайда",\n'
        '      "layout": "split | cards | stats | compare | steps",\n'
        '      "left_title": "только для compare: заголовок левой колонки",\n'
        '      "right_title": "только для compare: заголовок правой колонки",\n'
        '      "items": [\n'
        '        {"head": "жирный тезис (2-4 слова)", "text": "пояснение до 12 слов", "value": "число/дата только для stats", "side": "left или right только для compare"}\n'
        "      ]\n"
        "    }\n"
        "  ]\n"
        "}\n"
        "Правила:\n"
        "1. Выбери theme строго под предмет (tech — IT/физика/математика, nature — биология/химия/экология, history — история/литература/искусство, crimson — экономика/право, royal — универсальная).\n"
        "2. Сделай 6–8 слайдов. Чередуй layout, чтобы соседние слайды не повторялись.\n"
        "3. На каждом слайде 3–4 пункта в items. Последний слайд сделай итоговым (главные выводы).\n"
        "4. Язык презентации — язык темы."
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
