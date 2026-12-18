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
MODELS = ["gemini-3.8-flash", "gemini-3.7-flash", "gemini-3.5-flash-lite"]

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
        "Ты — Senior продуктовый дизайнер, арт-директор и методист учебных презентаций. "
        "Для каждой темы ты проектируешь уникальную визуальную дизайн-систему (цветовую палитру в HEX, "
        "типографику, стиль обложки и карточек) и продумываешь разнообразную композицию слайдов без воды. "
        "Отвечай строго валидным JSON без markdown-обёрток и лишних комментариев."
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
    """Собирает презентацию 16:9 с динамической дизайн-системой и 7 макетами."""
    import math
    import re

    from pptx import Presentation
    from pptx.dml.color import RGBColor
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
    from pptx.oxml.ns import qn
    from pptx.util import Inches, Pt

    # ---------- работа с цветом и контрастом ----------
    def clean_hex(val, fallback):
        s = str(val or "").strip().lstrip("#")
        if re.fullmatch(r"[0-9a-fA-F]{3}", s):
            s = "".join(ch * 2 for ch in s)
        if re.fullmatch(r"[0-9a-fA-F]{6}", s):
            return s.upper()
        return fallback

    def hex_to_rgb_tuple(h):
        return int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)

    def rgb_tuple_to_hex(r, g, b):
        return f"{max(0, min(255, int(round(r)))):02X}{max(0, min(255, int(round(g)))):02X}{max(0, min(255, int(round(b)))):02X}"

    def mix_hex(h1, h2, ratio_h2):
        r1, g1, b1 = hex_to_rgb_tuple(h1)
        r2, g2, b2 = hex_to_rgb_tuple(h2)
        t = max(0.0, min(1.0, ratio_h2))
        return rgb_tuple_to_hex(
            r1 * (1 - t) + r2 * t,
            g1 * (1 - t) + g2 * t,
            b1 * (1 - t) + b2 * t,
        )

    def luminance(h):
        r, g, b = [c / 255.0 for c in hex_to_rgb_tuple(h)]
        return 0.2126 * r + 0.7152 * g + 0.0722 * b

    def build_design_tokens(raw_ds):
        ds = raw_ds if isinstance(raw_ds, dict) else {}
        pal = ds.get("palette") if isinstance(ds.get("palette"), dict) else ds

        primary = clean_hex(pal.get("primary"), "2563EB")
        secondary = clean_hex(pal.get("secondary") or pal.get("accent"), "0D9488")
        raw_bg = clean_hex(pal.get("bg"), "F8FAFC")
        raw_dark = clean_hex(pal.get("dark_bg"), "0F172A")
        raw_ink = clean_hex(pal.get("ink"), "111827")

        # Гарантируем читаемый светлый фон слайдов с тонким оттенком темы
        bg = raw_bg if luminance(raw_bg) >= 0.84 else mix_hex(primary, "FFFFFF", 0.93)
        surface = "FFFFFF"
        border = mix_hex(primary, "E5E7EB", 0.80)
        tint = mix_hex(primary, "FFFFFF", 0.88)
        tint_secondary = mix_hex(secondary, "FFFFFF", 0.88)

        # Гарантируем глубокий тёмный фон для обложки, акцентов и финала
        dark_bg = raw_dark if luminance(raw_dark) <= 0.18 else mix_hex(primary, "0B0F19", 0.82)
        dark_surface = mix_hex(dark_bg, "FFFFFF", 0.09)

        # Адаптивные токены акцентов для светлого и тёмного фона
        primary_light = primary if luminance(primary) <= 0.55 else mix_hex(primary, "000000", 0.35)
        secondary_light = secondary if luminance(secondary) <= 0.55 else mix_hex(secondary, "000000", 0.35)
        primary_dark = primary if luminance(primary) >= 0.35 else mix_hex(primary, "FFFFFF", 0.42)
        secondary_dark = secondary if luminance(secondary) >= 0.35 else mix_hex(secondary, "FFFFFF", 0.42)

        ink = raw_ink if luminance(raw_ink) <= 0.22 else "111827"
        muted = mix_hex(ink, bg, 0.38)
        light_muted = mix_hex("FFFFFF", dark_bg, 0.26)

        # Типографика
        typo = ds.get("typography") if isinstance(ds.get("typography"), dict) else {}
        SAFE_FONTS = {
            "segoe ui": "Segoe UI",
            "calibri": "Calibri",
            "georgia": "Georgia",
            "cambria": "Cambria",
            "trebuchet ms": "Trebuchet MS",
            "arial": "Arial",
            "verdana": "Verdana",
            "consolas": "Consolas",
            "palatino linotype": "Palatino Linotype",
        }

        def pick_font(name, default):
            key = str(name or "").strip().lower()
            if key in SAFE_FONTS:
                return SAFE_FONTS[key]
            if any(w in key for w in ("serif", "times", "garamond", "playfair", "merriweather")):
                return "Georgia"
            if any(w in key for w in ("mono", "code", "courier", "fira", "jetbrains")):
                return "Consolas"
            return default

        font_heading = pick_font(typo.get("heading_font"), "Segoe UI")
        font_body = pick_font(typo.get("body_font"), "Calibri")

        cover_style = str(ds.get("cover_style", "hero_split")).lower().strip()
        if cover_style not in ("hero_split", "editorial_band", "bento_cover", "minimal_frame"):
            cover_style = "hero_split"

        card_style = str(ds.get("card_style", "top_bar")).lower().strip()
        if card_style not in ("top_bar", "left_stripe", "tinted_header", "outlined"):
            card_style = "top_bar"

        closing_style = str(ds.get("closing_style", "takeaways_grid")).lower().strip()
        if closing_style not in ("takeaways_grid", "summary_banner"):
            closing_style = "takeaways_grid"

        return {
            "bg": bg,
            "surface": surface,
            "border": border,
            "tint": tint,
            "tint_secondary": tint_secondary,
            "dark_bg": dark_bg,
            "dark_surface": dark_surface,
            "primary": primary_light,
            "secondary": secondary_light,
            "primary_dark": primary_dark,
            "secondary_dark": secondary_dark,
            "ink": ink,
            "muted": muted,
            "light_muted": light_muted,
            "font_heading": font_heading,
            "font_body": font_body,
            "cover_style": cover_style,
            "card_style": card_style,
            "closing_style": closing_style,
        }

    T = build_design_tokens(data.get("design_system"))

    W, H = 13.333, 7.5
    MX = 0.7
    CW = W - 2 * MX
    TOP, BOTTOM = 1.76, 6.68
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
                 space_after=0, line_spacing=1.18, first=False, font_name=None):
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        p.alignment = align
        p.space_after = Pt(space_after)
        p.line_spacing = line_spacing
        r = p.add_run()
        r.text = text
        r.font.name = font_name or T["font_body"]
        r.font.size = Pt(size)
        r.font.bold = bold
        r.font.color.rgb = rgb(color)

    def text_box(slide, x, y, w, h, text, size, color, bold=False,
                 anchor=MSO_ANCHOR.TOP, align=PP_ALIGN.LEFT, line_spacing=1.18, is_heading=False):
        tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        style_frame(tb.text_frame, anchor)
        fname = T["font_heading"] if is_heading else T["font_body"]
        add_para(
            tb.text_frame, text, size, color, bold, align,
            line_spacing=line_spacing, first=True, font_name=fname
        )
        return tb

    def item_box(slide, x, y, w, h, head, body, head_size, body_size,
                 head_color, body_color, anchor=MSO_ANCHOR.TOP, align=PP_ALIGN.LEFT):
        tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        style_frame(tb.text_frame, anchor)
        first = True
        if head:
            add_para(
                tb.text_frame, head, head_size, head_color, bold=True,
                align=align, space_after=4 if body else 0, line_spacing=1.15,
                first=first, font_name=T["font_heading"]
            )
            first = False
        if body:
            add_para(
                tb.text_frame, body, body_size, body_color, bold=False,
                align=align, space_after=0, line_spacing=1.2,
                first=first, font_name=T["font_body"]
            )
        return tb

    def shape(slide, kind, x, y, w, h, fill, border=None, border_w=1.0, radius=None):
        s = slide.shapes.add_shape(kind, Inches(x), Inches(y), Inches(w), Inches(h))
        style = s._element.find(qn("p:style"))
        if style is not None:
            s._element.remove(style)
        s.fill.solid()
        s.fill.fore_color.rgb = rgb(fill)
        if border:
            s.line.color.rgb = rgb(border)
            s.line.width = Pt(border_w)
        else:
            s.line.fill.background()
        if radius is not None and kind == MSO_SHAPE.ROUNDED_RECTANGLE:
            s.adjustments[0] = radius
        return s

    def badge(slide, x, y, d, label, fill, text_color="FFFFFF", size=14):
        c = shape(slide, MSO_SHAPE.OVAL, x, y, d, d, fill)
        style_frame(c.text_frame, MSO_ANCHOR.MIDDLE)
        add_para(
            c.text_frame, str(label), size, text_color, bold=True,
            align=PP_ALIGN.CENTER, first=True, font_name=T["font_heading"]
        )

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

    # ---------- 4 стиля обложки ----------
    def build_cover(prs, deck_title, subtitle, subject_tag, highlights):
        cover = prs.slides.add_slide(prs.slide_layouts[6])
        cs = T["cover_style"]

        if cs == "editorial_band":
            background(cover, T["dark_bg"])
            shape(cover, MSO_SHAPE.RECTANGLE, 0, 0, 0.36, H, T["primary"])
            shape(cover, MSO_SHAPE.RECTANGLE, 0.36, 0, 0.10, H, T["secondary"])

            tag = shape(cover, MSO_SHAPE.ROUNDED_RECTANGLE, 1.05, 0.95, 3.8, 0.42, T["dark_surface"], radius=0.25)
            style_frame(tag.text_frame, MSO_ANCHOR.MIDDLE)
            add_para(tag.text_frame, subject_tag, 11, T["secondary_dark"], bold=True, align=PP_ALIGN.CENTER, first=True)

            tsize = fit(deck_title, 11.2, 2.4, (48, 42, 38, 34, 30))
            text_box(cover, 1.05, 1.65, 11.2, 2.4, deck_title, tsize, "FFFFFF", bold=True, is_heading=True)
            ssize = fit(subtitle, 10.5, 1.0, (20, 18, 16))
            text_box(cover, 1.05, 4.15, 10.5, 1.0, subtitle, ssize, T["light_muted"])

            # Нижняя полоса из 3 ключевых фокусов темы
            shape(cover, MSO_SHAPE.RECTANGLE, 1.05, 5.45, 11.2, 0.02, T["dark_surface"])
            pillars = (highlights + ["Ключевые понятия", "Примеры и разбор", "Главные выводы"])[:3]
            pw = 3.5
            for idx, ptxt in enumerate(pillars):
                px = 1.05 + idx * 3.85
                text_box(cover, px, 5.65, pw, 0.3, f"0{idx + 1}", 12, T["primary_dark"], bold=True, is_heading=True)
                text_box(cover, px, 5.98, pw, 0.7, ptxt, 13, "FFFFFF", bold=False)

        elif cs == "bento_cover":
            background(cover, T["bg"])
            shape(cover, MSO_SHAPE.RECTANGLE, 0, 0, W, 0.10, T["primary"])
            tag = shape(cover, MSO_SHAPE.ROUNDED_RECTANGLE, 0.75, 1.15, 3.6, 0.42, T["tint"], radius=0.25)
            style_frame(tag.text_frame, MSO_ANCHOR.MIDDLE)
            add_para(tag.text_frame, subject_tag, 11, T["primary"], bold=True, align=PP_ALIGN.CENTER, first=True)

            tsize = fit(deck_title, 6.7, 2.7, (44, 38, 34, 30, 26))
            text_box(cover, 0.75, 1.85, 6.7, 2.7, deck_title, tsize, T["ink"], bold=True, anchor=MSO_ANCHOR.MIDDLE, is_heading=True)
            shape(cover, MSO_SHAPE.RECTANGLE, 0.75, 4.78, 1.3, 0.07, T["secondary"])
            ssize = fit(subtitle, 6.6, 1.3, (18, 16, 15))
            text_box(cover, 0.75, 5.05, 6.6, 1.3, subtitle, ssize, T["muted"])

            # Правая Bento-мозаика
            rx, rw = 7.85, 4.75
            shape(cover, MSO_SHAPE.ROUNDED_RECTANGLE, rx, 1.15, rw, 2.45, T["dark_bg"], radius=0.05)
            text_box(cover, rx + 0.35, 1.45, rw - 0.7, 0.35, "ФОКУС УРОКА", 11, T["secondary_dark"], bold=True)
            p0 = highlights[0] if highlights else deck_title
            text_box(cover, rx + 0.35, 1.9, rw - 0.7, 1.4, p0, fit(p0, rw - 0.7, 1.4, (20, 18, 16)), "FFFFFF", bold=True, is_heading=True)

            bw = (rw - 0.25) / 2
            shape(cover, MSO_SHAPE.ROUNDED_RECTANGLE, rx, 3.85, bw, 2.5, T["primary"], radius=0.05)
            p1 = highlights[1] if len(highlights) > 1 else "Структурированный разбор"
            text_box(cover, rx + 0.25, 4.15, bw - 0.5, 1.9, p1, fit(p1, bw - 0.5, 1.9, (17, 15, 14)), "FFFFFF", bold=True, anchor=MSO_ANCHOR.MIDDLE)

            shape(cover, MSO_SHAPE.ROUNDED_RECTANGLE, rx + bw + 0.25, 3.85, bw, 2.5, T["surface"], border=T["border"], radius=0.05)
            p2 = highlights[2] if len(highlights) > 2 else "Практика и выводы"
            text_box(cover, rx + bw + 0.5, 4.15, bw - 0.5, 1.9, p2, fit(p2, bw - 0.5, 1.9, (17, 15, 14)), T["ink"], bold=True, anchor=MSO_ANCHOR.MIDDLE)

        elif cs == "minimal_frame":
            background(cover, T["bg"])
            shape(cover, MSO_SHAPE.RECTANGLE, 0.55, 0.55, W - 1.1, H - 1.1, T["surface"], border=T["border"], border_w=1.5)
            shape(cover, MSO_SHAPE.RECTANGLE, 0.55, 0.55, W - 1.1, 0.14, T["primary"])
            shape(cover, MSO_SHAPE.RECTANGLE, 0.55, H - 0.69, W - 1.1, 0.14, T["secondary"])

            text_box(cover, 1.2, 1.35, W - 2.4, 0.4, subject_tag, 12, T["primary"], bold=True, align=PP_ALIGN.CENTER)
            tsize = fit(deck_title, W - 2.6, 2.6, (48, 42, 36, 32))
            text_box(cover, 1.3, 2.0, W - 2.6, 2.6, deck_title, tsize, T["ink"], bold=True, anchor=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.CENTER, is_heading=True)
            shape(cover, MSO_SHAPE.RECTANGLE, W / 2 - 0.9, 4.85, 1.8, 0.06, T["secondary"])
            ssize = fit(subtitle, W - 3.4, 1.2, (19, 17, 15))
            text_box(cover, 1.7, 5.15, W - 3.4, 1.2, subtitle, ssize, T["muted"], align=PP_ALIGN.CENTER)

        else:  # hero_split
            background(cover, T["dark_bg"])
            shape(cover, MSO_SHAPE.RECTANGLE, 8.9, 0, W - 8.9, H, T["primary"])
            shape(cover, MSO_SHAPE.RECTANGLE, 8.9, 0, 0.14, H, T["secondary"])

            # Динамические карточки на правой цветной панели
            pillars = (highlights + ["Теория и факты", "Ключевые закономерности", "Практические выводы"])[:3]
            for idx, ptxt in enumerate(pillars):
                py = 1.35 + idx * 1.75
                shape(cover, MSO_SHAPE.ROUNDED_RECTANGLE, 9.45, py, 3.3, 1.4, T["dark_bg"], radius=0.06)
                text_box(cover, 9.7, py + 0.18, 2.8, 0.28, f"0{idx + 1}", 11, T["secondary_dark"], bold=True)
                text_box(cover, 9.7, py + 0.48, 2.8, 0.78, ptxt, fit(ptxt, 2.8, 0.78, (14, 13, 12)), "FFFFFF", bold=True)

            tag = shape(cover, MSO_SHAPE.ROUNDED_RECTANGLE, 0.85, 1.25, 3.6, 0.42, T["dark_surface"], radius=0.25)
            style_frame(tag.text_frame, MSO_ANCHOR.MIDDLE)
            add_para(tag.text_frame, subject_tag, 11, T["secondary_dark"], bold=True, align=PP_ALIGN.CENTER, first=True)

            tsize = fit(deck_title, 7.5, 2.6, (46, 40, 36, 32, 28))
            text_box(cover, 0.85, 1.95, 7.5, 2.6, deck_title, tsize, "FFFFFF", bold=True, anchor=MSO_ANCHOR.MIDDLE, is_heading=True)
            shape(cover, MSO_SHAPE.RECTANGLE, 0.85, 4.75, 1.4, 0.07, T["secondary_dark"])
            ssize = fit(subtitle, 7.4, 1.2, (19, 17, 15))
            text_box(cover, 0.85, 5.02, 7.4, 1.2, subtitle, ssize, T["light_muted"])

    # ---------- шапка и подвал контентного слайда ----------
    def draw_header_footer(slide, idx, total, title, deck_title, dark=False):
        shape(slide, MSO_SHAPE.RECTANGLE, 0, 0, W, 0.07, T["secondary_dark"] if dark else T["primary"])
        pill = shape(
            slide, MSO_SHAPE.ROUNDED_RECTANGLE, MX, 0.46, 0.68, 0.42,
            T["secondary_dark"] if dark else T["primary"], radius=0.25
        )
        style_frame(pill.text_frame, MSO_ANCHOR.MIDDLE)
        add_para(
            pill.text_frame, f"{idx:02d}", 14, "FFFFFF", bold=True,
            align=PP_ALIGN.CENTER, first=True, font_name=T["font_heading"]
        )

        tx = MX + 0.88
        tw = CW - 0.88
        tsize = fit(title, tw, 0.85, (30, 27, 24, 21))
        text_box(
            slide, tx, 0.35, tw, 0.85, title, tsize,
            "FFFFFF" if dark else T["ink"], bold=True, anchor=MSO_ANCHOR.MIDDLE, is_heading=True
        )
        shape(slide, MSO_SHAPE.RECTANGLE, MX, 1.40, CW, 0.015, T["dark_surface"] if dark else T["border"])

        short_deck = deck_title if len(deck_title) <= 65 else deck_title[:62].rstrip() + "…"
        f_color = T["light_muted"] if dark else T["muted"]
        text_box(slide, MX, 6.96, 9.5, 0.3, f"NEUROX  ·  {short_deck}", 10, f_color)
        text_box(slide, W - MX - 1.5, 6.96, 1.5, 0.3, f"{idx} / {total}", 10, f_color, bold=True, align=PP_ALIGN.RIGHT)

    # ---------- отрисовка карточки по выбранному card_style ----------
    def draw_styled_card(slide, x, y, w, h, k, head, body, hs, bs):
        cs = T["card_style"]
        accent = T["primary"] if k % 2 == 0 else T["secondary"]
        if cs == "left_stripe":
            shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, h, T["surface"], border=T["border"], radius=0.04)
            shape(slide, MSO_SHAPE.RECTANGLE, x + 0.16, y + 0.22, 0.08, h - 0.44, accent)
            item_box(slide, x + 0.40, y + 0.22, w - 0.62, h - 0.44, head, body, hs, bs, T["ink"], T["muted"], anchor=MSO_ANCHOR.MIDDLE)
        elif cs == "tinted_header":
            shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, h, T["surface"], border=T["border"], radius=0.04)
            tint_fill = T["tint"] if k % 2 == 0 else T["tint_secondary"]
            hdr_h = min(0.68, h * 0.34)
            shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x + 0.14, y + 0.14, w - 0.28, hdr_h, tint_fill, radius=0.06)
            text_box(slide, x + 0.28, y + 0.14, w - 0.56, hdr_h, head or f"Пункт {k + 1}", hs, accent, bold=True, anchor=MSO_ANCHOR.MIDDLE, is_heading=True)
            text_box(slide, x + 0.28, y + hdr_h + 0.26, w - 0.56, h - hdr_h - 0.42, body, bs, T["muted"])
        elif cs == "outlined":
            shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, h, T["surface"], border=accent, border_w=1.5, radius=0.04)
            item_box(slide, x + 0.30, y + 0.26, w - 0.60, h - 0.52, head, body, hs, bs, T["ink"], T["muted"], anchor=MSO_ANCHOR.MIDDLE)
        else:  # top_bar
            shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, h, T["surface"], border=T["border"], radius=0.04)
            shape(slide, MSO_SHAPE.RECTANGLE, x + 0.28, y + 0.24, 0.55, 0.07, accent)
            item_box(slide, x + 0.28, y + 0.45, w - 0.56, h - 0.65, head, body, hs, bs, T["ink"], T["muted"])

    # ---------- 7 макетов содержимого ----------
    def layout_bento(slide, items):
        """Асимметричная Bento-сетка: крупный главный блок слева + мозаика справа."""
        hero = items[0]
        rest = items[1:4] or items[:1]

        lw = 4.65
        shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, MX, TOP, lw, CH, T["dark_bg"], radius=0.04)
        shape(slide, MSO_SHAPE.RECTANGLE, MX + 0.38, TOP + 0.38, 0.7, 0.08, T["secondary_dark"])
        text_box(slide, MX + 0.38, TOP + 0.58, lw - 0.76, 0.32, "ГЛАВНЫЙ ТЕЗИС", 11, T["secondary_dark"], bold=True)
        lhs, lbs = fit_item(hero["head"], hero["text"], lw - 0.76, CH - 1.35, [(24, 16), (21, 15), (19, 14), (17, 13)])
        item_box(
            slide, MX + 0.38, TOP + 1.05, lw - 0.76, CH - 1.4,
            hero["head"], hero["text"], lhs, lbs, "FFFFFF", T["light_muted"], anchor=MSO_ANCHOR.MIDDLE
        )

        rx = MX + lw + 0.32
        rw = CW - lw - 0.32
        if len(rest) == 1:
            it = rest[0]
            hs, bs = fit_item(it["head"], it["text"], rw - 0.6, CH - 0.8, [(22, 16), (19, 14.5)])
            draw_styled_card(slide, rx, TOP, rw, CH, 0, it["head"], it["text"], hs, bs)
        elif len(rest) == 2:
            gap = 0.28
            rh = (CH - gap) / 2
            hs, bs = min(fit_item(it["head"], it["text"], rw - 0.6, rh - 0.6, [(18, 14), (16, 13), (14.5, 12)]) for it in rest)
            for k, it in enumerate(rest):
                draw_styled_card(slide, rx, TOP + k * (rh + gap), rw, rh, k, it["head"], it["text"], hs, bs)
        else:
            # Верхняя широкая карточка + 2 нижние в ряд
            gap = 0.28
            top_h = 2.15
            bot_h = CH - top_h - gap
            bw = (rw - gap) / 2
            hs0, bs0 = fit_item(rest[0]["head"], rest[0]["text"], rw - 0.6, top_h - 0.55, [(18, 14), (16, 13), (14.5, 12)])
            draw_styled_card(slide, rx, TOP, rw, top_h, 0, rest[0]["head"], rest[0]["text"], hs0, bs0)
            hsb, bsb = min(fit_item(it["head"], it["text"], bw - 0.55, bot_h - 0.55, [(16, 13), (14.5, 12), (13.5, 11)]) for it in rest[1:3])
            for k, it in enumerate(rest[1:3]):
                draw_styled_card(slide, rx + k * (bw + gap), TOP + top_h + gap, bw, bot_h, k + 1, it["head"], it["text"], hsb, bsb)

    def layout_cards_grid(slide, items):
        """Модульная сетка карточек с адаптивным оформлением."""
        n = min(len(items), 6)
        items = items[:n]
        cols = 3 if n == 3 else (1 if n == 1 else 2)
        rows = math.ceil(n / cols)
        gap = 0.32
        cw = (CW - (cols - 1) * gap) / cols
        ch = min(3.7, CH) if rows == 1 else (CH - (rows - 1) * gap) / rows
        y0 = TOP + (CH - (rows * ch + (rows - 1) * gap)) / 2

        pairs = [(18, 14), (16, 13), (15, 12), (14, 11)]
        hs, bs = min(fit_item(it["head"], it["text"], cw - 0.65, ch - 0.95, pairs) for it in items)
        for k, it in enumerate(items):
            r, c = divmod(k, cols)
            x = MX + c * (cw + gap)
            y = y0 + r * (ch + gap)
            draw_styled_card(slide, x, y, cw, ch, k, it["head"], it["text"], hs, bs)

    def layout_hero_stat(slide, sl, items):
        """Фокус на крупной цифре, формуле или цитате + поддерживающие тезисы."""
        hero_val = str(sl.get("hero_value", "")).strip() or (items[0]["value"] if items else "") or "100%"
        hero_cap = str(sl.get("hero_caption", "")).strip() or (items[0]["head"] if items else "Ключевой показатель")
        support = items[1:4] if (items and items[0]["value"]) else items[:3]
        if not support:
            support = items[:1]

        # Верхний акцентный блок с гигантским значением
        banner_h = 2.15
        shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, MX, TOP, CW, banner_h, T["dark_bg"], radius=0.04)
        shape(slide, MSO_SHAPE.RECTANGLE, MX, TOP, 0.14, banner_h, T["secondary_dark"])
        vsize = fit(hero_val, 5.2, banner_h - 0.4, (48, 42, 36, 30, 24))
        text_box(
            slide, MX + 0.45, TOP + 0.2, 5.2, banner_h - 0.4, hero_val, vsize,
            T["secondary_dark"], bold=True, anchor=MSO_ANCHOR.MIDDLE, is_heading=True
        )
        shape(slide, MSO_SHAPE.RECTANGLE, MX + 5.85, TOP + 0.35, 0.02, banner_h - 0.7, T["dark_surface"])
        csize = fit(hero_cap, CW - 6.3, banner_h - 0.5, (22, 19, 17, 15))
        text_box(
            slide, MX + 6.15, TOP + 0.25, CW - 6.45, banner_h - 0.5, hero_cap, csize,
            "FFFFFF", bold=True, anchor=MSO_ANCHOR.MIDDLE, is_heading=True
        )

        # Нижний ряд поддерживающих карточек
        gap = 0.28
        y_bot = TOP + banner_h + gap
        h_bot = CH - banner_h - gap
        n = len(support)
        cw = (CW - (n - 1) * gap) / n
        hs, bs = min(fit_item(it["head"], it["text"], cw - 0.56, h_bot - 0.65, [(17, 13.5), (15, 12.5), (14, 11.5)]) for it in support)
        for k, it in enumerate(support):
            draw_styled_card(slide, MX + k * (cw + gap), y_bot, cw, h_bot, k, it["head"], it["text"], hs, bs)

    def layout_timeline(slide, items):
        """Горизонтальный таймлайн с чередованием карточек сверху и снизу оси."""
        items = items[:4]
        n = len(items)
        axis_y = TOP + CH / 2
        shape(slide, MSO_SHAPE.RECTANGLE, MX + 0.3, axis_y - 0.02, CW - 0.6, 0.04, T["primary"])

        gap = 0.24
        cw = (CW - (n - 1) * gap) / n
        card_h = 1.92
        hs, bs = min(fit_item(it["head"], it["text"], cw - 0.44, card_h - 0.36, [(15.5, 12.5), (14, 11.5), (13, 10.5)]) for it in items)

        for k, it in enumerate(items):
            x = MX + k * (cw + gap)
            cx = x + cw / 2
            is_top = (k % 2 == 0)
            color = T["primary"] if is_top else T["secondary"]
            label = it["value"] or f"Этап {k + 1}"

            # Узел на оси
            pill_w = min(cw * 0.78, 1.65)
            pill = shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, cx - pill_w / 2, axis_y - 0.19, pill_w, 0.38, color, radius=0.4)
            style_frame(pill.text_frame, MSO_ANCHOR.MIDDLE)
            add_para(pill.text_frame, label, fit(label, pill_w - 0.2, 0.32, (12, 11, 10)), "FFFFFF", bold=True, align=PP_ALIGN.CENTER, first=True)

            if is_top:
                cy = axis_y - 0.34 - card_h
                shape(slide, MSO_SHAPE.RECTANGLE, cx - 0.015, cy + card_h, 0.03, 0.15, color)
            else:
                cy = axis_y + 0.34
                shape(slide, MSO_SHAPE.RECTANGLE, cx - 0.015, axis_y + 0.19, 0.03, 0.15, color)

            shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, cy, cw, card_h, T["surface"], border=T["border"], radius=0.04)
            item_box(slide, x + 0.22, cy + 0.18, cw - 0.44, card_h - 0.36, it["head"], it["text"], hs, bs, T["ink"], T["muted"], anchor=MSO_ANCHOR.MIDDLE)

    def layout_steps(slide, items):
        """Пошаговый процесс с нумерацией и стрелками перехода."""
        items = items[:4]
        n = len(items)
        arrow_w = 0.28
        cw = (CW - (n - 1) * arrow_w) / n
        card_y = TOP + 0.75
        card_h = CH - 0.75
        hs, bs = min(fit_item(it["head"], it["text"], cw - 0.44, card_h - 0.45, [(16, 13), (14.5, 12), (13, 11)]) for it in items)

        for k, it in enumerate(items):
            x = MX + k * (cw + arrow_w)
            color = T["primary"] if k % 2 == 0 else T["secondary"]
            badge(slide, x + cw / 2 - 0.30, TOP + 0.04, 0.60, f"{k + 1}", color, size=15)
            shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, card_y, cw, card_h, T["surface"], border=T["border"], radius=0.04)
            shape(slide, MSO_SHAPE.RECTANGLE, x, card_y, cw, 0.08, color)
            item_box(slide, x + 0.22, card_y + 0.26, cw - 0.44, card_h - 0.46, it["head"], it["text"], hs, bs, T["ink"], T["muted"])

            if k < n - 1:
                shape(slide, MSO_SHAPE.RIGHT_ARROW, x + cw + 0.04, card_y + card_h / 2 - 0.14, arrow_w - 0.08, 0.28, T["secondary"])

    def layout_compare(slide, sl, items):
        """Сравнение в две колонки с разделителем VS."""
        left_title = str(sl.get("left_title", "")).strip() or "Подход А"
        right_title = str(sl.get("right_title", "")).strip() or "Подход Б"

        left_items = [it for it in items if it["side"] == "left"]
        right_items = [it for it in items if it["side"] == "right"]
        if not left_items or not right_items:
            mid = max(1, len(items) // 2)
            left_items, right_items = items[:mid], items[mid:] or items[:1]

        gap = 0.46
        cw = (CW - gap) / 2
        cols_data = [
            (MX, left_title, left_items[:3], T["primary"]),
            (MX + cw + gap, right_title, right_items[:3], T["secondary"]),
        ]

        for cx, col_title, col_items, color in cols_data:
            shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, cx, TOP, cw, CH, T["surface"], border=T["border"], radius=0.04)
            hdr = shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, cx + 0.22, TOP + 0.22, cw - 0.44, 0.58, color, radius=0.08)
            style_frame(hdr.text_frame, MSO_ANCHOR.MIDDLE)
            ct_size = fit(col_title, cw - 0.65, 0.52, (16, 14, 13))
            add_para(hdr.text_frame, col_title, ct_size, "FFFFFF", bold=True, align=PP_ALIGN.CENTER, first=True, font_name=T["font_heading"])

            avail_h = CH - 1.05
            row_h = avail_h / len(col_items)
            hs, bs = min(fit_item(it["head"], it["text"], cw - 0.6, row_h - 0.22, [(16, 13), (15, 12), (13.5, 11)]) for it in col_items)
            for j, it in enumerate(col_items):
                ry = TOP + 0.95 + j * row_h
                if j > 0:
                    shape(slide, MSO_SHAPE.RECTANGLE, cx + 0.28, ry - 0.04, cw - 0.56, 0.012, T["border"])
                item_box(slide, cx + 0.28, ry + 0.06, cw - 0.56, row_h - 0.16, it["head"], it["text"], hs, bs, T["ink"], T["muted"], anchor=MSO_ANCHOR.MIDDLE)

        badge(slide, MX + cw + gap / 2 - 0.26, TOP + CH / 2 - 0.26, 0.52, "VS", T["dark_bg"], size=12)

    def layout_hub_spoke(slide, sl, items):
        """Центральная схема-ядро с 4 выносками по углам."""
        if len(items) >= 5:
            center_head = items[0]["head"] or str(sl.get("center_title", "")).strip() or sl.get("title", "")
            center_text = items[0]["text"]
            spokes = items[1:5]
        else:
            center_head = str(sl.get("center_title", "")).strip() or str(sl.get("title", "")).strip()
            center_text = ""
            spokes = items[:4]

        # Координаты центрального ядра и 4 выносок
        hub_w, hub_h = 3.5, 1.85
        hub_x = MX + (CW - hub_w) / 2
        hub_y = TOP + (CH - hub_h) / 2

        card_w, card_h = 3.85, 2.05
        positions = [
            (MX, TOP),                                       # верх-лево
            (MX + CW - card_w, TOP),                         # верх-право
            (MX, TOP + CH - card_h),                         # низ-лево
            (MX + CW - card_w, TOP + CH - card_h),           # низ-право
        ]

        # Соединительные линии от угловых карточек к центру
        for idx in range(len(spokes)):
            px, py = positions[idx]
            line_x = px + card_w if idx % 2 == 0 else hub_x + hub_w
            line_w = (hub_x - (px + card_w)) if idx % 2 == 0 else (px - (hub_x + hub_w))
            line_y = py + card_h / 2
            if line_w > 0:
                shape(slide, MSO_SHAPE.RECTANGLE, line_x, line_y - 0.015, line_w, 0.03, T["primary"])

        # Центральное ядро
        shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, hub_x, hub_y, hub_w, hub_h, T["dark_bg"], border=T["secondary_dark"], border_w=2.0, radius=0.12)
        chs, cbs = fit_item(center_head, center_text, hub_w - 0.5, hub_h - 0.4, [(18, 13), (16, 12), (14.5, 11)])
        item_box(slide, hub_x + 0.25, hub_y + 0.2, hub_w - 0.5, hub_h - 0.4, center_head, center_text, chs, cbs, "FFFFFF", T["light_muted"], anchor=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.CENTER)

        # Выноски по углам
        hs, bs = min(fit_item(it["head"], it["text"], card_w - 0.52, card_h - 0.44, [(16, 13), (14.5, 12), (13, 11)]) for it in spokes)
        for idx, it in enumerate(spokes):
            px, py = positions[idx]
            draw_styled_card(slide, px, py, card_w, card_h, idx, it["head"], it["text"], hs, bs)

    # ---------- 2 макета итогового слайда ----------
    def layout_closing(slide, items):
        items = items[:4]
        if T["closing_style"] == "summary_banner" and len(items) >= 2:
            lead = items[0]
            rest = items[1:4]
            top_h = 1.75
            shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, MX, TOP, CW, top_h, T["primary"], radius=0.04)
            lhs, lbs = fit_item(lead["head"], lead["text"], CW - 0.8, top_h - 0.4, [(20, 15), (18, 14)])
            item_box(slide, MX + 0.4, TOP + 0.2, CW - 0.8, top_h - 0.4, lead["head"], lead["text"], lhs, lbs, "FFFFFF", "FFFFFF", anchor=MSO_ANCHOR.MIDDLE)

            gap = 0.28
            y_bot = TOP + top_h + gap
            h_bot = CH - top_h - gap
            cw = (CW - (len(rest) - 1) * gap) / len(rest)
            hs, bs = min(fit_item(it["head"], it["text"], cw - 0.5, h_bot - 0.85, [(16, 13), (14.5, 12)]) for it in rest)
            for k, it in enumerate(rest):
                x = MX + k * (cw + gap)
                shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, y_bot, cw, h_bot, T["dark_surface"], radius=0.04)
                badge(slide, x + 0.25, y_bot + 0.22, 0.44, k + 1, T["secondary_dark"], size=13)
                item_box(slide, x + 0.25, y_bot + 0.78, cw - 0.5, h_bot - 0.95, it["head"], it["text"], hs, bs, "FFFFFF", T["light_muted"])
        else:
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
                shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, cw, ch, T["dark_surface"], radius=0.04)
                badge(slide, x + 0.28, y + (ch - 0.52) / 2, 0.52, k + 1, T["secondary_dark"], size=14)
                item_box(slide, x + 0.98, y + 0.2, cw - 1.22, ch - 0.4, it["head"], it["text"], hs, bs, "FFFFFF", T["light_muted"], anchor=MSO_ANCHOR.MIDDLE)

    # ---------- сборка презентации ----------
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(W), Inches(H)
    deck_title = str(data.get("title", "Учебная презентация")).strip()
    subtitle = str(data.get("subtitle", "")).strip() or "Структурированный конспект и ключевые выводы"
    ds_raw = data.get("design_system") if isinstance(data.get("design_system"), dict) else {}
    subject_tag = str(ds_raw.get("subject_badge", "")).strip().upper() or "NEUROX  ·  УЧЕБНЫЙ МАТЕРИАЛ"

    prs.core_properties.title = deck_title
    prs.core_properties.author = "NEUROX"

    slides = [s for s in (data.get("slides") or []) if isinstance(s, dict)]
    highlights = [str(s.get("title", "")).strip() for s in slides[:3] if str(s.get("title", "")).strip()]

    # 1. Титульный слайд (выбранный ИИ стиль обложки)
    build_cover(prs, deck_title, subtitle, subject_tag, highlights)

    # 2. Контентные слайды с защитой от повторения одинаковых макетов подряд
    total_slides = len(slides) + 1
    ALL_LAYOUTS = ["bento", "hero_stat", "timeline", "compare", "hub_spoke", "steps", "cards_grid"]
    prev_layout = None

    for i, sl in enumerate(slides, 1):
        slide_num = i + 1
        title = str(sl.get("title", f"Раздел {i}")).strip().rstrip(".")
        items = normalize_items(sl)
        is_last = i == len(slides) and len(slides) >= 3

        slide = prs.slides.add_slide(prs.slide_layouts[6])
        background(slide, T["dark_bg"] if is_last else T["bg"])
        draw_header_footer(slide, slide_num, total_slides, title, deck_title, dark=is_last)

        if is_last:
            layout_closing(slide, items)
            continue

        kind = str(sl.get("layout", "")).lower().strip()
        if kind not in ALL_LAYOUTS:
            kind = ALL_LAYOUTS[(i - 1) % len(ALL_LAYOUTS)]

        # Жёсткая защита: два соседних слайда никогда не используют один и тот же макет
        if kind == prev_layout:
            alternatives = [lt for lt in ALL_LAYOUTS if lt != prev_layout]
            kind = alternatives[(i - 1) % len(alternatives)]
        prev_layout = kind

        if kind == "bento" and len(items) >= 2:
            layout_bento(slide, items)
        elif kind == "hero_stat":
            layout_hero_stat(slide, sl, items)
        elif kind == "timeline" and len(items) >= 2:
            layout_timeline(slide, items)
        elif kind == "compare" and len(items) >= 2:
            layout_compare(slide, sl, items)
        elif kind == "hub_spoke" and len(items) >= 3:
            layout_hub_spoke(slide, sl, items)
        elif kind == "steps" and len(items) >= 2:
            layout_steps(slide, items)
        else:
            layout_cards_grid(slide, items)

    buf = io.BytesIO()
    prs.save(buf)
    return buf.getvalue()


def make_presentation(client, topic):
    prompt = (
        f"Создай индивидуальную учебную презентацию на тему: «{topic}»\n\n"
        "ШАГ 1. Спроектируй уникальную дизайн-систему (design_system) конкретно под атмосферу и предмет этой темы:\n"
        "- Подбери гармоничную HEX-палитру (например: античность/история — тёплый пергамент, терракота, глубокий индиго; "
        "биология/экология — шалфей, лесной изумруд, охра; физика/IT — глубокий графит, электрик-синий, циан; "
        "литература/искусство — бордо, тёмный шоколад, золото). Не используй одинаковые шаблонные цвета!\n"
        "- Выбери подходящую пару шрифтов (heading_font и body_font) из: Segoe UI, Calibri, Georgia, Cambria, Trebuchet MS, Arial, Verdana, Consolas, Palatino Linotype.\n"
        "- Выбери стиль обложки (cover_style): hero_split | editorial_band | bento_cover | minimal_frame.\n"
        "- Выбери стиль карточек (card_style): top_bar | left_stripe | tinted_header | outlined.\n"
        "- Выбери стиль финала (closing_style): takeaways_grid | summary_banner.\n\n"
        "ШАГ 2. Составь 6–8 слайдов. Для каждого слайда выбери макет (layout) строго по смыслу контента:\n"
        "- bento: главный тезис + 2–3 дополняющих аспекта (асимметричная сетка).\n"
        "- hero_stat: фокус на 1 крупной цифре, дате, формуле или цитате (заполни hero_value и hero_caption) + 2–3 пояснения.\n"
        "- timeline: хронология, эпохи или эволюция (укажи дату/этап в поле value каждого item).\n"
        "- compare: сравнение двух понятий, эпох или методов (заполни left_title, right_title и side: left/right у каждого item).\n"
        "- hub_spoke: центральное понятие/система и 4 связанные выноски вокруг него (укажи center_title и 4 items).\n"
        "- steps: пошаговый алгоритм, процесс или причинно-следственная цепочка (3–4 шага).\n"
        "- cards_grid: классификация, виды или свойства (3–4 карточки).\n\n"
        "ЖЁСТКИЕ ПРАВИЛА КОНТЕНТА И ВЁРСТКИ:\n"
        "1. ЗАПРЕЩЕНО ставить одинаковый layout на два соседних слайда подряд! Чередуй макеты осознанно.\n"
        "2. Никакой воды и длинных абзацев: head — 2–4 слова, text — строго 6–12 слов, конкретные факты, цифры и примеры.\n"
        "3. Последний слайд — итоговые выводы по всей теме.\n"
        "4. Язык презентации должен совпадать с языком темы.\n\n"
        "Верни ТОЛЬКО валидный JSON по схеме:\n"
        "{\n"
        '  "title": "яркий заголовок презентации",\n'
        '  "subtitle": "ёмкий подзаголовок в 1 предложение",\n'
        '  "design_system": {\n'
        '    "subject_badge": "ПРЕДМЕТ · РАЗДЕЛ (до 28 символов)",\n'
        '    "palette": {\n'
        '      "primary": "#HEX",\n'
        '      "secondary": "#HEX",\n'
        '      "bg": "#HEX (очень светлый оттенок)",\n'
        '      "dark_bg": "#HEX (глубокий тёмный оттенок)",\n'
        '      "ink": "#HEX (тёмный цвет текста)"\n'
        "    },\n"
        '    "typography": {"heading_font": "шрифт", "body_font": "шрифт"},\n'
        '    "cover_style": "hero_split | editorial_band | bento_cover | minimal_frame",\n'
        '    "card_style": "top_bar | left_stripe | tinted_header | outlined",\n'
        '    "closing_style": "takeaways_grid | summary_banner"\n'
        "  },\n"
        '  "slides": [\n'
        "    {\n"
        '      "title": "заголовок слайда (до 5 слов)",\n'
        '      "layout": "bento | hero_stat | timeline | compare | hub_spoke | steps | cards_grid",\n'
        '      "hero_value": "только для hero_stat: крупная цифра/формула",\n'
        '      "hero_caption": "только для hero_stat: пояснение к цифре",\n'
        '      "center_title": "только для hub_spoke: название центрального ядра",\n'
        '      "left_title": "только для compare: заголовок левой колонки",\n'
        '      "right_title": "только для compare: заголовок правой колонки",\n'
        '      "items": [\n'
        '        {"head": "жирный тезис (2–4 слова)", "text": "краткое пояснение (6–12 слов)", "value": "дата/число для timeline или stats", "side": "left или right для compare"}\n'
        "      ]\n"
        "    }\n"
        "  ]\n"
        "}"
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
