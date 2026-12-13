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
MODELS = ["gemini-3.5-flash-lite", "gemini-3.7-flash"]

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
    """Собирает .pptx из словаря {title, slides:[{title, bullets}]}."""
    from pptx import Presentation

    prs = Presentation()
    first = prs.slides.add_slide(prs.slide_layouts[0])
    first.shapes.title.text = str(data["title"])
    first.placeholders[1].text = "Создано в NEUROX"

    for sl in data["slides"]:
        slide = prs.slides.add_slide(prs.slide_layouts[1])
        slide.shapes.title.text = str(sl.get("title", ""))
        bullets = [str(b) for b in sl.get("bullets", [])] or [" "]
        tf = slide.placeholders[1].text_frame
        tf.text = bullets[0]
        for b in bullets[1:]:
            tf.add_paragraph().text = b

    buf = io.BytesIO()
    prs.save(buf)
    return buf.getvalue()


def make_presentation(client, topic):
    prompt = (
        f"Составь учебную презентацию на тему: {topic}\n"
        "Верни ТОЛЬКО JSON такого вида:\n"
        '{"title": "название", "slides": [{"title": "заголовок слайда", '
        '"bullets": ["короткий пункт", "короткий пункт"]}]}\n'
        "6–8 слайдов, на каждом 3–5 коротких пунктов. "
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
