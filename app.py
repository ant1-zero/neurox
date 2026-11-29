import hmac
import logging
import time

import streamlit as st
from google import genai
from google.genai import errors, types

st.set_page_config(page_title="NEUROX", page_icon="🧠")

logger = logging.getLogger("neurox")

# ---------- Настройки ----------

# Основная модель + запасная на случай перегрузки или недоступности
MODELS = ["gemini-3.7-flash", "gemini-3.5-flash-lite"]

TIMEOUT_MS = 60_000          # таймаут одного запроса к API
MAX_ATTEMPTS = 3             # попыток на модель при временных ошибках сервера
RETRY_CODES = {500, 503, 504}  # коды, при которых имеет смысл повторить запрос
MAX_HISTORY = 20             # сколько последних сообщений отправлять модели
MAX_INPUT_CHARS = 4000       # максимальная длина одного вопроса

SYSTEM_PROMPT = (
    "Ты — NEUROX, умный учебный помощник для школьников и студентов. "
    "Отвечай на вопросы простым и понятным языком, без лишней воды. "
    "Ответы короткие и структурированные. Сложные темы объясняй по шагам "
    "и с простым примером. Задачи решай пошагово. "
    "В конце, если уместно, дай краткий конспект в 2–3 пунктах. "
    "Отвечай на том языке, на котором задан вопрос."
)

CONFIG = types.GenerateContentConfig(system_instruction=SYSTEM_PROMPT)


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


def generate_answer(client, contents):
    """Пробует модели по очереди; при временных сбоях сервера повторяет запрос."""
    last_error = None
    for model in MODELS:
        for attempt in range(MAX_ATTEMPTS):
            try:
                resp = client.models.generate_content(
                    model=model, contents=contents, config=CONFIG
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
                    time.sleep(2 * (attempt + 1))  # пауза 2 с, 4 с и повтор
                    continue
                break  # другая ошибка или попытки кончились — следующая модель
    raise last_error


def friendly_error(e):
    """Понятное сообщение для пользователя вместо сырого текста исключения."""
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
st.caption("ИИ-помощник для учёбы: задай вопрос и получи понятное объяснение")

api_key = get_secret("GEMINI_API_KEY")
if not api_key:
    st.error("Не задан GEMINI_API_KEY: добавьте его в Settings → Secrets или в .streamlit/secrets.toml")
    st.stop()

# Необязательный код доступа: включается, только если задан секрет ACCESS_CODE.
# Защищает ваш API-ключ от чужих запросов, если приложение открыто всем.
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
    if st.button("🗑️ Очистить чат"):
        st.session_state.messages = []
        st.rerun()

for m in st.session_state.messages:
    with st.chat_message(m["role"]):
        st.markdown(m["text"])

question = st.chat_input("Введите учебный вопрос...")

if question and question.strip():
    question = question.strip()

    if len(question) > MAX_INPUT_CHARS:
        st.warning(f"Вопрос слишком длинный ({len(question)} символов). Максимум — {MAX_INPUT_CHARS}.")
        st.stop()

    with st.chat_message("user"):
        st.markdown(question)

    turn = {"role": "user", "text": question}
    # В историю попадают только успешные пары «вопрос — ответ», поэтому она
    # всегда чередуется user/model и начинается с user, даже после обрезки.
    contents = to_contents(st.session_state.messages[-MAX_HISTORY:] + [turn])

    answer = None
    with st.chat_message("assistant"):
        with st.spinner("NEUROX думает..."):
            try:
                answer = generate_answer(client, contents)
            except Exception as e:
                st.error(friendly_error(e))
        if answer:
            st.markdown(answer)

    if answer:
        st.session_state.messages += [turn, {"role": "assistant", "text": answer}]
