import streamlit as st
from google import genai
from google.genai import types

st.set_page_config(page_title="NEUROX", page_icon="🧠")

MODEL = "gemini-2.5-flash"  # если будет ошибка модели, возьмите актуальное имя в Google AI Studio

SYSTEM_PROMPT = (
    "Ты — NEUROX, умный учебный помощник для школьников и студентов. "
    "Отвечай на вопросы простым и понятным языком, без лишней воды. "
    "Ответы короткие и структурированные. Сложные темы объясняй по шагам "
    "и с простым примером. Задачи решай пошагово. "
    "В конце, если уместно, дай краткий конспект в 2–3 пунктах. "
    "Отвечай на том языке, на котором задан вопрос."
)

client = genai.Client(api_key=st.secrets["GEMINI_API_KEY"])

st.title("🧠 NEUROX")
st.caption("ИИ-помощник для учёбы: задай вопрос и получи понятное объяснение")

if "messages" not in st.session_state:
    st.session_state.messages = []

for m in st.session_state.messages:
    with st.chat_message(m["role"]):
        st.markdown(m["text"])

question = st.chat_input("Введите учебный вопрос...")

if question:
    st.session_state.messages.append({"role": "user", "text": question})
    with st.chat_message("user"):
        st.markdown(question)

    contents = [
        types.Content(
            role="user" if m["role"] == "user" else "model",
            parts=[types.Part(text=m["text"])],
        )
        for m in st.session_state.messages
    ]

    with st.chat_message("assistant"):
        with st.spinner("NEUROX думает..."):
            try:
                resp = client.models.generate_content(
                    model=MODEL,
                    contents=contents,
                    config=types.GenerateContentConfig(system_instruction=SYSTEM_PROMPT),
                )
                answer = resp.text
            except Exception as e:
                answer = f"Ошибка: {e}"
        st.markdown(answer)
    st.session_state.messages.append({"role": "assistant", "text": answer})
