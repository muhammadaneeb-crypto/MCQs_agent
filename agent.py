"""
StudyGenie — AI MCQ Quiz Generator
==================================
Upload a PDF, PPTX, DOCX, or TXT file, type in how many MCQs you want,
and this agent will:
  1. Extract the text from your file
  2. Ask Groq (Llama / GPT-OSS models) to generate multiple-choice questions from it
  3. Let you attempt the quiz in a stylish, education-themed UI
  4. Score your attempt and show a detailed result (correct / wrong / explanations)

Run with:
    streamlit run app.py

You will need a Groq API key: https://console.groq.com/keys
Paste it in the sidebar when the app opens, or set it as an environment
variable GROQ_API_KEY before launching so the field pre-fills automatically.
"""

import io
import os
import json
import random

import streamlit as st
from groq import Groq

from pypdf import PdfReader
from docx import Document as DocxDocument
from pptx import Presentation


# --------------------------------------------------------------------------
# PAGE CONFIG + EDUCATION-THEMED STYLING
# --------------------------------------------------------------------------

st.set_page_config(
    page_title="StudyGenie | AI Quiz Maker",
    page_icon="🎓",
    layout="centered",
    initial_sidebar_state="expanded",
)

CUSTOM_CSS = """
<style>
    @import url('https://fonts.googleapis.com/css2?family=Poppins:wght@400;600;700;800&family=Merriweather:wght@400;700&display=swap');

    html, body, [class*="css"] {
        font-family: 'Poppins', sans-serif;
    }

    /* Classroom-style background: deep navy with a soft chalkboard-green glow */
    .stApp {
        background: radial-gradient(circle at top left, #1b3a4b 0%, #0d1b2a 55%, #081019 100%);
    }

    .block-container {
        padding-top: 1.6rem;
        max-width: 880px;
    }

    h1, h2, h3, h4, p, label, span, div {
        color: #eef3f7;
    }

    /* ---------- Hero banner ---------- */
    .hero {
        background: linear-gradient(120deg, #ffb703, #fb8500);
        padding: 30px 32px;
        border-radius: 20px;
        margin-bottom: 26px;
        box-shadow: 0 10px 28px rgba(0,0,0,0.4);
        position: relative;
        overflow: hidden;
        border: 2px dashed rgba(255,255,255,0.35);
    }
    .hero h1 {
        margin: 0;
        font-family: 'Merriweather', serif;
        font-size: 2.1rem;
        color: #16222a;
    }
    .hero p {
        margin: 8px 0 0 0;
        color: #2b2011;
        font-size: 1.02rem;
        font-weight: 600;
    }

    /* ---------- Sidebar ---------- */
    section[data-testid="stSidebar"] {
        background: linear-gradient(180deg, #10202e 0%, #0b1620 100%);
        border-right: 2px solid rgba(255,183,3,0.25);
    }
    section[data-testid="stSidebar"] h2, section[data-testid="stSidebar"] label {
        color: #ffe8b3 !important;
    }

    /* ---------- Question flashcards ---------- */
    .q-card {
        background: #fdf6e3;
        border-radius: 14px;
        padding: 22px 26px;
        margin-bottom: 20px;
        box-shadow: 0 6px 18px rgba(0,0,0,0.35);
        border-left: 8px solid #fb8500;
        position: relative;
    }
    .q-card p, .q-card span {
        color: #21303a;
    }
    .q-number {
        display: inline-block;
        background: #219ebc;
        color: white;
        font-weight: 700;
        padding: 4px 14px;
        border-radius: 999px;
        font-size: 0.78rem;
        letter-spacing: 0.03em;
        margin-bottom: 10px;
    }
    .q-text {
        font-family: 'Merriweather', serif;
        font-size: 1.08rem;
        font-weight: 700;
        color: #16222a;
        margin: 4px 0 2px 0;
    }

    /* Radio options styled like answer bubbles */
    div[role="radiogroup"] label {
        background: rgba(255,255,255,0.65);
        border-radius: 10px;
        padding: 8px 14px;
        margin-bottom: 6px;
        border: 1px solid rgba(0,0,0,0.08);
    }
    div[role="radiogroup"] label:hover {
        background: #ffe8b3;
    }
    div[role="radiogroup"] p {
        color: #21303a !important;
        font-weight: 500;
    }

    /* ---------- Badges ---------- */
    .badge-correct {
        background: #2a9d8f; color: white; padding: 4px 14px;
        border-radius: 999px; font-size: 0.78rem; font-weight: 700;
    }
    .badge-wrong {
        background: #e63946; color: white; padding: 4px 14px;
        border-radius: 999px; font-size: 0.78rem; font-weight: 700;
    }
    .badge-unanswered {
        background: #6b7280; color: white; padding: 4px 14px;
        border-radius: 999px; font-size: 0.78rem; font-weight: 700;
    }

    /* ---------- Report-card style score panel ---------- */
    .score-wrap {
        text-align: center;
        padding: 26px 20px;
        background: #fdf6e3;
        border-radius: 18px;
        border: 3px dashed #fb8500;
        margin-bottom: 10px;
    }
    .score-wrap h3, .score-wrap .big, .score-wrap .small {
        color: #16222a;
    }
    .score-circle {
        width: 170px;
        height: 170px;
        border-radius: 50%;
        margin: 0 auto 16px auto;
        display: flex;
        align-items: center;
        justify-content: center;
        background: conic-gradient(#2a9d8f var(--pct), rgba(0,0,0,0.08) 0);
        box-shadow: 0 0 24px rgba(42,157,143,0.45);
    }
    .score-inner {
        width: 138px;
        height: 138px;
        border-radius: 50%;
        background: #fdf6e3;
        display: flex;
        align-items: center;
        justify-content: center;
        flex-direction: column;
        border: 2px solid rgba(0,0,0,0.06);
    }
    .score-inner .big {
        font-size: 2.1rem;
        font-weight: 800;
    }
    .score-inner .small {
        font-size: 0.78rem;
        color: #556;
    }

    /* ---------- Buttons ---------- */
    .stButton>button {
        background: linear-gradient(120deg, #219ebc, #023047);
        color: white;
        border: none;
        border-radius: 10px;
        padding: 10px 22px;
        font-weight: 700;
        transition: transform 0.15s ease;
    }
    .stButton>button:hover {
        transform: translateY(-2px);
        color: white;
    }

    /* Metric cards */
    div[data-testid="stMetric"] {
        background: rgba(255,255,255,0.06);
        border-radius: 12px;
        padding: 10px;
        border: 1px solid rgba(255,255,255,0.12);
    }
</style>
"""

st.markdown(CUSTOM_CSS, unsafe_allow_html=True)


# --------------------------------------------------------------------------
# SESSION STATE INIT
# --------------------------------------------------------------------------

defaults = {
    "mcqs": None,          # list of question dicts
    "answers": {},         # {question_index: selected_option_index}
    "submitted": False,    # whether quiz has been graded
    "source_text": None,
    "file_name": None,
}
for key, val in defaults.items():
    if key not in st.session_state:
        st.session_state[key] = val


# --------------------------------------------------------------------------
# FILE TEXT EXTRACTION
# --------------------------------------------------------------------------

def extract_text_from_pdf(file_bytes: bytes) -> str:
    reader = PdfReader(io.BytesIO(file_bytes))
    pages_text = []
    for page in reader.pages:
        pages_text.append(page.extract_text() or "")
    return "\n".join(pages_text)


def extract_text_from_docx(file_bytes: bytes) -> str:
    doc = DocxDocument(io.BytesIO(file_bytes))
    parts = [p.text for p in doc.paragraphs if p.text.strip()]
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                if cell.text.strip():
                    parts.append(cell.text)
    return "\n".join(parts)


def extract_text_from_pptx(file_bytes: bytes) -> str:
    prs = Presentation(io.BytesIO(file_bytes))
    parts = []
    for slide in prs.slides:
        for shape in slide.shapes:
            if shape.has_text_frame:
                for para in shape.text_frame.paragraphs:
                    text = "".join(run.text for run in para.runs)
                    if text.strip():
                        parts.append(text)
            if shape.has_table:
                for row in shape.table.rows:
                    for cell in row.cells:
                        if cell.text.strip():
                            parts.append(cell.text)
    return "\n".join(parts)


def extract_text_from_txt(file_bytes: bytes) -> str:
    for encoding in ("utf-8", "latin-1"):
        try:
            return file_bytes.decode(encoding)
        except UnicodeDecodeError:
            continue
    return file_bytes.decode("utf-8", errors="ignore")


def extract_text(uploaded_file) -> str:
    """Dispatch to the right extractor based on file extension."""
    name = uploaded_file.name.lower()
    file_bytes = uploaded_file.read()

    if name.endswith(".pdf"):
        return extract_text_from_pdf(file_bytes)
    elif name.endswith(".docx"):
        return extract_text_from_docx(file_bytes)
    elif name.endswith(".doc"):
        raise ValueError(
            "Old binary .doc files are not directly supported. "
            "Please save/convert the file as .docx (in Word: File > Save As > "
            ".docx) and upload again."
        )
    elif name.endswith(".pptx"):
        return extract_text_from_pptx(file_bytes)
    elif name.endswith(".txt"):
        return extract_text_from_txt(file_bytes)
    else:
        raise ValueError(f"Unsupported file type: {name}")


# --------------------------------------------------------------------------
# MCQ GENERATION VIA GROQ
# --------------------------------------------------------------------------

GROQ_MODEL = "openai/gpt-oss-120b"  # Groq's current recommended general-purpose model

SYSTEM_PROMPT = """You are an expert quiz-maker and teacher. You create high quality,
unambiguous multiple-choice questions strictly based on the study material the
user provides.

Rules:
- Generate exactly the number of questions requested.
- Each question must have exactly 4 answer options.
- Exactly one option must be correct.
- Distractors (wrong options) must be plausible, not silly or obviously wrong.
- Do not invent facts that are not supported by the given text.
- Vary question difficulty and question type (fact recall, understanding, application) where possible.
- Return ONLY valid JSON, no markdown fences, no commentary, matching this schema:

{
  "questions": [
    {
      "question": "string",
      "options": ["string", "string", "string", "string"],
      "correct_index": 0,
      "explanation": "short string explaining why the correct answer is correct"
    }
  ]
}
"""


def generate_mcqs(api_key: str, source_text: str, num_questions: int):
    """Call the Groq API to turn source_text into a list of MCQ dicts."""
    client = Groq(api_key=api_key)

    # Guard against extremely long documents blowing the context/cost budget.
    max_chars = 60000
    trimmed_text = source_text[:max_chars]

    user_prompt = (
        f"Generate exactly {num_questions} multiple-choice questions from the "
        f"study material below.\n\n--- STUDY MATERIAL START ---\n{trimmed_text}\n"
        f"--- STUDY MATERIAL END ---"
    )

    response = client.chat.completions.create(
        model=GROQ_MODEL,
        max_tokens=4096,
        response_format={"type": "json_object"},
        messages=[
            {"role": "system", "content": SYSTEM_PROMPT},
            {"role": "user", "content": user_prompt},
        ],
    )

    raw_text = response.choices[0].message.content.strip()

    # Be defensive in case the model wraps the JSON in a code fence anyway.
    if raw_text.startswith("```"):
        raw_text = raw_text.strip("`")
        if raw_text.lower().startswith("json"):
            raw_text = raw_text[4:]
        raw_text = raw_text.strip()

    data = json.loads(raw_text)
    questions = data["questions"]

    # Shuffle option order per question so the correct answer isn't always index 0,
    # while keeping correct_index accurate.
    for q in questions:
        correct_option = q["options"][q["correct_index"]]
        random.shuffle(q["options"])
        q["correct_index"] = q["options"].index(correct_option)

    return questions


# --------------------------------------------------------------------------
# SIDEBAR — SETUP
# --------------------------------------------------------------------------

with st.sidebar:
    st.header("🎓 Class Setup")

    api_key_input = st.text_input(
        "Groq API Key",
        value=os.environ.get("GROQ_API_KEY", ""),
        type="password",
        help="Get a free key at https://console.groq.com/keys",
    )

    uploaded_file = st.file_uploader(
        "📎 Upload study material",
        type=["pdf", "pptx", "docx", "doc", "txt"],
    )

    num_questions = st.number_input(
        "🔢 How many MCQs do you want?",
        min_value=1,
        max_value=50,
        value=10,
        step=1,
        help="Type any number between 1 and 50.",
    )

    generate_clicked = st.button("🚀 Generate Quiz", use_container_width=True)

    st.markdown("---")
    if st.button("🔄 Reset everything", use_container_width=True):
        for key in defaults:
            st.session_state[key] = defaults[key]
        st.rerun()


# --------------------------------------------------------------------------
# HERO HEADER
# --------------------------------------------------------------------------

st.markdown(
    """
    <div class="hero">
        <h1>🎓 StudyGenie — AI Quiz Maker</h1>
        <p>📚 Upload your notes, slides, or textbook chapter → get an instant quiz → test yourself → see your report card!</p>
    </div>
    """,
    unsafe_allow_html=True,
)


# --------------------------------------------------------------------------
# GENERATE QUIZ
# --------------------------------------------------------------------------

if generate_clicked:
    if not api_key_input:
        st.error("Please enter your Groq API key in the sidebar.")
    elif not uploaded_file:
        st.error("Please upload a PDF, PPTX, DOCX, or TXT file in the sidebar.")
    else:
        try:
            with st.spinner("📄 Reading your file..."):
                text = extract_text(uploaded_file)
            if not text or not text.strip():
                st.error(
                    "Couldn't find any readable text in that file. "
                    "It might be a scanned/image-only document."
                )
            else:
                with st.spinner(f"🧑‍🏫 Writing {num_questions} quiz questions..."):
                    mcqs = generate_mcqs(api_key_input, text, int(num_questions))

                st.session_state.mcqs = mcqs
                st.session_state.answers = {}
                st.session_state.submitted = False
                st.session_state.source_text = text
                st.session_state.file_name = uploaded_file.name
                st.success(f"✅ Generated {len(mcqs)} questions from {uploaded_file.name}!")
        except ValueError as ve:
            st.error(str(ve))
        except json.JSONDecodeError:
            st.error(
                "The AI's response couldn't be parsed as JSON. Please try "
                "generating again — this occasionally happens with very long documents."
            )
        except Exception as e:
            st.error(f"Something went wrong: {e}")


# --------------------------------------------------------------------------
# QUIZ UI
# --------------------------------------------------------------------------

if st.session_state.mcqs and not st.session_state.submitted:
    st.subheader(f"📋 Quiz Time — {st.session_state.file_name}")
    st.caption(f"📝 {len(st.session_state.mcqs)} questions • Select one answer per question")

    with st.form("quiz_form"):
        for idx, q in enumerate(st.session_state.mcqs):
            st.markdown(
                f"""<div class="q-card">
                        <span class="q-number">Question {idx + 1}</span>
                        <p class="q-text">{q['question']}</p>
                    </div>""",
                unsafe_allow_html=True,
            )
            choice = st.radio(
                label=f"q_{idx}",
                options=list(range(len(q["options"]))),
                format_func=lambda i, opts=q["options"]: opts[i],
                key=f"radio_{idx}",
                index=None,
                label_visibility="collapsed",
            )
            st.session_state.answers[idx] = choice
            st.markdown("<br>", unsafe_allow_html=True)

        submitted = st.form_submit_button("✅ Submit Quiz", use_container_width=True)

    if submitted:
        st.session_state.submitted = True
        st.rerun()


# --------------------------------------------------------------------------
# RESULTS UI
# --------------------------------------------------------------------------

if st.session_state.mcqs and st.session_state.submitted:
    mcqs = st.session_state.mcqs
    answers = st.session_state.answers

    total = len(mcqs)
    correct_count = 0
    wrong_count = 0
    unanswered_count = 0

    for idx, q in enumerate(mcqs):
        chosen = answers.get(idx)
        if chosen is None:
            unanswered_count += 1
        elif chosen == q["correct_index"]:
            correct_count += 1
        else:
            wrong_count += 1

    pct = round((correct_count / total) * 100) if total else 0

    st.markdown(
        f"""
        <div class="score-wrap">
            <div class="score-circle" style="--pct: {pct}%;">
                <div class="score-inner">
                    <div class="big">{pct}%</div>
                    <div class="small">SCORE</div>
                </div>
            </div>
            <h3>🏆 You got {correct_count} out of {total} correct</h3>
        </div>
        """,
        unsafe_allow_html=True,
    )

    col1, col2, col3 = st.columns(3)
    col1.metric("✅ Correct", correct_count)
    col2.metric("❌ Wrong", wrong_count)
    col3.metric("➖ Unanswered", unanswered_count)

    st.markdown("---")
    st.subheader("📖 Answer Review")

    for idx, q in enumerate(mcqs):
        chosen = answers.get(idx)
        if chosen is None:
            badge = '<span class="badge-unanswered">Unanswered</span>'
        elif chosen == q["correct_index"]:
            badge = '<span class="badge-correct">Correct</span>'
        else:
            badge = '<span class="badge-wrong">Wrong</span>'

        chosen_text = q["options"][chosen] if chosen is not None else "— no answer —"
        correct_text = q["options"][q["correct_index"]]

        st.markdown(
            f"""
            <div class="q-card">
                <span class="q-number">Question {idx + 1}</span> {badge}
                <p class="q-text">{q['question']}</p>
                <p>🧑‍🎓 Your answer: <b>{chosen_text}</b></p>
                <p>✔️ Correct answer: <b>{correct_text}</b></p>
                <p style="color:#4a5568; font-size:0.92rem;">💡 {q['explanation']}</p>
            </div>
            """,
            unsafe_allow_html=True,
        )

    if st.button("🔁 Retake this quiz"):
        st.session_state.answers = {}
        st.session_state.submitted = False
        st.rerun()

elif not st.session_state.mcqs:
    st.info(
        "👈 Enter your Groq API key, upload a PDF / PPTX / DOCX / TXT file, "
        "type how many MCQs you want, then click **Generate Quiz** in the sidebar."
    )