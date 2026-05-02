"""
AI Assistant for Teachers – Exam Paper Generator
Powered by Groq API (llama-3.1-8b-instant)
"""

import os
import io
import streamlit as st
from groq import Groq
import PyPDF2
from docx import Document as DocxDocument
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH

# ─────────────────────────────────────────────
# PAGE CONFIG — let Streamlit handle all theming
# ─────────────────────────────────────────────
st.set_page_config(
    page_title="ExamCraft AI",
    page_icon="📝",
    layout="wide",
    initial_sidebar_state="expanded",
)


# ─────────────────────────────────────────────
# SECURE API KEY LOADING (no UI input)
# ─────────────────────────────────────────────
def load_api_key() -> str:
    """Load Groq API key from st.secrets or environment variable."""
    try:
        # Primary: Streamlit secrets (production-safe)
        return st.secrets["GROQ_API_KEY"]
    except (KeyError, FileNotFoundError):
        # Fallback: OS environment variable
        key = os.environ.get("GROQ_API_KEY", "")
        if not key:
            st.error("⚠️ Groq API key not found. Add it to `.streamlit/secrets.toml` or set `GROQ_API_KEY` env var.")
            st.stop()
        return key


# ─────────────────────────────────────────────
# PDF / TXT CONTENT EXTRACTOR
# ─────────────────────────────────────────────
MAX_CONTEXT_CHARS = 3000  # Stays safely within Groq free-tier TPM limit

def extract_file_content(uploaded_file) -> str:
    """
    Extract readable text from uploaded .pdf or .txt file.
    Truncates to MAX_CONTEXT_CHARS to avoid Groq 413 token-limit errors.
    """
    try:
        if uploaded_file.type == "application/pdf":
            reader = PyPDF2.PdfReader(uploaded_file)
            pages = [page.extract_text() or "" for page in reader.pages]
            raw_text = "\n".join(pages).strip()
        else:
            # Plain text file
            raw_text = uploaded_file.read().decode("utf-8", errors="ignore").strip()
    except Exception as e:
        st.warning(f"File reading error: {e}. Using empty content.")
        return ""

    # Truncate if the extracted text exceeds the safe context limit
    if len(raw_text) > MAX_CONTEXT_CHARS:
        st.warning(
            "📄 Document is large. Only the first ~500 words were used to generate "
            "the exam to stay within API limits."
        )
        return raw_text[:MAX_CONTEXT_CHARS]

    return raw_text


# ─────────────────────────────────────────────
# PROMPT BUILDER
# ─────────────────────────────────────────────
def build_prompt(
    topic_context: str,
    grade: str,
    difficulty: str,
    duration: int,
    total_marks: int,
    source_type: str,
) -> str:
    """Construct a detailed curriculum-designer prompt for the LLM."""
    context_instruction = (
        f"Base the entire exam strictly on the following uploaded source material:\n\n{topic_context}"
        if source_type == "Upload Source Material"
        else f"The exam should cover the following topic/subject:\n\n{topic_context}"
    )

    return f"""You are an expert curriculum designer and assessment specialist with 20 years of experience.

Your task: Create a complete, professional exam paper and a separate answer key.

## EXAM CONFIGURATION
- Grade/Semester Level: {grade}
- Difficulty: {difficulty}
- Duration: {duration} minutes
- Total Marks: {total_marks}
- {context_instruction}

## STRUCTURE REQUIREMENTS
Produce exactly the following sections:

### SECTION A – MULTIPLE CHOICE QUESTIONS (5 Questions)
- Each MCQ must have 4 options (A, B, C, D)
- Tag each with its Bloom's Taxonomy level: [Knowledge], [Comprehension], [Application], [Analysis], [Synthesis], or [Evaluation]
- Assign marks per question

### SECTION B – SHORT ANSWER QUESTIONS (3 Questions)
- Each requires a 3–5 sentence answer
- Tag each with its Bloom's Taxonomy level
- Assign marks per question

### SECTION C – LONG / ESSAY QUESTION (1 Question)
- Requires a detailed, structured response
- Tag with its Bloom's Taxonomy level
- Assign marks

---

After the exam paper, output a clearly separated block:

### ═══════════ ANSWER KEY ═══════════

#### MCQ Answers
List the correct option for each MCQ with a one-line explanation.

#### Short Answer – Model Answers
Provide concise model answers for each short answer question.

#### Essay – Grading Rubric
Provide a rubric table with 4 criteria: Argument/Thesis, Evidence & Examples, Structure & Clarity, and Critical Thinking. Each criterion out of 5 marks.

---

FORMAT RULES:
- Use clear numbered headings for questions
- Be academically rigorous and age-appropriate for {grade}
- Distribute {total_marks} total marks proportionally across all sections
- Do NOT include any conversational commentary—output only the exam and answer key
"""


# ─────────────────────────────────────────────
# GROQ API CALL
# ─────────────────────────────────────────────
def generate_exam(prompt: str, api_key: str) -> str:
    """Call Groq API and return the generated exam text."""
    client = Groq(api_key=api_key)
    response = client.chat.completions.create(
        model="llama-3.1-8b-instant",
        messages=[{"role": "user", "content": prompt}],
        temperature=0.7,
        max_tokens=4096,
    )
    return response.choices[0].message.content


# ─────────────────────────────────────────────
# DOCX EXPORTER
# ─────────────────────────────────────────────
def build_docx(exam_text: str, title: str) -> bytes:
    """
    Generate a formatted Word document from the exam text.
    Returns the file as a bytes object for download.
    """
    doc = DocxDocument()

    # ── Page margins ──
    for section in doc.sections:
        section.top_margin = Inches(1)
        section.bottom_margin = Inches(1)
        section.left_margin = Inches(1.2)
        section.right_margin = Inches(1.2)

    # ── Document title ──
    title_para = doc.add_paragraph()
    title_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = title_para.add_run(title)
    run.bold = True
    run.font.size = Pt(18)
    run.font.color.rgb = RGBColor(0x1B, 0x6B, 0x6B)   # Deep teal

    doc.add_paragraph()  # Spacer

    # ── Render lines ──
    lines = exam_text.split("\n")
    in_answer_key = False

    for line in lines:
        stripped = line.strip()
        if not stripped:
            doc.add_paragraph()   # Preserve blank lines
            continue

        # Detect answer key separator
        if "ANSWER KEY" in stripped.upper():
            in_answer_key = True
            doc.add_page_break()

        # ── Heading detection ──
        if stripped.startswith("### ") or stripped.startswith("## "):
            level = 2 if stripped.startswith("### ") else 1
            text = stripped.lstrip("#").strip()
            heading = doc.add_heading(text, level=level)
            for run in heading.runs:
                run.font.color.rgb = (
                    RGBColor(0x8B, 0x00, 0x00) if in_answer_key   # Dark red for answer key
                    else RGBColor(0x1B, 0x6B, 0x6B)               # Teal for exam
                )

        elif stripped.startswith("#### "):
            text = stripped.lstrip("#").strip()
            p = doc.add_paragraph()
            run = p.add_run(text)
            run.bold = True
            run.font.size = Pt(12)
            run.font.color.rgb = RGBColor(0x3A, 0x3A, 0x3A)

        elif stripped.startswith("**") and stripped.endswith("**"):
            # Bold inline text
            p = doc.add_paragraph()
            run = p.add_run(stripped.strip("*"))
            run.bold = True

        elif stripped.startswith("- ") or stripped.startswith("* "):
            # Bullet point
            doc.add_paragraph(stripped[2:], style="List Bullet")

        else:
            # Normal paragraph
            p = doc.add_paragraph(stripped)
            p.paragraph_format.space_after = Pt(4)

    # ── Serialize to bytes ──
    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return buffer.read()


# ─────────────────────────────────────────────
# SPLIT EXAM & ANSWER KEY
# ─────────────────────────────────────────────
def split_exam_and_key(full_text: str) -> tuple[str, str]:
    """Split the LLM output into exam body and answer key sections."""
    separator_keywords = ["ANSWER KEY", "═══════════"]
    for keyword in separator_keywords:
        if keyword in full_text.upper():
            idx = full_text.upper().find(keyword)
            # Walk back to find the line start
            line_start = full_text.rfind("\n", 0, idx)
            exam_part = full_text[:line_start].strip()
            key_part = full_text[line_start:].strip()
            return exam_part, key_part
    # Fallback: return everything as exam, empty key
    return full_text.strip(), ""


# ─────────────────────────────────────────────
# ── SIDEBAR CONFIGURATION ──
# ─────────────────────────────────────────────
with st.sidebar:
    st.markdown("## ⚙️ Exam Configuration")
    st.markdown("---")

    grade = st.selectbox(
        "🎓 Target Grade / Semester",
        ["Grade 6–8 (Middle School)", "Grade 9–10 (Secondary)", "Grade 11–12 (Pre-University)",
         "Semester 1 (University)", "Semester 2 (University)", "Semester 3–4 (University)",
         "Postgraduate Level"],
    )

    difficulty = st.selectbox(
        "📊 Exam Difficulty",
        ["Beginner", "Intermediate", "Advanced", "Expert"],
        index=1,
    )

    col1, col2 = st.columns(2)
    with col1:
        duration = st.number_input("⏱️ Duration (mins)", min_value=15, max_value=300, value=60, step=15)
    with col2:
        total_marks = st.number_input("🏆 Total Marks", min_value=10, max_value=200, value=100, step=5)

    st.markdown("---")
    st.markdown("### 📌 About")
    st.caption(
        "ExamCraft AI generates structured, Bloom's Taxonomy–tagged exam papers "
        "using the Groq LLaMA 3.1 model. Configure settings above, then provide "
        "your topic or upload a source document."
    )


# ─────────────────────────────────────────────
# ── MAIN CONTENT AREA ──
# ─────────────────────────────────────────────
st.markdown("# 📝 ExamCraft AI")
st.markdown("*An AI Assistant for Teachers – Generate professional, structured exam papers in seconds.*")
st.markdown("---")

# ── Data Source Selection ──
st.markdown("### 📂 Step 1 — Provide Exam Content")
source_type = st.radio(
    "How would you like to provide the exam topic?",
    ["Enter Topic Manually", "Upload Source Material"],
    horizontal=True,
)

topic_context = ""

if source_type == "Enter Topic Manually":
    topic_context = st.text_area(
        "📖 Subject & Topics",
        placeholder="e.g., Subject: Physics\nTopics: Thermodynamics, Laws of Entropy, Heat Transfer mechanisms",
        height=150,
    )
else:
    uploaded_file = st.file_uploader(
        "📎 Upload syllabus, notes, or book chapter (.pdf or .txt)",
        type=["pdf", "txt"],
    )
    if uploaded_file:
        with st.spinner("Extracting content from file…"):
            topic_context = extract_file_content(uploaded_file)
        if topic_context:
            st.success(f"✅ Extracted **{len(topic_context.split())} words** from `{uploaded_file.name}`")
            with st.expander("Preview extracted content"):
                st.text(topic_context[:1500] + ("…" if len(topic_context) > 1500 else ""))
        else:
            st.warning("Could not extract text from this file. Please try another.")

st.markdown("---")

# ── Generate Button ──
st.markdown("### 🚀 Step 2 — Generate Your Exam")

generate_col, _ = st.columns([1, 3])
with generate_col:
    generate_btn = st.button("⚡ Generate Exam", use_container_width=True)

# ─────────────────────────────────────────────
# GENERATION FLOW
# ─────────────────────────────────────────────
if generate_btn:
    if not topic_context.strip():
        st.warning("⚠️ Please enter a topic or upload a source file before generating.")
        st.stop()

    api_key = load_api_key()
    prompt = build_prompt(topic_context, grade, difficulty, duration, total_marks, source_type)

    with st.spinner("🧠 Crafting your exam paper — this may take 20–40 seconds…"):
        try:
            full_output = generate_exam(prompt, api_key)
            st.session_state["full_output"] = full_output
            st.session_state["grade"] = grade
            st.session_state["difficulty"] = difficulty
        except Exception as e:
            st.error(f"❌ Generation failed: {e}")
            st.stop()

# ─────────────────────────────────────────────
# DISPLAY RESULTS (persisted in session state)
# ─────────────────────────────────────────────
if "full_output" in st.session_state:
    full_output = st.session_state["full_output"]
    grade_label = st.session_state.get("grade", grade)
    diff_label = st.session_state.get("difficulty", difficulty)

    # Split exam body from answer key
    exam_body, answer_key = split_exam_and_key(full_output)

    st.success("✅ Exam generated successfully!")
    st.markdown("---")

    # ── Exam Paper Display ──
    st.markdown("## 📄 Generated Exam Paper")
    st.markdown(
        f"**Level:** {grade_label} &nbsp;|&nbsp; **Difficulty:** {diff_label} "
        f"&nbsp;|&nbsp; **Duration:** {duration} mins &nbsp;|&nbsp; **Total Marks:** {total_marks}"
    )
    st.markdown("---")
    st.markdown(exam_body)

    # ── Answer Key (hidden by default) ──
    if answer_key:
        st.markdown("---")
        with st.expander("🔑 Generate & View Answer Key", expanded=False):
            st.markdown(
                "> *This section is for the teacher only. Keep it hidden when printing for students.*"
            )
            st.markdown(answer_key)

    # ── Export Buttons ──
    st.markdown("---")
    st.markdown("### 💾 Step 3 — Export Your Exam")

    exam_title = f"Exam Paper – {grade_label} – {diff_label}"
    txt_content = f"{exam_title}\n{'='*60}\n\n{full_output}"
    docx_bytes = build_docx(full_output, exam_title)

    dl_col1, dl_col2, _ = st.columns([1, 1, 2])

    with dl_col1:
        st.download_button(
            label="📄 Download as .txt",
            data=txt_content.encode("utf-8"),
            file_name="exam_paper.txt",
            mime="text/plain",
            use_container_width=True,
        )
    with dl_col2:
        st.download_button(
            label="📝 Download as .docx",
            data=docx_bytes,
            file_name="exam_paper.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            use_container_width=True,
        )

    st.caption("*The .docx file includes professional formatting with teal headings and proper page layout.*")
