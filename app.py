import hashlib
import json
import re
import smtplib
import sqlite3
import time
from datetime import datetime
from email import encoders
from email.mime.base import MIMEBase
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText

import pandas as pd
import streamlit as st
from docx import Document
from fpdf import FPDF
from groq import Groq

# ---------------------------------------------------------
# 1. PAGE CONFIG & MODERN CUSTOM CSS
# ---------------------------------------------------------
st.set_page_config(
    page_title="AssessPro AI | Smart Exam Portal",
    page_icon="🎓",
    layout="wide",
    initial_sidebar_state="expanded",
)

st.markdown(
    """
<style>
    @import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;600;700&display=swap');
    html, body, [class*="css"] {
        font-family: 'Inter', sans-serif;
    }
    .hero-card {
        background: linear-gradient(135deg, #1e3c72 0%, #2a5298 100%);
        padding: 2rem;
        border-radius: 16px;
        color: white;
        box-shadow: 0 8px 24px rgba(30, 60, 114, 0.25);
        margin-bottom: 1.5rem;
    }
    .metric-card {
        background: #ffffff;
        border: 1px solid #e2e8f0;
        border-radius: 12px;
        padding: 1.25rem;
        text-align: center;
        box-shadow: 0 4px 10px rgba(0,0,0,0.04);
    }
    .metric-val {
        font-size: 2rem;
        font-weight: 700;
        color: #1e3c72;
    }
    .metric-label {
        font-size: 0.9rem;
        color: #64748b;
        font-weight: 600;
    }
    .question-box {
        background: #f8fafc;
        border-left: 5px solid #2a5298;
        padding: 1.2rem;
        border-radius: 8px;
        margin-bottom: 1rem;
    }
    .timer-box {
        background: #0f172a;
        color: #38bdf8;
        padding: 0.85rem 1.2rem;
        border-radius: 12px;
        text-align: center;
        font-weight: 700;
        font-size: 1.35rem;
        border: 1px solid #1e293b;
    }
    .timer-warn {
        background: #450a0a;
        color: #fca5a5;
        border-color: #ef4444;
    }
    .result-banner-pass {
        background: linear-gradient(135deg, #059669, #10b981);
        color: white;
        padding: 1.5rem;
        border-radius: 12px;
        text-align: center;
        margin-bottom: 1rem;
    }
    .result-banner-fail {
        background: linear-gradient(135deg, #dc2626, #ef4444);
        color: white;
        padding: 1.5rem;
        border-radius: 12px;
        text-align: center;
        margin-bottom: 1rem;
    }
    div.stButton > button {
        border-radius: 8px;
        font-weight: 600;
    }
</style>
""",
    unsafe_allow_html=True,
)

# ---------------------------------------------------------
# 2. DATABASE SETUP & HELPERS
# ---------------------------------------------------------
DB_FILE = "assessment_portal.db"


def hash_password(password: str) -> str:
    return hashlib.sha256(password.encode()).hexdigest()


def get_conn():
    return sqlite3.connect(DB_FILE, check_same_thread=False)


def init_db():
    conn = get_conn()
    c = conn.cursor()

    c.execute(
        """
        CREATE TABLE IF NOT EXISTS users (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            student_no TEXT UNIQUE,
            username TEXT UNIQUE NOT NULL,
            full_name TEXT NOT NULL,
            email TEXT NOT NULL,
            password_hash TEXT NOT NULL,
            role TEXT NOT NULL CHECK(role IN ('admin', 'student')),
            created_at TEXT DEFAULT CURRENT_TIMESTAMP
        )
    """
    )

    c.execute(
        """
        CREATE TABLE IF NOT EXISTS categories (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT UNIQUE NOT NULL,
            description TEXT
        )
    """
    )

    c.execute(
        """
        CREATE TABLE IF NOT EXISTS tests (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            title TEXT NOT NULL,
            category_id INTEGER,
            description TEXT,
            duration_mins INTEGER DEFAULT 15,
            pass_percentage REAL DEFAULT 50.0,
            questions_json TEXT NOT NULL,
            created_at TEXT DEFAULT CURRENT_TIMESTAMP,
            FOREIGN KEY (category_id) REFERENCES categories(id) ON DELETE SET NULL
        )
    """
    )

    cols = [r[1] for r in c.execute("PRAGMA table_info(tests)").fetchall()]
    if "duration_mins" not in cols:
        c.execute("ALTER TABLE tests ADD COLUMN duration_mins INTEGER DEFAULT 15")

    c.execute(
        """
        CREATE TABLE IF NOT EXISTS results (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            student_id INTEGER NOT NULL,
            student_no TEXT NOT NULL,
            test_id INTEGER NOT NULL,
            test_title TEXT NOT NULL,
            category_name TEXT,
            score INTEGER NOT NULL,
            total_questions INTEGER NOT NULL,
            percentage REAL NOT NULL,
            status TEXT NOT NULL,
            answers_json TEXT,
            submitted_at TEXT DEFAULT CURRENT_TIMESTAMP,
            FOREIGN KEY (student_id) REFERENCES users(id) ON DELETE CASCADE,
            FOREIGN KEY (test_id) REFERENCES tests(id) ON DELETE CASCADE
        )
    """
    )

    c.execute("SELECT * FROM users WHERE username = 'admin'")
    if not c.fetchone():
        c.execute(
            """
            INSERT INTO users (student_no, username, full_name, email, password_hash, role)
            VALUES (?, ?, ?, ?, ?, ?)
        """,
            ("ADM-001", "admin", "Super Admin", "admin@assesspro.local", hash_password("admin123"), "admin"),
        )

    c.execute("SELECT COUNT(*) FROM categories")
    if c.fetchone()[0] == 0:
        c.execute(
            "INSERT INTO categories (name, description) VALUES (?, ?)",
            ("General Knowledge", "General aptitude and IT assessment tests"),
        )

    conn.commit()
    conn.close()


init_db()

# ---------------------------------------------------------
# 3. GROQ AI MCQ GENERATOR, .DOCX PARSER & GRADING
# ---------------------------------------------------------
def _clean_json_array(raw: str):
    cleaned = raw.strip()
    cleaned = re.sub(r"^```(?:json)?\s*", "", cleaned)
    cleaned = re.sub(r"\s*```$", "", cleaned)
    return json.loads(cleaned)


def _norm_text(s: str) -> str:
    return re.sub(r"\s+", " ", str(s or "")).strip().lower()


def _token_to_index(token: str, num_options: int = 4):
    t = token.strip().upper()
    if t in {"A", "B", "C", "D"}:
        idx = "ABCD".index(t)
        return idx if idx < num_options else 0
    if t in {"1", "2", "3", "4"}:
        idx = int(t) - 1
        return idx if 0 <= idx < num_options else 0
    return None


def generate_mcqs_with_groq(api_key: str, topic: str, num_questions: int, difficulty: str):
    client = Groq(api_key=api_key)
    prompt = f"""
    Generate exactly {num_questions} multiple-choice questions (MCQs) on the topic: "{topic}".
    Difficulty level: {difficulty}.

    Return ONLY a valid JSON array of objects, with no extra markdown, explanation, or text outside the JSON.
    Each object must follow this exact structure:
    {{
        "question": "Question text here?",
        "options": ["Option A", "Option B", "Option C", "Option D"],
        "correct_index": 0
    }}
    Note: correct_index must be an integer from 0 to 3.
    """
    completion = client.chat.completions.create(
        model="llama-3.3-70b-versatile",
        messages=[
            {"role": "system", "content": "You are an expert exam creator. Output strictly valid JSON array only."},
            {"role": "user", "content": prompt},
        ],
        temperature=0.5,
        max_tokens=3000,
    )
    return _clean_json_array(completion.choices[0].message.content)


def extract_text_from_docx(uploaded_file) -> str:
    doc = Document(uploaded_file)
    chunks = []

    for p in doc.paragraphs:
        text = p.text.strip()
        if text:
            chunks.append(text)

    for table in doc.tables:
        for row in table.rows:
            cells = [c.text.strip() for c in row.cells if c.text.strip()]
            if cells:
                chunks.append(" | ".join(cells))

    return "\n".join(chunks)


def parse_mcqs_from_docx_text(raw_text: str):
    """Parses MCQs with A./B./C./D. options and trailing 1. C / 1.\tC answer keys."""
    lines = [re.sub(r"[ \t]+", " ", ln).strip() for ln in raw_text.splitlines() if ln.strip()]
    questions = []
    answer_key = {}
    current = None
    in_key_section = False

    key_header = re.compile(r"^(?:answer\s*key|answer\s*sheet|solutions?|key)\s*:?$", re.IGNORECASE)
    q_pattern = re.compile(r"^(?:Q(?:uestion)?\s*(\d+)[\).\:\-]?|(\d+)[\).\:])\s*(.+)$", re.IGNORECASE)
    opt_pattern = re.compile(r"^(?:Option\s*)?([A-D])[\).\:\-]\s*(.+)$", re.IGNORECASE)
    inline_ans = re.compile(
        r"^(?:Ans(?:wer)?|Correct(?:\s*Answer)?|Key)\s*[:\-]\s*(?:Option\s*)?(.+)$", re.IGNORECASE
    )
    key_line_pattern = re.compile(
        r"^Q?\s*(\d+)\s*[\).\:\-\t]+\s*(?:Option\s*)?([A-D1-4])\s*$", re.IGNORECASE
    )

    def finalize_current():
        if not current:
            return
        if current.get("question") and len(current["options"]) >= 2:
            opts = current["options"][:4]
            while len(opts) < 4:
                opts.append(f"Option {len(opts) + 1}")
            idx = current.get("correct_index", 0)
            if not isinstance(idx, int) or not (0 <= idx < len(opts)):
                idx = 0
            questions.append(
                {
                    "q_num": current.get("q_num"),
                    "question": current["question"],
                    "options": opts,
                    "correct_index": idx,
                }
            )

    for line in lines:
        if key_header.match(line):
            finalize_current()
            current = None
            in_key_section = True
            continue

        key_match = key_line_pattern.match(line)
        if key_match and (
            in_key_section
            or (current is not None and len(current["options"]) == 4 and int(key_match.group(1)) == 1)
        ):
            finalize_current()
            current = None
            in_key_section = True

        if in_key_section:
            parts = [p.strip() for p in line.split("|") if p.strip()]
            if (
                len(parts) >= 2
                and len(parts) % 2 == 0
                and all(re.fullmatch(r"Q?\s*\d+", parts[i], re.I) for i in range(0, len(parts), 2))
            ):
                for i in range(0, len(parts), 2):
                    q_num = int(re.sub(r"\D", "", parts[i]))
                    answer_key[q_num] = parts[i + 1].upper()
                continue

            compact_pairs = re.findall(
                r"Q?\s*(\d+)\s*[\).\:\-\s]+\s*(?:Option\s*)?([A-D1-4])(?=\s|$|,|;)",
                line,
                flags=re.IGNORECASE,
            )
            if compact_pairs:
                for q_num_str, ans_token in compact_pairs:
                    answer_key[int(q_num_str)] = ans_token.upper()
                continue

            m = key_line_pattern.match(line)
            if m:
                answer_key[int(m.group(1))] = m.group(2).upper()
            continue

        ans_match = inline_ans.match(line)
        if ans_match and current:
            val = ans_match.group(1).strip()
            idx = _token_to_index(val, len(current["options"]) or 4)
            if idx is not None:
                current["correct_index"] = idx
            continue

        opt_match = opt_pattern.match(line)
        if opt_match and current:
            current["options"].append(opt_match.group(2).strip())
            continue

        q_match = q_pattern.match(line)
        if q_match:
            finalize_current()
            q_num = int(q_match.group(1) or q_match.group(2))
            current = {
                "q_num": q_num,
                "question": q_match.group(3).strip(),
                "options": [],
                "correct_index": 0,
            }
        elif current and not current["options"]:
            current["question"] = f"{current['question']} {line}".strip()

    finalize_current()

    for i, q in enumerate(questions, start=1):
        q_num = q.pop("q_num", None) or i
        ans_val = answer_key.get(q_num)
        if ans_val is not None:
            idx = _token_to_index(ans_val, len(q["options"]))
            if idx is not None:
                q["correct_index"] = idx

    return questions


def parse_mcqs_with_groq_from_text(api_key: str, raw_text: str):
    client = Groq(api_key=api_key)
    prompt = f"""
    Extract all multiple-choice questions (MCQs) from the exam paper text below, matching any
    Answer Key section or table at the end to each question's correct_index.
    Return ONLY a valid JSON array with no markdown fences or extra text.
    Each item must have:
    - "question": string
    - "options": array of 4 strings
    - "correct_index": integer from 0 to 3

    Exam text:
    {raw_text[:12000]}
    """
    completion = client.chat.completions.create(
        model="llama-3.3-70b-versatile",
        messages=[
            {"role": "system", "content": "You convert exam documents and answer keys into strictly valid JSON arrays."},
            {"role": "user", "content": prompt},
        ],
        temperature=0.1,
        max_tokens=4000,
    )
    return _clean_json_array(completion.choices[0].message.content)


def grade_attempt(questions: list, user_answers: list) -> int:
    score = 0
    for idx, q in enumerate(questions):
        opts = q.get("options") or []
        if not opts:
            continue
        raw_idx = q.get("correct_index", 0)
        if isinstance(raw_idx, str):
            parsed_idx = _token_to_index(raw_idx, len(opts))
            correct_idx = parsed_idx if parsed_idx is not None else 0
        else:
            correct_idx = int(raw_idx) if 0 <= int(raw_idx) < len(opts) else 0

        expected_opt = opts[correct_idx]
        chosen = user_answers[idx] if idx < len(user_answers) else None
        if chosen is not None and _norm_text(chosen) == _norm_text(expected_opt):
            score += 1
    return score


# ---------------------------------------------------------
# 4. PDF RESULT CARD GENERATOR
# ---------------------------------------------------------
def generate_result_pdf(
    student_name, student_no, student_email, test_title, category_name, score, total, percentage, status, date_str
):
    pdf = FPDF()
    pdf.add_page()

    pdf.set_fill_color(30, 60, 114)
    pdf.rect(0, 0, 210, 40, "F")
    pdf.set_text_color(255, 255, 255)
    pdf.set_font("Helvetica", "B", 22)
    pdf.set_y(12)
    pdf.cell(0, 10, "ASSESSPRO AI - OFFICIAL RESULT CARD", align="C", new_x="LMARGIN", new_y="NEXT")
    pdf.set_font("Helvetica", "", 11)
    pdf.cell(0, 8, "Automated Examination & Assessment Portal", align="C", new_x="LMARGIN", new_y="NEXT")

    pdf.set_text_color(30, 41, 59)
    pdf.set_y(52)
    pdf.set_font("Helvetica", "B", 13)
    pdf.cell(0, 10, "Candidate Information", new_x="LMARGIN", new_y="NEXT")
    pdf.set_draw_color(203, 213, 225)
    pdf.line(10, pdf.get_y(), 200, pdf.get_y())
    pdf.ln(4)

    pdf.set_font("Helvetica", "", 11)
    pdf.cell(50, 8, "Student ID / Roll No:", border=0)
    pdf.set_font("Helvetica", "B", 11)
    pdf.cell(0, 8, f"{student_no}", new_x="LMARGIN", new_y="NEXT")

    pdf.set_font("Helvetica", "", 11)
    pdf.cell(50, 8, "Full Name:", border=0)
    pdf.set_font("Helvetica", "B", 11)
    pdf.cell(0, 8, f"{student_name}", new_x="LMARGIN", new_y="NEXT")

    pdf.set_font("Helvetica", "", 11)
    pdf.cell(50, 8, "Email Address:", border=0)
    pdf.set_font("Helvetica", "", 11)
    pdf.cell(0, 8, f"{student_email}", new_x="LMARGIN", new_y="NEXT")

    pdf.ln(8)

    pdf.set_font("Helvetica", "B", 13)
    pdf.cell(0, 10, "Assessment Summary", new_x="LMARGIN", new_y="NEXT")
    pdf.line(10, pdf.get_y(), 200, pdf.get_y())
    pdf.ln(5)

    rows = [
        ("Test / Paper Title", str(test_title)),
        ("Category", str(category_name)),
        ("Date & Time", str(date_str)),
        ("Marks Obtained", f"{score} / {total}"),
        ("Percentage", f"{percentage:.2f}%"),
        ("Final Status", str(status).upper()),
    ]

    for label, value in rows:
        pdf.set_font("Helvetica", "B", 11)
        pdf.set_fill_color(241, 245, 249)
        pdf.cell(75, 10, f"  {label}", border=1, fill=True)
        if label == "Final Status":
            if status.upper() == "PASS":
                pdf.set_text_color(5, 150, 105)
            else:
                pdf.set_text_color(220, 38, 38)
        pdf.set_font("Helvetica", "B" if label == "Final Status" else "", 11)
        pdf.cell(115, 10, f"  {value}", border=1, new_x="LMARGIN", new_y="NEXT")
        pdf.set_text_color(30, 41, 59)

    pdf.ln(15)
    pdf.set_font("Helvetica", "I", 9)
    pdf.set_text_color(100, 116, 139)
    pdf.cell(0, 8, "This is a system-generated result card issued by AssessPro AI.", align="C", new_x="LMARGIN", new_y="NEXT")

    return bytes(pdf.output())


# ---------------------------------------------------------
# 5. EMAIL DISPATCHER & RE-GRADING
# ---------------------------------------------------------
def send_result_email(
    smtp_server, smtp_port, sender_email, sender_password, recipient_email, student_name, test_title, percentage, status, pdf_bytes
):
    msg = MIMEMultipart()
    msg["From"] = sender_email
    msg["To"] = recipient_email
    msg["Subject"] = f"Result Card: {test_title} | Status: {status}"

    body = f"""
    Hello {student_name},

    Your assessment result for "{test_title}" is now ready.

    • Percentage: {percentage:.2f}%
    • Final Status: {status}

    Please find your official PDF Result Card attached to this email.

    Best regards,
    AssessPro AI Examination Portal
    """
    msg.attach(MIMEText(body, "plain"))

    part = MIMEBase("application", "octet-stream")
    part.set_payload(pdf_bytes)
    encoders.encode_base64(part)
    safe_title = re.sub(r"[^a-zA-Z0-9_-]", "_", test_title)
    part.add_header("Content-Disposition", f"attachment; filename=Result_Card_{safe_title}.pdf")
    msg.attach(part)

    server = smtplib.SMTP(smtp_server, int(smtp_port))
    server.starttls()
    server.login(sender_email, sender_password)
    server.sendmail(sender_email, recipient_email, msg.as_string())
    server.quit()


def finalize_student_exam(user, test, questions, answers_dict):
    user_answers = [answers_dict.get(i) for i in range(len(questions))]
    score = grade_attempt(questions, user_answers)
    total = max(len(questions), 1)
    pct = (score / total) * 100
    status = "PASS" if pct >= float(test.get("pass_percentage", 50.0)) else "FAIL"
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    conn = get_conn()
    conn.execute(
        """
        INSERT INTO results (student_id, student_no, test_id, test_title, category_name, score, total_questions, percentage, status, answers_json, submitted_at)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    """,
        (
            user["id"],
            user["student_no"],
            test["id"],
            test["title"],
            test["category_name"],
            score,
            len(questions),
            pct,
            status,
            json.dumps(user_answers),
            now_str,
        ),
    )
    conn.commit()
    conn.close()

    pdf_bytes = generate_result_pdf(
        user["full_name"],
        user["student_no"],
        user["email"],
        test["title"],
        test["category_name"],
        score,
        len(questions),
        pct,
        status,
        now_str,
    )

    smtp_cfg = st.session_state.get(
        "smtp_config",
        {
            "server": "smtp.gmail.com",
            "port": 587,
            "email": default_smtp_email,
            "password": default_smtp_pass,
        },
    )
    email_sent = False
    if smtp_cfg.get("email") and smtp_cfg.get("password"):
        try:
            send_result_email(
                smtp_cfg["server"],
                smtp_cfg["port"],
                smtp_cfg["email"],
                smtp_cfg["password"],
                user["email"],
                user["full_name"],
                test["title"],
                pct,
                status,
                pdf_bytes,
            )
            email_sent = True
        except Exception as e:
            st.warning(f"Result saved, but email could not be sent: {e}")

    st.session_state.last_result = {
        "title": test["title"],
        "score": score,
        "total": len(questions),
        "pct": pct,
        "status": status,
        "pdf": pdf_bytes,
        "email_sent": email_sent,
    }
    st.session_state.active_test = None
    st.session_state.exam_answers = {}
    st.session_state.exam_q_idx = 0
    st.session_state.exam_start_ts = None
    st.rerun()


def regrade_test_results(test_id: int) -> int:
    conn = get_conn()
    test_row = conn.execute(
        "SELECT questions_json, pass_percentage FROM tests WHERE id = ?",
        (int(test_id),),
    ).fetchone()
    if not test_row:
        conn.close()
        return 0

    questions = json.loads(test_row[0])
    pass_pct = float(test_row[1] if test_row[1] is not None else 50.0)
    total = len(questions)

    attempts = conn.execute(
        "SELECT id, answers_json FROM results WHERE test_id = ?",
        (int(test_id),),
    ).fetchall()

    updated = 0
    for res_id, answers_json in attempts:
        try:
            user_answers = json.loads(answers_json) if answers_json else []
        except Exception:
            user_answers = []

        score = grade_attempt(questions, user_answers)
        pct = (score / total * 100) if total > 0 else 0.0
        status = "PASS" if pct >= pass_pct else "FAIL"

        conn.execute(
            """
            UPDATE results
            SET score = ?, total_questions = ?, percentage = ?, status = ?
            WHERE id = ?
        """,
            (score, total, pct, status, res_id),
        )
        updated += 1

    conn.commit()
    conn.close()
    return updated


# ---------------------------------------------------------
# 6. SESSION STATE & SIDEBAR CONFIGURATION
# ---------------------------------------------------------
if "user" not in st.session_state:
    st.session_state.user = None
if "generated_mcqs" not in st.session_state:
    st.session_state.generated_mcqs = []
if "active_test" not in st.session_state:
    st.session_state.active_test = None
if "draft_title" not in st.session_state:
    st.session_state.draft_title = ""
if "exam_answers" not in st.session_state:
    st.session_state.exam_answers = {}
if "exam_q_idx" not in st.session_state:
    st.session_state.exam_q_idx = 0
if "exam_start_ts" not in st.session_state:
    st.session_state.exam_start_ts = None

default_groq = st.secrets.get("GROQ_API_KEY", "") if hasattr(st, "secrets") else ""
default_smtp_email = st.secrets.get("SMTP_EMAIL", "") if hasattr(st, "secrets") else ""
default_smtp_pass = st.secrets.get("SMTP_PASSWORD", "") if hasattr(st, "secrets") else ""

with st.sidebar:
    st.markdown("## 🎓 **AssessPro AI**")
    st.caption("Smart Assessment & Exam Portal")
    st.divider()

    if st.session_state.user:
        u = st.session_state.user
        st.success(f"Logged in as **{u['full_name']}**")
        st.caption(f"Role: `{u['role'].upper()}` | ID: `{u['student_no']}`")
        if st.button("🚪 Logout", use_container_width=True):
            st.session_state.user = None
            st.session_state.active_test = None
            st.session_state.exam_start_ts = None
            st.rerun()
        st.divider()

        if u["role"] == "admin":
            with st.expander("⚙️ Groq API & Email Settings"):
                groq_key = st.text_input(
                    "Groq API Key", value=default_groq, type="password", help="Get free key at console.groq.com"
                )
                st.session_state["groq_api_key"] = groq_key

                st.markdown("**SMTP Email (for Result Cards)**")
                smtp_server = st.text_input("SMTP Server", value="smtp.gmail.com")
                smtp_port = st.number_input("SMTP Port", value=587)
                smtp_email = st.text_input("Sender Email", value=default_smtp_email)
                smtp_pass = st.text_input(
                    "App Password", value=default_smtp_pass, type="password", help="Use Gmail 16-char App Password"
                )
                st.session_state["smtp_config"] = {
                    "server": smtp_server,
                    "port": smtp_port,
                    "email": smtp_email,
                    "password": smtp_pass,
                }

# ---------------------------------------------------------
# 7. LOGIN SCREEN
# ---------------------------------------------------------
if not st.session_state.user:
    st.markdown(
        """
    <div class="hero-card">
        <h1>🎓 AssessPro AI — Assessment Portal</h1>
        <p style="font-size:1.1rem; opacity:0.9;">AI-Powered MCQ Paper Creation, Online Testing, Automated Result Cards & Analytics</p>
    </div>
    """,
        unsafe_allow_html=True,
    )

    col1, col2, col3 = st.columns([1, 1.5, 1])
    with col2:
        st.subheader("🔐 Sign In to Your Account")
        with st.form("login_form"):
            login_id = st.text_input("Username or Student Roll No (e.g., STU-101)")
            password = st.text_input("Password", type="password")
            submitted = st.form_submit_button("Login", type="primary", use_container_width=True)

            if submitted:
                conn = get_conn()
                c = conn.cursor()
                c.execute(
                    """
                    SELECT id, student_no, username, full_name, email, role
                    FROM users
                    WHERE (username = ? OR student_no = ?) AND password_hash = ?
                """,
                    (login_id.strip(), login_id.strip(), hash_password(password)),
                )
                row = c.fetchone()
                conn.close()

                if row:
                    st.session_state.user = {
                        "id": row[0],
                        "student_no": row[1],
                        "username": row[2],
                        "full_name": row[3],
                        "email": row[4],
                        "role": row[5],
                    }
                    st.rerun()
                else:
                    st.error("Invalid credentials! Default Admin: `admin` / `admin123`")
        st.info("💡 **Default Super Admin:** Username `admin` | Password `admin123`")
    st.stop()

# ---------------------------------------------------------
# 8. SUPER ADMIN DASHBOARD
# ---------------------------------------------------------
if st.session_state.user["role"] == "admin":
    st.markdown(
        """
    <div class="hero-card">
        <h2>🛡️ Super Admin Control Center</h2>
        <p>Manage Categories, AI MCQ Papers, .docx Imports, Students, Account Settings & Results</p>
    </div>
    """,
        unsafe_allow_html=True,
    )

    conn = get_conn()
    total_students = pd.read_sql("SELECT COUNT(*) as c FROM users WHERE role='student'", conn)["c"][0]
    total_cats = pd.read_sql("SELECT COUNT(*) as c FROM categories", conn)["c"][0]
    total_tests = pd.read_sql("SELECT COUNT(*) as c FROM tests", conn)["c"][0]
    total_attempts = pd.read_sql("SELECT COUNT(*) as c FROM results", conn)["c"][0]
    conn.close()

    m1, m2, m3, m4 = st.columns(4)
    with m1:
        st.markdown(
            f'<div class="metric-card"><div class="metric-val">{total_students}</div><div class="metric-label">Registered Students</div></div>',
            unsafe_allow_html=True,
        )
    with m2:
        st.markdown(
            f'<div class="metric-card"><div class="metric-val">{total_cats}</div><div class="metric-label">Test Categories</div></div>',
            unsafe_allow_html=True,
        )
    with m3:
        st.markdown(
            f'<div class="metric-card"><div class="metric-val">{total_tests}</div><div class="metric-label">Uploaded Papers</div></div>',
            unsafe_allow_html=True,
        )
    with m4:
        st.markdown(
            f'<div class="metric-card"><div class="metric-val">{total_attempts}</div><div class="metric-label">Total Test Attempts</div></div>',
            unsafe_allow_html=True,
        )

    st.write("")
    tabs = st.tabs(
        [
            "📁 Categories",
            "✨ Create & Upload Paper",
            "📝 Edit / Delete Papers",
            "👥 Manage Students",
            "📊 Results & Student Lookup",
            "🔐 Account Settings",
        ]
    )

    # --- TAB 1: CATEGORIES ---
    with tabs[0]:
        st.subheader("Manage Test Categories")
        col_a, col_b = st.columns([1, 1.5])
        with col_a:
            with st.form("add_cat"):
                cat_name = st.text_input("Category Name (e.g., Python, General Knowledge)")
                cat_desc = st.text_area("Description")
                if st.form_submit_button("➕ Add Category", type="primary"):
                    if cat_name.strip():
                        try:
                            conn = get_conn()
                            conn.execute(
                                "INSERT INTO categories (name, description) VALUES (?, ?)",
                                (cat_name.strip(), cat_desc.strip()),
                            )
                            conn.commit()
                            conn.close()
                            st.success(f"Category '{cat_name}' added!")
                            st.rerun()
                        except sqlite3.IntegrityError:
                            st.error("Category already exists.")
        with col_b:
            conn = get_conn()
            cats_df = pd.read_sql("SELECT id, name, description FROM categories", conn)
            conn.close()
            st.dataframe(cats_df, use_container_width=True, hide_index=True)
            if not cats_df.empty:
                del_cat = st.selectbox("Select category to delete", cats_df["name"].tolist())
                if st.button("🗑️ Delete Selected Category"):
                    conn = get_conn()
                    conn.execute("DELETE FROM categories WHERE name = ?", (del_cat,))
                    conn.commit()
                    conn.close()
                    st.rerun()

    # --- TAB 2: CREATE & UPLOAD PAPER ---
    with tabs[1]:
        st.subheader("Design & Upload MCQ Paper")
        conn = get_conn()
        cats_df = pd.read_sql("SELECT id, name FROM categories", conn)
        conn.close()

        if cats_df.empty:
            st.warning("Please create at least one category first.")
        else:
            cat_map = dict(zip(cats_df["name"], cats_df["id"]))

            with st.expander("📄 Import MCQ Paper from .docx File (with Answer Key support)", expanded=True):
                docx_file = st.file_uploader("Upload Word Document (.docx)", type=["docx"])
                use_ai_fallback = st.checkbox("Use Groq AI fallback if formatting is irregular", value=True)

                if docx_file is not None and st.button("📥 Parse .docx Questions"):
                    try:
                        doc_text = extract_text_from_docx(docx_file)
                        parsed = parse_mcqs_from_docx_text(doc_text)

                        if not parsed and use_ai_fallback:
                            api_key = st.session_state.get("groq_api_key", "") or default_groq
                            if not api_key:
                                st.error("Add a Groq API Key in the sidebar to parse non-standard .docx layouts.")
                            else:
                                with st.spinner("Parsing .docx & Answer Key with Groq AI..."):
                                    parsed = parse_mcqs_with_groq_from_text(api_key, doc_text)

                        if parsed:
                            st.session_state.generated_mcqs = parsed
                            if not st.session_state.draft_title:
                                st.session_state.draft_title = docx_file.name.rsplit(".", 1)[0]
                            st.success(f"Loaded {len(parsed)} MCQs from {docx_file.name}. Review below and publish.")
                            st.rerun()
                        else:
                            st.warning("Could not detect MCQs automatically. Enable Groq AI fallback and retry.")
                    except Exception as e:
                        st.error(f"Failed to read .docx file: {e}")

            with st.expander("🤖 Generate MCQs Automatically with Groq AI"):
                gc1, gc2, gc3 = st.columns([2, 1, 1])
                with gc1:
                    ai_topic = st.text_input("Topic / Subject", placeholder="e.g., Python Loops & Functions")
                with gc2:
                    ai_count = st.number_input("No. of MCQs", min_value=1, max_value=20, value=5)
                with gc3:
                    ai_diff = st.selectbox("Difficulty", ["Easy", "Medium", "Hard"])

                if st.button("✨ Generate MCQs with Groq"):
                    api_key = st.session_state.get("groq_api_key", "") or default_groq
                    if not api_key:
                        st.error("Please enter your Groq API Key in the sidebar under ⚙️ Groq API & Email Settings.")
                    elif not ai_topic.strip():
                        st.warning("Please enter a topic.")
                    else:
                        with st.spinner("Generating MCQs using Groq Llama 3.3..."):
                            try:
                                mcqs = generate_mcqs_with_groq(api_key, ai_topic, ai_count, ai_diff)
                                st.session_state.generated_mcqs = mcqs
                                st.session_state.draft_title = ai_topic.strip()
                                st.success(f"Generated {len(mcqs)} MCQs successfully! Review or edit below.")
                                st.rerun()
                            except Exception as e:
                                st.error(f"Groq AI Error: {e}")

            st.divider()
            pc1, pc2, pc3, pc4 = st.columns([2, 1, 1, 1])
            with pc1:
                paper_title = st.text_input("Paper Title", value=st.session_state.draft_title)
            with pc2:
                selected_cat_name = st.selectbox("Category", list(cat_map.keys()))
            with pc3:
                duration_mins = st.number_input("Time Limit (mins)", min_value=1, max_value=240, value=15)
            with pc4:
                pass_pct = st.number_input("Passing %", min_value=10.0, max_value=100.0, value=50.0)

            paper_desc = st.text_input(
                "Instructions / Description", value="Read each question carefully and select the best option."
            )

            default_json = (
                json.dumps(st.session_state.generated_mcqs, indent=2)
                if st.session_state.generated_mcqs
                else json.dumps(
                    [
                        {
                            "question": "What does CPU stand for?",
                            "options": [
                                "Central Processing Unit",
                                "Computer Personal Unit",
                                "Central Program Utility",
                                "Control Processing Unit",
                            ],
                            "correct_index": 0,
                        }
                    ],
                    indent=2,
                )
            )

            questions_text = st.text_area(
                "Questions JSON (Verify correct_index before publishing)", value=default_json, height=300
            )

            if st.button("🚀 Publish Paper to Portal", type="primary"):
                try:
                    parsed_q = json.loads(questions_text)
                    if not isinstance(parsed_q, list) or len(parsed_q) == 0:
                        st.error("Questions JSON must be a non-empty list.")
                    elif not paper_title.strip():
                        st.error("Please enter a Paper Title.")
                    else:
                        conn = get_conn()
                        conn.execute(
                            """
                            INSERT INTO tests (title, category_id, description, duration_mins, pass_percentage, questions_json)
                            VALUES (?, ?, ?, ?, ?, ?)
                        """,
                            (
                                paper_title.strip(),
                                cat_map[selected_cat_name],
                                paper_desc.strip(),
                                int(duration_mins),
                                pass_pct,
                                json.dumps(parsed_q),
                            ),
                        )
                        conn.commit()
                        conn.close()
                        st.session_state.generated_mcqs = []
                        st.session_state.draft_title = ""
                        st.success(f"Paper '{paper_title}' ({duration_mins} min) uploaded under '{selected_cat_name}'!")
                        st.rerun()
                except Exception as e:
                    st.error(f"Invalid JSON format: {e}")

    # --- TAB 3: EDIT / DELETE PAPERS ---
    with tabs[2]:
        st.subheader("Edit or Delete Uploaded Papers")
        conn = get_conn()
        tests_df = pd.read_sql(
            """
            SELECT t.id, t.title, COALESCE(c.name, 'Uncategorized') as category,
                   COALESCE(t.duration_mins, 15) as duration_mins, t.pass_percentage, t.description, t.questions_json
            FROM tests t LEFT JOIN categories c ON t.category_id = c.id
            ORDER BY t.id DESC
        """,
            conn,
        )
        conn.close()

        if tests_df.empty:
            st.info("No papers uploaded yet.")
        else:
            sel_test_title = st.selectbox(
                "Select Paper to Manage",
                [f"#{r['id']} - {r['title']} ({r['category']})" for _, r in tests_df.iterrows()],
            )
            sel_id = int(sel_test_title.split(" - ")[0].replace("#", ""))
            row = tests_df[tests_df["id"] == sel_id].iloc[0]

            new_title = st.text_input("Edit Title", value=row["title"])
            ec_t1, ec_t2 = st.columns(2)
            with ec_t1:
                new_duration = st.number_input("Edit Time Limit (mins)", min_value=1, max_value=240, value=int(row["duration_mins"]))
            with ec_t2:
                new_pass = st.number_input("Edit Passing %", value=float(row["pass_percentage"]))
            new_desc = st.text_input("Edit Description", value=row["description"])
            new_json = st.text_area(
                "Edit Questions JSON", value=json.dumps(json.loads(row["questions_json"]), indent=2), height=280
            )

            ec1, ec2 = st.columns(2)
            with ec1:
                if st.button("💾 Save Changes", type="primary", use_container_width=True):
                    try:
                        json.loads(new_json)
                        conn = get_conn()
                        conn.execute(
                            """
                            UPDATE tests SET title=?, duration_mins=?, pass_percentage=?, description=?, questions_json=? WHERE id=?
                        """,
                            (new_title.strip(), int(new_duration), new_pass, new_desc.strip(), new_json, sel_id),
                        )
                        conn.commit()
                        conn.close()
                        st.success("Paper updated successfully!")
                        st.rerun()
                    except Exception as e:
                        st.error(f"Error updating paper: {e}")
            with ec2:
                if st.button("🗑️ Delete Paper", use_container_width=True):
                    conn = get_conn()
                    conn.execute("DELETE FROM tests WHERE id=?", (sel_id,))
                    conn.commit()
                    conn.close()
                    st.warning("Paper deleted.")
                    st.rerun()

    # --- TAB 4: MANAGE STUDENTS ---
    with tabs[3]:
        st.subheader("Register or Remove Students (Clients)")
        sc1, sc2 = st.columns([1, 1.8])
        with sc1:
            with st.form("add_student"):
                st.markdown("**Add New Student**")
                s_no = st.text_input("Assigned Student No / Roll No*", placeholder="e.g., STU-101")
                s_name = st.text_input("Full Name*")
                s_email = st.text_input("Email Address* (for Result Cards)")
                s_user = st.text_input("Login Username*")
                s_pass = st.text_input("Login Password*", type="password")
                if st.form_submit_button("➕ Register Student", type="primary"):
                    if all([s_no, s_name, s_email, s_user, s_pass]):
                        try:
                            conn = get_conn()
                            conn.execute(
                                """
                                INSERT INTO users (student_no, username, full_name, email, password_hash, role)
                                VALUES (?, ?, ?, ?, ?, 'student')
                            """,
                                (s_no.strip(), s_user.strip(), s_name.strip(), s_email.strip(), hash_password(s_pass)),
                            )
                            conn.commit()
                            conn.close()
                            st.success(f"Student {s_name} ({s_no}) added!")
                            st.rerun()
                        except sqlite3.IntegrityError:
                            st.error("Student No or Username already exists!")
                    else:
                        st.warning("Please fill in all fields.")
        with sc2:
            conn = get_conn()
            stu_df = pd.read_sql(
                "SELECT id, student_no, full_name, username, email, created_at FROM users WHERE role='student' ORDER BY id DESC",
                conn,
            )
            conn.close()
            st.dataframe(stu_df, use_container_width=True, hide_index=True)
            if not stu_df.empty:
                rem_stu = st.selectbox(
                    "Select Student to Remove", [f"{r['student_no']} - {r['full_name']}" for _, r in stu_df.iterrows()]
                )
                rem_no = rem_stu.split(" - ")[0]
                if st.button("🗑️ Remove Student"):
                    conn = get_conn()
                    conn.execute("DELETE FROM users WHERE student_no=? AND role='student'", (rem_no,))
                    conn.commit()
                    conn.close()
                    st.rerun()

    # --- TAB 5: RESULTS, STUDENT NO LOOKUP & RE-GRADE ---
    with tabs[4]:
        st.subheader("All Results & Student Record Lookup")
        lookup_no = st.text_input(
            "🔍 Search by Student No / Roll No (Leave blank to view all)", placeholder="e.g., STU-101"
        )

        conn = get_conn()
        query = """
            SELECT r.id, r.student_no, u.full_name, u.email, r.test_title, r.category_name,
                   r.score, r.total_questions, r.percentage, r.status, r.submitted_at
            FROM results r
            JOIN users u ON r.student_id = u.id
        """
        if lookup_no.strip():
            results_df = pd.read_sql(
                query + " WHERE r.student_no LIKE ? ORDER BY r.submitted_at DESC",
                conn,
                params=(f"%{lookup_no.strip()}%",),
            )
        else:
            results_df = pd.read_sql(query + " ORDER BY r.submitted_at DESC", conn)
        conn.close()

        if results_df.empty:
            st.info("No test results found.")
        else:
            if lookup_no.strip():
                avg_pct = results_df["percentage"].mean()
                st.success(f"Found **{len(results_df)}** record(s) for `{lookup_no}` | Average Score: **{avg_pct:.1f}%**")

            with st.expander("🔁 Re-grade Existing Attempts After Answer-Key Edit"):
                conn = get_conn()
                regrade_tests = pd.read_sql(
                    """
                    SELECT DISTINCT r.test_id, r.test_title
                    FROM results r
                    JOIN tests t ON r.test_id = t.id
                    ORDER BY r.test_title
                """,
                    conn,
                )
                conn.close()

                if regrade_tests.empty:
                    st.caption("No re-gradable tests found.")
                else:
                    rg_choice = st.selectbox(
                        "Select Test to Recalculate",
                        [f"#{int(r['test_id'])} - {r['test_title']}" for _, r in regrade_tests.iterrows()],
                        key="regrade_test_select",
                    )
                    rg_test_id = int(rg_choice.split(" - ")[0].replace("#", ""))
                    if st.button("🔁 Re-grade All Attempts for Selected Test", type="primary"):
                        count = regrade_test_results(rg_test_id)
                        st.success(f"Recalculated {count} attempt(s) using the latest answer key.")
                        st.rerun()

            st.dataframe(results_df, use_container_width=True, hide_index=True)

            csv_data = results_df.to_csv(index=False).encode("utf-8")
            st.download_button(
                "📥 Download Results (CSV)",
                data=csv_data,
                file_name=f"assessment_results_{datetime.now().strftime('%Y%m%d')}.csv",
                mime="text/csv",
            )

    # --- TAB 6: ADMIN ACCOUNT SETTINGS ---
    with tabs[5]:
        st.subheader("Super Admin Account Settings")
        admin_user = st.session_state.user

        with st.form("admin_profile_form"):
            new_full_name = st.text_input("Full Name", value=admin_user["full_name"])
            new_email = st.text_input("Email Address", value=admin_user["email"])
            if st.form_submit_button("💾 Update Profile", type="primary"):
                conn = get_conn()
                conn.execute(
                    "UPDATE users SET full_name=?, email=? WHERE id=?",
                    (new_full_name.strip(), new_email.strip(), admin_user["id"]),
                )
                conn.commit()
                conn.close()
                st.session_state.user["full_name"] = new_full_name.strip()
                st.session_state.user["email"] = new_email.strip()
                st.success("Profile updated.")
                st.rerun()

        st.divider()
        with st.form("admin_password_form"):
            st.markdown("**Change Password**")
            cur_pass = st.text_input("Current Password", type="password")
            new_pass = st.text_input("New Password", type="password")
            confirm_pass = st.text_input("Confirm New Password", type="password")
            if st.form_submit_button("🔑 Change Password", type="primary"):
                conn = get_conn()
                row = conn.execute(
                    "SELECT password_hash FROM users WHERE id=?", (admin_user["id"],)
                ).fetchone()
                if not row or row[0] != hash_password(cur_pass):
                    conn.close()
                    st.error("Current password is incorrect.")
                elif len(new_pass) < 6:
                    conn.close()
                    st.warning("New password must be at least 6 characters.")
                elif new_pass != confirm_pass:
                    conn.close()
                    st.error("New passwords do not match.")
                else:
                    conn.execute(
                        "UPDATE users SET password_hash=? WHERE id=?",
                        (hash_password(new_pass), admin_user["id"]),
                    )
                    conn.commit()
                    conn.close()
                    st.success("Password changed successfully.")

# ---------------------------------------------------------
# 9. STUDENT / CLIENT DASHBOARD (ONE-BY-ONE + TIMED EXAM)
# ---------------------------------------------------------
else:
    user = st.session_state.user
    st.markdown(
        f"""
    <div class="hero-card">
        <h2>👋 Welcome, {user['full_name']}!</h2>
        <p>Roll No: <b>{user['student_no']}</b> | Email: <b>{user['email']}</b></p>
    </div>
    """,
        unsafe_allow_html=True,
    )

    if st.session_state.active_test:
        test = st.session_state.active_test
        questions = json.loads(test["questions_json"])
        total_q = len(questions)
        duration_secs = int(test.get("duration_mins") or 15) * 60

        if st.session_state.exam_start_ts is None:
            st.session_state.exam_start_ts = time.time()

        elapsed = time.time() - st.session_state.exam_start_ts
        remaining = max(0, int(duration_secs - elapsed))
        mins, secs = divmod(remaining, 60)
        warn_cls = "timer-warn" if remaining <= 60 else ""

        hdr_l, hdr_r = st.columns([3, 1])
        with hdr_l:
            st.subheader(f"📝 {test['title']}")
            st.caption(
                f"Category: {test['category_name']} | Passing: {test['pass_percentage']}% | Question {st.session_state.exam_q_idx + 1} of {total_q}"
            )
        with hdr_r:
            st.markdown(
                f'<div class="timer-box {warn_cls}">⏱️ {mins:02d}:{secs:02d}</div>',
                unsafe_allow_html=True,
            )

        if remaining <= 0:
            st.warning("Time is up! Submitting your test automatically...")
            finalize_student_exam(user, test, questions, st.session_state.exam_answers)

        q_idx = max(0, min(st.session_state.exam_q_idx, total_q - 1))
        q = questions[q_idx]
        opts = q.get("options", [])

        st.progress((q_idx + 1) / total_q)
        st.markdown(
            f'<div class="question-box"><b>Q{q_idx + 1}. {q["question"]}</b></div>',
            unsafe_allow_html=True,
        )

        saved_choice = st.session_state.exam_answers.get(q_idx)
        saved_index = opts.index(saved_choice) if saved_choice in opts else None

        choice = st.radio(
            "Choose an option",
            options=opts,
            index=saved_index,
            key=f"exam_radio_{test['id']}_{q_idx}",
            label_visibility="collapsed",
        )
        if choice is not None:
            st.session_state.exam_answers[q_idx] = choice

        nav1, nav2, nav3, nav4 = st.columns([1, 1, 1, 1.4])
        with nav1:
            if st.button("⬅️ Previous", disabled=(q_idx == 0), use_container_width=True):
                st.session_state.exam_q_idx = q_idx - 1
                st.rerun()
        with nav2:
            if st.button("Next ➡️", disabled=(q_idx >= total_q - 1), use_container_width=True):
                st.session_state.exam_q_idx = q_idx + 1
                st.rerun()
        with nav3:
            if st.button("Cancel Test", use_container_width=True):
                st.session_state.active_test = None
                st.session_state.exam_answers = {}
                st.session_state.exam_q_idx = 0
                st.session_state.exam_start_ts = None
                st.rerun()
        with nav4:
            if st.button("✅ Submit Test", type="primary", use_container_width=True):
                finalize_student_exam(user, test, questions, st.session_state.exam_answers)

        time.sleep(1)
        st.rerun()

    else:
        if "last_result" in st.session_state:
            res = st.session_state.last_result
            banner_cls = "result-banner-pass" if res["status"] == "PASS" else "result-banner-fail"
            st.markdown(
                f"""
            <div class="{banner_cls}">
                <h2>🎉 Test Completed: {res['title']}</h2>
                <h3>Score: {res['score']} / {res['total']} ({res['pct']:.1f}%) — {res['status']}</h3>
            </div>
            """,
                unsafe_allow_html=True,
            )
            if res["email_sent"]:
                st.success(f"📧 Your official Result Card has been emailed to **{user['email']}**!")

            rc1, rc2 = st.columns([1, 1])
            with rc1:
                st.download_button(
                    "📄 Download Official PDF Result Card",
                    data=res["pdf"],
                    file_name=f"Result_Card_{user['student_no']}.pdf",
                    mime="application/pdf",
                    type="primary",
                    use_container_width=True,
                )
            with rc2:
                if st.button("Dismiss Banner", use_container_width=True):
                    del st.session_state["last_result"]
                    st.rerun()
            st.divider()

        st_tabs = st.tabs(["📚 Available Tests", "🏆 My Results & Result Cards"])

        with st_tabs[0]:
            conn = get_conn()
            avail_df = pd.read_sql(
                """
                SELECT t.id, t.title, COALESCE(c.name, 'General') as category_name,
                       t.description, COALESCE(t.duration_mins, 15) as duration_mins,
                       t.pass_percentage, t.questions_json
                FROM tests t LEFT JOIN categories c ON t.category_id = c.id
                ORDER BY t.id DESC
            """,
                conn,
            )
            conn.close()

            if avail_df.empty:
                st.info("No tests have been published yet. Check back later!")
            else:
                categories = ["All"] + sorted(avail_df["category_name"].unique().tolist())
                filt = st.selectbox("Filter by Category", categories)
                if filt != "All":
                    avail_df = avail_df[avail_df["category_name"] == filt]

                for _, row in avail_df.iterrows():
                    with st.container(border=True):
                        c1, c2 = st.columns([3, 1])
                        with c1:
                            st.markdown(f"### {row['title']}")
                            st.caption(
                                f"Category: **{row['category_name']}** | Time Limit: **{row['duration_mins']} mins** | Passing: **{row['pass_percentage']}%** | Questions: **{len(json.loads(row['questions_json']))}**"
                            )
                            st.write(row["description"])
                        with c2:
                            st.write("")
                            if st.button("Start Test ▶️", key=f"start_{row['id']}", type="primary", use_container_width=True):
                                st.session_state.active_test = row.to_dict()
                                st.session_state.exam_answers = {}
                                st.session_state.exam_q_idx = 0
                                st.session_state.exam_start_ts = time.time()
                                st.rerun()

        with st_tabs[1]:
            conn = get_conn()
            my_res = pd.read_sql(
                """
                SELECT test_title, category_name, score, total_questions, percentage, status, submitted_at
                FROM results WHERE student_id = ? ORDER BY submitted_at DESC
            """,
                conn,
                params=(user["id"],),
            )
            conn.close()

            if my_res.empty:
                st.info("You haven't attempted any tests yet.")
            else:
                st.dataframe(my_res, use_container_width=True, hide_index=True)
                for idx, r in my_res.iterrows():
                    pdf_b = generate_result_pdf(
                        user["full_name"],
                        user["student_no"],
                        user["email"],
                        r["test_title"],
                        r["category_name"],
                        r["score"],
                        r["total_questions"],
                        r["percentage"],
                        r["status"],
                        r["submitted_at"],
                    )
                    st.download_button(
                        f"📄 Download Result Card: {r['test_title']} ({r['submitted_at'][:10]})",
                        data=pdf_b,
                        file_name=f"Result_{user['student_no']}_{idx}.pdf",
                        mime="application/pdf",
                        key=f"dl_{idx}",
                    )
