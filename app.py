import os
import re
import sys
import json
import time
import random
import signal
import tempfile
import subprocess
import contextlib
from io import BytesIO, StringIO
from datetime import datetime, timezone, date
from functools import wraps
from flask import (
    Flask,
    render_template,
    request,
    redirect,
    url_for,
    session,
    flash,
    jsonify,
    send_file,
    send_from_directory,
)
from werkzeug.security import generate_password_hash, check_password_hash
from pydantic import BaseModel, Field
from google import genai
from pypdf import PdfReader
from docx import Document
from pptx import Presentation
from openpyxl import Workbook
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import cm
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, HRFlowable

DATABASE_URL = os.environ.get("DATABASE_URL", "")
USE_POSTGRES = DATABASE_URL.startswith("postgres")

if USE_POSTGRES:
    import psycopg2
    import psycopg2.extras
    if DATABASE_URL.startswith("postgres://"):
        DATABASE_URL = DATABASE_URL.replace("postgres://", "postgresql://", 1)
    DBIntegrityError = psycopg2.IntegrityError
else:
    import sqlite3
    DBIntegrityError = sqlite3.IntegrityError

app = Flask(__name__)
app.secret_key = os.environ.get("SECRET_KEY", "change-this-in-production")

ai_client = genai.Client(api_key=os.environ.get("GEMINI_API_KEY"))

MAX_EXAM_VIOLATIONS = 3
EXAM_GRACE_SECONDS = 15

CLASS_LEVELS = [
    "FORM ONE",
    "FORM TWO",
    "FORM THREE",
    "FORM FOUR",
    "FORM FIVE",
    "FORM SIX",
]

SUBJECT_CHOICES = [
    "COMPUTER SCIENCE",
    "INFORMATION AND COMPUTER STUDIES",
    "MATHEMATICS",
    "ADDITIONAL MATHS",
    "PHYSICS",
    "CHEMISTRY",
    "BIOLOGY",
    "GEOGRAPHY",
    "ENGLISH LANGUAGE",
    "HISTORY",
    "ECONOMICS",
    "HTM",
    "ACCOUNT",
    "BST",
    "ACADEMIC COMMUNICATION",
]

SUPPORTED_CODE_LANGUAGES = ("python", "cpp", "java", "javascript", "html")

DEFAULT_CODE_TEMPLATES = {
    "python": "name = input('Enter name: ')\nprint('Hello,', name)\n",
    "cpp": "#include <iostream>\n#include <string>\nusing namespace std;\n\nint main() {\n    string name;\n    if (getline(cin, name)) {\n        cout << \"Hello, \" << name << endl;\n    }\n    return 0;\n}\n",
    "java": "import java.util.Scanner;\n\npublic class Main {\n    public static void main(String[] args) {\n        Scanner sc = new Scanner(System.in);\n        if (sc.hasNextLine()) {\n            String name = sc.nextLine();\n            System.out.println(\"Hello, \" + name);\n        }\n        sc.close();\n    }\n}\n",
    "javascript": "const fs = require('fs');\nconst input = fs.readFileSync(0, 'utf8').trim();\nconsole.log('Hello,', input || 'Student');\n",
    "html": "<!-- HTML -->\n<div class='box'>\n  <h2>Hello from Code Lab</h2>\n  <p id='msg'>Live HTML + CSS + JS</p>\n  <button type='button' id='btn'>Click Me</button>\n</div>\n\n<style>\n.box { font-family: Arial, sans-serif; padding: 16px; border: 1px solid #cbd5e1; border-radius: 8px; }\nh2 { color: #0f294a; margin-top: 0; }\nbutton { padding: 8px 14px; background: #0369a1; color: #fff; border: none; border-radius: 6px; cursor: pointer; }\n</style>\n\n<script>\ndocument.getElementById('btn').addEventListener('click', function () {\n  const text = 'Button clicked at ' + new Date().toLocaleTimeString();\n  document.getElementById('msg').textContent = text;\n  console.log(text);\n});\n<\\/script>\n",
}


class ExamQuestionItem(BaseModel):
    question_type: str = Field(
        default="mcq",
        description="Use 'code' when asking the student to write a program/code snippet; otherwise use 'mcq'."
    )
    code_language: str | None = Field(
        default="python",
        description="For 'code' questions, set to 'python' or 'cpp'. For 'mcq' questions, set to null."
    )
    starter_code: str | None = Field(
        default=None,
        description="Optional starter template code for 'code' questions. Set to null for 'mcq' questions."
    )
    question_text: str = Field(
        description="Clear academic question text. Use LaTeX like $x^2 + 2x + 1 = 0$ or $$\\frac{a}{b}$$ for math equations when needed."
    )
    diagram_svg: str | None = Field(
        default=None,
        description="Optional valid inline <svg viewBox='0 0 500 220' width='100%' style='max-width:520px;height:auto;' xmlns='http://www.w3.org/2000/svg'>...</svg> diagram when needed. Otherwise null."
    )
    option_a: str = Field(default="", description="For 'mcq': Option A text without 'A.' prefix. For 'code': leave empty string ''.")
    option_b: str = Field(default="", description="For 'mcq': Option B text without 'B.' prefix. For 'code': leave empty string ''.")
    option_c: str = Field(default="", description="For 'mcq': Option C text without 'C.' prefix. For 'code': leave empty string ''.")
    option_d: str = Field(default="", description="For 'mcq': Option D text without 'D.' prefix. For 'code': leave empty string ''.")
    correct_option: str = Field(default="", description="For 'mcq': A, B, C, or D. For 'code': expected key logic/output summary or 'CODE'.")


class GeneratedExamPaper(BaseModel):
    questions: list[ExamQuestionItem]


def strip_null_bytes(value: str | None) -> str:
    if not value:
        return ""
    return value.replace("\x00", "").replace("\u0000", "")


def sanitize_svg(svg_str: str | None) -> str | None:
    if not svg_str:
        return None
    cleaned = strip_null_bytes(svg_str).strip()
    cleaned = re.sub(r"^```(?:svg|xml|html)?\s*", "", cleaned, flags=re.IGNORECASE)
    cleaned = re.sub(r"\s*```$", "", cleaned)
    cleaned = re.sub(r"<script\b[^>]*>.*?</script>", "", cleaned, flags=re.IGNORECASE | re.DOTALL)
    cleaned = re.sub(r"\son\w+\s*=\s*(['\"]).*?\1", "", cleaned, flags=re.IGNORECASE)
    match = re.search(r"<svg\b[^>]*>.*?</svg>", cleaned, flags=re.IGNORECASE | re.DOTALL)
    return match.group(0) if match else None


def normalize_level(value: str) -> str:
    cleaned = re.sub(r"[-_]+", " ", strip_null_bytes(value).strip().upper())
    return re.sub(r"\s+", " ", cleaned)


def normalize_subject(value: str) -> str:
    return re.sub(r"\s+", " ", strip_null_bytes(value).strip().upper())


def parse_teacher_levels(raw_value: str) -> list[str]:
    if not raw_value:
        return []
    parts = [normalize_level(p) for p in re.split(r"[,;|]+", raw_value) if normalize_level(p)]
    valid = []
    for item in parts:
        if item in CLASS_LEVELS and item not in valid:
            valid.append(item)
    return valid


def parse_teacher_subjects(raw_value: str) -> list[str]:
    if not raw_value:
        return []
    parts = [normalize_subject(p) for p in re.split(r"[,;|]+", raw_value) if normalize_subject(p)]
    subjects = []
    for item in parts:
        if item not in subjects:
            subjects.append(item)
    return subjects


def student_matches_teacher_levels(student_levels_raw: str | None, teacher_levels: list[str]) -> bool:
    if not student_levels_raw or not teacher_levels:
        return False
    student_levels = {
        normalize_level(p)
        for p in re.split(r"[,;|]+", student_levels_raw)
        if normalize_level(p)
    }
    return any(lvl in student_levels for lvl in teacher_levels)


def get_teacher_available_levels(conn, teacher_id: int) -> list[str]:
    teacher_user = query_one(conn, "SELECT class_levels FROM users WHERE id = ?", (teacher_id,))
    raw_levels = ""
    if teacher_user:
        raw_levels = (teacher_user["class_levels"] if "class_levels" in teacher_user.keys() and teacher_user["class_levels"] else "") or ""
    if not raw_levels:
        raw_levels = session.get("class_levels", "") or ""
    teacher_levels = parse_teacher_levels(raw_levels)
    return teacher_levels if teacher_levels else CLASS_LEVELS


def calc_percentage(score, total_marks) -> float:
    if not total_marks or int(total_marks) <= 0:
        return 0.0
    return round((float(score) / float(total_marks)) * 100.0, 1)


def _strip_latex_for_pdf(text: str) -> str:
    cleaned = strip_null_bytes(text or "")
    cleaned = cleaned.replace("$$", "").replace("$", "")
    return cleaned.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def parse_iso_date(val: str | None) -> date | None:
    if not val:
        return None
    s = strip_null_bytes(str(val)).strip()[:10]
    try:
        return datetime.strptime(s, "%Y-%m-%d").date()
    except ValueError:
        return None


def evaluate_exam_window_and_access(exam_row, access_row, today_d: date | None = None) -> dict:
    if today_d is None:
        today_d = datetime.now().date()

    start_str = strip_null_bytes((exam_row["start_date"] if "start_date" in exam_row.keys() else "") or "").strip()
    end_str = strip_null_bytes((exam_row["end_date"] if "end_date" in exam_row.keys() else "") or "").strip()

    start_d = parse_iso_date(start_str)
    end_d = parse_iso_date(end_str)

    out_of_date = False
    if start_d and today_d < start_d:
        out_of_date = True
    if end_d and today_d > end_d:
        out_of_date = True

    is_activated = bool(access_row and int(access_row["is_activated"] or 0) == 1)
    requested_activation = bool(access_row and int(access_row["requested_activation"] or 0) == 1)

    can_start = (not out_of_date) or is_activated

    if is_activated and out_of_date:
        status_label = "Activated by Teacher"
    elif out_of_date:
        status_label = "Out of Date"
    else:
        status_label = "Available"

    return {
        "start_date": start_str or "—",
        "end_date": end_str or "—",
        "is_out_of_date": out_of_date,
        "is_activated": is_activated,
        "requested_activation": requested_activation,
        "can_start": can_start,
        "status_label": status_label,
    }


def enforce_exam_time_limit(started_at_ts, duration_minutes) -> bool:
    if not started_at_ts or not duration_minutes:
        return True
    elapsed = time.time() - int(started_at_ts)
    allowed = (int(duration_minutes) * 60) + EXAM_GRACE_SECONDS
    return elapsed <= allowed


def get_db():
    if USE_POSTGRES:
        return psycopg2.connect(DATABASE_URL)
    conn = sqlite3.connect("subject_exams.db")
    conn.row_factory = sqlite3.Row
    return conn


def query_all(conn, sql, params=()):
    if USE_POSTGRES:
        sql_pg = sql.replace("?", "%s")
        with conn.cursor(cursor_factory=psycopg2.extras.RealDictCursor) as cur:
            cur.execute(sql_pg, params)
            return cur.fetchall()
    return conn.execute(sql, params).fetchall()


def query_one(conn, sql, params=()):
    rows = query_all(conn, sql, params)
    return rows[0] if rows else None


def execute_sql(conn, sql, params=()):
    if USE_POSTGRES:
        sql_pg = sql.replace("?", "%s")
        with conn.cursor() as cur:
            cur.execute(sql_pg, params)
    else:
        conn.execute(sql, params)


def init_live_tables(conn):
    if USE_POSTGRES:
        with conn.cursor() as cur:
            cur.execute("""
                CREATE TABLE IF NOT EXISTS code_workspaces (
                    id SERIAL PRIMARY KEY,
                    user_id INTEGER UNIQUE NOT NULL REFERENCES users(id),
                    language TEXT NOT NULL DEFAULT 'python',
                    code_content TEXT NOT NULL DEFAULT '',
                    stdin_input TEXT NOT NULL DEFAULT '',
                    last_output TEXT NOT NULL DEFAULT '',
                    updated_at TEXT NOT NULL
                );
                CREATE TABLE IF NOT EXISTS live_exam_progress (
                    id SERIAL PRIMARY KEY,
                    exam_id INTEGER NOT NULL REFERENCES exams(id),
                    student_id INTEGER NOT NULL REFERENCES users(id),
                    answers_json TEXT NOT NULL DEFAULT '{}',
                    answered_count INTEGER NOT NULL DEFAULT 0,
                    status TEXT NOT NULL DEFAULT 'in_progress',
                    violations_count INTEGER NOT NULL DEFAULT 0,
                    violation_log TEXT NOT NULL DEFAULT '',
                    updated_at TEXT NOT NULL,
                    UNIQUE(exam_id, student_id)
                );
                CREATE TABLE IF NOT EXISTS exam_access_requests (
                    id SERIAL PRIMARY KEY,
                    exam_id INTEGER NOT NULL REFERENCES exams(id),
                    student_id INTEGER NOT NULL REFERENCES users(id),
                    requested_activation INTEGER NOT NULL DEFAULT 0,
                    is_activated INTEGER NOT NULL DEFAULT 0,
                    requested_at TEXT DEFAULT '',
                    activated_at TEXT DEFAULT '',
                    UNIQUE(exam_id, student_id)
                );
            """)
            cur.execute("ALTER TABLE code_workspaces ADD COLUMN IF NOT EXISTS stdin_input TEXT NOT NULL DEFAULT ''")
            cur.execute("ALTER TABLE live_exam_progress ADD COLUMN IF NOT EXISTS violations_count INTEGER NOT NULL DEFAULT 0")
            cur.execute("ALTER TABLE live_exam_progress ADD COLUMN IF NOT EXISTS violation_log TEXT NOT NULL DEFAULT ''")
    else:
        cur = conn.cursor()
        cur.executescript("""
            CREATE TABLE IF NOT EXISTS code_workspaces (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                user_id INTEGER UNIQUE NOT NULL,
                language TEXT NOT NULL DEFAULT 'python',
                code_content TEXT NOT NULL DEFAULT '',
                stdin_input TEXT NOT NULL DEFAULT '',
                last_output TEXT NOT NULL DEFAULT '',
                updated_at TEXT NOT NULL,
                FOREIGN KEY (user_id) REFERENCES users(id)
            );
            CREATE TABLE IF NOT EXISTS live_exam_progress (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                exam_id INTEGER NOT NULL,
                student_id INTEGER NOT NULL,
                answers_json TEXT NOT NULL DEFAULT '{}',
                answered_count INTEGER NOT NULL DEFAULT 0,
                status TEXT NOT NULL DEFAULT 'in_progress',
                violations_count INTEGER NOT NULL DEFAULT 0,
                violation_log TEXT NOT NULL DEFAULT '',
                updated_at TEXT NOT NULL,
                UNIQUE(exam_id, student_id),
                FOREIGN KEY (exam_id) REFERENCES exams(id),
                FOREIGN KEY (student_id) REFERENCES users(id)
            );
            CREATE TABLE IF NOT EXISTS exam_access_requests (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                exam_id INTEGER NOT NULL,
                student_id INTEGER NOT NULL,
                requested_activation INTEGER NOT NULL DEFAULT 0,
                is_activated INTEGER NOT NULL DEFAULT 0,
                requested_at TEXT DEFAULT '',
                activated_at TEXT DEFAULT '',
                UNIQUE(exam_id, student_id),
                FOREIGN KEY (exam_id) REFERENCES exams(id),
                FOREIGN KEY (student_id) REFERENCES users(id)
            );
        """)
        cw_cols = [row[1] for row in cur.execute("PRAGMA table_info(code_workspaces)").fetchall()]
        if "stdin_input" not in cw_cols:
            cur.execute("ALTER TABLE code_workspaces ADD COLUMN stdin_input TEXT NOT NULL DEFAULT ''")

        lep_cols = [row[1] for row in cur.execute("PRAGMA table_info(live_exam_progress)").fetchall()]
        if "violations_count" not in lep_cols:
            cur.execute("ALTER TABLE live_exam_progress ADD COLUMN violations_count INTEGER NOT NULL DEFAULT 0")
        if "violation_log" not in lep_cols:
            cur.execute("ALTER TABLE live_exam_progress ADD COLUMN violation_log TEXT NOT NULL DEFAULT ''")


def init_db():
    conn = get_db()
    try:
        today_iso = datetime.now().strftime("%Y-%m-%d")
        if USE_POSTGRES:
            with conn.cursor() as cur:
                cur.execute(f"""
                    CREATE TABLE IF NOT EXISTS users (
                        id SERIAL PRIMARY KEY,
                        full_name TEXT NOT NULL,
                        email TEXT UNIQUE NOT NULL,
                        password_hash TEXT NOT NULL,
                        plain_password TEXT DEFAULT '',
                        role TEXT NOT NULL CHECK(role IN ('teacher', 'student')),
                        school_campus TEXT DEFAULT 'FEZA GIRLS''',
                        subject_or_class TEXT DEFAULT 'COMPUTER SCIENCE',
                        class_levels TEXT DEFAULT 'FORM SIX'
                    );
                    CREATE TABLE IF NOT EXISTS exams (
                        id SERIAL PRIMARY KEY,
                        teacher_id INTEGER NOT NULL REFERENCES users(id),
                        title TEXT NOT NULL,
                        subject TEXT NOT NULL,
                        level TEXT NOT NULL,
                        duration_minutes INTEGER NOT NULL,
                        num_questions INTEGER NOT NULL,
                        distribution_mode TEXT NOT NULL CHECK(distribution_mode IN ('same', 'different')),
                        start_date TEXT DEFAULT '{today_iso}',
                        end_date TEXT DEFAULT '2099-12-31',
                        exam_prompt TEXT DEFAULT '',
                        source_notes TEXT NOT NULL,
                        shared_questions_json TEXT,
                        created_at TEXT NOT NULL
                    );
                    CREATE TABLE IF NOT EXISTS student_exam_variants (
                        id SERIAL PRIMARY KEY,
                        exam_id INTEGER NOT NULL REFERENCES exams(id),
                        student_id INTEGER NOT NULL REFERENCES users(id),
                        questions_json TEXT NOT NULL,
                        UNIQUE(exam_id, student_id)
                    );
                    CREATE TABLE IF NOT EXISTS exam_sessions (
                        id SERIAL PRIMARY KEY,
                        exam_id INTEGER NOT NULL REFERENCES exams(id),
                        student_id INTEGER NOT NULL REFERENCES users(id),
                        started_at_ts BIGINT NOT NULL,
                        UNIQUE(exam_id, student_id)
                    );
                    CREATE TABLE IF NOT EXISTS submissions (
                        id SERIAL PRIMARY KEY,
                        exam_id INTEGER NOT NULL REFERENCES exams(id),
                        student_id INTEGER NOT NULL REFERENCES users(id),
                        score INTEGER NOT NULL,
                        total_marks INTEGER NOT NULL,
                        answers_json TEXT NOT NULL,
                        submitted_at TEXT NOT NULL,
                        UNIQUE(exam_id, student_id)
                    );
                """)
                cur.execute("ALTER TABLE users ADD COLUMN IF NOT EXISTS class_levels TEXT DEFAULT 'FORM SIX'")
                cur.execute("ALTER TABLE users ADD COLUMN IF NOT EXISTS plain_password TEXT DEFAULT ''")
                cur.execute("ALTER TABLE exams ADD COLUMN IF NOT EXISTS exam_prompt TEXT DEFAULT ''")
                cur.execute(f"ALTER TABLE exams ADD COLUMN IF NOT EXISTS start_date TEXT DEFAULT '{today_iso}'")
                cur.execute("ALTER TABLE exams ADD COLUMN IF NOT EXISTS end_date TEXT DEFAULT '2099-12-31'")
        else:
            cur = conn.cursor()
            cur.executescript(f"""
                CREATE TABLE IF NOT EXISTS users (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    full_name TEXT NOT NULL,
                    email TEXT UNIQUE NOT NULL,
                    password_hash TEXT NOT NULL,
                    plain_password TEXT DEFAULT '',
                    role TEXT NOT NULL CHECK(role IN ('teacher', 'student')),
                    school_campus TEXT DEFAULT 'FEZA GIRLS''',
                    subject_or_class TEXT DEFAULT 'COMPUTER SCIENCE',
                    class_levels TEXT DEFAULT 'FORM SIX'
                );
                CREATE TABLE IF NOT EXISTS exams (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    teacher_id INTEGER NOT NULL,
                    title TEXT NOT NULL,
                    subject TEXT NOT NULL,
                    level TEXT NOT NULL,
                    duration_minutes INTEGER NOT NULL,
                    num_questions INTEGER NOT NULL,
                    distribution_mode TEXT NOT NULL CHECK(distribution_mode IN ('same', 'different')),
                    start_date TEXT DEFAULT '{today_iso}',
                    end_date TEXT DEFAULT '2099-12-31',
                    exam_prompt TEXT DEFAULT '',
                    source_notes TEXT NOT NULL,
                    shared_questions_json TEXT,
                    created_at TEXT NOT NULL,
                    FOREIGN KEY (teacher_id) REFERENCES users(id)
                );
                CREATE TABLE IF NOT EXISTS student_exam_variants (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    exam_id INTEGER NOT NULL,
                    student_id INTEGER NOT NULL,
                    questions_json TEXT NOT NULL,
                    UNIQUE(exam_id, student_id),
                    FOREIGN KEY (exam_id) REFERENCES exams(id),
                    FOREIGN KEY (student_id) REFERENCES users(id)
                );
                CREATE TABLE IF NOT EXISTS exam_sessions (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    exam_id INTEGER NOT NULL,
                    student_id INTEGER NOT NULL,
                    started_at_ts INTEGER NOT NULL,
                    UNIQUE(exam_id, student_id),
                    FOREIGN KEY (exam_id) REFERENCES exams(id),
                    FOREIGN KEY (student_id) REFERENCES users(id)
                );
                CREATE TABLE IF NOT EXISTS submissions (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    exam_id INTEGER NOT NULL,
                    student_id INTEGER NOT NULL,
                    score INTEGER NOT NULL,
                    total_marks INTEGER NOT NULL,
                    answers_json TEXT NOT NULL,
                    submitted_at TEXT NOT NULL,
                    UNIQUE(exam_id, student_id),
                    FOREIGN KEY (exam_id) REFERENCES exams(id),
                    FOREIGN KEY (student_id) REFERENCES users(id)
                );
            """)
            user_cols = [row[1] for row in cur.execute("PRAGMA table_info(users)").fetchall()]
            if "class_levels" not in user_cols:
                cur.execute("ALTER TABLE users ADD COLUMN class_levels TEXT DEFAULT 'FORM SIX'")
            if "plain_password" not in user_cols:
                cur.execute("ALTER TABLE users ADD COLUMN plain_password TEXT DEFAULT ''")

            exam_cols = [row[1] for row in cur.execute("PRAGMA table_info(exams)").fetchall()]
            if "exam_prompt" not in exam_cols:
                cur.execute("ALTER TABLE exams ADD COLUMN exam_prompt TEXT DEFAULT ''")
            if "start_date" not in exam_cols:
                cur.execute(f"ALTER TABLE exams ADD COLUMN start_date TEXT DEFAULT '{today_iso}'")
            if "end_date" not in exam_cols:
                cur.execute("ALTER TABLE exams ADD COLUMN end_date TEXT DEFAULT '2099-12-31'")

        init_live_tables(conn)
        conn.commit()
    finally:
        conn.close()


_db_initialized = False


@app.before_request
def ensure_tables():
    global _db_initialized
    if not _db_initialized:
        init_db()
        _db_initialized = True


def login_required(role=None):
    def decorator(fn):
        @wraps(fn)
        def wrapper(*args, **kwargs):
            if "user_id" not in session:
                return redirect(url_for("login"))
            if role and session.get("role") != role:
                flash("Unauthorized access for your account role.", "error")
                return redirect(url_for("index"))
            return fn(*args, **kwargs)
        return wrapper
    return decorator


def extract_text_from_upload(file_storage) -> str:
    if not file_storage or not file_storage.filename:
        return ""

    filename = file_storage.filename.lower()
    raw_bytes = file_storage.read()
    if not raw_bytes:
        return ""

    if filename.endswith(".pdf"):
        reader = PdfReader(BytesIO(raw_bytes))
        pages = []
        for idx, page in enumerate(reader.pages, start=1):
            text = strip_null_bytes(page.extract_text() or "").strip()
            if text:
                pages.append(f"--- PDF Page {idx} ---\n{text}")
        return strip_null_bytes("\n\n".join(pages))

    if filename.endswith(".docx"):
        doc = Document(BytesIO(raw_bytes))
        parts = [strip_null_bytes(p.text).strip() for p in doc.paragraphs if strip_null_bytes(p.text).strip()]
        for table in doc.tables:
            for row in table.rows:
                row_vals = [strip_null_bytes(cell.text).strip() for cell in row.cells if strip_null_bytes(cell.text).strip()]
                if row_vals:
                    parts.append(" | ".join(row_vals))
        return strip_null_bytes("\n".join(parts))

    if filename.endswith(".pptx"):
        prs = Presentation(BytesIO(raw_bytes))
        slides = []
        for slide_idx, slide in enumerate(prs.slides, start=1):
            slide_lines = []
            for shape in slide.shapes:
                if shape.has_text_frame:
                    txt = strip_null_bytes(shape.text_frame.text).strip()
                    if txt:
                        slide_lines.append(txt)
                if shape.has_table:
                    for row in shape.table.rows:
                        row_vals = [strip_null_bytes(cell.text).strip() for cell in row.cells if strip_null_bytes(cell.text).strip()]
                        if row_vals:
                            slide_lines.append(" | ".join(row_vals))
            if slide_lines:
                slides.append(f"--- Slide {slide_idx} ---\n" + "\n".join(slide_lines))
        return strip_null_bytes("\n\n".join(slides))

    raise ValueError("Unsupported file format. Please upload a .pptx, .docx, or .pdf file.")


def generate_questions_with_ai(
    notes: str,
    subject: str,
    level: str,
    count: int,
    exam_prompt: str = "",
    variant_seed: str = "",
) -> list[dict]:
    trimmed_notes = strip_null_bytes(notes)[:12000]
    cleaned_prompt = strip_null_bytes(exam_prompt).strip()

    prompt = (
        f"You are an expert secondary school examiner writing strictly for the subject '{subject}' "
        f"at the '{level}' class level.\n"
        f"Generate exactly {count} high-quality exam questions specifically assessing '{subject}' concepts.\n"
        f"Teacher Custom Exam Instructions:\n"
        f"{cleaned_prompt if cleaned_prompt else 'Create balanced questions based on the provided material.'}\n\n"
        f"Rules:\n"
        f"1. When the teacher asks students to write code or a program, set `question_type` to 'code', "
        f"set `code_language` to 'python' or 'cpp', provide helpful `starter_code`, and leave `option_a`, "
        f"`option_b`, `option_c`, `option_d` as empty strings '' (NO multiple-choice options for coding questions).\n"
        f"2. For non-coding questions, set `question_type` to 'mcq', set `code_language` to null, "
        f"set `starter_code` to null, and provide 4 distinct options (A, B, C, D) with `correct_option` in ('A','B','C','D').\n"
        f"3. Whenever a question involves a diagram requested by the teacher, provide a clean inline <svg> "
        f"in `diagram_svg`; otherwise set `diagram_svg` to null.\n"
        f"4. Format math equations using LaTeX ($...$ or $$...$$).\n"
        f"5. Do NOT include any student's name inside question text or options.\n"
        f"6. {variant_seed}\n\n"
        f"TEACHER NOTES / SOURCE MATERIAL:\n{trimmed_notes if trimmed_notes else 'Use standard syllabus knowledge and the teacher prompt above.'}"
    )

    last_error = None
    for attempt in range(5):
        try:
            response = ai_client.models.generate_content(
                model="gemini-3.5-flash-lite",
                contents=prompt,
                config={
                    "response_mime_type": "application/json",
                    "response_schema": GeneratedExamPaper.model_json_schema(),
                    "temperature": 0.75 if variant_seed else 0.45,
                },
            )
            parsed = GeneratedExamPaper.model_validate_json(strip_null_bytes(response.text))
            items = []
            for q in parsed.questions[:count]:
                d = q.model_dump()
                for k, v in d.items():
                    if isinstance(v, str):
                        d[k] = strip_null_bytes(v)
                qtype = (d.get("question_type") or "mcq").strip().lower()
                d["question_type"] = "code" if qtype == "code" else "mcq"
                if d["question_type"] == "code":
                    lang = (d.get("code_language") or "python").strip().lower()
                    d["code_language"] = "cpp" if lang in ("cpp", "c++") else "python"
                    d["option_a"] = ""
                    d["option_b"] = ""
                    d["option_c"] = ""
                    d["option_d"] = ""
                    if not d.get("correct_option"):
                        d["correct_option"] = "CODE"
                else:
                    d["code_language"] = None
                    d["starter_code"] = None
                d["diagram_svg"] = sanitize_svg(d.get("diagram_svg"))
                items.append(d)
            return items
        except Exception as exc:
            last_error = exc
            err_str = str(exc)
            is_transient = (
                "503" in err_str
                or "UNAVAILABLE" in err_str
                or "429" in err_str
                or "RESOURCE_EXHAUSTED" in err_str
                or "500" in err_str
                or "INTERNAL" in err_str
            )
            if is_transient and attempt < 4:
                sleep_seconds = min(12, (2 ** attempt) + random.uniform(0.5, 2.0))
                time.sleep(sleep_seconds)
                continue
            raise

    raise last_error


def execute_python_snippet(code_text: str, stdin_data: str = "", stdin_input: str = "") -> str:
    cleaned = strip_null_bytes(code_text)
    cleaned_stdin = strip_null_bytes(stdin_input if stdin_input else stdin_data)
    if len(cleaned) > 15000:
        return "Error: Code exceeds maximum length of 15,000 characters."

    stdout_buf = []
    stderr_buf = []

    class _Writer:
        def __init__(self, target):
            self.target = target

        def write(self, s):
            if s:
                self.target.append(strip_null_bytes(str(s)))

        def flush(self):
            pass

    safe_builtins = {
        "abs": abs, "all": all, "any": any, "bin": bin, "bool": bool,
        "chr": chr, "dict": dict, "divmod": divmod, "enumerate": enumerate,
        "filter": filter, "float": float, "format": format, "hex": hex,
        "input": input, "int": int, "isinstance": isinstance, "len": len,
        "list": list, "map": map, "max": max, "min": min, "oct": oct,
        "ord": ord, "pow": pow, "print": print, "range": range, "repr": repr,
        "reversed": reversed, "round": round, "set": set, "slice": slice,
        "sorted": sorted, "str": str, "sum": sum, "tuple": tuple, "zip": zip,
        "__import__": __import__,
    }
    exec_globals = {"__builtins__": safe_builtins}

    def _timeout_handler(signum, frame):
        raise TimeoutError("Code execution timed out after 3 seconds.")

    alarm_set = False
    orig_stdin = sys.stdin
    sys.stdin = StringIO(cleaned_stdin)
    try:
        try:
            if hasattr(signal, "SIGALRM"):
                signal.signal(signal.SIGALRM, _timeout_handler)
                signal.alarm(3)
                alarm_set = True
        except (ValueError, AttributeError):
            alarm_set = False

        with contextlib.redirect_stdout(_Writer(stdout_buf)), contextlib.redirect_stderr(_Writer(stderr_buf)):
            exec(cleaned, exec_globals, {})
    except Exception as exc:
        stderr_buf.append(f"{type(exc).__name__}: {strip_null_bytes(str(exc))}")
    finally:
        sys.stdin = orig_stdin
        if alarm_set:
            try:
                signal.alarm(0)
            except (ValueError, AttributeError):
                pass

    out_str = "".join(stdout_buf).strip()
    err_str = "".join(stderr_buf).strip()
    combined = []
    if out_str:
        combined.append(out_str)
    if err_str:
        combined.append(f"[Stderr]\n{err_str}")
    return "\n\n".join(combined) if combined else "(Program finished with no output)"


def execute_cpp_snippet(code_text: str, stdin_data: str = "", stdin_input: str = "") -> str:
    cleaned = strip_null_bytes(code_text)
    cleaned_stdin = strip_null_bytes(stdin_input if stdin_input else stdin_data)
    if len(cleaned) > 15000:
        return "Error: Code exceeds maximum length of 15,000 characters."

    try:
        with tempfile.TemporaryDirectory() as tmpdir:
            src_path = os.path.join(tmpdir, "main.cpp")
            bin_name = "main.exe" if os.name == "nt" else "main"
            bin_path = os.path.join(tmpdir, bin_name)

            with open(src_path, "w", encoding="utf-8") as f:
                f.write(cleaned)

            compile_proc = subprocess.run(
                ["g++", "-std=c++17", "-O2", src_path, "-o", bin_path],
                capture_output=True,
                text=True,
                timeout=8,
            )
            if compile_proc.returncode != 0:
                err_msg = strip_null_bytes(compile_proc.stderr or compile_proc.stdout).strip()
                return f"[Compilation Error]\n{err_msg}"

            run_proc = subprocess.run(
                [bin_path],
                input=cleaned_stdin,
                capture_output=True,
                text=True,
                timeout=4,
            )
            out_str = strip_null_bytes(run_proc.stdout).strip()
            err_str = strip_null_bytes(run_proc.stderr).strip()
            parts = []
            if out_str:
                parts.append(out_str)
            if err_str:
                parts.append(f"[Stderr]\n{err_str}")
            return "\n\n".join(parts) if parts else "(Program finished with no output)"
    except FileNotFoundError:
        return "Error: C++ compiler (g++) is not installed on this server/workstation."
    except subprocess.TimeoutExpired:
        return "Error: C++ compilation or execution timed out."
    except Exception as exc:
        return f"Error running C++ code: {strip_null_bytes(str(exc))}"


def execute_java_snippet(code_text: str, stdin_input: str = "") -> str:
    cleaned = strip_null_bytes(code_text)
    cleaned_stdin = strip_null_bytes(stdin_input)
    if len(cleaned) > 15000:
        return "Error: Code exceeds maximum length of 15,000 characters."

    try:
        with tempfile.TemporaryDirectory() as tmpdir:
            class_match = re.search(r"public\s+class\s+([A-Za-z_][A-Za-z0-9_]*)", cleaned)
            class_name = class_match.group(1) if class_match else "Main"
            if not class_match:
                cleaned = f"public class Main {{\n{cleaned}\n}}"
                class_name = "Main"

            src_path = os.path.join(tmpdir, f"{class_name}.java")
            with open(src_path, "w", encoding="utf-8") as f:
                f.write(cleaned)

            compile_proc = subprocess.run(
                ["javac", src_path],
                capture_output=True,
                text=True,
                timeout=8,
            )
            if compile_proc.returncode != 0:
                err_msg = strip_null_bytes(compile_proc.stderr or compile_proc.stdout).strip()
                return f"[Java Compilation Error]\n{err_msg}"

            run_proc = subprocess.run(
                ["java", "-cp", tmpdir, class_name],
                input=cleaned_stdin,
                capture_output=True,
                text=True,
                timeout=4,
            )
            out_str = strip_null_bytes(run_proc.stdout).strip()
            err_str = strip_null_bytes(run_proc.stderr).strip()
            parts = []
            if out_str:
                parts.append(out_str)
            if err_str:
                parts.append(f"[Stderr]\n{err_str}")
            return "\n\n".join(parts) if parts else "(Program finished with no output)"
    except FileNotFoundError:
        return "Error: Java compiler/runtime (javac/java) is not installed on this server/workstation."
    except subprocess.TimeoutExpired:
        return "Error: Java compilation or execution timed out."
    except Exception as exc:
        return f"Error running Java code: {strip_null_bytes(str(exc))}"


def execute_js_snippet(code_text: str, stdin_input: str = "") -> str:
    cleaned = strip_null_bytes(code_text)
    cleaned_stdin = strip_null_bytes(stdin_input)
    if len(cleaned) > 15000:
        return "Error: Code exceeds maximum length of 15,000 characters."

    try:
        with tempfile.TemporaryDirectory() as tmpdir:
            script_path = os.path.join(tmpdir, "script.js")
            with open(script_path, "w", encoding="utf-8") as f:
                f.write(cleaned)

            run_proc = subprocess.run(
                ["node", script_path],
                input=cleaned_stdin,
                capture_output=True,
                text=True,
                timeout=4,
            )
            out_str = strip_null_bytes(run_proc.stdout).strip()
            err_str = strip_null_bytes(run_proc.stderr).strip()
            parts = []
            if out_str:
                parts.append(out_str)
            if err_str:
                parts.append(f"[Stderr]\n{err_str}")
            return "\n\n".join(parts) if parts else "(Program finished with no output)"
    except FileNotFoundError:
        return "Error: Node.js (node) is not installed on this server/workstation."
    except subprocess.TimeoutExpired:
        return "Error: JavaScript execution timed out."
    except Exception as exc:
        return f"Error running JavaScript code: {strip_null_bytes(str(exc))}"


def run_code_by_language(language: str, code_content: str, stdin_input: str = "") -> str:
    lang = (language or "python").strip().lower()
    if lang == "cpp":
        return execute_cpp_snippet(code_content, stdin_input=stdin_input)
    if lang == "java":
        return execute_java_snippet(code_content, stdin_input=stdin_input)
    if lang == "javascript":
        return execute_js_snippet(code_content, stdin_input=stdin_input)
    if lang == "html":
        return "(Rendered live in HTML/CSS/JS preview panel)"
    return execute_python_snippet(code_content, stdin_input=stdin_input)


@app.route("/")
def index():
    if "user_id" in session:
        if session["role"] == "teacher":
            return redirect(url_for("teacher_dashboard"))
        return redirect(url_for("student_dashboard"))
    return redirect(url_for("login"))


@app.route("/register", methods=["GET", "POST"])
def register():
    if request.method == "POST":
        full_name = strip_null_bytes(request.form.get("full_name", "")).strip().upper()
        email = strip_null_bytes(request.form.get("email", "")).strip().lower()
        password = strip_null_bytes(request.form.get("password", ""))
        role = strip_null_bytes(request.form.get("role", "student")).strip().lower()
        school_campus = strip_null_bytes(request.form.get("school_campus", "FEZA GIRLS'")).strip().upper()

        if role == "teacher":
            selected_subjects = [normalize_subject(s) for s in request.form.getlist("teacher_subjects")]
            valid_subjects = [s for s in selected_subjects if s in SUBJECT_CHOICES]
            if not valid_subjects:
                flash("Please select at least one teaching subject.", "error")
                return render_template("auth.html", mode="register", class_levels=CLASS_LEVELS, subjects=SUBJECT_CHOICES)
            subject_value = ", ".join(valid_subjects)

            selected_levels = [normalize_level(lvl) for lvl in request.form.getlist("teacher_levels")]
            valid_levels = [lvl for lvl in selected_levels if lvl in CLASS_LEVELS]
            if not valid_levels:
                flash("Please select at least one class level you teach.", "error")
                return render_template("auth.html", mode="register", class_levels=CLASS_LEVELS, subjects=SUBJECT_CHOICES)
            class_levels_value = ", ".join(valid_levels)
        else:
            role = "student"
            subject_value = "GENERAL STUDIES"
            student_class = normalize_level(request.form.get("student_class", ""))
            if student_class not in CLASS_LEVELS:
                flash("Please select a valid class level (Form One, Form Two, Form Three, Form Four, Form Five, or Form Six).", "error")
                return render_template("auth.html", mode="register", class_levels=CLASS_LEVELS, subjects=SUBJECT_CHOICES)
            class_levels_value = student_class

        stored_plain = password if role == "student" else ""

        conn = get_db()
        try:
            execute_sql(
                conn,
                """INSERT INTO users (full_name, email, password_hash, plain_password, role, school_campus, subject_or_class, class_levels)
                   VALUES (?, ?, ?, ?, ?, ?, ?, ?)""",
                (full_name, email, generate_password_hash(password), stored_plain, role, school_campus, subject_value, class_levels_value),
            )
            conn.commit()
            flash("Account created successfully! Please log in.", "success")
            return redirect(url_for("login"))
        except DBIntegrityError:
            conn.rollback()
            flash("An account with this email already exists.", "error")
        finally:
            conn.close()
    return render_template("auth.html", mode="register", class_levels=CLASS_LEVELS, subjects=SUBJECT_CHOICES)


@app.route("/login", methods=["GET", "POST"])
def login():
    if request.method == "POST":
        email = strip_null_bytes(request.form.get("email", "")).strip().lower()
        password = strip_null_bytes(request.form.get("password", ""))

        conn = get_db()
        try:
            user = query_one(conn, "SELECT * FROM users WHERE email = ?", (email,))
            if user and check_password_hash(user["password_hash"], password):
                if user["role"] == "student" and not (user["plain_password"] if "plain_password" in user.keys() else ""):
                    execute_sql(conn, "UPDATE users SET plain_password = ? WHERE id = ?", (password, user["id"]))
                    conn.commit()
        finally:
            conn.close()

        if user and check_password_hash(user["password_hash"], password):
            session["user_id"] = user["id"]
            session["full_name"] = user["full_name"]
            session["role"] = user["role"]
            session["school_campus"] = user["school_campus"]
            session["subject_or_class"] = user["subject_or_class"]
            session["class_levels"] = user["class_levels"] if "class_levels" in user.keys() and user["class_levels"] else ""
            return redirect(url_for("index"))
        flash("Invalid email or password.", "error")
    return render_template("auth.html", mode="login", class_levels=CLASS_LEVELS, subjects=SUBJECT_CHOICES)


@app.route("/reset-password", methods=["GET", "POST"])
def reset_password():
    if request.method == "POST":
        email = strip_null_bytes(request.form.get("email", "")).strip().lower()
        new_password = strip_null_bytes(request.form.get("new_password", ""))
        confirm_password = strip_null_bytes(request.form.get("confirm_password", ""))

        if not email or not new_password:
            flash("Please enter your email address and a new password.", "error")
            return render_template("auth.html", mode="reset_password", class_levels=CLASS_LEVELS, subjects=SUBJECT_CHOICES)

        if new_password != confirm_password:
            flash("New password and confirmation do not match.", "error")
            return render_template("auth.html", mode="reset_password", class_levels=CLASS_LEVELS, subjects=SUBJECT_CHOICES)

        conn = get_db()
        try:
            user = query_one(conn, "SELECT id, role FROM users WHERE email = ?", (email,))
            if not user:
                flash("No account found with that email address.", "error")
                return render_template("auth.html", mode="reset_password", class_levels=CLASS_LEVELS, subjects=SUBJECT_CHOICES)

            stored_plain = new_password if user["role"] == "student" else ""
            execute_sql(
                conn,
                "UPDATE users SET password_hash = ?, plain_password = ? WHERE id = ?",
                (generate_password_hash(new_password), stored_plain, user["id"]),
            )
            conn.commit()
            flash("Password reset successfully! You can now log in with your new password.", "success")
            return redirect(url_for("login"))
        finally:
            conn.close()

    return render_template("auth.html", mode="reset_password", class_levels=CLASS_LEVELS, subjects=SUBJECT_CHOICES)


@app.route("/profile", methods=["GET", "POST"])
@login_required()
def profile():
    user_id = session["user_id"]
    role = session.get("role", "student")

    conn = get_db()
    try:
        user = query_one(conn, "SELECT * FROM users WHERE id = ?", (user_id,))
        if not user:
            flash("Account not found.", "error")
            return redirect(url_for("logout"))

        if request.method == "POST":
            full_name = strip_null_bytes(request.form.get("full_name", "")).strip().upper()
            email = strip_null_bytes(request.form.get("email", "")).strip().lower()
            school_campus = strip_null_bytes(request.form.get("school_campus", "FEZA GIRLS'")).strip().upper()
            new_password = strip_null_bytes(request.form.get("new_password", ""))
            confirm_password = strip_null_bytes(request.form.get("confirm_password", ""))

            if not full_name or not email:
                flash("Full name and email address are required.", "error")
                return redirect(url_for("profile"))

            if new_password and new_password != confirm_password:
                flash("New password and confirmation password do not match.", "error")
                return redirect(url_for("profile"))

            if role == "teacher":
                selected_subjects = [normalize_subject(s) for s in request.form.getlist("teacher_subjects")]
                valid_subjects = [s for s in selected_subjects if s in SUBJECT_CHOICES]
                if not valid_subjects:
                    flash("Please select at least one teaching subject.", "error")
                    return redirect(url_for("profile"))
                subject_value = ", ".join(valid_subjects)

                selected_levels = [normalize_level(lvl) for lvl in request.form.getlist("teacher_levels")]
                valid_levels = [lvl for lvl in selected_levels if lvl in CLASS_LEVELS]
                if not valid_levels:
                    flash("Please select at least one class level you teach.", "error")
                    return redirect(url_for("profile"))
                class_levels_value = ", ".join(valid_levels)
            else:
                subject_value = user["subject_or_class"] or "GENERAL STUDIES"
                student_class = normalize_level(request.form.get("student_class", ""))
                if student_class not in CLASS_LEVELS:
                    flash("Please select a valid class level.", "error")
                    return redirect(url_for("profile"))
                class_levels_value = student_class

            try:
                if new_password:
                    stored_plain = new_password if role == "student" else ""
                    execute_sql(
                        conn,
                        """UPDATE users
                           SET full_name = ?, email = ?, password_hash = ?, plain_password = ?,
                               school_campus = ?, subject_or_class = ?, class_levels = ?
                           WHERE id = ?""",
                        (
                            full_name,
                            email,
                            generate_password_hash(new_password),
                            stored_plain,
                            school_campus,
                            subject_value,
                            class_levels_value,
                            user_id,
                        ),
                    )
                else:
                    execute_sql(
                        conn,
                        """UPDATE users
                           SET full_name = ?, email = ?, school_campus = ?,
                               subject_or_class = ?, class_levels = ?
                           WHERE id = ?""",
                        (full_name, email, school_campus, subject_value, class_levels_value, user_id),
                    )

                conn.commit()
                session["full_name"] = full_name
                session["school_campus"] = school_campus
                session["subject_or_class"] = subject_value
                session["class_levels"] = class_levels_value
                flash("Profile updated successfully!", "success")
                return redirect(url_for("profile"))
            except DBIntegrityError:
                conn.rollback()
                flash("That email address is already used by another account.", "error")
                return redirect(url_for("profile"))

        current_subjects = parse_teacher_subjects(user["subject_or_class"] or "")
        current_levels = parse_teacher_levels(user["class_levels"] or "")
        student_current_level = normalize_level(user["class_levels"] or "")
    finally:
        conn.close()

    return render_template(
        "profile.html",
        user=user,
        role=role,
        class_levels=CLASS_LEVELS,
        subjects=SUBJECT_CHOICES,
        current_subjects=current_subjects,
        current_levels=current_levels,
        student_current_level=student_current_level,
    )


@app.route("/teacher/reset-student-password", methods=["POST"])
@login_required(role="teacher")
def teacher_reset_student_password():
    student_id = request.form.get("student_id", "").strip()
    new_password = strip_null_bytes(request.form.get("new_password", "")).strip()

    if not student_id or not new_password:
        flash("Please select a student and enter a new password.", "error")
        return redirect(url_for("teacher_dashboard"))

    conn = get_db()
    try:
        available_levels = get_teacher_available_levels(conn, session["user_id"])
        student = query_one(
            conn,
            "SELECT id, full_name, role, class_levels FROM users WHERE id = ? AND role = 'student'",
            (int(student_id),),
        )
        if not student or not student_matches_teacher_levels(student["class_levels"], available_levels):
            flash("Student account not found or outside your taught class levels.", "error")
            return redirect(url_for("teacher_dashboard"))

        execute_sql(
            conn,
            "UPDATE users SET password_hash = ?, plain_password = ? WHERE id = ?",
            (generate_password_hash(new_password), new_password, student["id"]),
        )
        conn.commit()
        flash(f"Password updated for student {student['full_name']}.", "success")
    finally:
        conn.close()

    return redirect(url_for("teacher_dashboard"))


@app.route("/teacher/exam/<int:exam_id>/delete", methods=["POST"])
@login_required(role="teacher")
def delete_exam(exam_id):
    conn = get_db()
    try:
        exam = query_one(
            conn,
            "SELECT id, title FROM exams WHERE id = ? AND teacher_id = ?",
            (exam_id, session["user_id"]),
        )
        if not exam:
            flash("Exam not found or you do not have permission to delete it.", "error")
            return redirect(url_for("teacher_dashboard"))

        execute_sql(conn, "DELETE FROM submissions WHERE exam_id = ?", (exam_id,))
        execute_sql(conn, "DELETE FROM exam_sessions WHERE exam_id = ?", (exam_id,))
        execute_sql(conn, "DELETE FROM student_exam_variants WHERE exam_id = ?", (exam_id,))
        execute_sql(conn, "DELETE FROM live_exam_progress WHERE exam_id = ?", (exam_id,))
        execute_sql(conn, "DELETE FROM exam_access_requests WHERE exam_id = ?", (exam_id,))
        execute_sql(conn, "DELETE FROM exams WHERE id = ? AND teacher_id = ?", (exam_id, session["user_id"]))
        conn.commit()
        flash(f"Exam '{exam['title']}' has been deleted.", "success")
    except Exception as exc:
        conn.rollback()
        flash(f"Error deleting exam: {strip_null_bytes(str(exc))}", "error")
    finally:
        conn.close()

    return redirect(url_for("teacher_dashboard"))


@app.route("/teacher/student/<int:student_id>/delete", methods=["POST"])
@login_required(role="teacher")
def delete_student(student_id):
    conn = get_db()
    try:
        available_levels = get_teacher_available_levels(conn, session["user_id"])
        student = query_one(
            conn,
            "SELECT id, full_name, class_levels FROM users WHERE id = ? AND role = 'student'",
            (student_id,),
        )
        if not student or not student_matches_teacher_levels(student["class_levels"], available_levels):
            flash("Student account not found or outside your taught class levels.", "error")
            return redirect(url_for("teacher_dashboard"))

        execute_sql(conn, "DELETE FROM submissions WHERE student_id = ?", (student_id,))
        execute_sql(conn, "DELETE FROM exam_sessions WHERE student_id = ?", (student_id,))
        execute_sql(conn, "DELETE FROM student_exam_variants WHERE student_id = ?", (student_id,))
        execute_sql(conn, "DELETE FROM live_exam_progress WHERE student_id = ?", (student_id,))
        execute_sql(conn, "DELETE FROM exam_access_requests WHERE student_id = ?", (student_id,))
        execute_sql(conn, "DELETE FROM code_workspaces WHERE user_id = ?", (student_id,))
        execute_sql(conn, "DELETE FROM users WHERE id = ? AND role = 'student'", (student_id,))
        conn.commit()
        flash(f"Student '{student['full_name']}' has been deleted.", "success")
    except Exception as exc:
        conn.rollback()
        flash(f"Error deleting student: {strip_null_bytes(str(exc))}", "error")
    finally:
        conn.close()

    return redirect(url_for("teacher_dashboard"))


@app.route("/teacher/activate-exam/<int:exam_id>/<int:student_id>", methods=["POST"])
@login_required(role="teacher")
def teacher_activate_exam_for_student(exam_id, student_id):
    conn = get_db()
    try:
        init_live_tables(conn)
        exam = query_one(
            conn,
            "SELECT id, title FROM exams WHERE id = ? AND teacher_id = ?",
            (exam_id, session["user_id"]),
        )
        student = query_one(
            conn,
            "SELECT id, full_name FROM users WHERE id = ? AND role = 'student'",
            (student_id,),
        )
        if not exam or not student:
            flash("Exam or student not found.", "error")
            return redirect(url_for("teacher_dashboard"))

        now_str = datetime.now().strftime("%d %B, %Y %H:%M")
        existing = query_one(
            conn,
            "SELECT id FROM exam_access_requests WHERE exam_id = ? AND student_id = ?",
            (exam_id, student_id),
        )
        if existing:
            execute_sql(
                conn,
                """UPDATE exam_access_requests
                   SET is_activated = 1, activated_at = ?
                   WHERE exam_id = ? AND student_id = ?""",
                (now_str, exam_id, student_id),
            )
        else:
            execute_sql(
                conn,
                """INSERT INTO exam_access_requests
                   (exam_id, student_id, requested_activation, is_activated, requested_at, activated_at)
                   VALUES (?, ?, 0, 1, '', ?)""",
                (exam_id, student_id, now_str),
            )
        conn.commit()
        flash(f"Exam '{exam['title']}' activated for {student['full_name']}.", "success")
    finally:
        conn.close()

    return redirect(url_for("teacher_dashboard"))


@app.route("/student/request-activation/<int:exam_id>", methods=["POST"])
@login_required(role="student")
def student_request_exam_activation(exam_id):
    conn = get_db()
    try:
        init_live_tables(conn)
        exam = query_one(conn, "SELECT id, title FROM exams WHERE id = ?", (exam_id,))
        if not exam:
            flash("Exam not found.", "error")
            return redirect(url_for("student_dashboard"))

        student_id = session["user_id"]
        now_str = datetime.now().strftime("%d %B, %Y %H:%M")
        existing = query_one(
            conn,
            "SELECT id, is_activated FROM exam_access_requests WHERE exam_id = ? AND student_id = ?",
            (exam_id, student_id),
        )
        if existing and int(existing["is_activated"] or 0) == 1:
            flash(f"Exam '{exam['title']}' is already activated for you.", "success")
            return redirect(url_for("student_dashboard"))

        if existing:
            execute_sql(
                conn,
                """UPDATE exam_access_requests
                   SET requested_activation = 1, requested_at = ?
                   WHERE exam_id = ? AND student_id = ?""",
                (now_str, exam_id, student_id),
            )
        else:
            execute_sql(
                conn,
                """INSERT INTO exam_access_requests
                   (exam_id, student_id, requested_activation, is_activated, requested_at, activated_at)
                   VALUES (?, ?, 1, 0, ?, '')""",
                (exam_id, student_id, now_str),
            )
        conn.commit()
        flash(f"Activation request sent to your teacher for '{exam['title']}'.", "success")
    finally:
        conn.close()

    return redirect(url_for("student_dashboard"))


@app.route("/student/exam/<int:exam_id>/violation", methods=["POST"])
@login_required(role="student")
def log_exam_violation(exam_id):
    data = request.get_json(silent=True) or {}
    reason = strip_null_bytes(str(data.get("reason", "Tab switch or focus loss")))[:120]
    student_id = session["user_id"]
    now_str = datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M:%S UTC")
    stamp = datetime.now().strftime("%H:%M:%S")

    conn = get_db()
    try:
        init_live_tables(conn)
        already_sub = query_one(
            conn,
            "SELECT id FROM submissions WHERE exam_id = ? AND student_id = ?",
            (exam_id, student_id),
        )
        if already_sub:
            return jsonify({
                "status": "submitted",
                "violations": MAX_EXAM_VIOLATIONS,
                "max_violations": MAX_EXAM_VIOLATIONS,
                "auto_submit": True,
            })

        row = query_one(
            conn,
            """SELECT violations_count, violation_log
               FROM live_exam_progress
               WHERE exam_id = ? AND student_id = ?""",
            (exam_id, student_id),
        )
        prev_count = int(row["violations_count"]) if row and row["violations_count"] is not None else 0
        prev_log = (row["violation_log"] or "") if row else ""

        new_count = prev_count + 1
        entry = f"[{stamp}] {reason}"
        new_log = f"{prev_log}\n{entry}".strip()[-2000:]

        if row:
            execute_sql(
                conn,
                """UPDATE live_exam_progress
                   SET violations_count = ?, violation_log = ?, updated_at = ?
                   WHERE exam_id = ? AND student_id = ?""",
                (new_count, new_log, now_str, exam_id, student_id),
            )
        else:
            execute_sql(
                conn,
                """INSERT INTO live_exam_progress
                   (exam_id, student_id, answers_json, answered_count, status, violations_count, violation_log, updated_at)
                   VALUES (?, ?, '{}', 0, 'in_progress', ?, ?, ?)""",
                (exam_id, student_id, new_count, new_log, now_str),
            )
        conn.commit()
    finally:
        conn.close()

    return jsonify({
        "status": "logged",
        "violations": new_count,
        "max_violations": MAX_EXAM_VIOLATIONS,
        "auto_submit": new_count >= MAX_EXAM_VIOLATIONS,
    })


@app.route("/teacher/exam/<int:exam_id>/export-pdf")
@login_required(role="teacher")
def export_exam_pdf(exam_id):
    conn = get_db()
    try:
        exam = query_one(
            conn,
            "SELECT * FROM exams WHERE id = ? AND teacher_id = ?",
            (exam_id, session["user_id"]),
        )
        if not exam:
            flash("Exam not found or unauthorized.", "error")
            return redirect(url_for("teacher_dashboard"))

        questions = []
        if exam["shared_questions_json"]:
            raw_questions = json.loads(strip_null_bytes(exam["shared_questions_json"]))
            for q in raw_questions:
                item = dict(q)
                item["diagram_svg"] = sanitize_svg(item.get("diagram_svg"))
                questions.append(item)
        else:
            variants = query_all(
                conn,
                """SELECT v.questions_json
                   FROM student_exam_variants v
                   WHERE v.exam_id = ?
                   ORDER BY v.id ASC""",
                (exam_id,),
            )
            if variants:
                raw_questions = json.loads(strip_null_bytes(variants[0]["questions_json"]))
                for q in raw_questions:
                    item = dict(q)
                    item["diagram_svg"] = sanitize_svg(item.get("diagram_svg"))
                    questions.append(item)
    finally:
        conn.close()

    buf = BytesIO()
    doc = SimpleDocTemplate(
        buf,
        pagesize=A4,
        leftMargin=2 * cm,
        rightMargin=2 * cm,
        topMargin=2 * cm,
        bottomMargin=2 * cm,
    )
    styles = getSampleStyleSheet()
    title_style = ParagraphStyle(
        "ExamTitle",
        parent=styles["Heading1"],
        fontSize=15,
        spaceAfter=6,
    )
    meta_style = ParagraphStyle(
        "ExamMeta",
        parent=styles["Normal"],
        fontSize=9.5,
        textColor="#334155",
        spaceAfter=10,
    )
    q_style = ParagraphStyle(
        "QuestionText",
        parent=styles["Normal"],
        fontSize=10.5,
        leading=14,
        spaceBefore=8,
        spaceAfter=4,
    )
    opt_style = ParagraphStyle(
        "OptionText",
        parent=styles["Normal"],
        fontSize=10,
        leftIndent=14,
        leading=13,
        spaceAfter=2,
    )
    ans_style = ParagraphStyle(
        "AnswerText",
        parent=styles["Normal"],
        fontSize=9.5,
        textColor="#15803d",
        leftIndent=14,
        spaceTop=3,
        spaceAfter=8,
    )

    story = [
        Paragraph(_strip_latex_for_pdf(exam["title"]), title_style),
        Paragraph(
            f"<b>Subject:</b> {_strip_latex_for_pdf(exam['subject'])} &nbsp;|&nbsp; "
            f"<b>Level:</b> {_strip_latex_for_pdf(exam['level'])} &nbsp;|&nbsp; "
            f"<b>Duration:</b> {exam['duration_minutes']} mins &nbsp;|&nbsp; "
            f"<b>Questions:</b> {len(questions)}",
            meta_style,
        ),
        HRFlowable(width="100%", thickness=1, color="#cbd5e1"),
        Spacer(1, 8),
    ]

    for idx, q in enumerate(questions, start=1):
        q_text = _strip_latex_for_pdf(q.get("question_text", ""))
        story.append(Paragraph(f"<b>Q{idx}.</b> {q_text}", q_style))

        if q.get("diagram_svg"):
            story.append(
                Paragraph("<i>[Includes inline diagram — view in Exam Preview / Portal]</i>", meta_style)
            )

        qtype = (q.get("question_type") or "mcq").strip().lower()
        if qtype == "code":
            lang = _strip_latex_for_pdf((q.get("code_language") or "python").upper())
            story.append(Paragraph(f"<i>Coding Question ({lang}) — Write program code in answer sheet / Code Lab.</i>", opt_style))
            if q.get("starter_code"):
                starter = _strip_latex_for_pdf(q["starter_code"]).replace("\n", "<br/>")
                story.append(Paragraph(f"<font name='Courier' size='9'>{starter}</font>", opt_style))
        else:
            for letter, key in [("A", "option_a"), ("B", "option_b"), ("C", "option_c"), ("D", "option_d")]:
                opt_val = _strip_latex_for_pdf(q.get(key, ""))
                story.append(Paragraph(f"<b>{letter}.</b> {opt_val}", opt_style))

        if q.get("correct_option"):
            story.append(
                Paragraph(f"<b>Marking Key:</b> {_strip_latex_for_pdf(str(q['correct_option']))}", ans_style)
            )

    doc.build(story)
    buf.seek(0)

    safe_slug = re.sub(r"[^A-Za-z0-9_-]+", "_", (exam["title"] or "exam").strip().lower()).strip("_") or "exam"
    return send_file(
        buf,
        mimetype="application/pdf",
        as_attachment=True,
        download_name=f"{safe_slug}.pdf",
    )


@app.route("/teacher/export-excel/<section>")
@login_required(role="teacher")
def export_section_excel(section):
    section = strip_null_bytes(section).strip().lower()
    subject_filter = normalize_subject(request.args.get("subject", ""))
    level_filter = normalize_level(request.args.get("level", ""))
    search_filter = strip_null_bytes(request.args.get("q", "")).strip().lower()

    conn = get_db()
    try:
        available_levels = get_teacher_available_levels(conn, session["user_id"])
        exams = query_all(conn, "SELECT * FROM exams WHERE teacher_id = ? ORDER BY id DESC", (session["user_id"],))
        all_students = query_all(
            conn,
            "SELECT id, full_name, email, plain_password, school_campus, class_levels FROM users WHERE role = 'student' ORDER BY full_name ASC",
        )
        students = [st for st in all_students if student_matches_teacher_levels(st["class_levels"], available_levels)]
        all_submissions = query_all(conn, "SELECT exam_id, student_id FROM submissions")
        submitted_by_exam = {}
        for sub in all_submissions:
            submitted_by_exam.setdefault(sub["exam_id"], set()).add(sub["student_id"])

        raw_results = query_all(
            conn,
            """SELECT s.*, u.full_name AS student_name, u.class_levels AS student_class,
                      e.title AS exam_title, e.subject, e.level AS exam_level
               FROM submissions s
               JOIN users u ON s.student_id = u.id
               JOIN exams e ON s.exam_id = e.id
               WHERE e.teacher_id = ?
               ORDER BY s.submitted_at DESC""",
            (session["user_id"],),
        )
    finally:
        conn.close()

    def matches_filters(fields: list[str], row_subject: str = "", row_level: str = "") -> bool:
        if subject_filter and normalize_subject(row_subject) != subject_filter:
            return False
        if level_filter and normalize_level(row_level) != level_filter:
            return False
        if search_filter:
            haystack = " ".join(strip_null_bytes(f or "").lower() for f in fields)
            if search_filter not in haystack:
                return False
        return True

    wb = Workbook()
    ws = wb.active

    if section == "exams":
        ws.title = "Published Exams"
        ws.append(["Title", "Subject", "Class Level", "Start Date", "End Date", "Duration (mins)", "Questions", "Mode", "Created At"])
        for e in exams:
            if matches_filters([e["title"], e["subject"], e["level"], e["distribution_mode"]], e["subject"], e["level"]):
                ws.append([
                    strip_null_bytes(e["title"]),
                    strip_null_bytes(e["subject"]),
                    strip_null_bytes(e["level"]),
                    strip_null_bytes(e["start_date"] or ""),
                    strip_null_bytes(e["end_date"] or ""),
                    int(e["duration_minutes"]),
                    int(e["num_questions"]),
                    strip_null_bytes(e["distribution_mode"]),
                    strip_null_bytes(e["created_at"]),
                ])
        filename = "published_exams.xlsx"

    elif section == "summary":
        ws.title = "Attempt Summary"
        ws.append(["Exam Title", "Subject", "Class Level", "Eligible", "Attempted", "Not Attempted", "Pending Students"])
        for ex in exams:
            ex_lvl = normalize_level(ex["level"])
            eligible = [st for st in students if normalize_level(st["class_levels"] or "") == ex_lvl]
            att_ids = submitted_by_exam.get(ex["id"], set())
            att_count = sum(1 for st in eligible if st["id"] in att_ids)
            pending_names = [st["full_name"] for st in eligible if st["id"] not in att_ids]
            if matches_filters([ex["title"], ex["subject"], ex["level"], ", ".join(pending_names)], ex["subject"], ex["level"]):
                ws.append([
                    strip_null_bytes(ex["title"]),
                    strip_null_bytes(ex["subject"]),
                    strip_null_bytes(ex["level"]),
                    len(eligible),
                    att_count,
                    len(pending_names),
                    ", ".join(pending_names) if pending_names else "All attempted",
                ])
        filename = "attempt_summary.xlsx"

    elif section == "non_attempted":
        ws.title = "Non-Attempted"
        ws.append(["Student Name", "Email", "Class Level", "Pending Exam", "Subject"])
        for ex in exams:
            ex_lvl = normalize_level(ex["level"])
            eligible = [st for st in students if normalize_level(st["class_levels"] or "") == ex_lvl]
            att_ids = submitted_by_exam.get(ex["id"], set())
            for st in eligible:
                if st["id"] not in att_ids:
                    if matches_filters([st["full_name"], st["email"], st["class_levels"], ex["title"], ex["subject"]], ex["subject"], ex["level"]):
                        ws.append([
                            strip_null_bytes(st["full_name"]),
                            strip_null_bytes(st["email"]),
                            strip_null_bytes(st["class_levels"]),
                            strip_null_bytes(ex["title"]),
                            strip_null_bytes(ex["subject"]),
                        ])
        filename = "non_attempted_tests.xlsx"

    elif section == "students":
        ws.title = "Students"
        ws.append(["Student Name", "Email", "Class Level", "Campus", "Password"])
        for st in students:
            if matches_filters([st["full_name"], st["email"], st["class_levels"], st["school_campus"]], "", st["class_levels"] or ""):
                ws.append([
                    strip_null_bytes(st["full_name"]),
                    strip_null_bytes(st["email"]),
                    strip_null_bytes(st["class_levels"]),
                    strip_null_bytes(st["school_campus"]),
                    strip_null_bytes(st["plain_password"] or ""),
                ])
        filename = "students_list.xlsx"

    else:
        ws.title = "Student Scores"
        ws.append(["Student Name", "Class Level", "Subject", "Exam Title", "Exam Level", "Score", "Total Marks", "Percentage (%)", "Submitted At"])
        for r in raw_results:
            if not student_matches_teacher_levels(r["student_class"], available_levels):
                continue
            if matches_filters([r["student_name"], r["student_class"], r["subject"], r["exam_title"], r["exam_level"]], r["subject"], r["exam_level"]):
                ws.append([
                    strip_null_bytes(r["student_name"]),
                    strip_null_bytes(r["student_class"]),
                    strip_null_bytes(r["subject"]),
                    strip_null_bytes(r["exam_title"]),
                    strip_null_bytes(r["exam_level"]),
                    int(r["score"]),
                    int(r["total_marks"]),
                    float(calc_percentage(r["score"], r["total_marks"])),
                    strip_null_bytes(r["submitted_at"]),
                ])
        filename = "student_scores.xlsx"

    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)
    return send_file(
        buf,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        as_attachment=True,
        download_name=filename,
    )


@app.route("/logout")
def logout():
    session.clear()
    return redirect(url_for("login"))


@app.route("/api/code-sync", methods=["POST"])
@login_required()
def api_code_sync():
    data = request.get_json(silent=True) or {}
    language = strip_null_bytes(str(data.get("language", "python"))).strip().lower()
    if language not in SUPPORTED_CODE_LANGUAGES:
        language = "python"
    code_content = strip_null_bytes(str(data.get("code_content", "")))
    stdin_input = strip_null_bytes(str(data.get("stdin_input", "")))
    now_str = datetime.now().strftime("%d %B, %Y %H:%M:%S")

    conn = get_db()
    try:
        init_live_tables(conn)
        existing = query_one(conn, "SELECT id, last_output FROM code_workspaces WHERE user_id = ?", (session["user_id"],))
        prev_out = existing["last_output"] if existing else ""
        if existing:
            execute_sql(
                conn,
                """UPDATE code_workspaces
                   SET language = ?, code_content = ?, stdin_input = ?, last_output = ?, updated_at = ?
                   WHERE user_id = ?""",
                (language, code_content, stdin_input, prev_out, now_str, session["user_id"]),
            )
        else:
            execute_sql(
                conn,
                """INSERT INTO code_workspaces (user_id, language, code_content, stdin_input, last_output, updated_at)
                   VALUES (?, ?, ?, ?, '', ?)""",
                (session["user_id"], language, code_content, stdin_input, now_str),
            )
        conn.commit()
    finally:
        conn.close()

    return jsonify({"ok": True, "updated_at": now_str})


@app.route("/code-lab", methods=["GET", "POST"])
@login_required()
def code_lab():
    conn = get_db()
    try:
        init_live_tables(conn)
        now_str = datetime.now().strftime("%d %B, %Y %H:%M:%S")

        if request.method == "POST":
            try:
                language = strip_null_bytes(request.form.get("language", "python")).strip().lower()
                if language not in SUPPORTED_CODE_LANGUAGES:
                    language = "python"
                code_content = strip_null_bytes(request.form.get("code_content", ""))
                stdin_input = strip_null_bytes(request.form.get("stdin_input", ""))
                action = request.form.get("action", "run")

                if action == "run":
                    output_text = run_code_by_language(language, code_content, stdin_input=stdin_input)
                else:
                    existing_ws = query_one(conn, "SELECT last_output FROM code_workspaces WHERE user_id = ?", (session["user_id"],))
                    output_text = existing_ws["last_output"] if existing_ws else ""

                existing = query_one(conn, "SELECT id FROM code_workspaces WHERE user_id = ?", (session["user_id"],))
                if existing:
                    execute_sql(
                        conn,
                        """UPDATE code_workspaces
                           SET language = ?, code_content = ?, stdin_input = ?, last_output = ?, updated_at = ?
                           WHERE user_id = ?""",
                        (language, code_content, stdin_input, output_text, now_str, session["user_id"]),
                    )
                else:
                    execute_sql(
                        conn,
                        """INSERT INTO code_workspaces (user_id, language, code_content, stdin_input, last_output, updated_at)
                           VALUES (?, ?, ?, ?, ?, ?)""",
                        (session["user_id"], language, code_content, stdin_input, output_text, now_str),
                    )
                conn.commit()
            except Exception as exc:
                conn.rollback()
                flash(f"Error running code: {strip_null_bytes(str(exc))}", "error")

        workspace = query_one(conn, "SELECT * FROM code_workspaces WHERE user_id = ?", (session["user_id"],))
    finally:
        conn.close()

    default_lang = workspace["language"] if workspace and workspace["language"] in SUPPORTED_CODE_LANGUAGES else "python"
    default_code = workspace["code_content"] if workspace else DEFAULT_CODE_TEMPLATES[default_lang]
    default_stdin = workspace["stdin_input"] if workspace and "stdin_input" in workspace.keys() else ""
    default_output = workspace["last_output"] if workspace else ""

    return render_template(
        "code_lab.html",
        language=default_lang,
        code_content=default_code,
        stdin_input=default_stdin,
        output_text=default_output,
        updated_at=workspace["updated_at"] if workspace else "",
    )


@app.route("/api/live-answer/<int:exam_id>", methods=["POST"])
@login_required(role="student")
def live_answer_sync(exam_id):
    data = request.get_json(silent=True) or {}
    answers = data.get("answers", {})
    if not isinstance(answers, dict):
        answers = {}

    sanitized_answers = {}
    answered_count = 0
    for k, v in answers.items():
        val = strip_null_bytes(str(v))
        if val.strip():
            sanitized_answers[str(k)] = val
            answered_count += 1

    conn = get_db()
    try:
        init_live_tables(conn)
        now_str = datetime.now().strftime("%d %B, %Y %H:%M:%S")
        existing = query_one(
            conn,
            "SELECT id FROM live_exam_progress WHERE exam_id = ? AND student_id = ?",
            (exam_id, session["user_id"]),
        )
        answers_json = strip_null_bytes(json.dumps(sanitized_answers))
        if existing:
            execute_sql(
                conn,
                """UPDATE live_exam_progress
                   SET answers_json = ?, answered_count = ?, status = 'in_progress', updated_at = ?
                   WHERE exam_id = ? AND student_id = ?""",
                (answers_json, answered_count, now_str, exam_id, session["user_id"]),
            )
        else:
            execute_sql(
                conn,
                """INSERT INTO live_exam_progress (exam_id, student_id, answers_json, answered_count, status, updated_at)
                   VALUES (?, ?, ?, ?, 'in_progress', ?)""",
                (exam_id, session["user_id"], answers_json, answered_count, now_str),
            )
        conn.commit()
    finally:
        conn.close()

    return jsonify({"ok": True, "answered_count": answered_count, "updated_at": now_str})


@app.route("/teacher/live/<int:exam_id>")
@login_required(role="teacher")
def live_exam_monitor(exam_id):
    conn = get_db()
    try:
        init_live_tables(conn)
        exam = query_one(
            conn,
            "SELECT * FROM exams WHERE id = ? AND teacher_id = ?",
            (exam_id, session["user_id"]),
        )
        if not exam:
            flash("Exam not found or unauthorized.", "error")
            return redirect(url_for("teacher_dashboard"))
    finally:
        conn.close()

    return render_template("live_monitor.html", exam=exam)


@app.route("/api/live-activity/<int:exam_id>")
@login_required(role="teacher")
def api_live_activity(exam_id):
    conn = get_db()
    try:
        init_live_tables(conn)
        exam = query_one(
            conn,
            "SELECT * FROM exams WHERE id = ? AND teacher_id = ?",
            (exam_id, session["user_id"]),
        )
        if not exam:
            return jsonify({"error": "Not found"}), 404

        available_levels = get_teacher_available_levels(conn, session["user_id"])
        ex_level_norm = normalize_level(exam["level"])

        all_students = query_all(
            conn,
            "SELECT id, full_name, email, class_levels FROM users WHERE role = 'student' ORDER BY full_name ASC",
        )
        eligible = [
            st for st in all_students
            if student_matches_teacher_levels(st["class_levels"], available_levels)
            and normalize_level(st["class_levels"] or "") == ex_level_norm
        ]

        live_rows = {
            r["student_id"]: dict(r)
            for r in query_all(conn, "SELECT * FROM live_exam_progress WHERE exam_id = ?", (exam_id,))
        }
        sub_rows = {
            r["student_id"]: dict(r)
            for r in query_all(conn, "SELECT * FROM submissions WHERE exam_id = ?", (exam_id,))
        }
        code_rows = {
            r["user_id"]: dict(r)
            for r in query_all(conn, "SELECT * FROM code_workspaces")
        }

        students_payload = []
        for st in eligible:
            sid = st["id"]
            sub = sub_rows.get(sid)
            live = live_rows.get(sid)
            cw = code_rows.get(sid)

            violations_count = int(live.get("violations_count") or 0) if live else 0
            violation_log = (live.get("violation_log") or "") if live else ""

            if sub:
                status = "Submitted"
                answers_map = json.loads(strip_null_bytes(sub["answers_json"] or "{}"))
                answered_count = sum(1 for v in answers_map.values() if str(v).strip())
                score_text = f"{sub['score']}/{sub['total_marks']} ({calc_percentage(sub['score'], sub['total_marks'])}%)"
                updated_at = sub["submitted_at"]
            elif live:
                status = "Writing Answers"
                answers_map = json.loads(strip_null_bytes(live["answers_json"] or "{}"))
                answered_count = live["answered_count"]
                score_text = "In Progress"
                updated_at = live["updated_at"]
            else:
                status = "Not Started"
                answers_map = {}
                answered_count = 0
                score_text = "—"
                updated_at = "—"

            students_payload.append({
                "student_id": sid,
                "full_name": st["full_name"],
                "class_level": st["class_levels"],
                "status": status,
                "answered_count": answered_count,
                "total_questions": exam["num_questions"],
                "answers": answers_map,
                "score_text": score_text,
                "updated_at": updated_at,
                "violations_count": violations_count,
                "violation_log": violation_log,
                "code_language": cw["language"] if cw else "none",
                "code_content": cw["code_content"] if cw else "",
                "code_updated_at": cw["updated_at"] if cw else "",
            })

        return jsonify({
            "exam_title": exam["title"],
            "num_questions": exam["num_questions"],
            "students": students_payload,
        })
    finally:
        conn.close()


@app.route("/teacher", methods=["GET", "POST"])
@login_required(role="teacher")
def teacher_dashboard():
    conn = get_db()
    try:
        init_live_tables(conn)
        teacher_user = query_one(conn, "SELECT class_levels, subject_or_class FROM users WHERE id = ?", (session["user_id"],))
        raw_subjects = session.get("subject_or_class") or ""
        if teacher_user and teacher_user["subject_or_class"]:
            raw_subjects = teacher_user["subject_or_class"]

        available_levels = get_teacher_available_levels(conn, session["user_id"])

        teacher_subjects = parse_teacher_subjects(raw_subjects)
        if not teacher_subjects:
            teacher_subjects = ["COMPUTER SCIENCE"]

        if request.method == "POST":
            try:
                title = strip_null_bytes(request.form.get("title", "")).strip().upper()
                subject = normalize_subject(request.form.get("subject", ""))
                level = normalize_level(request.form.get("level", ""))
                if not level:
                    level = available_levels[0]
                if level not in available_levels:
                    raise ValueError("Please select a valid class level from the levels you teach.")

                if subject not in teacher_subjects:
                    raise ValueError("You can only create exams for subject(s) selected during your registration.")

                duration_minutes = int(request.form.get("duration_minutes", "60"))
                num_questions = int(request.form.get("num_questions", "10"))
                distribution_mode = request.form.get("distribution_mode", "same").strip().lower()
                if distribution_mode not in ("same", "different"):
                    distribution_mode = "same"

                today_iso = datetime.now().strftime("%Y-%m-%d")
                start_date_str = strip_null_bytes(request.form.get("start_date", today_iso)).strip() or today_iso
                end_date_str = strip_null_bytes(request.form.get("end_date", start_date_str)).strip() or start_date_str

                parsed_start = parse_iso_date(start_date_str)
                parsed_end = parse_iso_date(end_date_str)
                if not parsed_start or not parsed_end:
                    raise ValueError("Please provide valid Start Date and Ending Date.")
                if parsed_end < parsed_start:
                    raise ValueError("Ending Date cannot be earlier than Start Date.")

                exam_prompt = strip_null_bytes(request.form.get("exam_prompt", "")).strip()
                typed_notes = strip_null_bytes(request.form.get("source_notes", "")).strip()
                uploaded_file = request.files.get("notes_file")

                if not title:
                    raise ValueError("Please enter an exam title.")
                if duration_minutes <= 0:
                    raise ValueError("Duration must be greater than 0 minutes.")
                if not (1 <= num_questions <= 50):
                    raise ValueError("Number of questions must be between 1 and 50.")

                extracted_notes = extract_text_from_upload(uploaded_file)
                combined_notes = "\n\n".join(
                    part for part in [extracted_notes, typed_notes] if part
                ).strip()

                if not combined_notes and not exam_prompt:
                    raise ValueError("Please write a prompt in the exam prompt box, upload a file, or enter notes.")

                shared_json = None
                if distribution_mode == "same":
                    questions = generate_questions_with_ai(
                        combined_notes,
                        subject,
                        level,
                        num_questions,
                        exam_prompt=exam_prompt,
                    )
                    shared_json = strip_null_bytes(json.dumps(questions))

                execute_sql(
                    conn,
                    """INSERT INTO exams
                       (teacher_id, title, subject, level, duration_minutes, num_questions,
                        distribution_mode, start_date, end_date, exam_prompt, source_notes, shared_questions_json, created_at)
                       VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""",
                    (
                        session["user_id"],
                        title,
                        subject,
                        level,
                        duration_minutes,
                        num_questions,
                        distribution_mode,
                        parsed_start.strftime("%Y-%m-%d"),
                        parsed_end.strftime("%Y-%m-%d"),
                        exam_prompt,
                        combined_notes,
                        shared_json,
                        datetime.now().strftime("%d %B, %Y %H:%M"),
                    ),
                )
                conn.commit()
                flash(f"Exam '{title}' ({subject}) published for {level} ({parsed_start} to {parsed_end})!", "success")
            except Exception as exc:
                conn.rollback()
                flash(f"Error creating exam: {strip_null_bytes(str(exc))}", "error")

        exams = query_all(
            conn, "SELECT * FROM exams WHERE teacher_id = ? ORDER BY id DESC", (session["user_id"],)
        )
        raw_results = query_all(
            conn,
            """SELECT s.*, u.full_name AS student_name, u.school_campus, u.class_levels AS student_class,
                      e.title AS exam_title, e.subject, e.level AS exam_level
               FROM submissions s
               JOIN users u ON s.student_id = u.id
               JOIN exams e ON s.exam_id = e.id
               WHERE e.teacher_id = ?
               ORDER BY s.submitted_at DESC""",
            (session["user_id"],),
        )
        results = []
        for r in raw_results:
            if student_matches_teacher_levels(r["student_class"], available_levels):
                item = dict(r)
                item["percentage"] = calc_percentage(r["score"], r["total_marks"])
                results.append(item)

        all_students = query_all(
            conn,
            """SELECT id, full_name, email, plain_password, school_campus, class_levels
               FROM users
               WHERE role = 'student'
               ORDER BY full_name ASC""",
        )
        students = [
            st for st in all_students
            if student_matches_teacher_levels(st["class_levels"], available_levels)
        ]

        all_submissions = query_all(
            conn,
            "SELECT exam_id, student_id FROM submissions",
        )
        submitted_by_exam = {}
        for sub in all_submissions:
            submitted_by_exam.setdefault(sub["exam_id"], set()).add(sub["student_id"])

        access_rows = query_all(conn, "SELECT * FROM exam_access_requests")
        access_map = {(r["exam_id"], r["student_id"]): dict(r) for r in access_rows}

        today_d = datetime.now().date()
        exam_summaries = []
        non_attempted_rows = []
        activation_rows = []

        for ex in exams:
            ex_level_norm = normalize_level(ex["level"])
            eligible_students = [
                st for st in students
                if normalize_level(st["class_levels"] or "") == ex_level_norm
            ]
            attempted_ids = submitted_by_exam.get(ex["id"], set())
            attempted_students = [st for st in eligible_students if st["id"] in attempted_ids]
            not_attempted_students = [st for st in eligible_students if st["id"] not in attempted_ids]

            exam_summaries.append({
                "exam_id": ex["id"],
                "title": ex["title"],
                "subject": ex["subject"],
                "level": ex["level"],
                "start_date": ex["start_date"] if "start_date" in ex.keys() else "—",
                "end_date": ex["end_date"] if "end_date" in ex.keys() else "—",
                "eligible_count": len(eligible_students),
                "attempted_count": len(attempted_students),
                "not_attempted_count": len(not_attempted_students),
                "not_attempted_names": [st["full_name"] for st in not_attempted_students],
            })

            for st in not_attempted_students:
                non_attempted_rows.append({
                    "exam_id": ex["id"],
                    "exam_title": ex["title"],
                    "subject": ex["subject"],
                    "level": ex["level"],
                    "student_name": st["full_name"],
                    "student_email": st["email"],
                    "student_class": st["class_levels"],
                })

                acc = access_map.get((ex["id"], st["id"]))
                win = evaluate_exam_window_and_access(ex, acc, today_d=today_d)
                if win["is_out_of_date"] or win["requested_activation"] or win["is_activated"]:
                    activation_rows.append({
                        "exam_id": ex["id"],
                        "exam_title": ex["title"],
                        "subject": ex["subject"],
                        "level": ex["level"],
                        "start_date": win["start_date"],
                        "end_date": win["end_date"],
                        "student_id": st["id"],
                        "student_name": st["full_name"],
                        "student_class": st["class_levels"],
                        "requested_activation": win["requested_activation"],
                        "is_activated": win["is_activated"],
                        "status_label": win["status_label"],
                    })
    finally:
        conn.close()

    return render_template(
        "teacher_dashboard.html",
        exams=exams,
        results=results,
        students=students,
        exam_summaries=exam_summaries,
        non_attempted_rows=non_attempted_rows,
        activation_rows=activation_rows,
        class_levels=available_levels,
        all_class_levels=CLASS_LEVELS,
        subjects=teacher_subjects,
    )


@app.route("/teacher/exam/<int:exam_id>/preview")
@login_required(role="teacher")
def preview_exam(exam_id):
    conn = get_db()
    try:
        exam = query_one(
            conn,
            "SELECT * FROM exams WHERE id = ? AND teacher_id = ?",
            (exam_id, session["user_id"]),
        )
        if not exam:
            flash("Exam not found or you do not have permission to view it.", "error")
            return redirect(url_for("teacher_dashboard"))

        questions = []
        if exam["shared_questions_json"]:
            raw_questions = json.loads(strip_null_bytes(exam["shared_questions_json"]))
            for q in raw_questions:
                item = dict(q)
                item["diagram_svg"] = sanitize_svg(item.get("diagram_svg"))
                questions.append(item)
        else:
            variants = query_all(
                conn,
                """SELECT v.questions_json, u.full_name AS student_name
                   FROM student_exam_variants v
                   JOIN users u ON v.student_id = u.id
                   WHERE v.exam_id = ?
                   ORDER BY u.full_name ASC""",
                (exam_id,),
            )
            if variants:
                raw_questions = json.loads(strip_null_bytes(variants[0]["questions_json"]))
                for q in raw_questions:
                    item = dict(q)
                    item["diagram_svg"] = sanitize_svg(item.get("diagram_svg"))
                    questions.append(item)
            elif strip_null_bytes(exam["source_notes"]) or strip_null_bytes(exam["exam_prompt"] or ""):
                generated = generate_questions_with_ai(
                    exam["source_notes"],
                    exam["subject"],
                    exam["level"],
                    exam["num_questions"],
                    exam_prompt=exam["exam_prompt"] if "exam_prompt" in exam.keys() else "",
                )
                shared_json = strip_null_bytes(json.dumps(generated))
                execute_sql(
                    conn,
                    "UPDATE exams SET shared_questions_json = ? WHERE id = ?",
                    (shared_json, exam_id),
                )
                conn.commit()
                for q in generated:
                    item = dict(q)
                    item["diagram_svg"] = sanitize_svg(item.get("diagram_svg"))
                    questions.append(item)
    finally:
        conn.close()

    return render_template(
        "preview_exam.html",
        exam=exam,
        questions=questions,
    )


@app.route("/student")
@login_required(role="student")
def student_dashboard():
    conn = get_db()
    try:
        init_live_tables(conn)
        student = query_one(conn, "SELECT class_levels, subject_or_class FROM users WHERE id = ?", (session["user_id"],))
        student_class_raw = ""
        if student:
            student_class_raw = (student["class_levels"] if "class_levels" in student.keys() and student["class_levels"] else "") or ""
        if not student_class_raw:
            student_class_raw = session.get("class_levels", "")
        student_class_norm = normalize_level(student_class_raw)

        access_rows = query_all(
            conn,
            "SELECT * FROM exam_access_requests WHERE student_id = ?",
            (session["user_id"],),
        )
        access_by_exam = {r["exam_id"]: dict(r) for r in access_rows}

        all_exams = query_all(
            conn,
            """SELECT e.*, u.full_name AS teacher_name,
                      s.score AS my_score, s.total_marks AS my_total, s.submitted_at
               FROM exams e
               JOIN users u ON e.teacher_id = u.id
               LEFT JOIN submissions s ON s.exam_id = e.id AND s.student_id = ?
               ORDER BY e.id DESC""",
            (session["user_id"],),
        )
        today_d = datetime.now().date()
        level_exams = []
        for e in all_exams:
            if student_class_norm and normalize_level(e["level"]) == student_class_norm:
                row = dict(e)
                if e["my_score"] is not None:
                    row["my_percentage"] = calc_percentage(e["my_score"], e["my_total"])
                else:
                    row["my_percentage"] = None
                win = evaluate_exam_window_and_access(e, access_by_exam.get(e["id"]), today_d=today_d)
                row.update(win)
                level_exams.append(row)

        unattempted_exams = [e for e in level_exams if e["my_score"] is None]
        attempted_exams = [e for e in level_exams if e["my_score"] is not None]

        unattempted_subjects = []
        for e in unattempted_exams:
            subj = normalize_subject(e["subject"])
            if subj and subj not in unattempted_subjects:
                unattempted_subjects.append(subj)
    finally:
        conn.close()

    return render_template(
        "student_dashboard.html",
        exams=level_exams,
        unattempted_exams=unattempted_exams,
        attempted_exams=attempted_exams,
        unattempted_subjects=unattempted_subjects,
        student_class=student_class_norm,
    )


@app.route("/exam/<int:exam_id>", methods=["GET", "POST"])
@login_required(role="student")
def take_exam(exam_id):
    conn = get_db()
    try:
        init_live_tables(conn)
        exam = query_one(
            conn,
            """SELECT e.*, u.full_name AS teacher_name
               FROM exams e JOIN users u ON e.teacher_id = u.id
               WHERE e.id = ?""",
            (exam_id,),
        )

        if not exam:
            flash("Exam paper not found.", "error")
            return redirect(url_for("student_dashboard"))

        student = query_one(conn, "SELECT class_levels FROM users WHERE id = ?", (session["user_id"],))
        student_class_raw = (student["class_levels"] if student and "class_levels" in student.keys() else "") or session.get("class_levels", "")
        student_class_norm = normalize_level(student_class_raw)
        if normalize_level(exam["level"]) != student_class_norm:
            flash(f"This exam is restricted to {exam['level']} students only.", "error")
            return redirect(url_for("student_dashboard"))

        existing_sub = query_one(
            conn,
            "SELECT * FROM submissions WHERE exam_id = ? AND student_id = ?",
            (exam_id, session["user_id"]),
        )

        exam_sess = query_one(
            conn,
            "SELECT started_at_ts FROM exam_sessions WHERE exam_id = ? AND student_id = ?",
            (exam_id, session["user_id"]),
        )

        if not existing_sub and not exam_sess:
            acc = query_one(
                conn,
                "SELECT * FROM exam_access_requests WHERE exam_id = ? AND student_id = ?",
                (exam_id, session["user_id"]),
            )
            win = evaluate_exam_window_and_access(exam, acc, today_d=datetime.now().date())
            if not win["can_start"]:
                flash("This exam is Out of Date. Please request activation from your teacher before starting.", "error")
                return redirect(url_for("student_dashboard"))

        saved_prompt = exam["exam_prompt"] if "exam_prompt" in exam.keys() and exam["exam_prompt"] else ""

        if exam["distribution_mode"] == "same":
            raw_questions = json.loads(strip_null_bytes(exam["shared_questions_json"]))
        else:
            variant = query_one(
                conn,
                "SELECT questions_json FROM student_exam_variants WHERE exam_id = ? AND student_id = ?",
                (exam_id, session["user_id"]),
            )
            if variant:
                raw_questions = json.loads(strip_null_bytes(variant["questions_json"]))
            else:
                seed_instruction = (
                    f"Generate a UNIQUE exam variant specifically for candidate ID #{session['user_id']}. "
                    f"Vary scenarios, numerical values, and phrasing so this paper "
                    f"is distinct from other students' papers while testing the exact same syllabus concepts."
                )
                raw_questions = generate_questions_with_ai(
                    exam["source_notes"],
                    exam["subject"],
                    exam["level"],
                    exam["num_questions"],
                    exam_prompt=saved_prompt,
                    variant_seed=seed_instruction,
                )
                execute_sql(
                    conn,
                    "INSERT INTO student_exam_variants (exam_id, student_id, questions_json) VALUES (?, ?, ?)",
                    (exam_id, session["user_id"], strip_null_bytes(json.dumps(raw_questions))),
                )
                conn.commit()

        questions = []
        for q in raw_questions:
            item = dict(q)
            qtype = (item.get("question_type") or "mcq").strip().lower()
            item["question_type"] = "code" if qtype == "code" else "mcq"
            item["diagram_svg"] = sanitize_svg(item.get("diagram_svg"))
            questions.append(item)

        now_ts = int(datetime.now(timezone.utc).timestamp())
        duration_seconds = int(exam["duration_minutes"]) * 60

        if not existing_sub and not exam_sess:
            execute_sql(
                conn,
                "INSERT INTO exam_sessions (exam_id, student_id, started_at_ts) VALUES (?, ?, ?)",
                (exam_id, session["user_id"], now_ts),
            )
            conn.commit()
            started_at_ts = now_ts
        elif exam_sess:
            started_at_ts = int(exam_sess["started_at_ts"])
        else:
            started_at_ts = now_ts

        remaining_seconds = max(0, duration_seconds - (now_ts - started_at_ts))

        if request.method == "POST" and not existing_sub:
            auto_submitted = (
                request.form.get("auto_submitted") == "1"
                or (now_ts - started_at_ts) >= duration_seconds
                or not enforce_exam_time_limit(started_at_ts, exam["duration_minutes"])
            )
            score = 0
            gradable_count = 0
            student_answers = {}
            for idx, q in enumerate(questions):
                if q["question_type"] == "code":
                    code_val = strip_null_bytes(request.form.get(f"q_code_{idx}", ""))
                    student_answers[str(idx)] = code_val
                else:
                    gradable_count += 1
                    chosen = strip_null_bytes(request.form.get(f"q_{idx}", ""))
                    student_answers[str(idx)] = chosen
                    if chosen == q.get("correct_option"):
                        score += 1

            total_marks = gradable_count if gradable_count > 0 else len(questions)
            pct = calc_percentage(score, total_marks)
            now_display = datetime.now().strftime("%d %B, %Y %H:%M")
            execute_sql(
                conn,
                """INSERT INTO submissions (exam_id, student_id, score, total_marks, answers_json, submitted_at)
                   VALUES (?, ?, ?, ?, ?, ?)""",
                (
                    exam_id,
                    session["user_id"],
                    score,
                    total_marks,
                    strip_null_bytes(json.dumps(student_answers)),
                    now_display,
                ),
            )
            execute_sql(
                conn,
                "DELETE FROM exam_sessions WHERE exam_id = ? AND student_id = ?",
                (exam_id, session["user_id"]),
            )
            execute_sql(
                conn,
                """UPDATE live_exam_progress
                   SET answers_json = ?, status = 'submitted', updated_at = ?
                   WHERE exam_id = ? AND student_id = ?""",
                (strip_null_bytes(json.dumps(student_answers)), now_display, exam_id, session["user_id"]),
            )
            conn.commit()

            existing_sub = query_one(
                conn,
                "SELECT * FROM submissions WHERE exam_id = ? AND student_id = ?",
                (exam_id, session["user_id"]),
            )
            if auto_submitted:
                flash(f"Exam submitted automatically. You scored {score} out of {total_marks} ({pct}%).", "success")
            else:
                flash(f"Exam submitted! You scored {score} out of {total_marks} ({pct}%). Marks sent to your teacher.", "success")
    finally:
        conn.close()

    return render_template(
        "take_exam.html",
        exam=exam,
        questions=questions,
        submission=existing_sub,
        remaining_seconds=remaining_seconds,
        today_date=datetime.now().strftime("%dth %B, %Y"),
    )


@app.route("/site-icon")
def site_icon():
    return send_from_directory("templates", "IMAGE.ico", mimetype="image/x-icon")


if __name__ == "__main__":
    init_db()
    port = int(os.environ.get("PORT", 5000))
    app.run(host="0.0.0.0", port=port, debug=os.environ.get("FLASK_DEBUG", "0") == "1")
