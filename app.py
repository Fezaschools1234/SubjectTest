import os
import re
import json
import time
import random
from io import BytesIO
from datetime import datetime, timezone
from functools import wraps
from flask import Flask, render_template, request, redirect, url_for, session, flash
from werkzeug.security import generate_password_hash, check_password_hash
from pydantic import BaseModel, Field
from google import genai
from pypdf import PdfReader
from docx import Document
from pptx import Presentation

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

CLASS_LEVELS = [
    "FORM ONE",
    "FORM TWO",
    "FORM THREE",
    "FORM FIVE",
    "FORM SIX",
]

SUBJECT_CHOICES = [
    "COMPUTER SCIENCE",
    "INFORMATION AND COMPUTER STUDIES",
    "MATHEMATICS",
    "PHYSICS",
    "CHEMISTRY",
    "BIOLOGY",
    "GEOGRAPHY",
    "ENGLISH LANGUAGE",
    "HISTORY",
    "ECONOMICS",
]


class MCQItem(BaseModel):
    question_text: str = Field(
        description="Clear academic multiple-choice question text. Use LaTeX like $x^2 + 2x + 1 = 0$ or $$\\frac{a}{b}$$ for math equations when needed."
    )
    diagram_svg: str | None = Field(
        default=None,
        description="Optional valid inline <svg viewBox='0 0 500 220' width='100%' style='max-width:520px;height:auto;' xmlns='http://www.w3.org/2000/svg'>...</svg> diagram (such as a logic circuit, direct memory mapping block diagram, or geometric/graph diagram) when the prompt or question asks for an image/diagram. Use null if no diagram is needed."
    )
    option_a: str = Field(description="Option A text without 'A.' prefix. May include LaTeX math.")
    option_b: str = Field(description="Option B text without 'B.' prefix. May include LaTeX math.")
    option_c: str = Field(description="Option C text without 'C.' prefix. May include LaTeX math.")
    option_d: str = Field(description="Option D text without 'D.' prefix. May include LaTeX math.")
    correct_option: str = Field(description="Single uppercase letter: A, B, C, or D.")


class GeneratedExamPaper(BaseModel):
    questions: list[MCQItem]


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


def calc_percentage(score, total_marks) -> float:
    if not total_marks or int(total_marks) <= 0:
        return 0.0
    return round((float(score) / float(total_marks)) * 100.0, 1)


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


def init_db():
    conn = get_db()
    try:
        if USE_POSTGRES:
            with conn.cursor() as cur:
                cur.execute("""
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
        else:
            cur = conn.cursor()
            cur.executescript("""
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
                flash("Unauthorized access for your account role.", "
