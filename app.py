import os
import json
from io import BytesIO
from datetime import datetime
from functools import wraps
from urllib.parse import urlparse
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
else:
    import sqlite3

app = Flask(__name__)
app.secret_key = os.environ.get("SECRET_KEY", "change-this-in-production")

ai_client = genai.Client(api_key=os.environ.get("GEMINI_API_KEY"))


def get_db():
    if USE_POSTGRES:
        conn = psycopg2.connect(DATABASE_URL)
        return conn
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
    if USE_POSTGRES:
        with conn.cursor() as cur:
            cur.execute("""
                CREATE TABLE IF NOT EXISTS users (
                    id SERIAL PRIMARY KEY,
                    full_name TEXT NOT NULL,
                    email TEXT UNIQUE NOT NULL,
                    password_hash TEXT NOT NULL,
                    role TEXT NOT NULL CHECK(role IN ('teacher', 'student')),
                    school_campus TEXT DEFAULT 'SUBJECT GIRLS''',
                    subject_or_class TEXT DEFAULT 'COMPUTER SCIENCE'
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
    else:
        cur = conn.cursor()
        cur.executescript("""
            CREATE TABLE IF NOT EXISTS users (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                full_name TEXT NOT NULL,
                email TEXT UNIQUE NOT NULL,
                password_hash TEXT NOT NULL,
                role TEXT NOT NULL CHECK(role IN ('teacher', 'student')),
                school_campus TEXT DEFAULT 'SUBJECT GIRLS''',
                subject_or_class TEXT DEFAULT 'COMPUTER SCIENCE'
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
    conn.commit()
    conn.close()


# Ensure tables exist when Gunicorn imports app
try:
    init_db()
except Exception as e:
    print("DB init warning:", e)
