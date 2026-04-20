import os
import sqlite3
import json
import uuid
import datetime
import random
import docx
import io
import re
import csv
from flask import Flask, render_template, request, jsonify, Response, redirect, url_for

app = Flask(__name__)
# Секретный ключ для сессий и защиты данных
app.secret_key = os.environ.get('SECRET_KEY', 'smartgrade_secret_2026')

# --- НАСТРОЙКА БАЗЫ ДАННЫХ ---
# На хостинге (например, Render) используется переменная окружения DATABASE_URL
DATABASE_URL = os.environ.get('DATABASE_URL')

def get_db_connection():
    if DATABASE_URL:
        # Подключение к PostgreSQL (для сервера)
        import psycopg2
        from psycopg2.extras import RealDictCursor
        conn = psycopg2.connect(DATABASE_URL, sslmode='require')
        return conn
    else:
        # Подключение к SQLite (локально)
        conn = sqlite3.connect('smartgrade.db', check_same_thread=False)
        conn.row_factory = sqlite3.Row
        return conn

def init_db():
    conn = get_db_connection()
    cur = conn.cursor()
    
    # Таблица тестов
    cur.execute('''
        CREATE TABLE IF NOT EXISTS tests (
            test_id TEXT PRIMARY KEY,
            name TEXT,
            time_limit INTEGER,
            questions TEXT,
            created_at TEXT
        )
    ''')
    
    # Таблица результатов
    if DATABASE_URL:
        cur.execute('''
            CREATE TABLE IF NOT EXISTS results (
                id SERIAL PRIMARY KEY,
                test_id TEXT,
                student_name TEXT,
                student_group TEXT,
                status TEXT,
                score INTEGER,
                total INTEGER,
                timestamp TEXT
            )
        ''')
    else:
        cur.execute('''
            CREATE TABLE IF NOT EXISTS results (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                test_id TEXT,
                student_name TEXT,
                student_group TEXT,
                status TEXT,
                score INTEGER,
                total INTEGER,
                timestamp TEXT
            )
        ''')
    
    conn.commit()
    cur.close()
    conn.close()

# Инициализация БД при запуске приложения
init_db()

# --- ЛОГИКА ПАРСИНГА DOCX ---
def parse_docx(file_stream):
    doc = docx.Document(file_stream)
    questions = []
    current_q = None
    for para in doc.paragraphs:
        text = para.text.strip()
        if not text: continue
        # Определение начала вопроса
        if re.match(r'^\d+[\.\)]?\s+', text):
            if current_q and current_q["answer"]: questions.append(current_q)
            clean_q_text = re.sub(r'^\d+[\.\)]?\s+', '', text)
            current_q = {"q": clean_q_text, "options": [], "answer": ""}
        elif current_q is not None:
            # Определение вариантов ответов
            match = re.match(r'^([А-ЯA-Zа-яa-z])[\.\)]?\s+(.*)', text)
            if match:
                letter = match.group(1).upper()
                clean_opt_text = match.group(2).strip()
                current_q["options"].append(clean_opt_text)
                # По правилам проекта: вариант "А" — всегда правильный
                if letter in ['A', 'А']: current_q["answer"] = clean_opt_text
            else:
                current_q["options"].append(text)
                if len(current_q["options"]) == 1: current_q["answer"] = text
    if current_q and current_q["answer"]: questions.append(current_q)
    return questions

# --- ОСНОВНЫЕ МАРШРУТЫ ---

@app.route('/')
def index():
    # Перенаправляем с главной на панель учителя
    return redirect(url_for('teacher_dashboard'))

@app.route('/teacher', methods=['GET', 'POST'])
def teacher_dashboard():
    if request.method == 'POST':
        test_name = request.form.get('test_name')
        time_limit = int(request.form.get('time_limit', 15))
        test_id = str(uuid.uuid4())[:8] 
        file = request.files.get('test_file')
        
        if file and file.filename.endswith('.docx'):
            file_stream = io.BytesIO(file.read())
            questions = parse_docx(file_stream)
            if not questions: return "Ошибка: не удалось распознать вопросы в файле!"
            
            conn = get_db_connection()
            cur = conn.cursor()
            query = 'INSERT INTO tests (test_id, name, time_limit, questions, created_at) VALUES (%s, %s, %s, %s, %s)' if DATABASE_URL else 'INSERT INTO tests VALUES (?, ?, ?, ?, ?)'
            cur.execute(query, (test_id, test_name, time_limit, json.dumps(questions, ensure_ascii=False), str(datetime.datetime.now())))
            conn.commit()
            cur.close()
            conn.close()
            return render_template('success.html', test_name=test_name, test_id=test_id)
    return render_template('teacher.html')

@app.route('/results/<test_id>')
def view_results(test_id):
    conn = get_db_connection()
    cur = conn.cursor()
    
    cur.execute('SELECT * FROM tests WHERE test_id = %s' if DATABASE_URL else 'SELECT * FROM tests WHERE test_id = ?', (test_id,))
    row = cur.fetchone()
    if not row: return "Тест не найден!", 404
    test = dict(zip(['test_id', 'name', 'time_limit', 'questions', 'created_at'], row))
    
    cur.execute('SELECT * FROM results WHERE test_id = %s ORDER BY id DESC' if DATABASE_URL else 'SELECT * FROM results WHERE test_id = ? ORDER BY id DESC', (test_id,))
    db_results = cur.fetchall()
    
    cur.close()
    conn.close()
    return render_template('results.html', test=test, results=db_results)

@app.route('/export/<test_id>')
def export_results(test_id):
    conn = get_db_connection()
    cur = conn.cursor()
    cur.execute('SELECT student_name, student_group, status, score, total, timestamp FROM results WHERE test_id = %s ORDER BY id DESC' if DATABASE_URL else 'SELECT student_name, student_group, status, score, total, timestamp FROM results WHERE test_id = ? ORDER BY id DESC', (test_id,))
    db_results = cur.fetchall()
    cur.close()
    conn.close()

    def generate():
        data = io.StringIO()
        writer = csv.writer(data, delimiter=';') 
        data.write('\ufeff') # Метка BOM для корректной кириллицы в Excel
        writer.writerow(['Студент', 'Группа', 'Статус', 'Баллы', 'Всего вопросов', 'Дата'])
        yield data.getvalue()
        data.seek(0)
        data.truncate(0)

        for row in db_results:
            # Универсальный доступ к данным для SQLite и Postgres
            if hasattr(row, 'keys'):
                res = [row['student_name'], row['student_group'], row['status'], row['score'], row['total'], row['timestamp']]
            else:
                res = list(row)
            writer.writerow(res)
            yield data.getvalue()
            data.seek(0)
            data.truncate(0)

    response = Response(generate(), mimetype='text/csv')
    response.headers.set("Content-Disposition", f"attachment; filename=results_{test_id}.csv")
    return response

@app.route('/test/<test_id>', methods=['GET', 'POST'])
def student_login(test_id):
    conn = get_db_connection()
    cur = conn.cursor()
    cur.execute('SELECT * FROM tests WHERE test_id = %s' if DATABASE_URL else 'SELECT * FROM tests WHERE test_id = ?', (test_id,))
    row = cur.fetchone()
    conn.close()
    if not row: return "Тест не найден!", 404
    
    test = dict(zip(['test_id', 'name', 'time_limit', 'questions', 'created_at'], row))
    test['questions'] = json.loads(test['questions'])
    
    if request.method == 'POST':
        student_name = request.form.get('student_name')
        group = request.form.get('group')
        shuffled = test['questions'].copy()
        random.shuffle(shuffled)
        for q in shuffled: random.shuffle(q['options'])
        return render_template('test_active.html', test={"name": test["name"], "questions": shuffled, "test_id": test_id, "time_limit": test["time_limit"]}, student_name=student_name, group=group)
    
    return render_template('student_login.html', test=test)

@app.route('/submit_test', methods=['POST'])
def submit_test():
    data = request.json
    conn = get_db_connection()
    cur = conn.cursor()
    
    cur.execute('SELECT questions FROM tests WHERE test_id = %s' if DATABASE_URL else 'SELECT questions FROM tests WHERE test_id = ?', (data['test_id'],))
    questions_json = cur.fetchone()[0]
    questions = json.loads(questions_json)
    
    score = 0
    corrects = {q['q']: q['answer'] for q in questions}
    for q_t, ans in data.get('answers', {}).items():
        if corrects.get(q_t) == ans: score += 1
        
    query = '''INSERT INTO results (test_id, student_name, student_group, status, score, total, timestamp) VALUES (%s, %s, %s, %s, %s, %s, %s)''' if DATABASE_URL else '''INSERT INTO results (test_id, student_name, student_group, status, score, total, timestamp) VALUES (?, ?, ?, ?, ?, ?, ?)'''
    cur.execute(query, (data['test_id'], data['student_name'], data['group'], data['status'], score, len(questions), datetime.datetime.now().strftime("%d.%m.%Y %H:%M")))
    
    conn.commit()
    cur.close()
    conn.close()
    return jsonify({"score": score, "total": len(questions)})

if __name__ == '__main__':
    # Автоматическое определение порта для хостинга
    port = int(os.environ.get("PORT", 5000))
    app.run(host='0.0.0.0', port=port)