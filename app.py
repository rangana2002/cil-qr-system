from flask import Flask, request, render_template, redirect, url_for, send_file
import sqlite3
from datetime import datetime, date, time, timedelta
from io import BytesIO
from openpyxl import Workbook

app = Flask(__name__)

import os

DB = os.environ.get("DB_PATH", "checklist.db")

# Only Line 3 for now
MACHINE_LINES = ["Line 3"]
TASKS = ["cleaning", "inspection", "lubrication"]


# =========================
# Database helpers
# =========================
def db_connect():
    con = sqlite3.connect(DB)
    con.row_factory = sqlite3.Row
    return con


def init_db():
    con = db_connect()
    cur = con.cursor()

    cur.execute("""
        CREATE TABLE IF NOT EXISTS logs (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            shift_key TEXT NOT NULL,
            shift_name TEXT NOT NULL,
            log_date TEXT NOT NULL,
            log_time TEXT NOT NULL,
            employee_id TEXT NOT NULL,
            name TEXT NOT NULL,
            line TEXT NOT NULL,
            task TEXT NOT NULL
        )
    """)

    # Prevent duplicate completion per shift + line + task
    cur.execute("""
        CREATE UNIQUE INDEX IF NOT EXISTS idx_unique_shift_task
        ON logs (shift_key, line, task)
    """)

    con.commit()
    con.close()


# Initialize DB at startup (Flask 3 compatible)
init_db()


# =========================
# Shift logic
# =========================
def current_shift(now=None):
    """
    DAY   : 07:00 - 18:59
    NIGHT : 19:00 - 06:59 (next day)
    """
    now = now or datetime.now()
    t = now.time()

    day_start = time(7, 0, 0)
    night_start = time(19, 0, 0)

    if day_start <= t < night_start:
        d = now.date().isoformat()
        return f"{d}-DAY", "DAY"
    else:
        if t < day_start:
            d = (now.date() - timedelta(days=1)).isoformat()
        else:
            d = now.date().isoformat()
        return f"{d}-NIGHT", "NIGHT"


# =========================
# Routes
# =========================
@app.get("/")
def home():
    return redirect(url_for("dashboard"))


@app.get("/dashboard")
def dashboard():
    shift_key, shift_name = current_shift()

    con = db_connect()
    cur = con.cursor()

    cur.execute(
        "SELECT line, task, name, employee_id, log_time FROM logs WHERE shift_key=?",
        (shift_key,)
    )
    rows = cur.fetchall()
    con.close()

    # Build status map
    status = {line: {task: None for task in TASKS} for line in MACHINE_LINES}

    for r in rows:
        status[r["line"]][r["task"]] = {
            "name": r["name"],
            "employee_id": r["employee_id"],
            "time": r["log_time"]
        }

    return render_template(
        "dashboard.html",
        date=date.today().isoformat(),
        shift=shift_name,
        lines=MACHINE_LINES,
        tasks=TASKS,
        status=status
    )


@app.post("/submit")
def submit():
    name = (request.form.get("name") or "").strip()
    employee_id = (request.form.get("employee_id") or "").strip()
    line = request.form.get("line")
    task = request.form.get("task")

    if not name or not employee_id:
        return "Name and Employee ID are required", 400

    if line not in MACHINE_LINES or task not in TASKS:
        return "Invalid line or task", 400

    now = datetime.now()
    shift_key, shift_name = current_shift(now)
    d = now.date().isoformat()
    t = now.strftime("%H:%M:%S")

    con = db_connect()
    cur = con.cursor()

    try:
        cur.execute(
            """
            INSERT INTO logs
            (shift_key, shift_name, log_date, log_time, employee_id, name, line, task)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (shift_key, shift_name, d, t, employee_id, name, line, task),
        )
        con.commit()

    except sqlite3.IntegrityError:
        # Already done for this shift + line + task
        pass

    finally:
        con.close()

    return redirect(url_for("dashboard"))


@app.get("/export/excel")
def export_excel():
    con = db_connect()
    cur = con.cursor()

    cur.execute("""
        SELECT shift_key, shift_name, log_date, log_time,
               line, task, employee_id, name
        FROM logs
        ORDER BY id DESC
    """)
    rows = cur.fetchall()
    con.close()

    wb = Workbook()
    ws = wb.active
    ws.title = "CIL Logs"

    headers = [
        "Shift Key", "Shift",
        "Date", "Time",
        "Machine Line", "Task",
        "Employee ID", "Name"
    ]
    ws.append(headers)

    for r in rows:
        ws.append([
            r["shift_key"], r["shift_name"],
            r["log_date"], r["log_time"],
            r["line"], r["task"],
            r["employee_id"], r["name"]
        ])

    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)

    filename = f"cil_logs_{date.today().isoformat()}.xlsx"
    return send_file(
        buf,
        as_attachment=True,
        download_name=filename,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


# =========================
# Run server
# =========================
if __name__ == "__main__":
    print("🚀 Flask server running")
    print("🌐 http://127.0.0.1:5000/dashboard")
    app.run(host="0.0.0.0", port=5000, debug=True)