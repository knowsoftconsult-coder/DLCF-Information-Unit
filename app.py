import os
import io
import csv
import sqlite3
from datetime import datetime
from functools import wraps
from flask import (
    Flask, render_template, request, redirect, url_for, flash,
    session, send_file, abort, jsonify
)
from werkzeug.utils import secure_filename
from reportlab.lib.pagesizes import A4
from reportlab.lib import colors
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, Image as RLImage
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import mm
from docx import Document
from docx.shared import Inches, Pt
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import BarChart, PieChart, LineChart, Reference
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

app = Flask(__name__)
APP_DIR = os.path.dirname(os.path.abspath(__file__))
VOLUME_PATH = os.environ.get("RAILWAY_VOLUME_MOUNT_PATH", APP_DIR)
DB_PATH = os.environ.get("DCLM_DB_PATH", os.path.join(VOLUME_PATH, "dclm_reports.db"))
UPLOAD_FOLDER = os.path.join(VOLUME_PATH, "uploads")
os.makedirs(UPLOAD_FOLDER, exist_ok=True)
app.config["UPLOAD_FOLDER"] = UPLOAD_FOLDER
app.config["MAX_CONTENT_LENGTH"] = 1 * 1024 * 1024  # 1 MB

app.secret_key = os.environ.get("FLASK_SECRET_KEY", "change-this-secret")

# Passwords (set via Railway variables)
PASSWORDS = {
    "sectional": os.environ.get("PASSWORD_SECTIONAL", "Sectional#2026Retreat"),
    "messages": os.environ.get("PASSWORD_MESSAGES", "Messages#2026Retreat"),
    "attendance": os.environ.get("PASSWORD_ATTENDANCE", "Attendance#2026Retreat"),
    "missing": os.environ.get("PASSWORD_MISSING", "Missing#2026Retreat"),
    "admin": os.environ.get("PASSWORD_ADMIN", "Admin#2026Retreat!"),
}

UNITS = {
    "Usher Section": 17, "Transport Section": 1, "Life Press": 1, "Children": 14,
    "Welfare Section": 4, "Accommodation": 2, "Prayer Warrior Section": 11,
    "Security": 11, "Electrical Section": 4, "Supermarket Attendance": 4,
    "Kitchen Workers": 12, "Counselling Units": 2, "Social Media & Online": 2,
    "Information Section": 5, "Water / Works": 2,
}
RETREAT_DAYS = {
    "Day 1": "24 December 2026", "Day 2": "25 December 2026",
    "Day 3": "26 December 2026", "Day 4": "27 December 2026",
    "Day 5": "28 December 2026",
}
SESSIONS = [
    "Faith Clinic", "Morning Message", "Bible Teaching", "Bible Study",
    "Believers' Ministry", "Evening Message", "Revival Session", "Others"
]

def connect_db():
    os.makedirs(os.path.dirname(os.path.abspath(DB_PATH)), exist_ok=True)
    con = sqlite3.connect(DB_PATH, timeout=30)
    con.row_factory = sqlite3.Row
    return con

def init_db():
    with connect_db() as con:
        con.execute("""
            CREATE TABLE IF NOT EXISTS reports (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                submitted_at TEXT, retreat_day TEXT, retreat_date TEXT, unit TEXT,
                expected_count INTEGER, present_count INTEGER, leader_name TEXT,
                leader_phone TEXT, progress TEXT, challenges TEXT,
                recommendations TEXT, signature_name TEXT
            )
        """)
        con.execute("""
            CREATE TABLE IF NOT EXISTS messages (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                submitted_at TEXT, report_date TEXT, time_started TEXT, time_ended TEXT,
                session TEXT, minister TEXT, topic TEXT, bible_text TEXT,
                subtopics TEXT, observation TEXT, picture_path TEXT
            )
        """)
        con.execute("""
            CREATE TABLE IF NOT EXISTS attendance (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                submitted_at TEXT, report_date TEXT, session TEXT,
                brothers INTEGER DEFAULT 0, sisters INTEGER DEFAULT 0,
                youth INTEGER DEFAULT 0, young_adult INTEGER DEFAULT 0,
                campus INTEGER DEFAULT 0, children_girls INTEGER DEFAULT 0,
                children_boys INTEGER DEFAULT 0, visitors_men INTEGER DEFAULT 0,
                visitors_women INTEGER DEFAULT 0, visitors_boys INTEGER DEFAULT 0,
                visitors_girls INTEGER DEFAULT 0
            )
        """)
        con.execute("""
            CREATE TABLE IF NOT EXISTS missing_items (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                submitted_at TEXT, report_date TEXT, unit TEXT,
                item_description TEXT, location_last_seen TEXT,
                reporter_name TEXT, reporter_phone TEXT, notes TEXT
            )
        """)
        con.commit()

def section_required(section):
    def decorator(fn):
        @wraps(fn)
        def wrapper(*args, **kwargs):
            if not session.get(f"{section}_auth") and not session.get("admin_auth"):
                return redirect(url_for("login", section=section, next=request.path))
            return fn(*args, **kwargs)
        return wrapper
    return decorator

def admin_required(fn):
    @wraps(fn)
    def wrapper(*args, **kwargs):
        if not session.get("admin_auth"):
            return redirect(url_for("login", section="admin", next=request.path))
        return fn(*args, **kwargs)
    return wrapper

@app.context_processor
def inject():
    return {"units": UNITS, "retreat_days": RETREAT_DAYS, "sessions": SESSIONS}

@app.route("/")
def home():
    return render_template("home.html")

@app.route("/login/<section>", methods=["GET", "POST"])
def login(section):
    if section not in PASSWORDS:
        abort(404)
    if request.method == "POST":
        if request.form.get("password") == PASSWORDS[section]:
            session[f"{section}_auth"] = True
            if section == "admin":
                session["admin_auth"] = True
            return redirect(request.args.get("next") or url_for("home"))
        flash("Incorrect password.", "error")
    return render_template("login.html", section=section)

@app.route("/logout")
def logout():
    session.clear()
    return redirect(url_for("home"))

# ---------- SECTIONAL ----------
@app.route("/sectional", methods=["GET", "POST"])
@section_required("sectional")
def sectional():
    if request.method == "POST":
        report_date = request.form.get("report_date", "")
        unit = request.form.get("unit")
        if not report_date or unit not in UNITS:
            flash("Please enter a valid date and select a unit.", "error")
            return redirect(url_for("sectional"))
        try:
            present = int(request.form.get("present_count") or 0)
        except ValueError:
            present = 0
        expected = UNITS[unit]
        with connect_db() as con:
            con.execute("""
                INSERT INTO reports (submitted_at, retreat_day, retreat_date, unit,
                expected_count, present_count, leader_name, leader_phone, progress,
                challenges, recommendations, signature_name)
                VALUES (?,?,?,?,?,?,?,?,?,?,?,?)
            """, (
                datetime.now().isoformat(), report_date, report_date, unit, expected, present,
                request.form.get("leader_name",""), request.form.get("leader_phone",""),
                request.form.get("progress",""), request.form.get("challenges",""),
                request.form.get("recommendations",""), request.form.get("signature_name","")
            ))
            con.commit()
        flash("Sectional report saved.", "success")
        return redirect(url_for("sectional"))
    return render_template("sectional.html")

# ---------- MESSAGES ----------
@app.route("/messages", methods=["GET", "POST"])
@section_required("messages")
def messages():
    if request.method == "POST":
        picture_path = None
        if "picture" in request.files:
            f = request.files["picture"]
            if f and f.filename:
                filename = secure_filename(f.filename)
                picture_path = os.path.join("uploads", filename)
                f.save(os.path.join(app.config["UPLOAD_FOLDER"], filename))
        with connect_db() as con:
            con.execute("""
                INSERT INTO messages (submitted_at, report_date, time_started, time_ended,
                session, minister, topic, bible_text, subtopics, observation, picture_path)
                VALUES (?,?,?,?,?,?,?,?,?,?,?)
            """, (
                datetime.now().isoformat(),
                request.form.get("report_date"),
                request.form.get("time_started"),
                request.form.get("time_ended"),
                request.form.get("session"),
                request.form.get("minister"),
                request.form.get("topic"),
                request.form.get("bible_text"),
                request.form.get("subtopics"),
                request.form.get("observation"),
                picture_path
            ))
            con.commit()
        flash("Message report saved.", "success")
        return redirect(url_for("messages"))
    return render_template("messages.html")

# ---------- ATTENDANCE ----------
@app.route("/attendance", methods=["GET", "POST"])
@section_required("attendance")
def attendance():
    if request.method == "POST":
        fields = ["brothers","sisters","youth","young_adult","campus",
                  "children_girls","children_boys","visitors_men","visitors_women",
                  "visitors_boys","visitors_girls"]
        values = [int(request.form.get(f) or 0) for f in fields]
        with connect_db() as con:
            con.execute(f"""
                INSERT INTO attendance (submitted_at, report_date, session, {','.join(fields)})
                VALUES (?,?,?,{','.join(['?']*len(fields))})
            """, [datetime.now().isoformat(), request.form.get("report_date"),
                  request.form.get("session")] + values)
            con.commit()
        flash("Attendance saved.", "success")
        return redirect(url_for("attendance"))
    return render_template("attendance.html")

# ---------- ADMIN ----------
@app.route("/admin")
@admin_required
def admin():
    with connect_db() as con:
        sectional = con.execute("SELECT * FROM reports ORDER BY id DESC").fetchall()
        messages = con.execute("SELECT * FROM messages ORDER BY id DESC").fetchall()
        attendance = con.execute("SELECT * FROM attendance ORDER BY id DESC").fetchall()
        missing = con.execute("SELECT * FROM missing_items ORDER BY id DESC").fetchall()
    return render_template("admin.html", sectional=sectional, messages=messages, attendance=attendance, missing=missing)

@app.route("/admin/download/<fmt>")
@admin_required
def download(fmt):
    with connect_db() as con:
        reports = con.execute("SELECT * FROM reports ORDER BY retreat_day, unit").fetchall()
        messages = con.execute("SELECT * FROM messages ORDER BY report_date").fetchall()
        att = con.execute("SELECT * FROM attendance ORDER BY report_date").fetchall()

    if fmt == "excel":
        wb = Workbook()
        ws = wb.active
        ws.title = "Sectional Reports"
        headers = ["Day","Unit","Expected","Present","Leader","Progress","Challenges","Recommendations"]
        ws.append(headers)
        for r in reports:
            ws.append([r["retreat_day"], r["unit"], r["expected_count"], r["present_count"],
                       r["leader_name"], r["progress"], r["challenges"], r["recommendations"]])
        # Simple bar chart
        chart = BarChart()
        chart.title = "Present vs Expected"
        data = Reference(ws, min_col=3, min_row=1, max_col=4, max_row=min(16, len(reports)+1))
        chart.add_data(data, titles_from_data=True)
        ws.add_chart(chart, "J2")
        buf = io.BytesIO()
        wb.save(buf)
        buf.seek(0)
        return send_file(buf, as_attachment=True, download_name="DCLM_Reports.xlsx",
                         mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

    if fmt == "word":
        doc = Document()
        doc.add_heading("DCLM December 2026 Retreat – Consolidated Report", 0)
        doc.add_heading("Sectional Reports", 1)
        for r in reports:
            doc.add_heading(f"{r['retreat_day']} – {r['unit']}", 2)
            doc.add_paragraph(f"Expected: {r['expected_count']} | Present: {r['present_count']}")
            doc.add_paragraph(f"Progress: {r['progress'] or '-'}")
            doc.add_paragraph(f"Challenges: {r['challenges'] or '-'}")
            doc.add_paragraph(f"Recommendations: {r['recommendations'] or '-'}")
        buf = io.BytesIO()
        doc.save(buf)
        buf.seek(0)
        return send_file(buf, as_attachment=True, download_name="DCLM_Reports.docx",
                         mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document")

    if fmt == "pdf":
        buf = io.BytesIO()
        doc = SimpleDocTemplate(buf, pagesize=A4)
        styles = getSampleStyleSheet()
        story = [Paragraph("DCLM December 2026 Retreat – Consolidated Report", styles["Title"]), Spacer(1, 12)]
        for r in reports:
            story.append(Paragraph(f"<b>{r['retreat_day']} – {r['unit']}</b>", styles["Heading2"]))
            story.append(Paragraph(f"Expected: {r['expected_count']} | Present: {r['present_count']}", styles["Normal"]))
            story.append(Paragraph(f"<b>Progress:</b> {r['progress'] or '-'}", styles["Normal"]))
            story.append(Paragraph(f"<b>Challenges:</b> {r['challenges'] or '-'}", styles["Normal"]))
            story.append(Paragraph(f"<b>Recommendations:</b> {r['recommendations'] or '-'}", styles["Normal"]))
            story.append(Spacer(1, 10))
        doc.build(story)
        buf.seek(0)
        return send_file(buf, as_attachment=True, download_name="DCLM_Reports.pdf", mimetype="application/pdf")

    abort(400)

@app.route("/health")
def health():
    return {"status": "ok"}

init_db()

if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", 5000)))

# ---------- MISSING ITEMS ----------
@app.route("/missing", methods=["GET", "POST"])
@section_required("missing")
def missing():
    if request.method == "POST":
        with connect_db() as con:
            con.execute("""
                INSERT INTO missing_items (submitted_at, report_date, unit, item_description,
                location_last_seen, reporter_name, reporter_phone, notes)
                VALUES (?,?,?,?,?,?,?,?)
            """, (
                datetime.now().isoformat(),
                request.form.get("report_date"),
                request.form.get("unit"),
                request.form.get("item_description"),
                request.form.get("location_last_seen"),
                request.form.get("reporter_name"),
                request.form.get("reporter_phone"),
                request.form.get("notes")
            ))
            con.commit()
        flash("Missing item report saved.", "success")
        return redirect(url_for("missing"))
    return render_template("missing.html")

# ---------- PDF FORM DOWNLOADS ----------
def generate_section_pdf(title, fields):
    buf = io.BytesIO()
    c = canvas.Canvas(buf, pagesize=A4)
    width, height = A4
    navy = colors.HexColor("#1F4E79")
    blue = colors.HexColor("#2E75B6")
    yellow = colors.HexColor("#FFF2CC")
    
    c.setFillColor(navy)
    c.rect(0, height - 32*mm, width, 32*mm, fill=1, stroke=0)
    c.setFillColor(colors.white)
    c.setFont("Helvetica-Bold", 14)
    c.drawCentredString(width/2, height - 14*mm, "DCLM DECEMBER 2026 RETREAT")
    c.setFont("Helvetica", 9)
    c.drawCentredString(width/2, height - 20*mm, "Information and Secretariat Section")
    c.setFont("Helvetica", 8)
    c.drawCentredString(width/2, height - 26*mm, title)
    
    y = height - 42*mm
    c.setFillColor(blue)
    c.roundRect(12*mm, y-7*mm, width-24*mm, 7*mm, 2, fill=1, stroke=0)
    c.setFillColor(colors.white)
    c.setFont("Helvetica-Bold", 10)
    c.drawString(15*mm, y-5*mm, "Form Fields")
    y -= 14*mm
    
    for label, field_name in fields:
        c.setFillColor(colors.black)
        c.setFont("Helvetica-Bold", 9)
        c.drawString(12*mm, y, label)
        c.acroForm.textfield(
            name=field_name,
            x=12*mm, y=y-9*mm,
            width=180*mm, height=7*mm,
            borderColor=navy, fillColor=yellow, textColor=colors.black,
            forceBorder=True, fontSize=10
        )
        y -= 14*mm
    
    c.setFillColor(navy)
    c.rect(0, 0, width, 10*mm, fill=1, stroke=0)
    c.setFillColor(colors.white)
    c.setFont("Helvetica", 7)
    c.drawCentredString(width/2, 4*mm, "Paper form for users without phone access | Hand in to Information & Secretariat")
    c.save()
    buf.seek(0)
    return buf

@app.route("/download-form/<section>")
def download_form(section):
    forms = {
        "sectional": ("Sectional Daily Report Form", [
            ("Date", "date"), ("Unit / Section", "unit"), ("Unit Leader Name", "leader"),
            ("Expected Members", "expected"), ("Members Present", "present"),
            ("Unit Leader Name", "leader"), ("Progress Recorded Today", "progress"),
            ("Challenges Encountered", "challenges"), ("Recommendations", "recommendations"),
            ("Signature", "signature")
        ]),
        "messages": ("Messages Report Form", [
            ("Date", "date"), ("Session", "session"), ("Minister", "minister"),
            ("Topic", "topic"), ("Bible Text", "bible"), ("Sub-topics", "subtopics"),
            ("General Observation", "observation")
        ]),
        "attendance": ("Attendance Report Form", [
            ("Date", "date"), ("Session", "session"),
            ("Brothers (Men)", "brothers"), ("Sisters (Female)", "sisters"),
            ("Youth", "youth"), ("Young Adult", "young_adult"),
            ("Campus", "campus"), ("Children Girls", "children_girls"),
            ("Children Boys", "children_boys"), ("Visitors Men", "visitors_men"),
            ("Visitors Women", "visitors_women")
        ]),
        "missing": ("Missing Items Report Form", [
            ("Date", "date"), ("Unit / Section", "unit"),
            ("Item Description", "item"), ("Location Last Seen", "location"),
            ("Reporter Name", "reporter"), ("Reporter Phone", "phone"),
            ("Additional Notes", "notes")
        ])
    }
    if section not in forms:
        abort(404)
    title, fields = forms[section]
    buf = generate_section_pdf(title, fields)
    return send_file(buf, as_attachment=True, download_name=f"DCLM_{section}_Form.pdf", mimetype="application/pdf")

@app.route("/health")
def health():
    return {"status": "ok"}

init_db()

if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", 5000)))
