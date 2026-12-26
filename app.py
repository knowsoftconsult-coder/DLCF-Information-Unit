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
from reportlab.pdfgen import canvas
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

app = Flask(__name__, static_folder='static')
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
    "sectional": os.environ.get("PASSWORD_SECTIONAL", "111"),
    "messages": os.environ.get("PASSWORD_MESSAGES", "222"),
    "attendance": os.environ.get("PASSWORD_ATTENDANCE", "333"),
    "missing": os.environ.get("PASSWORD_MISSING", "444"),
    "admin": os.environ.get("PASSWORD_ADMIN", "555"),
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


def add_logo_to_story(story):
    """Insert logo at the beginning of a PDF story if available."""
    logo_path = os.path.join(APP_DIR, "static", "deeper-life-logo.png")
    if os.path.exists(logo_path):
        try:
            from reportlab.platypus import Image as RLImage
            img = RLImage(logo_path, width=40*mm, height=40*mm)
            story.insert(0, img)
            story.insert(1, Spacer(1, 6*mm))
        except Exception:
            pass
    return story

def connect_db():
    os.makedirs(os.path.dirname(os.path.abspath(DB_PATH)), exist_ok=True)
    con = sqlite3.connect(DB_PATH, timeout=30)
    con.row_factory = sqlite3.Row
    return con


def insert_sample_data():
    """Insert rich deletable sample data so charts and reports look complete."""
    now = datetime.now().isoformat(timespec="seconds")
    with connect_db() as con:
        existing = con.execute("SELECT COUNT(*) FROM reports WHERE signature_name = 'SAMPLE'").fetchone()[0]
        if existing > 0:
            return "Sample data already exists"
        
        units_sample = [
            ("Usher Section", 17, "Brother John", "08012345678"),
            ("Children", 14, "Sister Mary", "08087654321"),
            ("Kitchen Workers", 12, "Brother Peter", "07011112222"),
            ("Security", 11, "Brother James", "08099998888"),
            ("Prayer Warrior Section", 11, "Sister Grace", "08123456789"),
            ("Accommodation", 8, "Brother David", "07055556666"),
            ("Welfare Section", 6, "Sister Peace", "08044443333"),
            ("Transport Section", 5, "Brother Paul", "08111112222"),
        ]
        days = [
            ("Day 1", "24 December 2026"),
            ("Day 2", "25 December 2026"),
            ("Day 3", "26 December 2026"),
            ("Day 4", "27 December 2026"),
            ("Day 5", "28 December 2026"),
        ]
        progress_texts = [
            "Smooth operations throughout the day. Workers arrived on time and served with joy.",
            "Excellent coordination. New volunteers integrated well into the team.",
            "All sessions covered effectively. Positive feedback from participants.",
            "Strong teamwork observed. Equipment and materials were adequate.",
            "Successful day with high spiritual atmosphere. No major incidents."
        ]
        challenge_texts = [
            "Slight delay in transport for some workers in the morning.",
            "Need additional helpers during peak hours.",
            "One equipment item required minor repair.",
            "Weather affected outdoor movement briefly.",
            "Some workers needed clearer instructions on rotation."
        ]
        rec_texts = [
            "Begin transport arrangement 30 minutes earlier next time.",
            "Recruit two more volunteers for this section.",
            "Schedule equipment check the evening before.",
            "Prepare indoor alternative plans for outdoor activities.",
            "Hold a short briefing each morning before duty starts."
        ]
        
        for day_idx, (day_name, date_str) in enumerate(days):
            for u_idx, (unit, expected, leader, phone) in enumerate(units_sample):
                present = max(1, expected - (u_idx % 3) - (day_idx % 2))
                prog = progress_texts[(day_idx + u_idx) % len(progress_texts)]
                chal = challenge_texts[(day_idx + u_idx) % len(challenge_texts)]
                rec = rec_texts[(day_idx + u_idx) % len(rec_texts)]
                con.execute("""
                    INSERT INTO reports (submitted_at, retreat_day, retreat_date, unit, expected_count, present_count,
                    leader_name, leader_phone, progress, challenges, recommendations, signature_name)
                    VALUES (?,?,?,?,?,?,?,?,?,?,?,?)
                """, (now, day_name, date_str, unit, expected, present, leader, phone, prog, chal, rec, "SAMPLE"))
        
        # Messages
        messages = [
            ("24 December 2026", "07:00", "08:30", "Faith Clinic", "Pastor W.F. Kumuyi", "The Power of Prayer", "Luke 18:1", "Persistent prayer | Faith that moves mountains", "Powerful session, many prayed through. SAMPLE"),
            ("25 December 2026", "09:00", "10:30", "Morning Message", "Pastor R.A. Hassan", "Holiness and Victory", "Hebrews 12:14", "Purity | Separation | Power", "Clear and practical message. SAMPLE"),
            ("26 December 2026", "14:00", "15:30", "Bible Teaching", "Group Pastors", "The Atoning Blood", "1 John 1:7", "Cleansing | Access | Victory", "Interactive and well received. SAMPLE"),
        ]
        for m in messages:
            con.execute("""
                INSERT INTO messages (submitted_at, report_date, time_started, time_ended, session, minister, topic, bible_text, subtopics, observation)
                VALUES (?,?,?,?,?,?,?,?,?,?)
            """, (now, *m))
        
        # Attendance (expanded categories)
        att = [
            ("24 December 2026", "Morning Message", 180, 240, 35, 25, 30, 35, 12, 8, 12, 18, 5, 4),
            ("25 December 2026", "Bible Teaching", 160, 220, 30, 25, 28, 30, 10, 8, 10, 15, 4, 3),
            ("26 December 2026", "Evening Message", 200, 260, 40, 30, 35, 40, 15, 10, 15, 20, 6, 5),
        ]
        for a in att:
            con.execute("""
                INSERT INTO attendance (submitted_at, report_date, session, brothers, sisters, youth_boys, youth_girls, children_boys, children_girls, campus_boys, campus_girls, visitors_men, visitors_women, visitors_boys, visitors_girls)
                VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
            """, (now, *a))
        
        # Missing items
        con.execute("""
            INSERT INTO missing_items (submitted_at, report_date, unit, item_description, location_last_seen, reporter_name, reporter_phone, notes)
            VALUES (?, '24 December 2026', 'Usher Section', 'Black Bible (King James)', 'Main auditorium front row', 'Brother James', '08099998888', 'SAMPLE - Please delete when live data starts')
        """, (now,))
        
        con.commit()
    return "Rich sample data inserted successfully"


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
        
        # Ensure newer columns exist
        for col in ["youth_boys", "youth_girls", "campus_boys", "campus_girls"]:
            try:
                con.execute(f"ALTER TABLE attendance ADD COLUMN {col} INTEGER DEFAULT 0")
            except Exception:
                pass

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

@app.route("/admin/sample-data", methods=["POST"])
@admin_required
def load_sample_data():
    try:
        msg = insert_sample_data()
        flash(msg, "success")
    except Exception as e:
        flash(f"Failed to load sample data: {str(e)}", "error")
    return redirect(url_for("admin"))

@app.route("/admin/delete-sample", methods=["POST"])
@admin_required
def delete_sample_data():
    with connect_db() as con:
        con.execute("DELETE FROM reports WHERE signature_name = 'SAMPLE'")
        con.execute("DELETE FROM messages WHERE observation LIKE '%SAMPLE%'")
        con.execute("DELETE FROM attendance WHERE report_date LIKE '%December 2026%' AND brothers > 100")
        con.execute("DELETE FROM missing_items WHERE notes LIKE '%SAMPLE%'")
        con.commit()
    flash("All sample data deleted. Ready for live data.", "success")
    return redirect(url_for("admin"))

@app.route("/admin")
@admin_required
def admin():
    with connect_db() as con:
        sectional = [dict(r) for r in con.execute("SELECT * FROM reports ORDER BY id DESC").fetchall()]
        messages = [dict(r) for r in con.execute("SELECT * FROM messages ORDER BY id DESC").fetchall()]
        attendance = [dict(r) for r in con.execute("SELECT * FROM attendance ORDER BY id DESC").fetchall()]
        missing = [dict(r) for r in con.execute("SELECT * FROM missing_items ORDER BY id DESC").fetchall()]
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
        story = add_logo_to_story(story)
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


@app.route("/admin/final-report/<fmt>")
@admin_required
def final_report(fmt):
    with connect_db() as con:
        reports = con.execute("SELECT * FROM reports ORDER BY retreat_date, unit").fetchall()
        messages = con.execute("SELECT * FROM messages ORDER BY report_date").fetchall()
        attendance = con.execute("SELECT * FROM attendance ORDER BY report_date").fetchall()
        missing = con.execute("SELECT * FROM missing_items ORDER BY report_date").fetchall()

    if fmt == "pdf":
        buf = io.BytesIO()
        doc = SimpleDocTemplate(buf, pagesize=A4, rightMargin=15*mm, leftMargin=15*mm, topMargin=15*mm, bottomMargin=15*mm)
        styles = getSampleStyleSheet()
        story = []
        story = add_logo_to_story(story)
        
        # Cover-like title
        story.append(Paragraph("DCLM DECEMBER 2026 RETREAT", styles["Title"]))
        story.append(Paragraph("Information and Secretariat Section — Consolidated Final Report", styles["Heading2"]))
        story.append(Spacer(1, 12))
        
        # Executive Summary
        story.append(Paragraph("CHAPTER ONE — EXECUTIVE SUMMARY", styles["Heading1"]))
        total_expected = sum(r["expected_count"] for r in reports) or 0
        total_present = sum(r["present_count"] for r in reports) or 0
        story.append(Paragraph(f"Total expected workers across units: <b>{total_expected}</b>", styles["Normal"]))
        story.append(Paragraph(f"Total present workers recorded: <b>{total_present}</b>", styles["Normal"]))
        story.append(Paragraph(f"Number of sectional reports submitted: <b>{len(reports)}</b>", styles["Normal"]))
        story.append(Paragraph(f"Message reports: <b>{len(messages)}</b> | Attendance records: <b>{len(attendance)}</b> | Missing items: <b>{len(missing)}</b>", styles["Normal"]))
        story.append(Spacer(1, 12))
        
        # Sectional Reports
        story.append(Paragraph("CHAPTER TWO — SECTIONAL REPORTS", styles["Heading1"]))
        for r in reports:
            story.append(Paragraph(f"<b>{r['retreat_date']} — {r['unit']}</b>", styles["Heading2"]))
            story.append(Paragraph(f"Leader: {r['leader_name']} | Expected: {r['expected_count']} | Present: {r['present_count']}", styles["Normal"]))
            story.append(Paragraph(f"<b>Progress:</b> {r['progress'] or '-'}", styles["Normal"]))
            story.append(Paragraph(f"<b>Challenges:</b> {r['challenges'] or '-'}", styles["Normal"]))
            story.append(Paragraph(f"<b>Recommendations:</b> {r['recommendations'] or '-'}", styles["Normal"]))
            story.append(Spacer(1, 8))
        
        # Messages
        story.append(Paragraph("CHAPTER THREE — MESSAGES & MINISTRATIONS", styles["Heading1"]))
        for m in messages:
            story.append(Paragraph(f"<b>{m['report_date']} — {m['session']}: {m['topic']}</b>", styles["Heading2"]))
            story.append(Paragraph(f"Minister: {m['minister']} | Bible Text: {m['bible_text'] or '-'}", styles["Normal"]))
            story.append(Paragraph(f"Observation: {m['observation'] or '-'}", styles["Normal"]))
            if m["picture_path"]:
                story.append(Paragraph("(Picture uploaded — available in system)", styles["Italic"]))
            story.append(Spacer(1, 8))
        
        # Attendance summary
        story.append(Paragraph("CHAPTER FOUR — ATTENDANCE SUMMARY", styles["Heading1"]))
        if attendance:
            data = [["Date", "Session", "Brothers", "Sisters", "Youth", "Total"]]
            for a in attendance:
                tot = (a["brothers"] or 0) + (a["sisters"] or 0) + (a["youth"] or 0) + (a["young_adult"] or 0) + (a["campus"] or 0)
                data.append([a["report_date"], a["session"], a["brothers"], a["sisters"], a["youth"], tot])
            t = Table(data, colWidths=[30*mm, 40*mm, 20*mm, 20*mm, 20*mm, 20*mm])
            t.setStyle(TableStyle([("GRID", (0,0), (-1,-1), 0.5, colors.grey), ("BACKGROUND", (0,0), (-1,0), colors.HexColor("#1F4E79")), ("TEXTCOLOR", (0,0), (-1,0), colors.white)]))
            story.append(t)
        else:
            story.append(Paragraph("No attendance records yet.", styles["Normal"]))
        
        story.append(Spacer(1, 12))
        story.append(Paragraph("CHAPTER FIVE — RECOMMENDATIONS & MISSING ITEMS", styles["Heading1"]))
        story.append(Paragraph("Missing Items Reported:", styles["Heading2"]))
        for mi in missing:
            story.append(Paragraph(f"• {mi['report_date']}: {mi['item_description']} (Reported by {mi['reporter_name']})", styles["Normal"]))
        
        doc.build(story)
        buf.seek(0)
        return send_file(buf, as_attachment=True, download_name="DCLM_Final_Report.pdf", mimetype="application/pdf")

    if fmt == "word":
        doc = Document()
        doc.add_heading("DCLM DECEMBER 2026 RETREAT", 0)
        doc.add_heading("Consolidated Final Report — Information & Secretariat", 1)
        
        doc.add_heading("Chapter One — Executive Summary", 1)
        doc.add_paragraph(f"Sectional reports: {len(reports)}")
        doc.add_paragraph(f"Message reports: {len(messages)}")
        doc.add_paragraph(f"Attendance records: {len(attendance)}")
        doc.add_paragraph(f"Missing items: {len(missing)}")
        
        doc.add_heading("Chapter Two — Sectional Reports", 1)
        for r in reports:
            doc.add_heading(f"{r['retreat_date']} — {r['unit']}", 2)
            doc.add_paragraph(f"Leader: {r['leader_name']} | Expected: {r['expected_count']} | Present: {r['present_count']}")
            doc.add_paragraph(f"Progress: {r['progress'] or '-'}")
            doc.add_paragraph(f"Challenges: {r['challenges'] or '-'}")
            doc.add_paragraph(f"Recommendations: {r['recommendations'] or '-'}")
        
        doc.add_heading("Chapter Three — Messages", 1)
        for m in messages:
            doc.add_heading(f"{m['session']}: {m['topic']}", 2)
            doc.add_paragraph(f"Minister: {m['minister']} | {m['report_date']}")
            doc.add_paragraph(m["observation"] or "-")
        
        buf = io.BytesIO()
        doc.save(buf)
        buf.seek(0)
        return send_file(buf, as_attachment=True, download_name="DCLM_Final_Report.docx", mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document")

    abort(400)

@app.route("/health")
def health():
    return {"status": "ok"}


init_db()

# Auto-insert sample data on first run if no real data exists
try:
    with connect_db() as con:
        count = con.execute("SELECT COUNT(*) FROM reports").fetchone()[0]
        if count == 0:
            insert_sample_data()
            print("Sample data auto-loaded for preview")
except Exception as e:
    print("Sample auto-load skipped:", e)

if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", 5000)))

# ---------- MISSING ITEMS ----------
@app.route("/missing", methods=["GET", "POST"])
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
    
    # Header with logo
    c.setFillColor(navy)
    c.rect(0, height - 32*mm, width, 32*mm, fill=1, stroke=0)
    
    # Logo (left side)
    logo_path = os.path.join(APP_DIR, "static", "deeper-life-logo.png")
    if os.path.exists(logo_path):
        try:
            c.drawImage(logo_path, 8*mm, height - 28*mm, width=22*mm, height=22*mm, mask='auto', preserveAspectRatio=True)
        except Exception:
            pass
    
    c.setFillColor(colors.white)
    c.setFont("Helvetica-Bold", 14)
    c.drawCentredString(width/2 + 8*mm, height - 14*mm, "DCLM DECEMBER 2026 RETREAT")
    c.setFont("Helvetica", 9)
    c.drawCentredString(width/2 + 8*mm, height - 20*mm, "Information and Secretariat Section")
    c.setFont("Helvetica", 8)
    c.drawCentredString(width/2 + 8*mm, height - 26*mm, title)
    
    y = height - 42*mm
    c.setFillColor(blue)
    c.roundRect(12*mm, y-7*mm, width-24*mm, 7*mm, 2, fill=1, stroke=0)
    c.setFillColor(colors.white)
    c.setFont("Helvetica-Bold", 10)
    c.drawString(15*mm, y-5*mm, "Reporting Form")
    y -= 14*mm
    
    for label, field_name in fields:
        c.setFillColor(colors.black)
        c.setFont("Helvetica-Bold", 9)
        c.drawString(12*mm, y, label)
        
        # Larger height for narrative fields
        is_long = any(k in field_name.lower() for k in ["progress", "challenges", "recommendations", "observation", "subtopics", "notes"])
        field_h = 28*mm if is_long else 8*mm
        
        c.acroForm.textfield(
            name=field_name,
            x=12*mm, y=y - field_h - 2*mm,
            width=180*mm, height=field_h,
            borderColor=navy, fillColor=yellow, textColor=colors.black,
            forceBorder=True, fontSize=9,
            fieldFlags="multiline" if is_long else ""
        )
        y -= (field_h + 6*mm)
        if y < 30*mm:
            c.showPage()
            y = height - 20*mm
    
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
            ("Progress Recorded Today", "progress"),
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
            ("Adult Men", "brothers"), ("Adult Women", "sisters"),
            ("Youth Boys", "youth_boys"), ("Youth Girls", "youth_girls"),
            ("Children Boys", "children_boys"), ("Children Girls", "children_girls"),
            ("Campus Boys", "campus_boys"), ("Campus Girls", "campus_girls"),
            ("Visitors Men", "visitors_men"), ("Visitors Women", "visitors_women")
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


init_db()

# Auto-insert sample data on first run if no real data exists
try:
    with connect_db() as con:
        count = con.execute("SELECT COUNT(*) FROM reports").fetchone()[0]
        if count == 0:
            insert_sample_data()
            print("Sample data auto-loaded for preview")
except Exception as e:
    print("Sample auto-load skipped:", e)

if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", 5000)))
