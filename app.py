import io, os, re, sqlite3, zipfile, json
from datetime import datetime
from pathlib import Path

import pandas as pd
import barcode
from barcode.writer import ImageWriter
from flask import Flask, render_template, request, redirect, url_for, flash, send_file, jsonify

APP_DIR = Path(__file__).resolve().parent
DB_PATH = APP_DIR / "students.db"
BARCODE_DIR = APP_DIR / "static" / "barcodes"
BARCODE_DIR.mkdir(parents=True, exist_ok=True)
BARCODE_OPTIONS = {
    "module_width": 0.25, "module_height": 18, "quiet_zone": 3,
    "font_size": 10, "text_distance": 8, "write_text": False,
}

app = Flask(__name__)
app.secret_key = os.environ.get("SECRET_KEY", "change-this-development-key")
app.config["MAX_CONTENT_LENGTH"] = 20 * 1024 * 1024

ALIASES = {
    "usn": ["usn", "university seat number", "seat number", "student usn",
            "faculty id", "staff id", "employee id", "teacher id", "id"],
    "person_type": ["person type", "type", "category", "role", "user type"],
    "name": ["name", "student name", "faculty name", "staff name", "full name"],
    "section": ["section", "sec"],
    "branch": ["branch", "department", "dept"],
    "semester": ["semester", "sem"],
}

def db():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn

def normalize(value):
    return re.sub(r"[^a-z0-9]", "", str(value or "").strip().lower())

def init_db():
    with db() as conn:
        conn.execute("""CREATE TABLE IF NOT EXISTS students (
            usn TEXT PRIMARY KEY, details TEXT NOT NULL, updated_at TEXT NOT NULL)""")
        conn.execute("""CREATE TABLE IF NOT EXISTS scans (
            id INTEGER PRIMARY KEY AUTOINCREMENT, usn TEXT NOT NULL,
            scanned_at TEXT NOT NULL, status TEXT NOT NULL)""")
        columns = {r["name"] for r in conn.execute("PRAGMA table_info(students)")}
        if "unique_code" not in columns:
            conn.execute("ALTER TABLE students ADD COLUMN unique_code TEXT")
        if "person_type" not in columns:
            conn.execute("ALTER TABLE students ADD COLUMN person_type TEXT NOT NULL DEFAULT 'Student'")
        rows = conn.execute("SELECT usn, details, unique_code FROM students").fetchall()
        for row in rows:
            if not row["unique_code"]:
                conn.execute("UPDATE students SET unique_code=? WHERE usn=?",
                             ("STU-" + re.sub(r"[^A-Z0-9]", "", row["usn"].upper()), row["usn"]))
        conn.execute("CREATE UNIQUE INDEX IF NOT EXISTS idx_students_unique_code ON students(unique_code)")

def get_student_columns(df):
    normalized = {normalize(c): c for c in df.columns}
    result = {}
    for key, choices in ALIASES.items():
        for choice in choices:
            if normalize(choice) in normalized:
                result[key] = normalized[normalize(choice)]
                break
    if "usn" not in result:
        raise ValueError("Excel must contain USN for students or Faculty ID / Staff ID for faculty.")
    return result

def make_barcode(unique_code, output_path=None):
    code = barcode.get("code128", str(unique_code), writer=ImageWriter())
    if output_path:
        return code.save(str(output_path), options=BARCODE_OPTIONS.copy())
    buffer = io.BytesIO()
    code.write(buffer, options=BARCODE_OPTIONS.copy())
    buffer.seek(0)
    return buffer

def load_students():
    with db() as conn:
        rows = conn.execute("SELECT usn, unique_code, person_type, details FROM students ORDER BY person_type, usn").fetchall()
    return [(r["usn"], r["unique_code"], r["person_type"], json.loads(r["details"])) for r in rows]

@app.route("/")
def index():
    people = load_students()
    with db() as conn:
        scan_count = conn.execute("SELECT COUNT(*) FROM scans").fetchone()[0]
    return render_template("index.html", students=people, scan_count=scan_count)

@app.post("/upload")
def upload_excel():
    file = request.files.get("excel_file")
    if not file or not file.filename.lower().endswith((".xlsx", ".xls", ".csv")):
        flash("Choose an Excel (.xlsx, .xls) or CSV file.", "error")
        return redirect(url_for("index"))
    try:
        if file.filename.lower().endswith(".csv"):
            sheets = {"Records": pd.read_csv(file)}
        else:
            # Read every worksheet so Students and Faculty can be kept in one workbook.
            sheets = pd.read_excel(file, sheet_name=None)

        added = 0
        with db() as conn:
            for sheet_name, raw_df in sheets.items():
                df = raw_df.fillna("")
                if df.empty:
                    continue
                columns = get_student_columns(df)
                sheet_is_faculty = normalize(sheet_name) in ["faculty", "staff", "teachers"]
                for _, row in df.iterrows():
                    identifier = str(row[columns["usn"]]).strip().upper()
                    if not identifier or identifier.lower() == "nan":
                        continue
                    details = {}
                    for col in df.columns:
                        value = row[col]
                        if hasattr(value, "item"):
                            value = value.item()
                        details[str(col)] = str(value).strip()

                    type_value = str(row[columns["person_type"]]).strip().lower() if "person_type" in columns else ""
                    is_faculty = sheet_is_faculty or any(
                        word in type_value for word in ["faculty", "staff", "teacher", "lecturer"]
                    )
                    if not type_value and not is_faculty:
                        is_faculty = any(
                            normalize(k) in ["facultyid", "staffid", "employeeid", "teacherid"]
                            for k in df.columns
                        )
                        designation = " ".join(
                            str(v).lower() for k, v in details.items()
                            if normalize(k) in ["designation", "role"]
                        )
                        is_faculty = is_faculty or any(
                            w in designation for w in ["faculty", "professor", "lecturer", "assistant professor"]
                        )

                    person_type = "Faculty" if is_faculty else "Student"
                    prefix = "FAC-" if is_faculty else "STU-"
                    unique_code = prefix + re.sub(r"[^A-Z0-9]", "", identifier)
                    conn.execute("""INSERT INTO students(usn, details, updated_at, unique_code, person_type)
                        VALUES(?,?,?,?,?) ON CONFLICT(usn) DO UPDATE SET
                        details=excluded.details, updated_at=excluded.updated_at,
                        unique_code=excluded.unique_code, person_type=excluded.person_type""",
                        (identifier, json.dumps(details, ensure_ascii=False),
                         datetime.now().isoformat(timespec="seconds"), unique_code, person_type))
                    added += 1
        flash(f"Imported/updated {added} student and faculty records successfully.", "success")
    except Exception as exc:
        flash(f"Could not import Excel: {exc}", "error")
    return redirect(url_for("index"))

def find_person(identifier):
    with db() as conn:
        return conn.execute("SELECT usn, unique_code, person_type, details FROM students WHERE upper(usn)=? OR upper(unique_code)=?",
                            (identifier.strip().upper(), identifier.strip().upper())).fetchone()

@app.get("/student/<usn>")
def student_details(usn):
    row = find_person(usn)
    if not row:
        return jsonify({"ok": False, "message": "Record not found. Check the USN / Faculty ID / unique code or upload the correct Excel sheet."}), 404
    details = json.loads(row["details"])
    return jsonify({"ok": True, "usn": row["usn"], "unique_code": row["unique_code"],
                    "person_type": row["person_type"], "details": details,
                    "barcode_url": url_for("barcode_image", usn=row["unique_code"])})

@app.get("/barcode/<usn>.png")
def barcode_image(usn):
    row = find_person(usn)
    if not row:
        return "Record not found", 404
    image_buffer = make_barcode(row["unique_code"])
    return send_file(image_buffer, mimetype="image/png", download_name=f'{row["unique_code"]}.png')

@app.get("/download-all")
def download_all():
    people = load_students()
    if not people:
        flash("Upload the student and faculty Excel sheet first.", "error")
        return redirect(url_for("index"))
    memory = io.BytesIO()
    with zipfile.ZipFile(memory, "w", zipfile.ZIP_DEFLATED) as zf:
        for _, unique_code, _, _ in people:
            image = make_barcode(unique_code)
            zf.writestr(f"barcodes/{unique_code}.png", image.getvalue())
    memory.seek(0)
    return send_file(memory, mimetype="application/zip", as_attachment=True,
                     download_name="all_person_barcodes.zip")

@app.post("/scan")
def scan():
    data = request.get_json(silent=True) or request.form
    code = str(data.get("usn", data.get("code", ""))).strip().upper()
    if not code:
        return jsonify({"ok": False, "message": "No barcode value received. Please scan again or enter the unique code."}), 400
    person = find_person(code)
    with db() as conn:
        conn.execute("INSERT INTO scans(usn, scanned_at, status) VALUES(?,?,?)",
                     (code, datetime.now().isoformat(timespec="seconds"), "SUCCESS" if person else "NOT_FOUND"))
    if not person:
        return jsonify({"ok": False, "message": "Invalid or unreadable barcode. Scan again or enter the unique code."}), 404
    return student_details(person["unique_code"])

@app.get("/health")
def health():
    return jsonify({"status": "running"})

if __name__ == "__main__":
    init_db()
    app.run(host="127.0.0.1", port=5000, debug=True)
