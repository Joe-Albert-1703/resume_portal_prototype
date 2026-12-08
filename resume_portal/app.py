import base64
import io
import os
import re
import uuid
import zipfile
from datetime import datetime
from pathlib import Path

from flask import Flask, jsonify, request, send_file, send_from_directory
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_LEFT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import mm
from reportlab.platypus import (
    SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, KeepTogether
)
from reportlab.lib.utils import ImageReader
from pypdf import PdfReader

BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = BASE_DIR / "data"
PHOTO_DIR = DATA_DIR / "photos"
OUTPUT_DIR = BASE_DIR / "output"
WORKBOOK = DATA_DIR / "resumes.xlsx"

app = Flask(__name__, static_folder="static")
app.config["MAX_CONTENT_LENGTH"] = 8 * 1024 * 1024  # 8 MB request limit

SHEETS = {
    "Students": ["student_id", "name", "email", "phone", "dob", "passport",
                 "address", "college", "photo_path", "submitted_at"],
    "Education": ["student_id", "year", "examination", "institution", "board", "percentage"],
    "Experience": ["student_id", "company", "location", "designation", "start_date",
                   "end_date", "project_role", "details"],
    "Projects": ["student_id", "title", "details"],
    "Extracurriculars": ["student_id", "activity"],
}

def ensure_workbook():
    DATA_DIR.mkdir(exist_ok=True)
    PHOTO_DIR.mkdir(exist_ok=True)
    OUTPUT_DIR.mkdir(exist_ok=True)
    if not WORKBOOK.exists():
        wb = Workbook()
        ws = wb.active
        ws.title = "Students"
        for sheet_name, headers in SHEETS.items():
            ws = wb[sheet_name] if sheet_name in wb.sheetnames else wb.create_sheet(sheet_name)
            ws.append(headers)
            for cell in ws[1]:
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = PatternFill("solid", fgColor="344054")
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions
        wb.save(WORKBOOK)

def clean(value, limit=500):
    value = str(value or "").strip()
    return value[:limit]

def rows_as_dicts(ws):
    values = list(ws.values)
    if not values:
        return []
    headers = values[0]
    return [dict(zip(headers, row)) for row in values[1:] if any(v is not None for v in row)]

def get_student_data(student_id):
    ensure_workbook()
    wb = load_workbook(WORKBOOK, data_only=True)
    student_rows = rows_as_dicts(wb["Students"])
    student = next((r for r in student_rows if str(r["student_id"]) == str(student_id)), None)
    if not student:
        return None
    result = dict(student)
    for sheet_name in ("Education", "Experience", "Projects", "Extracurriculars"):
        result[sheet_name.lower()] = [
            r for r in rows_as_dicts(wb[sheet_name])
            if str(r["student_id"]) == str(student_id)
        ]
    return result

def all_student_data():
    ensure_workbook()
    wb = load_workbook(WORKBOOK, data_only=True)
    ids = [str(r["student_id"]) for r in rows_as_dicts(wb["Students"])]
    return [get_student_data(sid) for sid in ids]

def save_photo(data_url, student_id):
    if not data_url or "," not in data_url:
        return ""
    header, encoded = data_url.split(",", 1)
    match = re.match(r"data:image/(png|jpeg|jpg|webp);base64", header, re.I)
    if not match:
        return ""
    extension = match.group(1).lower().replace("jpeg", "jpg")
    try:
        raw = base64.b64decode(encoded, validate=True)
    except Exception:
        return ""
    if len(raw) > 5 * 1024 * 1024:
        return ""
    path = PHOTO_DIR / f"{student_id}.{extension}"
    path.write_bytes(raw)
    return str(path.relative_to(BASE_DIR))

def normalise_payload(data):
    data = data or {}
    student = {
        "name": clean(data.get("name"), 100),
        "email": clean(data.get("email"), 120),
        "phone": clean(data.get("phone"), 30),
        "dob": clean(data.get("dob"), 40),
        "passport": clean(data.get("passport"), 40),
        "address": clean(data.get("address"), 250),
        "college": clean(data.get("college") or "College name and logo", 100),
    }
    education = []
    for item in (data.get("education") or [])[:5]:
        if any(clean(item.get(k)) for k in ("year", "examination", "institution", "board", "percentage")):
            education.append({k: clean(item.get(k), 100) for k in
                              ("year", "examination", "institution", "board", "percentage")})
    experience = []
    for item in (data.get("experience") or [])[:3]:
        if any(clean(item.get(k)) for k in ("company", "designation", "details")):
            experience.append({k: clean(item.get(k), 500 if k == "details" else 100)
                               for k in ("company", "location", "designation", "start_date",
                                         "end_date", "project_role", "details")})
    projects = []
    for item in (data.get("projects") or [])[:4]:
        if clean(item.get("title")) or clean(item.get("details")):
            projects.append({"title": clean(item.get("title"), 120),
                             "details": clean(item.get("details"), 500)})
    extracurriculars = [clean(x, 160) for x in (data.get("extracurriculars") or [])[:4] if clean(x)]
    return student, education, experience, projects, extracurriculars

def make_pdf(data):
    """One shared renderer is used by both preview and final ZIP generation."""
    student, education, experience, projects, extracurriculars = normalise_payload({
        **data,
        "education": data.get("education", []),
        "experience": data.get("experience", []),
        "projects": data.get("projects", []),
        "extracurriculars": data.get("extracurriculars", []),
    })
    buffer = io.BytesIO()
    styles = getSampleStyleSheet()
    body = ParagraphStyle("ResumeBody", parent=styles["Normal"], fontName="Helvetica",
                          fontSize=8.2, leading=10, spaceAfter=2)
    small = ParagraphStyle("ResumeSmall", parent=body, fontSize=7.4, leading=8.8)
    bold = ParagraphStyle("ResumeBold", parent=body, fontName="Helvetica-Bold")
    section_style = ParagraphStyle("Section", parent=bold, fontSize=9, leading=11)
    bullet_style = ParagraphStyle("Bullet", parent=body, leftIndent=12, firstLineIndent=-7,
                                  bulletIndent=0, spaceAfter=3)
    doc = SimpleDocTemplate(buffer, pagesize=A4, rightMargin=16*mm, leftMargin=16*mm,
                            topMargin=39*mm, bottomMargin=20*mm,
                            title=f"{student['name']} - Resume")
    story = []

    def section(label):
        t = Table([[Paragraph(label, section_style)]], colWidths=[178*mm])
        t.setStyle(TableStyle([
            ("BACKGROUND", (0,0), (-1,-1), colors.HexColor("#D9D9D9")),
            ("LEFTPADDING", (0,0), (-1,-1), 4),
            ("RIGHTPADDING", (0,0), (-1,-1), 4),
            ("TOPPADDING", (0,0), (-1,-1), 2),
            ("BOTTOMPADDING", (0,0), (-1,-1), 2),
        ]))
        story.extend([t, Spacer(1, 3)])

    if experience:
        section("Professional Experience")
        for exp in experience:
            heading = " - ".join(x for x in [
                exp["company"], exp["location"], exp["designation"],
                ", ".join(x for x in [exp["start_date"], exp["end_date"]] if x)
            ] if x)
            block = [Paragraph(f"<b>{heading}</b>", body)]
            if exp["project_role"] or exp["details"]:
                block.append(Paragraph(
                    f"• <b>{exp['project_role'] or 'Project / Role'}:</b> {exp['details']}",
                    bullet_style))
            story.extend([KeepTogether(block), Spacer(1, 2)])

    if education:
        section("Education")
        table_data = [[
            Paragraph("<b>Year</b>", small), Paragraph("<b>Examination</b>", small),
            Paragraph("<b>Institution/College Name</b>", small),
            Paragraph("<b>University/Board Name</b>", small),
            Paragraph("<b>Percentage</b>", small)
        ]]
        for e in education:
            table_data.append([Paragraph(e[k] or " ", small) for k in
                               ("year", "examination", "institution", "board", "percentage")])
        table = Table(table_data, colWidths=[17*mm, 40*mm, 55*mm, 48*mm, 18*mm], repeatRows=1)
        table.setStyle(TableStyle([
            ("GRID", (0,0), (-1,-1), 0.45, colors.black),
            ("BACKGROUND", (0,0), (-1,0), colors.HexColor("#F0F0F0")),
            ("VALIGN", (0,0), (-1,-1), "MIDDLE"),
            ("LEFTPADDING", (0,0), (-1,-1), 3),
            ("RIGHTPADDING", (0,0), (-1,-1), 3),
            ("TOPPADDING", (0,0), (-1,-1), 3),
            ("BOTTOMPADDING", (0,0), (-1,-1), 3),
        ]))
        story.extend([table, Spacer(1, 7)])

    if projects:
        section("Other Projects")
        for project in projects:
            block = []
            if project["title"]:
                block.append(Paragraph(f"<b>{project['title']}</b>", body))
            if project["details"]:
                block.append(Paragraph(f"• {project['details']}", bullet_style))
            if block:
                story.extend([KeepTogether(block), Spacer(1, 3)])

    if extracurriculars:
        section("Extracurriculars")
        for activity in extracurriculars:
            story.append(Paragraph(f"• {activity}", bullet_style))

    if not any([experience, education, projects, extracurriculars]):
        story.append(Paragraph("Resume details have not been provided.", body))

    photo_path = BASE_DIR / data.get("photo_path", "") if data.get("photo_path") else None

    def draw_page(canvas, document):
        canvas.saveState()
        width, height = A4
        canvas.setFont("Helvetica-Bold", 10)
        canvas.drawCentredString(width/2, height - 12*mm, student["college"] or "College name and logo")
        canvas.setLineWidth(1.2)
        canvas.line(16*mm, height - 18*mm, width - 16*mm, height - 18*mm)
        canvas.setFont("Helvetica-Bold", 14)
        canvas.drawCentredString(width/2, height - 27*mm, student["name"].upper() or "STUDENT NAME")

        # Photo placeholder/preview at the upper-right, like the supplied template.
        px, py, pw, ph = width - 41*mm, height - 43*mm, 25*mm, 28*mm
        canvas.setStrokeColor(colors.HexColor("#777777"))
        canvas.rect(px, py, pw, ph, stroke=1, fill=0)
        if photo_path and photo_path.exists():
            try:
                canvas.drawImage(ImageReader(str(photo_path)), px+1, py+1, pw-2, ph-2,
                                 preserveAspectRatio=True, anchor="c", mask="auto")
            except Exception:
                canvas.setFont("Helvetica", 7)
                canvas.drawCentredString(px+pw/2, py+ph/2, "Photo")
        else:
            canvas.setFont("Helvetica", 8)
            canvas.drawCentredString(px+pw/2, py+ph/2, "Photo")

        canvas.setStrokeColor(colors.black)
        canvas.setLineWidth(0.5)
        canvas.line(16*mm, 14*mm, width-16*mm, 14*mm)
        footer = (f"Mobile: {student['phone'] or '—'}; Email: {student['email'] or '—'}; "
                  f"Date of Birth: {student['dob'] or '—'};")
        footer2 = (f"Passport Number: {student['passport'] or '—'}; "
                   f"Permanent Address: {student['address'] or '—'}")
        canvas.setFont("Helvetica-Oblique", 7)
        canvas.drawCentredString(width/2, 10*mm, footer[:155])
        canvas.drawCentredString(width/2, 6.5*mm, footer2[:155])
        canvas.restoreState()

    doc.build(story, onFirstPage=draw_page, onLaterPages=draw_page)
    pdf_bytes = buffer.getvalue()
    # Safety check: reject rather than silently deliver a multi-page resume.
    if len(PdfReader(io.BytesIO(pdf_bytes)).pages) != 1:
        raise ValueError("This resume is too long for one page. Please shorten the details.")
    return pdf_bytes

@app.get("/")
def index():
    return send_from_directory("static", "index.html")

@app.get("/<path:path>")
def static_files(path):
    return send_from_directory("static", path)

@app.get("/api/stats")
def stats():
    ensure_workbook()
    return jsonify({"students": len(all_student_data())})

@app.post("/api/preview")
def preview():
    try:
        data = request.get_json(force=True)
        # Preview photo is written to a temporary file so the PDF renderer is identical.
        preview_id = "preview_" + uuid.uuid4().hex
        photo_path = save_photo(data.get("photo_data"), preview_id)
        data["photo_path"] = photo_path
        try:
            pdf = make_pdf(data)
        finally:
            if photo_path:
                (BASE_DIR / photo_path).unlink(missing_ok=True)
        return send_file(io.BytesIO(pdf), mimetype="application/pdf",
                         download_name="resume-preview.pdf")
    except ValueError as exc:
        return jsonify({"error": str(exc)}), 400
    except Exception as exc:
        app.logger.exception("Preview failed")
        return jsonify({"error": "Could not create preview. Check the entered details."}), 400

@app.post("/api/submit")
def submit():
    try:
        ensure_workbook()
        data = request.get_json(force=True)
        student, education, experience, projects, extracurriculars = normalise_payload(data)
        if not student["name"] or not student["email"]:
            return jsonify({"error": "Name and email are required."}), 400
        student_id = uuid.uuid4().hex[:12]
        photo_path = save_photo(data.get("photo_data"), student_id)
        wb = load_workbook(WORKBOOK)
        wb["Students"].append([student_id, student["name"], student["email"], student["phone"],
                               student["dob"], student["passport"], student["address"],
                               student["college"], photo_path, datetime.now().isoformat(timespec="seconds")])
        for e in education:
            wb["Education"].append([student_id] + [e[k] for k in
                ("year", "examination", "institution", "board", "percentage")])
        for e in experience:
            wb["Experience"].append([student_id] + [e[k] for k in
                ("company", "location", "designation", "start_date", "end_date",
                 "project_role", "details")])
        for p in projects:
            wb["Projects"].append([student_id, p["title"], p["details"]])
        for activity in extracurriculars:
            wb["Extracurriculars"].append([student_id, activity])
        wb.save(WORKBOOK)
        return jsonify({"message": "Resume details submitted successfully.", "student_id": student_id})
    except Exception:
        app.logger.exception("Submission failed")
        return jsonify({"error": "Could not save submission. Please try again."}), 400

@app.post("/api/generate-zip")
def generate_zip():
    try:
        students = all_student_data()
        if not students:
            return jsonify({"error": "There are no student submissions yet."}), 400
        memory_file = io.BytesIO()
        errors = []
        with zipfile.ZipFile(memory_file, "w", zipfile.ZIP_DEFLATED) as archive:
            for student in students:
                try:
                    pdf = make_pdf(student)
                    safe_name = re.sub(r"[^A-Za-z0-9_-]+", "_", student["name"]).strip("_") or "student"
                    archive.writestr(f"{safe_name}_{student['student_id']}.pdf", pdf)
                except ValueError as exc:
                    errors.append(f"{student['name']}: {exc}")
        if errors:
            return jsonify({"error": "ZIP not created. Shorten these resumes and try again: " + " | ".join(errors)}), 400
        memory_file.seek(0)
        return send_file(memory_file, mimetype="application/zip", as_attachment=True,
                         download_name="all_student_resumes.zip")
    except Exception:
        app.logger.exception("ZIP generation failed")
        return jsonify({"error": "Could not generate the ZIP file."}), 500

if __name__ == "__main__":
    ensure_workbook()
    print("Resume portal running at http://127.0.0.1:5000")
    app.run(host="127.0.0.1", port=5000, debug=True)
