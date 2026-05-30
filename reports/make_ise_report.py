from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.shared import Inches, Pt, RGBColor
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER
from reportlab.lib.pagesizes import letter
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import inch
from reportlab.platypus import (
    SimpleDocTemplate,
    Paragraph,
    Spacer,
    Table,
    TableStyle,
    PageBreak,
)


ROOT = Path(__file__).resolve().parent
DOCX_OUT = ROOT / "ISE2_Sentinel_AI_Report.docx"
PDF_OUT = ROOT / "ISE2_Sentinel_AI_Report.pdf"


student_info = [
    ("Roll No", "DS__"),
    ("Name", "Your Name"),
    ("PRN", "Your PRN"),
    ("Batch", "D1"),
    ("ISE Date", "May 18, 2026"),
    ("ISE Time", "11:00 AM"),
]

tool_mapping = [
    ("React + Vite", "Frontend dashboard, login flow, modules, and Sentinel chat widget (port 5173)"),
    ("Express.js", "Backend REST APIs for auth, posts, learning, labs, monitoring, and safety tips (port 5000)"),
    ("Firebase", "Authentication and Firestore-backed application data"),
    ("FastAPI", "Python AI service exposing the /chat endpoint with interactive API docs (port 8000)"),
    ("LangGraph", "Agent workflow routing awareness, quiz, and answer-evaluation flows"),
    ("SQLite", "Conversation checkpoint memory stored in sentinel_memory.db"),
    ("GitHub", "Version control repository: github.com/Samarthk2117/angadi"),
    ("Docker/Jenkins", "Optional deployment and CI/CD layer to be added for containerization and pipeline screenshots"),
]

commands = [
    ("1. Project Setup & Install Dependencies", [
        "git clone https://github.com/Samarthk2117/angadi.git",
        "cd angadi",
        "cd frontend && npm install",
        "cd ../backend && npm install",
        "cd ..",
        "python -m venv venv",
        r"venv\Scripts\activate",
        "pip install -r app/requirements.txt",
    ]),
    ("2. FastAPI AI Service", [
        "python -m uvicorn app.main:app --reload --port 8000",
        "# Open http://127.0.0.1:8000/docs for Swagger UI",
    ]),
    ("3. Express Backend API", [
        "cd backend",
        "node server.js",
        "# Open http://127.0.0.1:5000/api",
    ]),
    ("4. React Frontend Application", [
        "cd frontend",
        "npm run dev",
        "# Open http://127.0.0.1:5173",
    ]),
    ("5. GitHub Version Control", [
        "git init",
        "git add .",
        'git commit -m "Sentinel AI Cybersecurity Awareness Platform"',
        "git remote add origin https://github.com/Samarthk2117/angadi.git",
        "git branch -M main",
        "git push -u origin main",
    ]),
    ("6. Docker Containerization (Optional)", [
        "# Add Dockerfiles for frontend, backend, and FastAPI services",
        "docker build -t sentinel-ai-frontend ./frontend",
        "docker build -t sentinel-ai-backend ./backend",
        "docker build -t sentinel-ai-fastapi .",
    ]),
    ("7. Jenkins CI/CD Pipeline (Optional)", [
        "docker run -p 8080:8080 -p 50000:50000 --name jenkins jenkins/jenkins:lts",
        "# Open http://127.0.0.1:8080 and configure a pipeline from the GitHub repository",
    ]),
]

screenshots = [
    ("Screenshot 1: React Dashboard", "Sentinel dashboard showing all six live modules at http://127.0.0.1:5173/dashboard"),
    ("Screenshot 2: Firebase Login", "Authentication page for user sign-in and protected route access"),
    ("Screenshot 3: Sentinel Assistant", "AI-powered cyber guide chat widget connected to the FastAPI service"),
    ("Screenshot 4: FastAPI Swagger UI", "Swagger documentation for the /chat endpoint at http://127.0.0.1:8000/docs"),
    ("Screenshot 5: Express Backend", "Backend API server running on http://127.0.0.1:5000 with protected routes"),
    ("Screenshot 6: Community Module", "Community feed for posting and upvoting cyber safety information"),
    ("Screenshot 7: Spot the Scam", "Interactive scam-awareness game module for phishing and fraud training"),
    ("Screenshot 8: GitHub Repository", "Repository github.com/Samarthk2117/angadi containing frontend, backend, and AI service code"),
    ("Screenshot 9: Docker/Jenkins", "Optional container and CI/CD dashboard screenshots after deployment setup"),
]


def set_cell_shading(cell, fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), fill)
    tc_pr.append(shd)


def set_cell_border(cell, color="D9E2EC"):
    tc_pr = cell._tc.get_or_add_tcPr()
    borders = OxmlElement("w:tcBorders")
    for edge in ("top", "left", "bottom", "right"):
        tag = OxmlElement(f"w:{edge}")
        tag.set(qn("w:val"), "single")
        tag.set(qn("w:sz"), "4")
        tag.set(qn("w:space"), "0")
        tag.set(qn("w:color"), color)
        borders.append(tag)
    tc_pr.append(borders)


def style_document(doc):
    section = doc.sections[0]
    section.top_margin = Inches(0.8)
    section.bottom_margin = Inches(0.8)
    section.left_margin = Inches(0.8)
    section.right_margin = Inches(0.8)

    styles = doc.styles
    normal = styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(10.5)
    normal.paragraph_format.space_after = Pt(5)
    normal.paragraph_format.line_spacing = 1.08

    for name, size, color in [
        ("Heading 1", 15, "1F4D78"),
        ("Heading 2", 12.5, "2E74B5"),
    ]:
        style = styles[name]
        style.font.name = "Calibri"
        style.font.size = Pt(size)
        style.font.bold = True
        style.font.color.rgb = RGBColor.from_string(color)
        style.paragraph_format.space_before = Pt(10)
        style.paragraph_format.space_after = Pt(5)


def add_title(doc):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run("KIT's College of Engineering (Empowered Autonomous), Kolhapur")
    run.bold = True
    run.font.size = Pt(13)

    for text in [
        "Department of Computer Science & Engineering (DS)",
        "Course Name: Advanced Web Development Lab | Course Code: UDSPC0633",
        "ISE 2    A.Y. 2025-2026",
        "CO: 1,2     BL: 3     Conduction Date: May 18, 2026",
    ]:
        p = doc.add_paragraph(text)
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER


def add_table(doc, headers, rows, widths=None):
    table = doc.add_table(rows=1, cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    if widths:
        for idx, width in enumerate(widths):
            table.columns[idx].width = Inches(width)
    hdr = table.rows[0].cells
    for idx, header in enumerate(headers):
        hdr[idx].text = header
        set_cell_shading(hdr[idx], "E8EEF5")
        set_cell_border(hdr[idx])
        for paragraph in hdr[idx].paragraphs:
            for run in paragraph.runs:
                run.bold = True
    for row in rows:
        cells = table.add_row().cells
        for idx, value in enumerate(row):
            cells[idx].text = value
            cells[idx].vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            set_cell_border(cells[idx])
    doc.add_paragraph()
    return table


def add_code_block(doc, lines):
    for line in lines:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.25)
        p.paragraph_format.space_after = Pt(1)
        run = p.add_run(line)
        run.font.name = "Consolas"
        run.font.size = Pt(9)


def build_docx():
    doc = Document()
    style_document(doc)
    add_title(doc)

    doc.add_heading("Student Information", level=1)
    add_table(doc, ["Field", "Details"], student_info, widths=[1.6, 4.8])

    doc.add_heading("Problem Statement", level=1)
    doc.add_paragraph(
        "Design and implement a cybersecurity awareness and incident-readiness platform "
        "using React, Express.js, Firebase, FastAPI, LangGraph, GitHub, and optional Docker/Jenkins deployment."
    )
    doc.add_paragraph("Use Case: Sentinel AI Cybersecurity Awareness Platform")

    doc.add_heading("Tool-to-Component Mapping", level=1)
    add_table(doc, ["Tool", "Component Implemented"], tool_mapping, widths=[1.7, 4.7])

    doc.add_section(WD_SECTION.NEW_PAGE)
    doc.add_heading("Application Creation Commands", level=1)
    for title, lines in commands:
        doc.add_heading(title, level=2)
        add_code_block(doc, lines)

    doc.add_section(WD_SECTION.NEW_PAGE)
    doc.add_heading("Screenshots of Running Applications", level=1)
    for idx, (title, caption) in enumerate(screenshots, start=1):
        if idx in (4, 7):
            doc.add_section(WD_SECTION.NEW_PAGE)
        doc.add_heading(title, level=2)
        p = doc.add_paragraph(caption)
        p.paragraph_format.keep_with_next = True
        box = add_table(doc, ["Paste screenshot here"], [(" ",)], widths=[6.4])
        box.rows[1].height = Inches(1.5)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p.add_run("Asst. Prof. Vinay S. Prabhavalkar     Subject In charge").bold = True
    doc.save(DOCX_OUT)


def para_style(name, size=10.5, leading=13, color=colors.black, alignment=0, bold=False):
    return ParagraphStyle(
        name,
        parent=getSampleStyleSheet()["Normal"],
        fontName="Helvetica-Bold" if bold else "Helvetica",
        fontSize=size,
        leading=leading,
        textColor=color,
        alignment=alignment,
        spaceAfter=5,
    )


def build_pdf():
    doc = SimpleDocTemplate(
        str(PDF_OUT),
        pagesize=letter,
        rightMargin=0.75 * inch,
        leftMargin=0.75 * inch,
        topMargin=0.65 * inch,
        bottomMargin=0.65 * inch,
    )
    story = []
    title = para_style("Title", 12, 15, colors.black, TA_CENTER, True)
    center = para_style("Center", 10.5, 13, colors.black, TA_CENTER)
    h1 = para_style("H1", 14, 17, colors.HexColor("#1F4D78"), bold=True)
    h2 = para_style("H2", 11.5, 14, colors.HexColor("#2E74B5"), bold=True)
    body = para_style("Body", 10, 13)
    code = para_style("Code", 8.5, 10.5)
    code.fontName = "Courier"

    story.append(Paragraph("KIT's College of Engineering (Empowered Autonomous), Kolhapur", title))
    for line in [
        "Department of Computer Science & Engineering (DS)",
        "Course Name: Advanced Web Development Lab | Course Code: UDSPC0633",
        "ISE 2    A.Y. 2025-2026",
        "CO: 1,2     BL: 3     Conduction Date: May 18, 2026",
    ]:
        story.append(Paragraph(line, center))
    story.append(Spacer(1, 12))

    def table(data, widths):
        tbl = Table(data, colWidths=[w * inch for w in widths])
        tbl.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#E8EEF5")),
            ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#D9E2EC")),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
            ("FONTSIZE", (0, 0), (-1, -1), 9),
            ("LEFTPADDING", (0, 0), (-1, -1), 6),
            ("RIGHTPADDING", (0, 0), (-1, -1), 6),
            ("TOPPADDING", (0, 0), (-1, -1), 5),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
        ]))
        story.append(tbl)
        story.append(Spacer(1, 10))

    story.append(Paragraph("Student Information", h1))
    table([["Field", "Details"], *student_info], [1.5, 4.8])
    story.append(Paragraph("Problem Statement", h1))
    story.append(Paragraph(
        "Design and implement a cybersecurity awareness and incident-readiness platform using React, "
        "Express.js, Firebase, FastAPI, LangGraph, GitHub, and optional Docker/Jenkins deployment.",
        body,
    ))
    story.append(Paragraph("Use Case: Sentinel AI Cybersecurity Awareness Platform", body))
    story.append(Paragraph("Tool-to-Component Mapping", h1))
    table([["Tool", "Component Implemented"], *tool_mapping], [1.6, 4.7])

    story.append(PageBreak())
    story.append(Paragraph("Application Creation Commands", h1))
    for title_text, lines in commands:
        story.append(Paragraph(title_text, h2))
        for line in lines:
            story.append(Paragraph(line.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;"), code))
        story.append(Spacer(1, 4))

    story.append(PageBreak())
    story.append(Paragraph("Screenshots of Running Applications", h1))
    for idx, (title_text, caption) in enumerate(screenshots, start=1):
        if idx in (4, 7):
            story.append(PageBreak())
        story.append(Paragraph(title_text, h2))
        story.append(Paragraph(caption, body))
        box = Table([["Paste screenshot here"]], colWidths=[6.3 * inch], rowHeights=[1.15 * inch])
        box.setStyle(TableStyle([
            ("GRID", (0, 0), (-1, -1), 0.6, colors.HexColor("#C9D4E2")),
            ("TEXTCOLOR", (0, 0), (-1, -1), colors.HexColor("#7A869A")),
            ("ALIGN", (0, 0), (-1, -1), "CENTER"),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ]))
        story.append(box)
        story.append(Spacer(1, 8))
    story.append(Paragraph("Asst. Prof. Vinay S. Prabhavalkar     Subject In charge", para_style("Sign", 10, 12, alignment=2, bold=True)))
    doc.build(story)


if __name__ == "__main__":
    build_docx()
    build_pdf()
    print(DOCX_OUT)
    print(PDF_OUT)
