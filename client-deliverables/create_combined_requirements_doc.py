from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor


OUT = Path(__file__).parent / "Client_System_Requirements_Test-Case-Gen-AI_and_Data-Gen-AI.docx"


def font(run, size=None, bold=None, color=None):
    run.font.name = "Calibri"
    run._element.rPr.rFonts.set(qn("w:ascii"), "Calibri")
    run._element.rPr.rFonts.set(qn("w:hAnsi"), "Calibri")
    if size:
        run.font.size = Pt(size)
    if bold is not None:
        run.bold = bold
    if color:
        run.font.color.rgb = RGBColor(*color)


def shade(cell, value):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), value)
    tc_pr.append(shd)


def cell_margins(cell):
    tc_pr = cell._tc.get_or_add_tcPr()
    margins = OxmlElement("w:tcMar")
    for side, value in (("top", 80), ("start", 120), ("bottom", 80), ("end", 120)):
        item = OxmlElement(f"w:{side}")
        item.set(qn("w:w"), str(value))
        item.set(qn("w:type"), "dxa")
        margins.append(item)
    tc_pr.append(margins)


def add_note(doc, text):
    table = doc.add_table(rows=1, cols=2)
    table.autofit = False
    widths = (1200, 8160)
    for cell, width in zip(table.rows[0].cells, widths):
        cell.width = Inches(width / 1440)
        cell._tc.tcPr.tcW.set(qn("w:w"), str(width))
        cell._tc.tcPr.tcW.set(qn("w:type"), "dxa")
        cell_margins(cell)
    shade(table.cell(0, 0), "E8EEF5")
    shade(table.cell(0, 1), "F4F6F9")
    r = table.cell(0, 0).paragraphs[0].add_run("Important")
    font(r, 10, True, (31, 77, 120))
    r = table.cell(0, 1).paragraphs[0].add_run(text)
    font(r, 10)
    spacer = doc.add_paragraph()
    spacer.paragraph_format.space_after = Pt(0)


def add_bullets(doc, items):
    for item in items:
        p = doc.add_paragraph(style="List Bullet")
        p.paragraph_format.left_indent = Inches(0.25)
        p.paragraph_format.first_line_indent = Inches(-0.15)
        p.paragraph_format.space_after = Pt(2)
        r = p.add_run(item)
        font(r, 10.5)


doc = Document()
section = doc.sections[0]
section.top_margin = Inches(0.78)
section.bottom_margin = Inches(0.72)
section.left_margin = Inches(0.85)
section.right_margin = Inches(0.85)
section.header_distance = Inches(0.3)
section.footer_distance = Inches(0.35)

normal = doc.styles["Normal"]
normal.font.name = "Calibri"
normal._element.rPr.rFonts.set(qn("w:ascii"), "Calibri")
normal._element.rPr.rFonts.set(qn("w:hAnsi"), "Calibri")
normal.font.size = Pt(10.5)
normal.paragraph_format.space_after = Pt(4)
normal.paragraph_format.line_spacing = 1.1

for name, size, before, after in (("Heading 1", 14, 11, 4), ("Heading 2", 11.5, 7, 2)):
    style = doc.styles[name]
    style.font.name = "Calibri"
    style._element.rPr.rFonts.set(qn("w:ascii"), "Calibri")
    style._element.rPr.rFonts.set(qn("w:hAnsi"), "Calibri")
    style.font.size = Pt(size)
    style.font.bold = True
    style.font.color.rgb = RGBColor(46, 116, 181)
    style.paragraph_format.space_before = Pt(before)
    style.paragraph_format.space_after = Pt(after)

header = section.header.paragraphs[0]
header.alignment = WD_ALIGN_PARAGRAPH.RIGHT
r = header.add_run("Client installation guide")
font(r, 8, color=(89, 89, 89))

footer = section.footer.paragraphs[0]
footer.alignment = WD_ALIGN_PARAGRAPH.RIGHT
r = footer.add_run("Client system requirements")
font(r, 8, color=(89, 89, 89))

p = doc.add_paragraph()
p.paragraph_format.space_after = Pt(2)
r = p.add_run("System Requirements")
font(r, 22, True, (11, 37, 69))
p = doc.add_paragraph()
p.paragraph_format.space_after = Pt(10)
r = p.add_run("Test Case Gen AI and Data Gen AI | Windows client setup")
font(r, 10.5, color=(89, 89, 89))

doc.add_paragraph("Windows system for both applications", style="Heading 1")
doc.add_paragraph("The client should provide one Windows 11 computer that meets these practical requirements:")
add_bullets(doc, [
    "Windows 11, 64-bit edition, with administrator access for installing software.",
    "4-core processor, 16 GB RAM recommended, and at least 20 GB free disk space.",
    "Stable internet connection and an up-to-date Google Chrome or Microsoft Edge browser.",
    "Microsoft Excel is recommended for opening and reviewing generated Excel files.",
])

doc.add_paragraph("1. Test Case Gen AI", style="Heading 1")
doc.add_paragraph("Recommended setup: Docker Desktop for Windows. Docker runs the application, MongoDB database and document conversion service together.")
add_bullets(doc, [
    "Install Docker Desktop with Docker Compose. Enable WSL 2 and hardware virtualization when prompted.",
    "Keep local ports 5000, 8000, 4000 and 27017 available.",
    "Gemini API access is required for document search and indexing. Also provide access to one generation provider: Gemini, OpenAI or Anthropic.",
    "Normal startup: docker compose up -d --build. Open http://localhost:5000 when startup is complete.",
])
add_note(doc, "The first startup can take longer because Docker needs to download images and install the required services.")

doc.add_paragraph("2. Data Gen AI", style="Heading 1")
doc.add_paragraph("Data Gen AI runs as a local backend with a browser-based frontend.")
add_bullets(doc, [
    "Install Python 3.12 with pip for the backend, and Node.js 20 LTS with npm for the frontend.",
    "Keep local ports 8000 (backend) and 5173 (frontend) available.",
    "Provide at least one supported AI provider key: Google, OpenAI or Anthropic.",
    "Start the backend after installing backend/requirements.txt and configuring backend/.env. Start the frontend with npm ci, then npm run dev in the frontend folder.",
])

doc.add_paragraph("What the client needs to provide", style="Heading 1")
add_bullets(doc, [
    "The project folders or source-code access. Git is only needed when the projects are received from a repository.",
    "Client-owned AI service accounts and API keys, supplied separately from the project files.",
    "A local backup location for uploaded documents, workspaces and generated Excel files.",
])
add_note(doc, "Keep API keys in the supplied .env files only. Do not place keys in source code, shared documents or email.")

props = doc.core_properties
props.title = "System Requirements - Test Case Gen AI and Data Gen AI"
props.subject = "Client system requirements"
props.author = ""
props.comments = ""
doc.save(OUT)
