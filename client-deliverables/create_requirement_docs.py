from pathlib import Path

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor


OUT = Path(__file__).parent


def set_font(run, size=None, bold=None, color=None):
    run.font.name = "Calibri"
    run._element.rPr.rFonts.set(qn("w:ascii"), "Calibri")
    run._element.rPr.rFonts.set(qn("w:hAnsi"), "Calibri")
    if size:
        run.font.size = Pt(size)
    if bold is not None:
        run.bold = bold
    if color:
        run.font.color.rgb = RGBColor(*color)


def set_cell_shading(cell, fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), fill)
    tc_pr.append(shd)


def set_cell_margins(cell, top=80, start=120, bottom=80, end=120):
    tc = cell._tc
    tc_pr = tc.get_or_add_tcPr()
    tc_mar = tc_pr.first_child_found_in("w:tcMar")
    if tc_mar is None:
        tc_mar = OxmlElement("w:tcMar")
        tc_pr.append(tc_mar)
    for side, value in (("top", top), ("start", start), ("bottom", bottom), ("end", end)):
        node = tc_mar.find(qn(f"w:{side}"))
        if node is None:
            node = OxmlElement(f"w:{side}")
            tc_mar.append(node)
        node.set(qn("w:w"), str(value))
        node.set(qn("w:type"), "dxa")


def set_table_geometry(table, widths):
    table.autofit = False
    tbl_pr = table._tbl.tblPr
    tbl_w = tbl_pr.first_child_found_in("w:tblW")
    tbl_w.set(qn("w:w"), "9360")
    tbl_w.set(qn("w:type"), "dxa")
    tbl_layout = tbl_pr.first_child_found_in("w:tblLayout")
    if tbl_layout is None:
        tbl_layout = OxmlElement("w:tblLayout")
        tbl_pr.append(tbl_layout)
    tbl_layout.set(qn("w:type"), "fixed")
    for row in table.rows:
        for cell, width in zip(row.cells, widths):
            cell.width = Inches(width / 1440)
            tc_w = cell._tc.tcPr.tcW
            tc_w.set(qn("w:w"), str(width))
            tc_w.set(qn("w:type"), "dxa")
            set_cell_margins(cell)


def add_page_number(paragraph):
    paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    run = paragraph.add_run("Page ")
    set_font(run, 8, color=(89, 89, 89))
    fld_char1 = OxmlElement("w:fldChar")
    fld_char1.set(qn("w:fldCharType"), "begin")
    instr_text = OxmlElement("w:instrText")
    instr_text.set(qn("xml:space"), "preserve")
    instr_text.text = "PAGE"
    fld_char2 = OxmlElement("w:fldChar")
    fld_char2.set(qn("w:fldCharType"), "end")
    run._r.append(fld_char1)
    run._r.append(instr_text)
    run._r.append(fld_char2)


def make_doc(title, subtitle, sections, filename):
    doc = Document()
    section = doc.sections[0]
    section.top_margin = Inches(0.78)
    section.bottom_margin = Inches(0.72)
    section.left_margin = Inches(0.85)
    section.right_margin = Inches(0.85)
    section.header_distance = Inches(0.3)
    section.footer_distance = Inches(0.35)

    styles = doc.styles
    normal = styles["Normal"]
    normal.font.name = "Calibri"
    normal._element.rPr.rFonts.set(qn("w:ascii"), "Calibri")
    normal._element.rPr.rFonts.set(qn("w:hAnsi"), "Calibri")
    normal.font.size = Pt(10.5)
    normal.paragraph_format.space_after = Pt(4)
    normal.paragraph_format.line_spacing = 1.1

    for name, size, before, after in (("Heading 1", 14, 11, 4), ("Heading 2", 11.5, 7, 2)):
        style = styles[name]
        style.font.name = "Calibri"
        style._element.rPr.rFonts.set(qn("w:ascii"), "Calibri")
        style._element.rPr.rFonts.set(qn("w:hAnsi"), "Calibri")
        style.font.size = Pt(size)
        style.font.color.rgb = RGBColor(46, 116, 181)
        style.font.bold = True
        style.paragraph_format.space_before = Pt(before)
        style.paragraph_format.space_after = Pt(after)

    header_p = section.header.paragraphs[0]
    header_p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    header_run = header_p.add_run("Client installation guide")
    set_font(header_run, 8, color=(89, 89, 89))
    add_page_number(section.footer.paragraphs[0])

    title_p = doc.add_paragraph()
    title_p.paragraph_format.space_after = Pt(2)
    run = title_p.add_run(title)
    set_font(run, 22, True, (11, 37, 69))
    subtitle_p = doc.add_paragraph()
    subtitle_p.paragraph_format.space_after = Pt(10)
    run = subtitle_p.add_run(subtitle)
    set_font(run, 10.5, color=(89, 89, 89))

    for heading, intro, bullets, note in sections:
        doc.add_paragraph(heading, style="Heading 1")
        if intro:
            doc.add_paragraph(intro)
        for bullet in bullets:
            p = doc.add_paragraph(style="List Bullet")
            p.paragraph_format.left_indent = Inches(0.25)
            p.paragraph_format.first_line_indent = Inches(-0.15)
            p.paragraph_format.space_after = Pt(2)
            r = p.add_run(bullet)
            set_font(r, 10.5)
        if note:
            table = doc.add_table(rows=1, cols=2)
            set_table_geometry(table, [1180, 8180])
            set_cell_shading(table.cell(0, 0), "E8EEF5")
            set_cell_shading(table.cell(0, 1), "F4F6F9")
            tag = table.cell(0, 0).paragraphs[0].add_run("Note")
            set_font(tag, 10, True, (31, 77, 120))
            text = table.cell(0, 1).paragraphs[0].add_run(note)
            set_font(text, 10)
            doc.add_paragraph().paragraph_format.space_after = Pt(0)

    props = doc.core_properties
    props.title = title
    props.subject = "Client system requirements"
    props.author = ""
    props.comments = ""
    doc.save(OUT / filename)


make_doc(
    "Test Case Gen AI - System Requirements",
    "Short client checklist for installing and running the application on a Windows computer.",
    [
        (
            "Recommended Windows system",
            "This application is easiest to run with Docker Desktop. It packages the application, database and document conversion service together.",
            [
                "Windows 10 or Windows 11, 64-bit edition.",
                "4-core processor, 16 GB RAM recommended, and at least 20 GB free disk space.",
                "Stable internet connection for AI services, Docker image downloads and software updates.",
                "Google Chrome or Microsoft Edge (current version) for using the web application.",
            ],
            None,
        ),
        (
            "Software to install",
            "The client machine needs the following before setup:",
            [
                "Docker Desktop for Windows, including Docker Compose. Enable WSL 2 and hardware virtualization when Docker Desktop asks.",
                "Git, if the project will be received from a source-code repository. It is not needed when a complete project folder is supplied.",
                "No separate database installation is needed; MongoDB runs inside Docker.",
            ],
            "For a non-Docker development setup, Python 3.11 and Node.js 18 are also required, plus Docker for MongoDB and the document conversion service.",
        ),
        (
            "Network and access needed",
            "Keep these local ports free on the Windows computer:",
            [
                "5000 - application website",
                "8000 - backend API",
                "4000 - document conversion service",
                "27017 - local MongoDB database",
                "Gemini API access is required for document search and indexing. Also provide access to one scenario-generation provider: Gemini, OpenAI or Anthropic.",
            ],
            "API keys must be created for the client and saved locally in the project's .env file. Do not share keys in email, documents or source code.",
        ),
        (
            "What the client receives and how it starts",
            "Provide the project folder, an .env template and the approved API keys separately. From the project folder, the normal startup command is:",
            [
                "docker compose up -d --build",
                "Then open http://localhost:5000 in the browser.",
                "The first start may take longer because Docker downloads the required images and installs dependencies.",
            ],
            None,
        ),
    ],
    "Test-Case-Gen-AI_System-Requirements.docx",
)


make_doc(
    "Data Gen AI - System Requirements",
    "Short client checklist for installing and running the application on a Windows computer.",
    [
        (
            "Recommended Windows system",
            "Data Gen AI runs as a local backend and a browser-based frontend.",
            [
                "Windows 10 or Windows 11, 64-bit edition.",
                "4-core processor, 8 GB RAM minimum (16 GB recommended), and at least 10 GB free disk space.",
                "Stable internet connection for installing software and using the selected AI service.",
                "Google Chrome or Microsoft Edge (current version) for using the application.",
            ],
            None,
        ),
        (
            "Software to install",
            "Install these items on the Windows computer:",
            [
                "Python 3.12 and pip for the backend service.",
                "Node.js 20 LTS with npm for the frontend service.",
                "Git, if the project will be received from a source-code repository. It is not needed when a complete project folder is supplied.",
                "Microsoft Excel is recommended to open and review the generated Excel files.",
            ],
            None,
        ),
        (
            "Network and AI access",
            "Keep these local ports free:",
            [
                "8000 - backend API",
                "5173 - frontend website during local use",
                "At least one supported AI provider key: Google, OpenAI or Anthropic.",
            ],
            "The provider key belongs in backend/.env, created from backend/.env.example. Keep it private and outside source control.",
        ),
        (
            "Basic setup and start",
            "The handover should include the project folder and separate provider credentials. The normal local setup is:",
            [
                "Backend: create a Python virtual environment, install backend/requirements.txt, configure backend/.env, then start the API on port 8000.",
                "Frontend: run npm ci inside frontend, set VITE_API_URL=http://localhost:8000, then run npm run dev.",
                "Open the local URL shown by Vite (normally http://localhost:5173).",
            ],
            "No separate database service is listed in the current project setup. Generated workbooks should still be backed up as part of the client's normal file backup process.",
        ),
    ],
    "Data-Gen-AI_System-Requirements.docx",
)
