import os
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn

OUTPUT_DIR = os.path.join(os.getcwd(), "templates")

def set_cell_background(cell, hex_color):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)

def set_cell_margins(cell, top=100, bottom=100, left=150, right=150):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement('w:tcMar')
    for m, val in [('top', top), ('bottom', bottom), ('left', left), ('right', right)]:
        node = OxmlElement(f'w:{m}')
        node.set(qn('w:w'), str(val))
        node.set(qn('w:type'), 'dxa')
        tcMar.append(node)
    tcPr.append(tcMar)

def remove_table_borders(table):
    tblPr = table._tbl.tblPr
    borders = parse_xml(f'''
        <w:tblBorders {nsdecls("w")}>
            <w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/>
            <w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>
            <w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/>
            <w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>
            <w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/>
            <w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/>
        </w:tblBorders>
    ''')
    tblPr.append(borders)

def add_bottom_border(paragraph, color_hex="2B547E", size="12"):
    pPr = paragraph._p.get_or_add_pPr()
    pBdr = parse_xml(f'''
        <w:pBdr {nsdecls("w")}>
            <w:bottom w:val="single" w:sz="{size}" w:space="4" w:color="{color_hex}"/>
        </w:pBdr>
    ''')
    pPr.append(pBdr)

def add_photo_box(container, bg_hex="E2E8F0", text_hex="475569"):
    tbl = container.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell = tbl.cell(0, 0)
    cell.width = Inches(1.4)
    set_cell_background(cell, bg_hex)
    set_cell_margins(cell, top=450, bottom=450, left=100, right=100)
    p = cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run("[ INSERT PHOTO ]")
    run.font.size = Pt(9)
    run.font.bold = True
    run.font.color.rgb = RGBColor.from_string(text_hex)

def style_run(run, font_name="Calibri", size=10.5, bold=False, italic=False, color_hex="1E293B"):
    run.font.name = font_name
    run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic
    run.font.color.rgb = RGBColor.from_string(color_hex)

def build_resumes(folder):
    # Layout A: Left Dark Sidebar + Photo Placeholder
    doc = Document()
    for s in doc.sections:
        s.top_margin = s.bottom_margin = s.left_margin = s.right_margin = Inches(0.4)
    tbl = doc.add_table(rows=1, cols=2)
    remove_table_borders(tbl)
    left, right = tbl.cell(0, 0), tbl.cell(0, 1)
    left.width, right.width = Inches(2.4), Inches(5.3)
    set_cell_background(left, "1E293B")
    set_cell_margins(left, 250, 250, 200, 200)
    set_cell_margins(right, 250, 250, 250, 200)

    add_photo_box(left, "334155", "F8FAFC")
    p = left.add_paragraph()
    p.paragraph_format.space_before = Pt(14)
    style_run(p.add_run("CONTACT\n"), "Segoe UI", 10, True, False, "38BDF8")
    style_run(p.add_run("email@example.com\n(555) 234-5678\nCity, State\https://nlinkedin.com\n\n"), "Segoe UI", 9, False, False, "E2E8F0")
    style_run(p.add_run("CORE SKILLS\n"), "Segoe UI", 10, True, False, "38BDF8")
    style_run(p.add_run("• Project Management\n• Strategic Planning\n• Cross-Team Leadership\n• Data Analysis\n• Process Automation"), "Segoe UI", 9, False, False, "E2E8F0")

    rp = right.paragraphs[0]
    style_run(rp.add_run("JORDAN TAYLOR\n"), "Segoe UI", 22, True, False, "0F172A")
    style_run(rp.add_run("SENIOR OPERATIONS MANAGER"), "Segoe UI", 11, True, False, "0284C7")
    
    for heading, body in [
        ("PROFESSIONAL SUMMARY", "Results-oriented operations leader with 8+ years of experience streamlining workflows and scaling cross-functional teams."),
        ("EXPERIENCE", "Operations Lead | Acme Corp (2021 – Present)\n• Reduced operational bottlenecks by 32% through automated reporting.\n• Managed a $1.4M departmental budget across 18 team members.\n\nProject Coordinator | Northstar Logistics (2018 – 2021)\n• Coordinated regional supply schedules with 99.2% on-time delivery."),
        ("EDUCATION", "B.S. in Business Administration — State University")
    ]:
        h = right.add_paragraph()
        h.paragraph_format.space_before = Pt(12)
        style_run(h.add_run(heading), "Segoe UI", 11, True, False, "0F172A")
        add_bottom_border(h, "CBD5E1", "6")
        b = right.add_paragraph()
        style_run(b.add_run(body), "Segoe UI", 10, False, False, "334155")
    doc.save(os.path.join(folder, "Resume_Sidebar_Photo.docx"))

    # Layout B: Top-Right Contact Split
    doc = Document()
    tbl = doc.add_table(rows=1, cols=2)
    remove_table_borders(tbl)
    c1, c2 = tbl.cell(0, 0), tbl.cell(0, 1)
    c1.width, c2.width = Inches(4.0), Inches(2.5)
    p1 = c1.paragraphs[0]
    style_run(p1.add_run("ALEXANDER REED\n"), "Georgia", 20, True, False, "111827")
    style_run(p1.add_run("Financial Analyst & Strategist"), "Georgia", 11, False, True, "4B5563")
    p2 = c2.paragraphs[0]
    p2.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    style_run(p2.add_run("1200 Market Street, Suite 400\nNew York, NY 10001\nalex.reed@example.com\n(555) 890-1234"), "Georgia", 9.5, False, False, "374151")
    
    div = doc.add_paragraph()
    add_bottom_border(div, "111827", "16")
    for sec, txt in [
        ("EXECUTIVE PROFILE", "Detail-driven financial analyst specializing in forecasting, variance modeling, and M&A due diligence."),
        ("PROFESSIONAL EXPERIENCE", "Senior Financial Analyst — Sterling Capital (2020 – Present)\n• Built dynamic 5-year revenue models supporting $45M in capital allocation.\n\nFinancial Associate — Beacon Advisory (2017 – 2020)\n• Prepared quarterly investor briefings and KPI dashboards."),
        ("EDUCATION & CERTIFICATIONS", "M.B.A. Finance, Metro Business School | Chartered Financial Analyst (CFA)")
    ]:
        hp = doc.add_paragraph()
        hp.paragraph_format.space_before = Pt(10)
        style_run(hp.add_run(sec), "Georgia", 11, True, False, "111827")
        bp = doc.add_paragraph()
        style_run(bp.add_run(txt), "Georgia", 10, False, False, "1F2937")
    doc.save(os.path.join(folder, "Resume_Executive_TopRight.docx"))

    # Layout C: Top Banner with Photo Left + 2-Column Body
    doc = Document()
    banner = doc.add_table(rows=1, cols=2)
    remove_table_borders(banner)
    b_left, b_right = banner.cell(0, 0), banner.cell(0, 1)
    b_left.width, b_right.width = Inches(1.8), Inches(4.7)
    set_cell_background(b_left, "F1F5F9")
    set_cell_background(b_right, "F1F5F9")
    set_cell_margins(b_left, 150, 150, 150, 100)
    set_cell_margins(b_right, 150, 150, 100, 150)
    add_photo_box(b_left, "CBD5E1", "1E293B")
    bp = b_right.paragraphs[0]
    style_run(bp.add_run("MAYA LIN\n"), "Arial", 20, True, False, "0F766E")
    style_run(bp.add_run("UX / Product Designer\n"), "Arial", 11, True, False, "334155")
    style_run(bp.add_run("maya.lin@example.com  |  https://example.com  |  (555) 345-6789"), "Arial", 9, False, False, "475569")

    doc.add_paragraph()
    cols = doc.add_table(rows=1, cols=2)
    remove_table_borders(cols)
    col1, col2 = cols.cell(0, 0), cols.cell(0, 1)
    col1.width, col2.width = Inches(4.2), Inches(2.3)
    p_main = col1.paragraphs[0]
    style_run(p_main.add_run("WORK HISTORY\n"), "Arial", 11, True, False, "0F766E")
    style_run(p_main.add_run("Lead Product Designer — CloudWave (2022–Present)\nRedesigned core onboarding flow, boosting user activation by 24%.\n\nUI Designer — PixelForge Studio (2019–2022)\nCreated responsive design systems across 12 SaaS applications."), "Arial", 9.5, False, False, "1E293B")
    p_side = col2.paragraphs[0]
    style_run(p_side.add_run("TOOLS & SKILLS\n"), "Arial", 11, True, False, "0F766E")
    style_run(p_side.add_run("• Figma & Sketch\n• Design Systems\n• User Research\n• HTML / CSS\n• Prototyping\n\n"), "Arial", 9.5, False, False, "1E293B")
    style_run(p_side.add_run("EDUCATION\n"), "Arial", 11, True, False, "0F766E")
    style_run(p_side.add_run("B.F.A. Interaction Design\nDesign Institute"), "Arial", 9.5, False, False, "1E293B")
    doc.save(os.path.join(folder, "Resume_Banner_Photo_TwoCol.docx"))

    # Layout D: Classic Centered Minimalist
    doc = Document()
    head = doc.add_paragraph()
    head.alignment = WD_ALIGN_PARAGRAPH.CENTER
    style_run(head.add_run("SAMUEL CARTER\n"), "Calibri", 18, True, False, "000000")
    style_run(head.add_run("Chicago, IL  •  (555) 987-6543  •  sam.carter@example.com"), "Calibri", 10, False, False, "4B5563")
    add_bottom_border(head, "9CA3AF", "8")
    for title, content in [
        ("SUMMARY", "Software engineer focused on backend APIs, cloud infrastructure, and distributed systems."),
        ("TECHNICAL SKILLS", "Languages: Python, Go, TypeScript, SQL  |  Cloud: AWS, Docker, Kubernetes, Terraform"),
        ("EXPERIENCE", "Backend Engineer — DataStream Inc. (2021 – Present)\n• Engineered high-throughput event pipelines processing 15,000 requests/second.\n\nSoftware Developer — WebCore Systems (2019 – 2021)\n• Built RESTful microservices and reduced database query latency by 40%."),
        ("EDUCATION", "B.S. Computer Science — Illinois Tech")
    ]:
        tp = doc.add_paragraph()
        tp.paragraph_format.space_before = Pt(10)
        style_run(tp.add_run(title), "Calibri", 11, True, False, "111827")
        cp = doc.add_paragraph()
        style_run(cp.add_run(content), "Calibri", 10, False, False, "1F2937")
    doc.save(os.path.join(folder, "Resume_Classic_Centered.docx"))

def build_cover_pages(folder):
    # Layout A: Bold Left Vertical Accent Bar
    doc = Document()
