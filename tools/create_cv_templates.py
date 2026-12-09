from pathlib import Path
import shutil

from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor


ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "output" / "templates"
FONT = "Arial"

NAVY = "16324F"
BLUE = "1F5A7A"
TEAL = "2AA198"
MINT = "8DE2D2"
WHITE = "FFFFFF"
INK = "17212B"
GRAY = "52606D"
PALE = "EAF1F5"
LINE = "C9D6DE"


SUMMARY = (
    "Software Developer with 5+ years of experience building and supporting enterprise HRMS/ERP applications. "
    "Strong in C#, ASP.NET MVC, SQL Server, T-SQL, SSRS/RDL, REST APIs and IIS, with frontend experience in "
    "React and Next.js. Translate payroll and HR requirements into maintainable application logic, stored "
    "procedures, reports and production fixes."
)

EXPERIENCE = [
    "Develop and maintain KORMEE, an enterprise HRMS platform supporting employee information, payroll, attendance, leave, overtime, appraisal, income tax, bonus, final settlement, security and HR reporting.",
    "Design SQL Server stored procedures and business rules for business-critical HR and payroll workflows while preserving data integrity and the existing enterprise architecture.",
    "Build and enhance SSRS/RDL operational and management reports using datasets, parameters, grouping, expressions, totals and conditional formatting.",
    "Investigate and resolve production issues involving SQL Server, application logic, reporting, duplicate data, security filtering and synchronization processes.",
    "Create and validate database scripts for bulk updates, employee data changes and process automation before production execution.",
    "Integrate REST APIs, maintain frontend functionality and support IIS deployment and application troubleshooting.",
]


def set_run(run, size=9, bold=False, italic=False, color=INK):
    run.font.name = FONT
    run._element.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), FONT)
    run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic
    if color:
        run.font.color.rgb = RGBColor.from_string(color)
    return run


def add_run(paragraph, text, **kwargs):
    return set_run(paragraph.add_run(text), **kwargs)


def shade(cell, fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = tc_pr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        tc_pr.append(shd)
    shd.set(qn("w:fill"), fill)


def cell_margins(cell, top=90, start=100, bottom=90, end=100):
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_mar = tc_pr.first_child_found_in("w:tcMar")
    if tc_mar is None:
        tc_mar = OxmlElement("w:tcMar")
        tc_pr.append(tc_mar)
    for name, value in (("top", top), ("start", start), ("bottom", bottom), ("end", end)):
        node = tc_mar.find(qn(f"w:{name}"))
        if node is None:
            node = OxmlElement(f"w:{name}")
            tc_mar.append(node)
        node.set(qn("w:w"), str(value))
        node.set(qn("w:type"), "dxa")


def no_borders(table):
    tbl_pr = table._tbl.tblPr
    borders = tbl_pr.first_child_found_in("w:tblBorders")
    if borders is None:
        borders = OxmlElement("w:tblBorders")
        tbl_pr.append(borders)
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        element = OxmlElement(f"w:{edge}")
        element.set(qn("w:val"), "nil")
        borders.append(element)


def keep_row(row):
    tr_pr = row._tr.get_or_add_trPr()
    cant_split = OxmlElement("w:cantSplit")
    cant_split.set(qn("w:val"), "1")
    tr_pr.append(cant_split)


def hyperlink(paragraph, text, url, color=BLUE):
    rel_id = paragraph.part.relate_to(
        url,
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
        is_external=True,
    )
    link = OxmlElement("w:hyperlink")
    link.set(qn("r:id"), rel_id)
    run = OxmlElement("w:r")
    props = OxmlElement("w:rPr")
    fonts = OxmlElement("w:rFonts")
    for attr in ("ascii", "hAnsi", "eastAsia", "cs"):
        fonts.set(qn(f"w:{attr}"), FONT)
    props.append(fonts)
    color_node = OxmlElement("w:color")
    color_node.set(qn("w:val"), color)
    props.append(color_node)
    size_node = OxmlElement("w:sz")
    size_node.set(qn("w:val"), "17")
    props.append(size_node)
    underline = OxmlElement("w:u")
    underline.set(qn("w:val"), "single")
    props.append(underline)
    text_node = OxmlElement("w:t")
    text_node.text = text
    run.append(props)
    run.append(text_node)
    link.append(run)
    paragraph._p.append(link)


def setup(document, top=0.46, bottom=0.46, left=0.52, right=0.52):
    section = document.sections[0]
    section.page_width = Inches(8.2677)
    section.page_height = Inches(11.6929)
    section.top_margin = Inches(top)
    section.bottom_margin = Inches(bottom)
    section.left_margin = Inches(left)
    section.right_margin = Inches(right)
    normal = document.styles["Normal"]
    normal.font.name = FONT
    normal._element.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), FONT)
    normal.font.size = Pt(9)
    normal.paragraph_format.space_after = Pt(0)
    for style_name in ("List Bullet", "List Bullet 2"):
        style = document.styles[style_name]
        style.font.name = FONT
        style._element.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), FONT)
        style.font.size = Pt(9)


def heading(cell, text, color=NAVY, rule=True, before=5):
    paragraph = cell.add_paragraph()
    paragraph.paragraph_format.space_before = Pt(before)
    paragraph.paragraph_format.space_after = Pt(2)
    add_run(paragraph, text.upper(), size=10, bold=True, color=color)
    if rule:
        p_pr = paragraph._p.get_or_add_pPr()
        p_bdr = OxmlElement("w:pBdr")
        bottom = OxmlElement("w:bottom")
        bottom.set(qn("w:val"), "single")
        bottom.set(qn("w:sz"), "8")
        bottom.set(qn("w:space"), "1")
        bottom.set(qn("w:color"), TEAL)
        p_bdr.append(bottom)
        p_pr.append(p_bdr)
    return paragraph


def side_heading(cell, text):
    paragraph = cell.add_paragraph()
    paragraph.paragraph_format.space_before = Pt(7)
    paragraph.paragraph_format.space_after = Pt(2)
    add_run(paragraph, text.upper(), size=9.2, bold=True, color=MINT)
    return paragraph


def paragraph(cell, text, size=8.8, color=INK, bold=False, italic=False, after=1, align=None):
    p = cell.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(after)
    p.paragraph_format.line_spacing = 1.0
    if align is not None:
        p.alignment = align
    add_run(p, text, size=size, color=color, bold=bold, italic=italic)
    return p


def bullet(cell, text, size=8.7, color=INK, after=1.2, level=1):
    p = cell.add_paragraph(style="List Bullet" if level == 1 else "List Bullet 2")
    p.paragraph_format.left_indent = Inches(0.22 if level == 1 else 0.42)
    p.paragraph_format.first_line_indent = Inches(-0.15)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(after)
    p.paragraph_format.line_spacing = 1.0
    add_run(p, text, size=size, color=color)
    return p


def topic_line(cell, topic, text, size=8.6, color=INK, after=1):
    p = cell.add_paragraph()
    p.paragraph_format.space_after = Pt(after)
    p.paragraph_format.line_spacing = 1.0
    add_run(p, f"{topic}: ", size=size, bold=True, color=color)
    add_run(p, text, size=size, color=color)
    return p


def create_sidebar():
    document = Document()
    setup(document, top=0.35, bottom=0.35, left=0.35, right=0.35)
    table = document.add_table(rows=1, cols=2)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    no_borders(table)
    left, right = table.rows[0].cells
    left.width = Inches(2.15)
    right.width = Inches(5.08)
    left.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.TOP
    right.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.TOP
    cell_margins(left, top=190, start=170, bottom=160, end=150)
    cell_margins(right, top=160, start=220, bottom=130, end=170)
    shade(left, NAVY)
    keep_row(table.rows[0])

    initials = left.paragraphs[0]
    initials.alignment = WD_ALIGN_PARAGRAPH.CENTER
    initials.paragraph_format.space_after = Pt(8)
    add_run(initials, "DH", size=24, bold=True, color=MINT)

    side_heading(left, "Contact")
    paragraph(left, "Dhaka, Bangladesh", color=WHITE)
    paragraph(left, "(+88) 01515253313", color=WHITE)
    paragraph(left, "delowarhossen1224@gmail.com", size=8.2, color=WHITE)
    link_p = left.add_paragraph()
    link_p.paragraph_format.space_after = Pt(2)
    hyperlink(link_p, "LinkedIn profile", "https://linkedin.com/in/delowar-hossen-292b96113/", color=MINT)

    side_heading(left, "Core Skills")
    for item in ["C# and ASP.NET MVC", "SQL Server and T-SQL", "Stored procedures", "SSRS/RDL reporting", "REST APIs and IIS", "React and Next.js"]:
        bullet(left, item, size=8.5, color=WHITE, after=1)

    side_heading(left, "Tools")
    for item in ["Visual Studio", "VS Code", "Git and GitHub", "Postman", "Chrome DevTools"]:
        bullet(left, item, size=8.5, color=WHITE, after=1)

    side_heading(left, "Training")
    topic_line(left, "Web Development", "Programming Hero, 2022", size=8.1, color=WHITE)
    topic_line(left, "Systems Analysis and C#", "IsDB-BISEW, 2020", size=8.1, color=WHITE)

    side_heading(left, "Education")
    topic_line(left, "M.A. English Literature", "National University, 2017", size=8.1, color=WHITE)
    topic_line(left, "B.A. English Literature", "National University, 2016", size=8.1, color=WHITE)

    side_heading(left, "Languages")
    paragraph(left, "Bengali - Native", size=8.4, color=WHITE)
    paragraph(left, "English - Conversational", size=8.4, color=WHITE)
    paragraph(left, "Hindi - Conversational", size=8.4, color=WHITE)

    name = right.paragraphs[0]
    name.paragraph_format.space_after = Pt(1)
    add_run(name, "Md. Delowar Hossen", size=22, bold=True, color=NAVY)
    title = right.add_paragraph()
    title.paragraph_format.space_after = Pt(6)
    add_run(title, "Software Developer", size=11.5, bold=True, color=TEAL)
    add_run(title, "  .NET, SQL Server, React and Next.js", size=9.2, color=GRAY)

    heading(right, "Profile", before=1)
    paragraph(right, SUMMARY, size=8.9, after=2)

    heading(right, "Experience")
    role = right.add_paragraph()
    role.paragraph_format.tab_stops.add_tab_stop(Inches(4.55), WD_TAB_ALIGNMENT.RIGHT)
    role.paragraph_format.space_after = Pt(0)
    add_run(role, "Programmer", size=10.2, bold=True, color=NAVY)
    add_run(role, "\tJan 2021 - Present", size=8.6, bold=True, color=GRAY)
    paragraph(right, "CSL (Software Resource Ltd.), Dhaka, Bangladesh", size=8.7, color=GRAY, italic=True, after=2)
    for item in EXPERIENCE:
        bullet(right, item, size=8.6, after=1.1)

    heading(right, "Selected Platform Work")
    paragraph(right, "KORMEE Enterprise HRMS", size=10, bold=True, color=NAVY, after=0)
    paragraph(right, "ASP.NET MVC, C#, SQL Server, JavaScript, AJAX, Bootstrap and SSRS/RDL", size=8.5, italic=True, color=GRAY, after=2)
    paragraph(
        right,
        "Contribute across application logic, database development, reporting, frontend maintenance, API integration, deployment support and production troubleshooting for an end-to-end HRMS platform.",
        size=8.7,
        after=2,
    )
    topic_line(right, "HRMS coverage", "Payroll, attendance, leave, appraisal, income tax, security, document management, shift management and HR reporting.", size=8.6)
    topic_line(right, "Data reliability", "Maintain SQL logic and validated scripts for operational changes, automation and production fixes.", size=8.6)

    document.core_properties.title = "Modern Sidebar Resume - Md. Delowar Hossen"
    document.core_properties.author = "Md. Delowar Hossen"
    path = OUT / "Template-2-Modern-Sidebar.docx"
    document.save(path)
    return path


def create_hybrid():
    document = Document()
    setup(document, top=0.42, bottom=0.42, left=0.55, right=0.55)

    header = document.add_table(rows=1, cols=2)
    header.alignment = WD_TABLE_ALIGNMENT.CENTER
    header.autofit = False
    no_borders(header)
    name_cell, contact_cell = header.rows[0].cells
    name_cell.width = Inches(4.4)
    contact_cell.width = Inches(2.65)
    for cell in (name_cell, contact_cell):
        shade(cell, NAVY)
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        cell_margins(cell, top=120, start=150, bottom=120, end=150)
    name = name_cell.paragraphs[0]
    name.paragraph_format.space_after = Pt(1)
    add_run(name, "Md. Delowar Hossen", size=20, bold=True, color=WHITE)
    paragraph(name_cell, "Software Developer", size=10.5, bold=True, color=MINT, after=0)
    paragraph(name_cell, ".NET, SQL Server, React and Next.js", size=8.8, color=WHITE, after=0)
    contact = contact_cell.paragraphs[0]
    contact.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    add_run(contact, "Dhaka, Bangladesh", size=8.4, color=WHITE)
    for value in ["(+88) 01515253313", "delowarhossen1224@gmail.com"]:
        p = contact_cell.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_after = Pt(0)
        add_run(p, value, size=8.1, color=WHITE)
    link_p = contact_cell.add_paragraph()
    link_p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    link_p.paragraph_format.space_after = Pt(0)
    hyperlink(link_p, "LinkedIn profile", "https://linkedin.com/in/delowar-hossen-292b96113/", color=MINT)

    body = document.add_table(rows=1, cols=1)
    body.alignment = WD_TABLE_ALIGNMENT.CENTER
    body.autofit = False
    no_borders(body)
    main = body.cell(0, 0)
    main.width = Inches(7.05)
    cell_margins(main, top=60, start=0, bottom=0, end=0)
    main.paragraphs[0]._element.getparent().remove(main.paragraphs[0]._element)

    heading(main, "Professional Profile", before=2)
    paragraph(main, SUMMARY, size=8.9, after=1)
    heading(main, "Professional Experience")
    role = main.add_paragraph()
    role.paragraph_format.tab_stops.add_tab_stop(Inches(6.9), WD_TAB_ALIGNMENT.RIGHT)
    role.paragraph_format.space_after = Pt(0)
    add_run(role, "Programmer, CSL (Software Resource Ltd.)", size=10, bold=True, color=NAVY)
    add_run(role, "\tJan 2021 - Present", size=8.6, bold=True, color=GRAY)
    paragraph(main, "Dhaka, Bangladesh", size=8.4, italic=True, color=GRAY, after=2)
    for item in EXPERIENCE:
        bullet(main, item, size=8.55, after=1)

    heading(main, "KORMEE Enterprise HRMS")
    paragraph(main, "ASP.NET MVC, C#, SQL Server, JavaScript, AJAX, Bootstrap and SSRS/RDL", size=8.5, italic=True, color=GRAY, after=1)
    paragraph(
        main,
        "Contribute to application logic, database development, reporting, frontend maintenance, API integration, deployment support and production troubleshooting across payroll and core HR workflows.",
        size=8.7,
        after=3,
    )

    lower = main.add_table(rows=1, cols=2)
    lower.alignment = WD_TABLE_ALIGNMENT.CENTER
    lower.autofit = False
    no_borders(lower)
    left, right = lower.rows[0].cells
    left.width = Inches(3.45)
    right.width = Inches(3.45)
    for cell in (left, right):
        shade(cell, PALE)
        cell_margins(cell, top=80, start=110, bottom=80, end=110)
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.TOP
    left.paragraphs[0]._element.getparent().remove(left.paragraphs[0]._element)
    right.paragraphs[0]._element.getparent().remove(right.paragraphs[0]._element)

    heading(left, "Technical Toolkit", before=0)
    topic_line(left, "Backend", "C#, ASP.NET MVC, ASP.NET/.NET, REST APIs", size=8.3)
    topic_line(left, "Data", "SQL Server, T-SQL, stored procedures, SSRS/RDL", size=8.3)
    topic_line(left, "Frontend", "React.js, Next.js, React Router, Redux Toolkit", size=8.3)
    topic_line(left, "Tools", "Visual Studio, Git/GitHub, Postman, IIS", size=8.3)

    heading(right, "Training and Education", before=0)
    topic_line(right, "Web Development", "Programming Hero, 2022", size=8.3)
    topic_line(right, "Systems Analysis and C#", "IsDB-BISEW, 2020", size=8.3)
    topic_line(right, "M.A. English Literature", "National University, 2017", size=8.3)
    topic_line(right, "B.A. English Literature", "National University, 2016", size=8.3)
    topic_line(right, "Languages", "Bengali, English and Hindi", size=8.3)

    document.core_properties.title = "Hybrid Accent Resume - Md. Delowar Hossen"
    document.core_properties.author = "Md. Delowar Hossen"
    path = OUT / "Template-3-Hybrid-Accent.docx"
    document.save(path)
    return path


def main():
    OUT.mkdir(parents=True, exist_ok=True)
    source = ROOT / "output" / "docx" / "Delowar-Hossen-CV-Modern.docx"
    template_one = OUT / "Template-1-ATS-Professional.docx"
    shutil.copy2(source, template_one)
    paths = [template_one, create_sidebar(), create_hybrid()]
    for path in paths:
        print(path)


if __name__ == "__main__":
    main()
