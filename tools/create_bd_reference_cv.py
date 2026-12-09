from pathlib import Path

from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor


ROOT = Path(__file__).resolve().parents[1]
DOCX_PATH = ROOT / "output" / "docx" / "Delowar-Hossen-CV-BD-Professional.docx"
PHOTO_PATH = ROOT / "Delowar.png"

FONT = "Times New Roman"
BLUE = "0563C1"
BAR = "BFBFBF"
BLACK = "000000"
GRAY = "404040"


def run_font(run, size=10.2, bold=False, italic=False, color=BLACK):
    run.font.name = FONT
    run._element.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), FONT)
    run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic
    if color:
        run.font.color.rgb = RGBColor.from_string(color)
    return run


def add_run(paragraph, text, **kwargs):
    return run_font(paragraph.add_run(text), **kwargs)


def set_cell_shading(cell, fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = tc_pr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        tc_pr.append(shd)
    shd.set(qn("w:fill"), fill)


def set_cell_margins(cell, top=10, start=25, bottom=10, end=25):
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
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        element = OxmlElement(f"w:{edge}")
        element.set(qn("w:val"), "nil")
        borders.append(element)
    tbl_pr.append(borders)


def keep_with_next(paragraph):
    p_pr = paragraph._p.get_or_add_pPr()
    keep = OxmlElement("w:keepNext")
    keep.set(qn("w:val"), "1")
    p_pr.append(keep)


def hyperlink(paragraph, text, url):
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
    color = OxmlElement("w:color")
    color.set(qn("w:val"), BLUE)
    props.append(color)
    underline = OxmlElement("w:u")
    underline.set(qn("w:val"), "single")
    props.append(underline)
    size = OxmlElement("w:sz")
    size.set(qn("w:val"), "19")
    props.append(size)
    text_node = OxmlElement("w:t")
    text_node.text = text
    run.append(props)
    run.append(text_node)
    link.append(run)
    paragraph._p.append(link)


def section_bar(document, text):
    table = document.add_table(rows=1, cols=1)
    table.autofit = False
    table.columns[0].width = Inches(6.9)
    no_borders(table)
    cell = table.cell(0, 0)
    set_cell_shading(cell, BAR)
    set_cell_margins(cell, top=25, start=25, bottom=25, end=25)
    paragraph = cell.paragraphs[0]
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(0)
    paragraph.paragraph_format.line_spacing = 1.0
    keep_with_next(paragraph)
    add_run(paragraph, text.upper(), size=11.0, bold=True)
    return table


def labeled_line(document, label, value, after=0.3):
    paragraph = document.add_paragraph()
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(after)
    paragraph.paragraph_format.line_spacing = 1.0
    add_run(paragraph, f"{label}: ", size=9.8, bold=True)
    add_run(paragraph, value, size=9.8)
    return paragraph


def skill_line(document, label, value):
    paragraph = document.add_paragraph(style="List Bullet")
    paragraph.paragraph_format.left_indent = Inches(0.25)
    paragraph.paragraph_format.first_line_indent = Inches(-0.16)
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(2.0)
    paragraph.paragraph_format.line_spacing = 1.10
    add_run(paragraph, f"{label}: ", size=10.5, bold=True)
    add_run(paragraph, value, size=10.5)


def bullet(document, text, after=3.0):
    paragraph = document.add_paragraph(style="List Bullet")
    paragraph.paragraph_format.left_indent = Inches(0.31)
    paragraph.paragraph_format.first_line_indent = Inches(-0.18)
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(after)
    paragraph.paragraph_format.line_spacing = 1.12
    add_run(paragraph, text, size=10.5)
    return paragraph


def topic_bullet(document, topic, text, after=2.0):
    paragraph = document.add_paragraph(style="List Bullet")
    paragraph.paragraph_format.left_indent = Inches(0.31)
    paragraph.paragraph_format.first_line_indent = Inches(-0.18)
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(after)
    paragraph.paragraph_format.line_spacing = 1.10
    add_run(paragraph, f"{topic}: ", size=10.4, bold=True)
    add_run(paragraph, text, size=10.4)
    return paragraph


def configure(document):
    section = document.sections[0]
    section.page_width = Inches(8.2677)
    section.page_height = Inches(11.6929)
    section.top_margin = Inches(0.65)
    section.bottom_margin = Inches(0.6)
    section.left_margin = Inches(0.68)
    section.right_margin = Inches(0.68)
    normal = document.styles["Normal"]
    normal.font.name = FONT
    normal._element.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), FONT)
    normal.font.size = Pt(10.6)
    normal.paragraph_format.space_after = Pt(0)
    normal.paragraph_format.line_spacing = 1.10
    list_style = document.styles["List Bullet"]
    list_style.font.name = FONT
    list_style._element.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), FONT)
    list_style.font.size = Pt(10.5)


def build():
    document = Document()
    configure(document)

    header = document.add_table(rows=1, cols=2)
    header.alignment = WD_TABLE_ALIGNMENT.CENTER
    header.autofit = False
    no_borders(header)
    header.columns[0].width = Inches(5.75)
    header.columns[1].width = Inches(1.08)
    identity, photo_cell = header.rows[0].cells
    identity.width = Inches(5.75)
    photo_cell.width = Inches(1.08)
    identity.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    photo_cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    set_cell_margins(identity, top=0, start=15, bottom=0, end=80)
    set_cell_margins(photo_cell, top=0, start=45, bottom=0, end=65)

    name = identity.paragraphs[0]
    name.alignment = WD_ALIGN_PARAGRAPH.CENTER
    name.paragraph_format.space_after = Pt(0)
    add_run(name, "Md. Delowar Hossen", size=17, bold=True)

    title = identity.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title.paragraph_format.space_before = Pt(0)
    title.paragraph_format.space_after = Pt(4)
    add_run(
        title,
        "Software Developer | .NET | SQL Server | React.js/Next.js | SSRS/RDL",
        size=9.5,
        bold=True,
        color=BLUE,
    )

    for label, value in (
        ("Address", "Dhaka, Bangladesh"),
        ("Phone", "(+88) 01515253313"),
        ("Email", "delowarhossen1224@gmail.com"),
    ):
        contact = identity.add_paragraph()
        contact.paragraph_format.space_before = Pt(0)
        contact.paragraph_format.space_after = Pt(0)
        contact.paragraph_format.line_spacing = 1.0
        add_run(contact, f"{label}: ", size=9.5, bold=True)
        add_run(contact, value, size=9.5)

    link_line = identity.add_paragraph()
    link_line.paragraph_format.space_before = Pt(0)
    link_line.paragraph_format.space_after = Pt(0)
    add_run(link_line, "LinkedIn: ", size=9.5, bold=True)
    hyperlink(link_line, "linkedin.com/in/delowar-hossen-292b96113", "https://linkedin.com/in/delowar-hossen-292b96113/")

    photo = photo_cell.paragraphs[0]
    photo.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    photo.paragraph_format.space_before = Pt(0)
    photo.paragraph_format.space_after = Pt(0)
    photo.add_run().add_picture(str(PHOTO_PATH), width=Inches(0.94))

    header_gap = document.add_paragraph()
    header_gap.paragraph_format.space_before = Pt(0)
    header_gap.paragraph_format.space_after = Pt(0)
    header_gap.paragraph_format.line_spacing = Pt(3)
    add_run(header_gap, "", size=3)

    section_bar(document, "Professional Summary")
    summary = document.add_paragraph()
    summary.paragraph_format.space_before = Pt(1)
    summary.paragraph_format.space_after = Pt(10)
    summary.paragraph_format.line_spacing = 1.10
    add_run(
        summary,
        "Software Developer with 5+ years of experience building and supporting enterprise HRMS/ERP applications. "
        "Strong in C#, ASP.NET MVC, SQL Server, T-SQL, SSRS/RDL, REST APIs and IIS, with frontend experience in "
        "React and Next.js. Translate payroll and HR business requirements into maintainable application logic, "
        "stored procedures, reports and production fixes.",
        size=10.6,
    )

    section_bar(document, "Skills")
    skill_line(document, "Backend", "C#, ASP.NET MVC, ASP.NET/.NET, .NET Framework, REST APIs")
    skill_line(document, "Database and reporting", "SQL Server, T-SQL, stored procedures, CTEs, temp tables, SSRS/RDL, data migration")
    skill_line(document, "Frontend", "React.js, Next.js, React Router, React Hooks, Redux Toolkit, Bootstrap, Axios, AJAX")
    skill_line(document, "Additional", "TypeScript, JavaScript, XML, Tailwind CSS, JWT")
    skill_line(document, "Tools", "Visual Studio, VS Code, Git/GitHub, Postman, Chrome DevTools, IIS")

    section_bar(document, "Experience")
    role = document.add_paragraph()
    role.paragraph_format.tab_stops.add_tab_stop(Inches(6.66), WD_TAB_ALIGNMENT.RIGHT)
    role.paragraph_format.space_after = Pt(0)
    add_run(role, "Programmer", size=10.5, bold=True)
    add_run(role, "\tJan 2021 - Present", size=10.1, bold=True, color=GRAY)
    company = document.add_paragraph()
    company.paragraph_format.space_after = Pt(2)
    add_run(company, "CSL (Software Resource Ltd.), Dhaka, Bangladesh", size=10.1, italic=True, color=GRAY)

    responsibilities = [
        "Develop and maintain KORMEE, an enterprise HRMS platform supporting employee information, payroll, attendance, leave, overtime, appraisal, income tax, bonus, final settlement, security and HR reporting.",
        "Design SQL Server stored procedures and business rules for business-critical HR and payroll workflows while preserving data integrity and the existing enterprise architecture.",
        "Build and enhance SSRS/RDL operational and management reports using datasets, parameters, grouping, expressions, totals and conditional formatting.",
        "Investigate and resolve production issues involving SQL Server, application logic, reporting, duplicate data, security filtering and synchronization processes.",
        "Create and validate database scripts for bulk updates, employee data changes and process automation before production execution.",
        "Integrate REST APIs, maintain frontend functionality and support IIS deployment and application troubleshooting.",
    ]
    for item in responsibilities:
        bullet(document, item)

    section_bar(document, "Selected Technical Contribution")
    project = document.add_paragraph()
    project.paragraph_format.space_before = Pt(1)
    project.paragraph_format.space_after = Pt(0)
    add_run(project, "KORMEE Enterprise HRMS", size=10.4, bold=True)
    add_run(project, " - ASP.NET MVC, C#, SQL Server, JavaScript, AJAX, Bootstrap and SSRS/RDL", size=9.9, italic=True, color=GRAY)
    topic_bullet(document, "HRMS coverage", "Payroll, attendance, leave, appraisal, income tax, security, document management, shift management and HR reporting.")
    topic_bullet(document, "Data reliability", "Maintain SQL logic and validated scripts for operational changes, automation and production fixes.")

    section_bar(document, "Training and Education")
    topic_bullet(document, "Professional Web Development Course", "Programming Hero, 2022", after=0.8)
    topic_bullet(document, "Enterprise Systems Analysis and Design - C#", "IsDB-BISEW, 2020", after=0.8)
    topic_bullet(document, "M.A. in English Literature", "Habibullah Bahar College, National University, 2017", after=0.8)
    topic_bullet(document, "B.A. in English Literature", "Habibullah Bahar College, National University, 2016", after=0.8)

    section_bar(document, "Languages")
    languages = document.add_paragraph()
    languages.paragraph_format.space_before = Pt(1)
    languages.paragraph_format.space_after = Pt(0)
    add_run(languages, "Bengali", size=10.2, bold=True)
    add_run(languages, ": Native; ", size=10.2)
    add_run(languages, "English", size=10.2, bold=True)
    add_run(languages, ": Conversational; ", size=10.2)
    add_run(languages, "Hindi", size=10.2, bold=True)
    add_run(languages, ": Conversational", size=10.2)

    document.core_properties.title = "Bangladesh Professional CV - Md. Delowar Hossen"
    document.core_properties.subject = "Software Developer CV"
    document.core_properties.author = "Md. Delowar Hossen"
    document.core_properties.keywords = "Software Developer, Bangladesh, .NET, SQL Server, React, HRMS"
    DOCX_PATH.parent.mkdir(parents=True, exist_ok=True)
    document.save(DOCX_PATH)
    print(DOCX_PATH)


if __name__ == "__main__":
    build()
