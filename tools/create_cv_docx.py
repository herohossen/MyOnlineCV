from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor


ROOT = Path(__file__).resolve().parents[1]
OUTPUT_DIR = ROOT / "output" / "docx"
OUTPUT_PATH = OUTPUT_DIR / "Delowar-Hossen-CV.docx"

FONT = "Times New Roman"
BLUE = "1F70B7"
HEADING_FILL = "BFBFBF"


def set_cell_shading(cell, fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = tc_pr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        tc_pr.append(shd)
    shd.set(qn("w:fill"), fill)


def set_cell_margins(cell, top=20, start=40, bottom=20, end=40):
    tc = cell._tc
    tc_pr = tc.get_or_add_tcPr()
    tc_mar = tc_pr.first_child_found_in("w:tcMar")
    if tc_mar is None:
        tc_mar = OxmlElement("w:tcMar")
        tc_pr.append(tc_mar)
    for margin, value in (("top", top), ("start", start), ("bottom", bottom), ("end", end)):
        node = tc_mar.find(qn(f"w:{margin}"))
        if node is None:
            node = OxmlElement(f"w:{margin}")
            tc_mar.append(node)
        node.set(qn("w:w"), str(value))
        node.set(qn("w:type"), "dxa")


def remove_table_borders(table):
    tbl_pr = table._tbl.tblPr
    borders = tbl_pr.first_child_found_in("w:tblBorders")
    if borders is None:
        borders = OxmlElement("w:tblBorders")
        tbl_pr.append(borders)
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        tag = qn(f"w:{edge}")
        element = borders.find(tag)
        if element is None:
            element = OxmlElement(f"w:{edge}")
            borders.append(element)
        element.set(qn("w:val"), "nil")


def set_repeat_table_header(row):
    tr_pr = row._tr.get_or_add_trPr()
    tbl_header = OxmlElement("w:tblHeader")
    tbl_header.set(qn("w:val"), "true")
    tr_pr.append(tbl_header)


def keep_with_next(paragraph, value=True):
    p_pr = paragraph._p.get_or_add_pPr()
    keep = p_pr.find(qn("w:keepNext"))
    if keep is None:
        keep = OxmlElement("w:keepNext")
        p_pr.append(keep)
    keep.set(qn("w:val"), "1" if value else "0")


def add_hyperlink(paragraph, text, url, color=BLUE, underline=True):
    part = paragraph.part
    relation_id = part.relate_to(
        url,
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
        is_external=True,
    )
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), relation_id)
    run = OxmlElement("w:r")
    run_properties = OxmlElement("w:rPr")

    run_fonts = OxmlElement("w:rFonts")
    for attr in ("ascii", "hAnsi", "eastAsia", "cs"):
        run_fonts.set(qn(f"w:{attr}"), FONT)
    run_properties.append(run_fonts)

    color_node = OxmlElement("w:color")
    color_node.set(qn("w:val"), color)
    run_properties.append(color_node)

    size = OxmlElement("w:sz")
    size.set(qn("w:val"), "22")
    run_properties.append(size)

    if underline:
        underline_node = OxmlElement("w:u")
        underline_node.set(qn("w:val"), "single")
        run_properties.append(underline_node)

    text_node = OxmlElement("w:t")
    text_node.text = text
    run.append(run_properties)
    run.append(text_node)
    hyperlink.append(run)
    paragraph._p.append(hyperlink)


def add_run(paragraph, text, bold=False, italic=False, color=None, size=None):
    run = paragraph.add_run(text)
    run.bold = bold
    run.italic = italic
    run.font.name = FONT
    run._element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
    if color:
        run.font.color.rgb = RGBColor.from_string(color)
    if size:
        run.font.size = Pt(size)
    return run


def add_heading_bar(document, text):
    table = document.add_table(rows=1, cols=1)
    table.autofit = False
    table.columns[0].width = Inches(7.0)
    cell = table.cell(0, 0)
    set_cell_shading(cell, HEADING_FILL)
    set_cell_margins(cell, top=15, start=30, bottom=15, end=30)
    paragraph = cell.paragraphs[0]
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(0)
    keep_with_next(paragraph)
    add_run(paragraph, text.upper(), bold=True, size=11.5)
    return table


def add_label_line(document, label, text, after=0):
    paragraph = document.add_paragraph()
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(after)
    add_run(paragraph, f"{label}: ", bold=True, size=11)
    add_run(paragraph, text, size=11)
    return paragraph


def add_skill_item(document, label, text):
    paragraph = document.add_paragraph(style="List Bullet")
    paragraph.paragraph_format.left_indent = Inches(0.27)
    paragraph.paragraph_format.first_line_indent = Inches(-0.16)
    paragraph.paragraph_format.space_after = Pt(1)
    add_run(paragraph, f"{label}: ", bold=True, size=10.7)
    add_run(paragraph, text, size=10.7)


def add_responsibility(document, text):
    paragraph = document.add_paragraph(style="List Bullet 2")
    paragraph.paragraph_format.left_indent = Inches(0.57)
    paragraph.paragraph_format.first_line_indent = Inches(-0.2)
    paragraph.paragraph_format.space_after = Pt(1.2)
    paragraph.paragraph_format.line_spacing = 1.0
    add_run(paragraph, text, size=10.4)


def add_education_item(document, degree, year, institution):
    paragraph = document.add_paragraph(style="List Bullet")
    paragraph.paragraph_format.left_indent = Inches(0.27)
    paragraph.paragraph_format.first_line_indent = Inches(-0.16)
    paragraph.paragraph_format.space_after = Pt(0)
    keep_with_next(paragraph)
    add_run(paragraph, f"{degree} - {year}", size=11)
    detail = document.add_paragraph()
    detail.paragraph_format.left_indent = Inches(0.56)
    detail.paragraph_format.space_before = Pt(0)
    detail.paragraph_format.space_after = Pt(7)
    add_run(detail, institution, size=11)


def configure_document(document):
    section = document.sections[0]
    section.page_width = Inches(8.2677)
    section.page_height = Inches(11.6929)
    section.top_margin = Inches(0.62)
    section.bottom_margin = Inches(0.62)
    section.left_margin = Inches(0.78)
    section.right_margin = Inches(0.78)

    normal = document.styles["Normal"]
    normal.font.name = FONT
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
    normal.font.size = Pt(11)
    normal.paragraph_format.space_after = Pt(0)
    normal.paragraph_format.line_spacing = 1.0

    for style_name in ("List Bullet", "List Bullet 2"):
        style = document.styles[style_name]
        style.font.name = FONT
        style._element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
        style.font.size = Pt(10.7)


def build_document():
    document = Document()
    configure_document(document)

    title = document.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title.paragraph_format.space_after = Pt(0)
    add_run(title, "Md. Delowar Hossen", bold=True, size=18)

    subtitle = document.add_paragraph()
    subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
    subtitle.paragraph_format.space_before = Pt(1)
    subtitle.paragraph_format.space_after = Pt(11)
    add_run(
        subtitle,
        "Software Developer | .NET | SQL Server | React.js/Next.js | SSRS/RDL",
        bold=True,
        color=BLUE,
        size=11,
    )

    add_label_line(document, "Address", "271/2A, Southkafrul, Dhaka-cantonment, Dhaka-1206.")
    add_label_line(document, "Phone", "(+88) 01515253313")
    add_label_line(document, "Email", "delowarhossen1224@gmail.com")
    linkedin = document.add_paragraph()
    linkedin.paragraph_format.space_after = Pt(8)
    add_run(linkedin, "LinkedIn: ", bold=True, size=11)
    add_hyperlink(linkedin, "linkedin.com/in/delowar-hossen-292b96113/", "https://linkedin.com/in/delowar-hossen-292b96113/")

    add_heading_bar(document, "Professional Summary")
    summary = document.add_paragraph()
    summary.paragraph_format.space_before = Pt(1)
    summary.paragraph_format.space_after = Pt(8)
    summary.paragraph_format.line_spacing = 1.0
    add_run(
        summary,
        "Software Developer with 5+ years of professional experience in enterprise HRMS/ERP software "
        "development, SQL Server programming, reporting, and business application support. Strong hands-on "
        "experience with ASP.NET MVC, C#, T-SQL, SSRS/RDL, REST APIs, and IIS. Currently working on KORMEE, "
        "an enterprise HRMS platform covering payroll, attendance, leave, overtime, appraisal, tax, final "
        "settlement, security, and reporting. Experienced in translating business requirements into reliable "
        "application logic, stored procedures, reports, and production fixes.",
        size=10.7,
    )

    add_heading_bar(document, "Skills")
    add_skill_item(document, "Backend", "C#, ASP.NET MVC, ASP.NET/.NET, .NET Framework, REST API")
    add_skill_item(document, "Database", "SQL Server, T-SQL, Stored Procedures, CTEs, Temp Tables, Complex Queries, Data Migration, Troubleshooting")
    add_skill_item(document, "Frontend", "React.js, Next.js, React Router, React Hook, Bootstrap, Axios, Ajax, Redux Toolkit")
    add_skill_item(document, "Familiar", "Typescript, XML, Tailwind, JWT")
    add_skill_item(document, "Tools", "Visual Studio, Git/GitHub, VS Code, Chrome DevTools, Postman, IIS")

    add_heading_bar(document, "Experience")
    add_label_line(document, "Company Name", "CSL (Software Resource Ltd.)")
    add_label_line(document, "Duration", "17-Jan-2021 to Present")
    add_label_line(document, "Position", "Programmer")
    responsibilities_label = document.add_paragraph()
    responsibilities_label.paragraph_format.space_after = Pt(1)
    keep_with_next(responsibilities_label)
    add_run(responsibilities_label, "Job Responsibilities:", bold=True, size=11)

    responsibilities = [
        "Develop and maintain KORMEE, an enterprise HRMS application, using ASP.NET MVC, C#, SQL Server, JavaScript, AJAX, Bootstrap and SSRS/RDL.",
        "Design and develop complex SQL Server stored procedures and business rules for employee information, payroll, attendance, leave, overtime, appraisal, income tax, bonus and final settlement.",
        "Develop and modify operational and management reports using SSRS/RDL, including datasets, parameters, grouping, expressions, totals, conditional formatting, headers and footers.",
        "Analyze client requirements and convert them into maintainable application logic while preserving existing enterprise architecture and data integrity.",
        "Investigate and resolve production issues involving SQL Server, application logic, reporting, duplicate data, security filtering and synchronization processes.",
        "Create safe database scripts for bulk updates, employee data changes and process automation; validate critical changes before production execution.",
        "Integrate and consume REST APIs, maintain frontend functionality, and support IIS deployment and application troubleshooting.",
    ]
    for item in responsibilities:
        add_responsibility(document, item)

    key_areas = document.add_paragraph(style="List Bullet")
    key_areas.paragraph_format.left_indent = Inches(0.27)
    key_areas.paragraph_format.first_line_indent = Inches(-0.16)
    key_areas.paragraph_format.space_before = Pt(1)
    key_areas.paragraph_format.space_after = Pt(0)
    add_run(key_areas, "Key HRMS Areas: ", bold=True, size=10.4)
    add_run(
        key_areas,
        "Employee Management, Payroll, Salary Processing, Attendance, Leave, Overtime, Appraisal, Income Tax, "
        "Bonus, Final Settlement, Training, Security, Document Management, Shift Management and HR Reporting.",
        size=10.4,
    )

    document.add_page_break()

    add_heading_bar(document, "Professional Training")
    training_one = document.add_paragraph()
    training_one.paragraph_format.space_after = Pt(1)
    add_run(training_one, "Enterprise Systems Analysis & Design-C#", bold=True, size=11)
    add_run(training_one, " - IsDB-BISEW, 2020", size=11)
    training_two = document.add_paragraph()
    training_two.paragraph_format.space_after = Pt(8)
    add_run(training_two, "Professional Web Development Course", bold=True, size=11)
    add_run(training_two, " - Programming Hero, 2022.", size=11)

    add_heading_bar(document, "Educational Qualifications")
    add_education_item(document, "M.A. in English Literature", "2017", "Habibullah Bahar College (National University)")
    add_education_item(document, "B.A. in English Literature", "2016", "Habibullah Bahar College (National University)")

    add_heading_bar(document, "Language Skill")
    language = document.add_paragraph()
    language.paragraph_format.space_before = Pt(2)
    language.paragraph_format.space_after = Pt(8)
    add_run(language, "Bengali: ", bold=True, size=11)
    add_run(language, "Native, ", size=11)
    add_run(language, "English: ", bold=True, size=11)
    add_run(language, "Conversational, ", size=11)
    add_run(language, "Hindi: ", bold=True, size=11)
    add_run(language, "Conversational.", size=11)

    add_heading_bar(document, "Extra-Curricular Activities")
    activities = document.add_paragraph()
    activities.paragraph_format.space_before = Pt(2)
    activities.paragraph_format.space_after = Pt(8)
    add_run(activities, "Reading books, researching new ideas, and learning something new.", size=11)

    add_heading_bar(document, "Personal Details")
    details = [
        ("Name", "Md. Delowar Hossen"),
        ("Father's Name", "Md. Hassem"),
        ("Mother's Name", "Delowara Begum"),
        ("Date of Birth", "January 01 1994"),
        ("Nationality", "Bangladeshi"),
        ("Marital Status", "Single"),
        ("Religion", "Islam"),
    ]
    table = document.add_table(rows=len(details), cols=3)
    table.autofit = False
    remove_table_borders(table)
    widths = (Inches(2.5), Inches(0.32), Inches(3.5))
    for row, (label, value) in zip(table.rows, details):
        for cell, width in zip(row.cells, widths):
            cell.width = width
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            set_cell_margins(cell, top=0, start=0, bottom=0, end=0)
        p0, p1, p2 = (cell.paragraphs[0] for cell in row.cells)
        for p in (p0, p1, p2):
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
        add_run(p0, label, bold=True, size=10.8)
        add_run(p1, ":", bold=True, size=10.8)
        add_run(p2, value, size=10.8)

    declaration = document.add_paragraph()
    declaration.paragraph_format.space_before = Pt(38)
    declaration.paragraph_format.space_after = Pt(12)
    add_run(
        declaration,
        "I hereby declare that the above information is true to the best of my knowledge and belief.",
        size=11,
    )
    thanks = document.add_paragraph()
    thanks.paragraph_format.space_after = Pt(24)
    add_run(thanks, "Thanking you.", size=11)
    signature = document.add_paragraph()
    signature.paragraph_format.space_after = Pt(0)
    add_run(signature, ".................................", size=11)
    signer = document.add_paragraph()
    signer.paragraph_format.space_before = Pt(0)
    add_run(signer, "Md. Delowar Hossen", bold=True, size=11)

    document.core_properties.title = "Curriculum Vitae - Md. Delowar Hossen"
    document.core_properties.subject = "Professional CV"
    document.core_properties.author = "Md. Delowar Hossen"
    document.core_properties.keywords = "CV, Software Developer, .NET, SQL Server, React"

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    document.save(OUTPUT_PATH)
    return OUTPUT_PATH


if __name__ == "__main__":
    print(build_document())
