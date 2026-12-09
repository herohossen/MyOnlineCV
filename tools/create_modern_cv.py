from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor


ROOT = Path(__file__).resolve().parents[1]
OUTPUT_DIR = ROOT / "output" / "docx"
OUTPUT_PATH = OUTPUT_DIR / "Delowar-Hossen-CV-Modern.docx"

FONT = "Arial"
NAVY = "17365D"
BLUE = "1F4E79"
GRAY = "4F4F4F"
LIGHT_GRAY = "D9E2F3"


def set_font(run, size=9.5, bold=False, italic=False, color=None):
    run.font.name = FONT
    run._element.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), FONT)
    run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic
    if color:
        run.font.color.rgb = RGBColor.from_string(color)
    return run


def add_run(paragraph, text, **kwargs):
    return set_font(paragraph.add_run(text), **kwargs)


def set_keep_with_next(paragraph):
    p_pr = paragraph._p.get_or_add_pPr()
    keep = OxmlElement("w:keepNext")
    keep.set(qn("w:val"), "1")
    p_pr.append(keep)


def set_bottom_border(paragraph, color=LIGHT_GRAY, size="10"):
    p_pr = paragraph._p.get_or_add_pPr()
    p_bdr = p_pr.find(qn("w:pBdr"))
    if p_bdr is None:
        p_bdr = OxmlElement("w:pBdr")
        p_pr.append(p_bdr)
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), size)
    bottom.set(qn("w:space"), "1")
    bottom.set(qn("w:color"), color)
    p_bdr.append(bottom)


def add_hyperlink(paragraph, text, url):
    relation_id = paragraph.part.relate_to(
        url,
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
        is_external=True,
    )
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), relation_id)
    run = OxmlElement("w:r")
    props = OxmlElement("w:rPr")
    fonts = OxmlElement("w:rFonts")
    for name in ("ascii", "hAnsi", "eastAsia", "cs"):
        fonts.set(qn(f"w:{name}"), FONT)
    props.append(fonts)
    color = OxmlElement("w:color")
    color.set(qn("w:val"), BLUE)
    props.append(color)
    size = OxmlElement("w:sz")
    size.set(qn("w:val"), "18")
    props.append(size)
    underline = OxmlElement("w:u")
    underline.set(qn("w:val"), "single")
    props.append(underline)
    text_node = OxmlElement("w:t")
    text_node.text = text
    run.append(props)
    run.append(text_node)
    hyperlink.append(run)
    paragraph._p.append(hyperlink)


def add_section_heading(document, text):
    paragraph = document.add_paragraph(style="Heading 1")
    paragraph.paragraph_format.space_before = Pt(5)
    paragraph.paragraph_format.space_after = Pt(2)
    paragraph.paragraph_format.line_spacing = 1.0
    set_keep_with_next(paragraph)
    set_bottom_border(paragraph)
    add_run(paragraph, text.upper(), size=10.8, bold=True, color=NAVY)
    return paragraph


def add_labeled_line(document, label, value, after=0.6, indent=0):
    paragraph = document.add_paragraph()
    paragraph.paragraph_format.left_indent = Inches(indent)
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(after)
    paragraph.paragraph_format.line_spacing = 1.0
    add_run(paragraph, f"{label}: ", size=9.2, bold=True, color=NAVY)
    add_run(paragraph, value, size=9.2)
    return paragraph


def add_bullet(document, text, after=1.2, size=9.2):
    paragraph = document.add_paragraph(style="List Bullet")
    paragraph.paragraph_format.left_indent = Inches(0.23)
    paragraph.paragraph_format.first_line_indent = Inches(-0.16)
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(after)
    paragraph.paragraph_format.line_spacing = 1.0
    add_run(paragraph, text, size=size)
    return paragraph


def add_topic_bullet(document, topic, text, after=1.2):
    paragraph = document.add_paragraph(style="List Bullet")
    paragraph.paragraph_format.left_indent = Inches(0.23)
    paragraph.paragraph_format.first_line_indent = Inches(-0.16)
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(after)
    paragraph.paragraph_format.line_spacing = 1.0
    add_run(paragraph, f"{topic}: ", size=9.2, bold=True, color=NAVY)
    add_run(paragraph, text, size=9.2)
    return paragraph


def configure(document):
    section = document.sections[0]
    section.page_width = Inches(8.2677)
    section.page_height = Inches(11.6929)
    section.top_margin = Inches(0.52)
    section.bottom_margin = Inches(0.52)
    section.left_margin = Inches(0.66)
    section.right_margin = Inches(0.66)

    normal = document.styles["Normal"]
    normal.font.name = FONT
    normal._element.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), FONT)
    normal.font.size = Pt(9.5)
    normal.paragraph_format.space_after = Pt(0)
    normal.paragraph_format.line_spacing = 1.0

    for style_name in ("List Bullet", "Heading 1"):
        style = document.styles[style_name]
        style.font.name = FONT
        style._element.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), FONT)
        style.font.size = Pt(9.5)


def build_document():
    document = Document()
    configure(document)

    name = document.add_paragraph()
    name.alignment = WD_ALIGN_PARAGRAPH.CENTER
    name.paragraph_format.space_after = Pt(0)
    add_run(name, "Md. Delowar Hossen", size=21, bold=True, color=NAVY)

    title = document.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title.paragraph_format.space_before = Pt(0)
    title.paragraph_format.space_after = Pt(2)
    add_run(title, "Software Developer - .NET, SQL Server, React and Next.js", size=10.5, bold=True, color=BLUE)

    contact = document.add_paragraph()
    contact.alignment = WD_ALIGN_PARAGRAPH.CENTER
    contact.paragraph_format.space_after = Pt(0)
    add_run(
        contact,
        "Dhaka, Bangladesh, (+88) 01515253313, delowarhossen1224@gmail.com",
        size=9,
        color=GRAY,
    )
    links = document.add_paragraph()
    links.alignment = WD_ALIGN_PARAGRAPH.CENTER
    links.paragraph_format.space_before = Pt(0)
    links.paragraph_format.space_after = Pt(3)
    add_run(links, "LinkedIn: ", size=9, color=GRAY)
    add_hyperlink(
        links,
        "linkedin.com/in/delowar-hossen-292b96113",
        "https://linkedin.com/in/delowar-hossen-292b96113/",
    )

    add_section_heading(document, "Professional Summary")
    summary = document.add_paragraph()
    summary.paragraph_format.space_after = Pt(1)
    summary.paragraph_format.line_spacing = 1.0
    add_run(
        summary,
        "Software Developer with 5+ years of experience building and supporting enterprise HRMS/ERP applications. "
        "Strong in C#, ASP.NET MVC, SQL Server, T-SQL, SSRS/RDL, REST APIs and IIS, with frontend experience in "
        "React and Next.js. Translate payroll and HR business requirements into maintainable application logic, "
        "stored procedures, reports and production fixes.",
        size=9.4,
    )

    add_section_heading(document, "Technical Skills")
    add_labeled_line(document, "Backend", "C#, ASP.NET MVC, ASP.NET/.NET, .NET Framework, REST APIs")
    add_labeled_line(document, "Data and reporting", "SQL Server, T-SQL, stored procedures, CTEs, temp tables, SSRS/RDL, data migration")
    add_labeled_line(document, "Frontend", "React.js, Next.js, React Router, React Hooks, Redux Toolkit, Bootstrap, Axios, AJAX")
    add_labeled_line(document, "Tools and delivery", "Visual Studio, VS Code, Git/GitHub, Postman, Chrome DevTools, IIS")
    add_labeled_line(document, "Additional", "TypeScript, JavaScript, XML, Tailwind CSS, JWT")

    add_section_heading(document, "Professional Experience")
    role = document.add_paragraph()
    role.paragraph_format.tab_stops.add_tab_stop(Inches(6.85), WD_TAB_ALIGNMENT.RIGHT)
    role.paragraph_format.space_after = Pt(0)
    set_keep_with_next(role)
    add_run(role, "Programmer", size=10.2, bold=True, color=NAVY)
    add_run(role, "\tJan 2021 - Present", size=9.2, bold=True, color=GRAY)
    company = document.add_paragraph()
    company.paragraph_format.space_after = Pt(2)
    set_keep_with_next(company)
    add_run(company, "CSL (Software Resource Ltd.), Dhaka, Bangladesh", size=9.4, italic=True, color=GRAY)

    experience = [
        "Develop and maintain KORMEE, an enterprise HRMS platform supporting employee information, payroll, attendance, leave, overtime, appraisal, income tax, bonus, final settlement, security and HR reporting.",
        "Design SQL Server stored procedures and business rules for business-critical HR and payroll workflows while preserving data integrity and the existing enterprise architecture.",
        "Build and enhance SSRS/RDL operational and management reports using datasets, parameters, grouping, expressions, totals, conditional formatting, headers and footers.",
        "Investigate and resolve production issues involving SQL Server, application logic, reporting, duplicate data, security filtering and synchronization processes.",
        "Create and validate database scripts for bulk updates, employee data changes and process automation before production execution.",
        "Integrate REST APIs, maintain frontend functionality and support IIS deployment and application troubleshooting.",
    ]
    for item in experience:
        add_bullet(document, item)

    add_section_heading(document, "Selected Technical Contribution")
    project = document.add_paragraph()
    project.paragraph_format.space_after = Pt(0)
    set_keep_with_next(project)
    add_run(project, "KORMEE Enterprise HRMS", size=10, bold=True, color=NAVY)
    add_run(project, " - ASP.NET MVC, C#, SQL Server, JavaScript, AJAX, Bootstrap and SSRS/RDL", size=9.2, italic=True, color=GRAY)
    contribution = document.add_paragraph()
    contribution.paragraph_format.space_after = Pt(1)
    contribution.paragraph_format.line_spacing = 1.0
    add_run(
        contribution,
        "Contribute across application logic, database development, reporting, frontend maintenance, API integration, "
        "deployment support and production troubleshooting for an end-to-end HRMS platform.",
        size=9.2,
    )
    add_topic_bullet(document, "HRMS coverage", "Employee management, payroll, salary processing, attendance, leave, overtime, appraisal, income tax, training, document management, shift management and reporting.")
    add_topic_bullet(document, "Data reliability", "Develop maintainable SQL logic and validated scripts for operational changes, automation and production fixes.")

    add_section_heading(document, "Training and Education")
    add_topic_bullet(document, "Professional Web Development Course", "Programming Hero, 2022", after=0.5)
    add_topic_bullet(document, "Enterprise Systems Analysis and Design - C#", "IsDB-BISEW, 2020", after=0.5)
    add_topic_bullet(document, "M.A. in English Literature", "Habibullah Bahar College, National University, 2017", after=0.5)
    add_topic_bullet(document, "B.A. in English Literature", "Habibullah Bahar College, National University, 2016", after=0.5)

    add_section_heading(document, "Languages")
    languages = document.add_paragraph()
    languages.paragraph_format.space_after = Pt(0)
    add_run(languages, "Bengali", size=9.2, bold=True, color=NAVY)
    add_run(languages, " - Native; ", size=9.2)
    add_run(languages, "English", size=9.2, bold=True, color=NAVY)
    add_run(languages, " - Conversational; ", size=9.2)
    add_run(languages, "Hindi", size=9.2, bold=True, color=NAVY)
    add_run(languages, " - Conversational", size=9.2)

    document.core_properties.title = "Resume - Md. Delowar Hossen"
    document.core_properties.subject = "Software Developer Resume"
    document.core_properties.author = "Md. Delowar Hossen"
    document.core_properties.keywords = "Software Developer, .NET, C#, SQL Server, React, Next.js, HRMS"

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    document.save(OUTPUT_PATH)
    print(OUTPUT_PATH)


if __name__ == "__main__":
    build_document()
