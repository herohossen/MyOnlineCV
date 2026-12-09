from pathlib import Path

from docx import Document
from pypdf import PdfReader


ROOT = Path(__file__).resolve().parents[1]
docx_path = ROOT / "output" / "docx" / "Delowar-Hossen-CV-BD-Professional.docx"
pdf_path = ROOT / "output" / "pdf" / "Delowar-Hossen-CV-BD-Professional.pdf"

document = Document(docx_path)
parts = [paragraph.text for paragraph in document.paragraphs]
for table in document.tables:
    for row in table.rows:
        for cell in row.cells:
            parts.extend(paragraph.text for paragraph in cell.paragraphs)
text = "\n".join(parts)

required = [
    "Md. Delowar Hossen",
    "PROFESSIONAL SUMMARY",
    "SKILLS",
    "EXPERIENCE",
    "SELECTED TECHNICAL CONTRIBUTION",
    "TRAINING AND EDUCATION",
    "LANGUAGES",
    "KORMEE Enterprise HRMS",
]
forbidden = [
    "Father's Name",
    "Mother's Name",
    "Religion",
    "Marital Status",
    "I hereby declare",
    "271/2A",
]

assert all(item in text for item in required)
assert not any(item in text for item in forbidden)

links = [
    relation.target_ref
    for relation in document.part.rels.values()
    if relation.reltype.endswith("/hyperlink")
]
assert any("linkedin.com" in link for link in links)
assert len(document.inline_shapes) == 1, "Expected one embedded passport photo"

pages = PdfReader(pdf_path).pages
assert len(pages) == 1
pdf_text = pages[0].extract_text() or ""
assert "Md. Delowar Hossen" in pdf_text
assert "KORMEE Enterprise HRMS" in pdf_text

print(
    f"Verified Bangladesh professional CV: {len(document.paragraphs)} paragraphs, "
    f"{len(document.tables)} tables, {len(links)} hyperlink, one embedded photo, one A4 page"
)
