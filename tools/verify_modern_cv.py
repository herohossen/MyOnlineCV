from pathlib import Path

from docx import Document
from pypdf import PdfReader


ROOT = Path(__file__).resolve().parents[1]
docx_path = ROOT / "output" / "docx" / "Delowar-Hossen-CV-Modern.docx"
pdf_path = ROOT / "output" / "pdf" / "Delowar-Hossen-CV-Modern.pdf"

document = Document(docx_path)
body = "\n".join(paragraph.text for paragraph in document.paragraphs)

required = [
    "PROFESSIONAL SUMMARY",
    "TECHNICAL SKILLS",
    "PROFESSIONAL EXPERIENCE",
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
]

missing = [value for value in required if value not in body]
unexpected = [value for value in forbidden if value in body]
assert not missing, f"Missing expected content: {missing}"
assert not unexpected, f"Found removed personal content: {unexpected}"
assert len(document.tables) == 0, "ATS version must not contain tables"

hyperlinks = [
    relation.target_ref
    for relation in document.part.rels.values()
    if relation.reltype.endswith("/hyperlink")
]
assert any("linkedin.com" in link for link in hyperlinks), "LinkedIn hyperlink is missing"

pages = PdfReader(pdf_path).pages
assert len(pages) == 1, f"Expected one PDF page, found {len(pages)}"
pdf_text = pages[0].extract_text() or ""
assert "Md. Delowar Hossen" in pdf_text
assert "KORMEE Enterprise HRMS" in pdf_text

print(
    f"Final verification passed: {len(document.paragraphs)} paragraphs, "
    f"0 tables, {len(hyperlinks)} hyperlink, {len(pages)} PDF page"
)
