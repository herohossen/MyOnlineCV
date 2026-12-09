from pathlib import Path

from docx import Document
from pypdf import PdfReader


ROOT = Path(__file__).resolve().parents[1]
templates = ROOT / "output" / "templates"
renders = ROOT / "tmp" / "template-renders"

files = [
    (templates / "Template-1-ATS-Professional.docx", renders / "Template-1.pdf"),
    (templates / "Template-2-Modern-Sidebar.docx", renders / "Template-2.pdf"),
    (templates / "Template-3-Hybrid-Accent.docx", renders / "Template-3.pdf"),
]

for docx_path, pdf_path in files:
    document = Document(docx_path)
    text_parts = [paragraph.text for paragraph in document.paragraphs]
    for table in document.tables:
        for row in table.rows:
            for cell in row.cells:
                text_parts.extend(paragraph.text for paragraph in cell.paragraphs)
    text = "\n".join(text_parts)
    assert "Md. Delowar Hossen" in text, docx_path.name
    assert "KORMEE" in text, docx_path.name
    assert "Programmer" in text, docx_path.name
    assert "Father's Name" not in text, docx_path.name
    links = [
        relation.target_ref
        for relation in document.part.rels.values()
        if relation.reltype.endswith("/hyperlink")
    ]
    assert any("linkedin.com" in link for link in links), docx_path.name
    pages = PdfReader(pdf_path).pages
    assert len(pages) == 1, f"{docx_path.name}: expected one page, found {len(pages)}"
    assert docx_path.stat().st_size > 30000, docx_path.name
    print(f"Verified {docx_path.name}: one page, {len(links)} hyperlink")
