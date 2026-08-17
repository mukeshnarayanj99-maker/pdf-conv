import io
from pathlib import Path

import pymupdf
from docx import Document

import main


def sample_pdf_bytes():
    doc = pymupdf.open()
    page = doc.new_page()
    page.insert_text((72, 72), "PrivConvert smoke test")
    data = doc.tobytes()
    doc.close()
    return data


def sample_docx_bytes():
    doc = Document()
    doc.add_heading("PrivConvert", level=1)
    doc.add_paragraph("Smoke test document.")
    out = io.BytesIO()
    doc.save(out)
    return out.getvalue()


def test_pdf_to_txt():
    out = main.pdf_to_txt(sample_pdf_bytes()).decode("utf-8")
    assert "PrivConvert smoke test" in out


def test_pdf_to_docx():
    out = main.pdf_to_docx(sample_pdf_bytes())
    parsed = Document(io.BytesIO(out))
    text = "\n".join(p.text for p in parsed.paragraphs)
    assert "PrivConvert smoke test" in text


def test_docx_signature():
    main.validate_signature("docx", sample_docx_bytes())


def test_docx_to_pdf_if_libreoffice_present():
    import shutil
    if shutil.which("libreoffice") or shutil.which("soffice"):
        out = main.libreoffice_convert(sample_docx_bytes(), "docx", "pdf")
        assert out.startswith(b"%PDF-")


if __name__ == "__main__":
    test_pdf_to_txt()
    test_pdf_to_docx()
    test_docx_signature()
    test_docx_to_pdf_if_libreoffice_present()
    print("All smoke tests passed")
