from io import BytesIO
from zipfile import ZipFile

import pytest
from pypdf import PdfWriter
from pypdf.generic import DecodedStreamObject, DictionaryObject, NameObject

from email_agent import documents
from email_agent.documents import read_document
from email_agent.mail import MailError


def package(parts):
    data = BytesIO()
    with ZipFile(data, "w") as archive:
        for name, content in parts.items():
            archive.writestr(name, content)
    return data.getvalue()


def test_word_runs_tables_and_text_cutoff(monkeypatch):
    xml = """<w:document xmlns:w="urn:word"><w:body>
        <w:p><w:r><w:t>Order </w:t></w:r><w:r><w:t>status</w:t></w:r></w:p>
        <w:tbl><w:tr><w:tc><w:p><w:r><w:t>Pending</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
        </w:body></w:document>"""
    data = package({"word/document.xml": xml, "word/comments.xml": "private"})
    text, info = read_document(data, ".docx")
    assert text == "[Paragraph 1] Order status\n[Paragraph 2] Pending"
    assert info["paragraphs_read"] == 2 and not info["truncated"]
    monkeypatch.setattr(documents, "MAX_CHARS", 18)
    clipped, info = read_document(data, ".docx")
    assert clipped == text[:18] and info["truncated"]


def test_office_unsafe_xml_is_rejected():
    xml = '<!DOCTYPE p [<!ENTITY example "private">]><p><t>&example;</t></p>'
    with pytest.raises(MailError, match="protected") as error:
        read_document(package({"word/document.xml": xml}), ".docx")
    assert "private" not in str(error.value)


def test_slides_in_presentation_order_and_no_external_access():
    parts = {
        "ppt/presentation.xml": """<p:presentation xmlns:p="urn:p" xmlns:r="urn:r">
            <p:sldIdLst><p:sldId id="256" r:id="r2"/><p:sldId id="257" r:id="r1"/></p:sldIdLst>
            </p:presentation>""",
        "ppt/_rels/presentation.xml.rels": """<Relationships>
            <Relationship Id="r1" Type="urn:r/slide" Target="slides/slide1.xml"/>
            <Relationship Id="r2" Type="urn:r/slide" Target="/ppt/slides/slide2.xml"/>
            </Relationships>""",
        "ppt/slides/slide1.xml": "<sld><p><t>Closing</t></p></sld>",
        "ppt/slides/slide2.xml": "<sld><p><t>Opening</t></p></sld>",
    }
    text, info = read_document(package(parts), ".pptx")
    assert text == "[Slide 1] Opening\n[Slide 2] Closing"
    assert info["slides"] == 2 and not info["truncated"]
    rels = "ppt/_rels/presentation.xml.rels"
    parts[rels] = parts[rels].replace('Id="r2"', 'Id="r2" TargetMode="External"')
    with pytest.raises(MailError, match="reference"):
        read_document(package(parts), ".pptx")


def make_pdf(blank=False, encrypted=False):
    pdf = PdfWriter()
    page = pdf.add_blank_page(600, 400)
    if not blank:
        font = DictionaryObject(
            {
                NameObject("/Type"): NameObject("/Font"),
                NameObject("/Subtype"): NameObject("/Type1"),
                NameObject("/BaseFont"): NameObject("/Helvetica"),
            }
        )
        page[NameObject("/Resources")] = DictionaryObject(
            {NameObject("/Font"): DictionaryObject({NameObject("/F1"): font})}
        )
        stream = DecodedStreamObject()
        stream.set_data(b"BT /F1 14 Tf 50 350 Td (Due Friday) Tj ET")
        page[NameObject("/Contents")] = stream
    pdf.add_blank_page(600, 400)
    if encrypted:
        pdf.encrypt("fixture")
    data = BytesIO()
    pdf.write(data)
    return data.getvalue()


def test_pdf_text_and_page_limit(monkeypatch):
    data = make_pdf()
    text, info = read_document(data, ".pdf")
    assert text == "[Page 1] Due Friday"
    assert info["pages"] == 2 and info["pages_without_text"] == 1
    assert not info["truncated"]
    monkeypatch.setattr(documents, "MAX_PAGES", 1)
    _, info = read_document(data, ".pdf")
    assert info["pages_read"] == 1 and info["truncated"]


def test_pdf_unreadable_and_protected():
    with pytest.raises(MailError, match="OCR"):
        read_document(make_pdf(blank=True), ".pdf")
    with pytest.raises(MailError, match="Encrypted"):
        read_document(make_pdf(encrypted=True), ".pdf")
    with pytest.raises(MailError, match="damaged"):
        read_document(b"private data", ".pdf")
