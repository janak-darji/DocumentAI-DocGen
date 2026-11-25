"""Tests for dynamic document generation engine and formatting preservation."""

import io
import re
import docx
import pytest

from app.schemas.render_document import (
    DynamicSectionItem,
    DynamicSubSectionItem,
    LocationItem,
    OrganizationLogo,
    RenderDocumentRequest,
)
from app.services.document_generator import (
    extract_pipe_table_rows,
    generate_document_bytes,
    normalize_section_title,
    split_content_blocks,
)


def test_normalize_section_title():
    assert normalize_section_title("1\tWHS Policy and Commitment") == "whspolicyandcommitment"
    assert normalize_section_title("1.1\tGeneral Policy") == "generalpolicy"
    assert normalize_section_title("12.10.4\tScaffold Access and Egress") == "scaffoldaccessandegress"
    assert normalize_section_title("Compliance Action Required") == "complianceactionrequired"


def test_split_content_blocks_and_pipe_tables():
    content = """Introduction text paragraph.

| Header 1 | Header 2 |
| --- | --- |
| Val 1 | Val 2 |
| Val 3 | Val 4 |

Follow-up conclusion text."""

    blocks = split_content_blocks(content)
    assert len(blocks) == 3
    assert blocks[0][0] == "text"
    assert "Introduction text" in blocks[0][1]

    assert blocks[1][0] == "table_md"
    rows = extract_pipe_table_rows(blocks[1][1])
    assert len(rows) == 3
    assert rows[0] == ["Header 1", "Header 2"]
    assert rows[1] == ["Val 1", "Val 2"]
    assert rows[2] == ["Val 3", "Val 4"]

    assert blocks[2][0] == "text"
    assert "Follow-up conclusion" in blocks[2][1]


def test_generate_document_no_duplicate_sections():
    """Verifies generated DOCX maintains ~842 paragraphs without duplicate appended sections."""
    req = RenderDocumentRequest(
        templateName="docformate.docx",
        documentTitle="Safety Management Plan Test",
        tradeName="Carpentry",
        stateCode="NSW",
        generalInformation={
            "legal_name": "Test Builder Pty Ltd",
            "trading_name": "Test Builder",
            "abn": "11 222 333 444",
            "business_address": "100 George St, Sydney NSW 2000",
            "contact_person": "Jane Doe",
            "telephone": "0400 111 222",
            "site_address": "50 King St, Sydney NSW 2000",
        },
        locations=[
            LocationItem(
                id="loc-hosp",
                type="hospital",
                name="Royal Prince Alfred Hospital",
                address="Missenden Rd, Camperdown NSW 2050",
                phone="(02) 9515 6111",
                mapUrl="https://maps.google.com/?q=Royal+Prince+Alfred+Hospital",
                isSelected=True,
            ),
        ],
        sections=[
            DynamicSectionItem(
                sectionKey="sec-1",
                sectionNumber="1",
                level=1,
                title="WHS Policy and Commitment",
                content="""We are committed to safety.

| Action Item | Person | Target |
| --- | --- | --- |
| Induction | Supervisor | Daily |

- Safety first rule.
""",
                orderIndex=1,
                isIncluded=True,
                isEdited=True,
                subSections=[],
            ),
            DynamicSectionItem(
                sectionKey="sec-2",
                sectionNumber="2",
                level=1,
                title="Rehabilitation Policy",
                content="Standard unedited content",
                orderIndex=2,
                isIncluded=True,
                isEdited=False,
                subSections=[],
            ),
            DynamicSectionItem(
                sectionKey="sec-14",
                sectionNumber="14",
                level=1,
                title="Compliance Action Required",
                content="Standard unedited content",
                orderIndex=14,
                isIncluded=True,
                isEdited=False,
                subSections=[],
            ),
        ],
    )

    docx_bytes = generate_document_bytes(req)
    assert len(docx_bytes) > 100_000

    doc = docx.Document(io.BytesIO(docx_bytes))
    # Original reference docformate.docx template had 863 paragraphs including 154+ dead empty paragraphs.
    # With clean spacing and redundant blank page elimination, paragraph count stays compact (~670-720) without duplicated sections (which blew out to 1088+).
    assert 650 <= len(doc.paragraphs) <= 750

    # Ensure last non-empty heading is Compliance Action Required, not a duplicate WHS Policy
    non_empty_paras = [p.text.strip() for p in doc.paragraphs if p.text.strip()]
    assert non_empty_paras[-1] == "Compliance Action Required"

    # Verify Table 0 has legal name populated
    assert "Test Builder Pty Ltd" in doc.tables[0].rows[0].cells[1].text


def test_first_page_logo_right_aligned_only():
    """Verifies organization logo is stamped ONLY in first page header (right-aligned) and not on subsequent pages."""
    from docx.enum.text import WD_ALIGN_PARAGRAPH

    # Valid 1x1 transparent PNG base64
    tiny_png_b64 = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=="

    req = RenderDocumentRequest(
        templateName="docformate.docx",
        documentTitle="Logo Position Test",
        tradeName="Carpentry",
        stateCode="NSW",
        organizationLogo=OrganizationLogo(data=tiny_png_b64, mimeType="image/png"),
        generalInformation={"legal_name": "Safety First Ltd"},
        sections=[
            DynamicSectionItem(
                sectionKey="sec-1",
                sectionNumber="1",
                level=1,
                title="WHS Policy and Commitment",
                content="Safety rules text.",
                orderIndex=1,
                isIncluded=True,
                isEdited=True,
            ),
        ],
    )

    docx_bytes = generate_document_bytes(req)
    doc = docx.Document(io.BytesIO(docx_bytes))

    # Must have at least 1 section with different first page header enabled
    s0 = doc.sections[0]
    assert s0.different_first_page_header_footer is True

    # First page header must have right-aligned paragraph with drawing
    first_hdr = s0.first_page_header
    assert len(first_hdr.paragraphs) >= 1
    assert first_hdr.paragraphs[0].alignment == WD_ALIGN_PARAGRAPH.RIGHT
    has_drawing_first = any(
        "drawing" in r._element.xml or "graphic" in r._element.xml
        for p in first_hdr.paragraphs
        for r in p.runs
    )
    assert has_drawing_first is True

    # Normal header (page 2+) of section 0 must NOT have drawing/graphic
    has_drawing_normal = any(
        "drawing" in r._element.xml or "graphic" in r._element.xml
        for p in s0.header.paragraphs
        for r in p.runs
    )
    assert has_drawing_normal is False

    # Any subsequent sections must NOT have drawing/graphic
    for s in doc.sections[1:]:
        has_drawing_subsequent = any(
            "drawing" in r._element.xml or "graphic" in r._element.xml
            for p in s.header.paragraphs
            for r in p.runs
        )
        assert has_drawing_subsequent is False


