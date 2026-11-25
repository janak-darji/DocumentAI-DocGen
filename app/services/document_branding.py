"""Stamps the organization's uploaded logo into a generated document's first page header."""

from __future__ import annotations

import base64
import io

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches, Pt
from PIL import Image

from app.exceptions import DocumentRenderError
from app.schemas.render_document import OrganizationLogo

MAX_HEIGHT_INCHES = 1.4
MAX_WIDTH_INCHES = 3.2


def apply_header_logo(doc: Document, logo: OrganizationLogo | None) -> None:
    """Inserts the organization logo into the first page header (right-aligned).

    Ensures the logo appears ONLY on the first page, right-aligned, with a
    clearly visible, proportioned size, and does NOT appear across every
    subsequent page's header or footer.
    """
    if logo is None or not logo.data:
        return

    try:
        image_bytes = base64.b64decode(logo.data, validate=False)
    except Exception as exc:  # noqa: BLE001
        raise DocumentRenderError(
            "Organization logo could not be decoded", detail=f"{type(exc).__name__}: {exc}"
        ) from exc

    if not image_bytes or not doc.sections:
        return

    # Calculate proportional dimensions for a clear, prominent logo
    target_height_in = MAX_HEIGHT_INCHES
    target_width_in: float | None = None
    try:
        with Image.open(io.BytesIO(image_bytes)) as img:
            w, h = img.size
            if w > 0 and h > 0:
                aspect = w / h
                calc_width = MAX_HEIGHT_INCHES * aspect
                if calc_width > MAX_WIDTH_INCHES:
                    target_width_in = MAX_WIDTH_INCHES
                    target_height_in = MAX_WIDTH_INCHES / aspect
                else:
                    target_width_in = calc_width
                    target_height_in = MAX_HEIGHT_INCHES
    except Exception:
        target_height_in = MAX_HEIGHT_INCHES
        target_width_in = None

    # First section: enable different first page header
    first_section = doc.sections[0]
    first_section.different_first_page_header_footer = True

    # 1. First page header: right-aligned logo
    first_header = first_section.first_page_header
    paragraph = (
        first_header.paragraphs[0] if first_header.paragraphs else first_header.add_paragraph()
    )
    for run in list(paragraph.runs):
        run.text = ""
    paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(0)

    run = paragraph.add_run()
    if target_width_in is not None:
        run.add_picture(
            io.BytesIO(image_bytes),
            width=Inches(target_width_in),
            height=Inches(target_height_in),
        )
    else:
        run.add_picture(io.BytesIO(image_bytes), height=Inches(target_height_in))

    # 2. Section 0 regular header (pages 2+): clear any image runs
    normal_header = first_section.header
    for p in normal_header.paragraphs:
        for r in list(p.runs):
            if "drawing" in r._element.xml or "graphic" in r._element.xml:
                p._element.remove(r._element)

    # 3. All subsequent sections: unlink from section 0 and ensure no image runs
    for section in doc.sections[1:]:
        section.header.is_linked_to_previous = False
        for p in section.header.paragraphs:
            for r in list(p.runs):
                if "drawing" in r._element.xml or "graphic" in r._element.xml:
                    p._element.remove(r._element)
        if section.different_first_page_header_footer:
            for p in section.first_page_header.paragraphs:
                for r in list(p.runs):
                    if "drawing" in r._element.xml or "graphic" in r._element.xml:
                        p._element.remove(r._element)
