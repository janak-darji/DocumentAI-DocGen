"""Document sections and General Information field extraction route."""

from __future__ import annotations

from fastapi import APIRouter, Depends, File, UploadFile

from app.exceptions import PayloadTooLargeError, UnsupportedFileTypeError
from app.schemas.document_sections import ParsedDocumentSectionsResponse
from app.security import max_upload_bytes, verify_docgen_api_key
from app.services.document_section_parser import (
    parse_docx_sections_bytes,
    parse_pdf_sections_bytes,
)

router = APIRouter(tags=["sections"], dependencies=[Depends(verify_docgen_api_key)])

SUPPORTED_EXTENSIONS = {".docx", ".doc", ".pdf"}
SUPPORTED_MIME_TYPES = {
    "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    "application/msword",
    "application/pdf",
}


@router.post("/parse-document-sections", response_model=ParsedDocumentSectionsResponse)
async def parse_document_sections_route(
    file: UploadFile = File(...),
) -> ParsedDocumentSectionsResponse:
    """
    Parses an uploaded DOC/DOCX/PDF document and returns structured sections,
    subsections hierarchy, and dynamic General Information fields.
    """
    if not file.filename:
        raise UnsupportedFileTypeError("File name is required")

    extension = file.filename.lower()
    if not any(extension.endswith(ext) for ext in SUPPORTED_EXTENSIONS):
        raise UnsupportedFileTypeError("Only DOC, DOCX, and PDF files are supported")

    content = await file.read()

    if len(content) > max_upload_bytes():
        raise PayloadTooLargeError(
            "Uploaded file is too large",
            detail=f"Maximum upload size is {max_upload_bytes()} bytes",
        )

    if extension.endswith(".pdf"):
        return parse_pdf_sections_bytes(content)

    return parse_docx_sections_bytes(content)
