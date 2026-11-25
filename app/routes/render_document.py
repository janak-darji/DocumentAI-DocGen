"""Dynamic document generation and Word rendering route."""

from __future__ import annotations

from fastapi import APIRouter, Depends
from fastapi.responses import Response

from app.exceptions import DocumentRenderError
from app.schemas.render_document import RenderDocumentRequest
from app.security import verify_docgen_api_key
from app.services.document_generator import generate_document_bytes

router = APIRouter(tags=["render-document"], dependencies=[Depends(verify_docgen_api_key)])


@router.post("/render-document")
async def render_dynamic_document(request: RenderDocumentRequest) -> Response:
    """
    Renders a dynamic document using the static docformate.docx template,
    populating General Information, selected nearby locations, and edited sections.
    """
    try:
        docx_bytes = generate_document_bytes(request)
    except DocumentRenderError:
        raise
    except Exception as exc:  # noqa: BLE001
        raise DocumentRenderError(
            "Dynamic document generation failed",
            detail=f"{type(exc).__name__}: {exc}",
        ) from exc

    safe_filename = "document-generated.docx"
    return Response(
        content=docx_bytes,
        media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        headers={"Content-Disposition": f'attachment; filename="{safe_filename}"'},
    )
