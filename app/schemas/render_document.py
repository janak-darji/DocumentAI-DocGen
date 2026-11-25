"""Pydantic schemas for dynamic document generation and rendering."""

from __future__ import annotations

from typing import Any, Optional
from pydantic import BaseModel, Field


class DynamicSubSectionItem(BaseModel):
    """A subsection within a main section."""

    id: Optional[str] = None
    sectionKey: str
    sectionNumber: Optional[str] = None
    level: int = 2
    title: str
    content: str = ""
    orderIndex: int = 0
    isIncluded: bool = True
    isEdited: bool = False


class DynamicSectionItem(BaseModel):
    """A main section containing optional subsections."""

    id: Optional[str] = None
    sectionKey: str
    sectionNumber: Optional[str] = None
    level: int = 1
    title: str
    content: str = ""
    orderIndex: int = 0
    isIncluded: bool = True
    isEdited: bool = False
    subSections: list[DynamicSubSectionItem] = Field(default_factory=list)


class OrganizationLogo(BaseModel):
    """Base64-encoded company logo to stamp into the generated document's header."""

    data: str
    mimeType: str


class LocationItem(BaseModel):
    """An emergency location (hospital, medical centre, emergency service)."""

    id: Optional[str] = None
    type: str = "hospital"  # hospital, medical_centre, emergency_service
    name: str
    address: str
    phone: Optional[str] = None
    mapUrl: Optional[str] = None
    distanceKm: Optional[float] = None
    isSelected: bool = True


class RenderDocumentRequest(BaseModel):
    """Request payload for rendering a dynamic document from static DOCX template."""

    templateName: Optional[str] = "docformate.docx"
    documentTitle: str = "Site Safety Plan"
    tradeName: Optional[str] = None
    stateCode: Optional[str] = None
    generalInformation: dict[str, Any] = Field(default_factory=dict)
    locations: list[LocationItem] = Field(default_factory=list)
    sections: list[DynamicSectionItem] = Field(default_factory=list)
    organizationLogo: Optional[OrganizationLogo] = None
