"""Dynamic document generation engine using python-docx with static template preservation."""

from __future__ import annotations

import io
import os
import re
from pathlib import Path
from typing import Any, Optional

import docx
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.opc.constants import RELATIONSHIP_TYPE
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor
from docx.table import Table, _Cell
from lxml import etree

from app.exceptions import DocumentRenderError
from app.logger import logger
from app.services.document_branding import apply_header_logo
from app.schemas.render_document import (
    DynamicSectionItem,
    DynamicSubSectionItem,
    LocationItem,
    RenderDocumentRequest,
)

TEMPLATES_DIR = Path(__file__).resolve().parents[2] / "templates"
DEFAULT_TEMPLATE = "docformate_updated.docx"

# Standard template section titles to prevent duplicate appending at the end of the document
STANDARD_TEMPLATE_TITLES = {
    "introduction",
    "emergencynumbersandgeneralinformation",
    "whspolicyandcommitment",
    "generalpolicy",
    "commitmenttopolicyobjective",
    "scopeofpolicywhoitappliesto",
    "sitesafetyplan",
    "rehabilitationpolicy",
    "environmentalpolicy",
    "workhealthandsafetyduties",
    "dutyofapcbubusinessowner",
    "dutyofworkersincludingsitesupervisors",
    "dutyofotherpersonsattheworkplacevisitorstothesite",
    "rolesandresponsibilities",
    "workersandsubcontractorsrolesandresponsibilities",
    "registerofallworkerswithspecificwhsresponsibilities",
    "consultationcooperationcoordination",
    "consultationprocedures",
    "prestartmeeting",
    "toolboxmeetingtbm",
    "directconsultationwithworkers",
    "trainingandcommunication",
    "communicationofwhsinformation",
    "trainingandcompetency",
    "rcscrystallinesilicasubstancescsstraining",
    "trainingprogram",
    "sitesafetyrules",
    "alcoholanddrugspolicy",
    "firstaidpolicyandprocedures",
    "hazardidentificationriskassessmentandcontrol",
    "riskmanagement",
    "stepbystepprocedure",
    "thehierarchyofriskcontrolselectthemosteffectivecontrolmeasure",
    "incidentinjuryandemergencymanagementprocedures",
    "incidentmanagement",
    "assessingacasualtyfollowdiagramprocedure",
    "incidentreportingandnotificationprocedures",
    "dutytopreservetheincidentsite",
    "emergencypreparednessandresponse",
    "generalinstruction",
    "reportinginjuriesillnessesandincidents",
    "generalsafeworkprocedures",
    "safeaccessandegress",
    "personalprotectiveequipmentpperespiratoryprotectiveequipmentrpe",
    "hazardouschemicalsprocedures",
    "manualhandlingproceduresandhazardousmanualtasks",
    "storageofmaterialsdesignandhandlingprocedures",
    "generalhandtooluse",
    "generalpowertooluse",
    "workvehicleandtrailer",
    "workingatheights",
    "scaffolding",
    "fallrestraintsystem",
    "elevatingworkplatforms",
    "ladderssafeworkprocedures",
    "riskmanagementkeyactionpointsworkingatheights",
    "demolitionworkandasbestosmanagement",
    "hotworks",
    "silicadustrespirablecrystallinesilicarcs",
    "highriskconstructionworkhrcw",
    "safeworkmethodstatementsswms",
    "preparingasafeworkmethodstatementswms",
    "informationrequiredtocompleteasafeworkmethodstatementswms",
    "collectingswmsfromcontractorspcbu",
    "monitoringtheuseofswms",
    "reviewingtoimproveswms",
    "revisingswms",
    "complianceactionrequired",
    "principalcontractor",
    "projectdetails",
    "subcontractor",
}


def _apply_run_font(
    run: docx.text.run.Run,
    font_name: str = "Calibri",
    font_size_pt: float = 10.5,
    color_rgb: Optional[RGBColor] = None,
) -> None:
    """Applies font name, size, and explicit w:rFonts XML properties to enforce Word font consistency."""
    run.font.name = font_name
    run.font.size = Pt(font_size_pt)
    if color_rgb is not None:
        run.font.color.rgb = color_rgb
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.append(rFonts)
    rFonts.set(qn("w:ascii"), font_name)
    rFonts.set(qn("w:hAnsi"), font_name)
    rFonts.set(qn("w:cs"), font_name)


def set_cell_text(
    cell: _Cell,
    text: str,
    bold: bool = False,
    font_name: str = "Calibri",
    font_size_pt: float = 10.0,
    color_rgb: Optional[RGBColor] = None,
    align: Optional[WD_ALIGN_PARAGRAPH] = None,
    space_before_pt: float = 0.0,
    space_after_pt: float = 0.0,
) -> docx.text.paragraph.Paragraph:
    """
    Sets text in a table cell while strictly preserving paragraph structure,
    enforcing consistent font family (Calibri), font size, and tight spacing.
    """
    if not cell.paragraphs:
        p = cell.add_paragraph()
    else:
        p = cell.paragraphs[0]
        for extra_p in cell.paragraphs[1:]:
            p_elem = extra_p._p
            p_elem.getparent().remove(p_elem)
        for child in list(p._element):
            if child.tag.endswith("r"):
                p._element.remove(child)

    p.paragraph_format.space_before = Pt(space_before_pt)
    p.paragraph_format.space_after = Pt(space_after_pt)
    p.paragraph_format.line_spacing = 1.05
    if align is not None:
        p.alignment = align

    run = p.add_run(text)
    run.bold = bold
    _apply_run_font(run, font_name=font_name, font_size_pt=font_size_pt, color_rgb=color_rgb)
    return p


def extract_sec_num(text: str) -> str:
    """Extracts leading section number like '1', '1.1', '1.1.1', '12.10.4' from heading text."""
    m = re.match(r"^\s*(\d+(?:\.\d+)*)", text)
    return m.group(1) if m else ""


def normalize_section_title(title: str) -> str:
    """Normalizes section title for matching: strips leading numbers, punctuation, and spaces."""
    if not title:
        return ""
    t = re.sub(r"^\s*[\d.]+\s*[\t.]*\s*", "", title)
    t = re.sub(r"[^a-zA-Z0-9]", "", t).lower()
    return t


def add_hyperlink(
    paragraph: docx.text.paragraph.Paragraph,
    url: str,
    text: str,
    color_hex: str = "004B87",
    underline: bool = True,
) -> None:
    """Adds a clickable external hyperlink to a paragraph preserving document formatting."""
    try:
        part = paragraph.part
        r_id = part.relate_to(url, RELATIONSHIP_TYPE.HYPERLINK, is_external=True)

        hyperlink = OxmlElement("w:hyperlink")
        hyperlink.set(qn("r:id"), r_id)

        new_run = OxmlElement("w:r")
        rPr = OxmlElement("w:rPr")

        rFonts = OxmlElement("w:rFonts")
        rFonts.set(qn("w:ascii"), "Calibri")
        rFonts.set(qn("w:hAnsi"), "Calibri")
        rFonts.set(qn("w:cs"), "Calibri")
        rPr.append(rFonts)

        if color_hex:
            c = OxmlElement("w:color")
            c.set(qn("w:val"), color_hex)
            rPr.append(c)

        if underline:
            u = OxmlElement("w:u")
            u.set(qn("w:val"), "single")
            rPr.append(u)

        new_run.append(rPr)
        text_elem = OxmlElement("w:t")
        text_elem.text = text
        new_run.append(text_elem)

        hyperlink.append(new_run)
        paragraph._p.append(hyperlink)
    except Exception as exc:  # noqa: BLE001
        logger.warning("Failed to add XML hyperlink: %s, falling back to plain text", exc)
        run = paragraph.add_run(f"{text} ({url})")
        run.underline = True
        _apply_run_font(run, "Calibri", 10.0)


def normalize_key(key: str) -> str:
    """Normalizes placeholder key string for case-insensitive matching."""
    return re.sub(r"[^a-zA-Z0-9]", "", key).lower()


def replace_placeholders_in_text(text: str, replacements: dict[str, str]) -> str:
    """
    Replaces {{placeholder}} tokens with values.
    Supports flexible matching (e.g. {{project_name}}, {{Project Name}}, {{project-name}}).
    """
    if "{{" not in text or "}}" not in text:
        return text

    normalized_map = {normalize_key(k): str(v) for k, v in replacements.items() if v is not None}

    def _replace_match(match: re.Match) -> str:
        inner = match.group(1).strip()
        norm = normalize_key(inner)
        if norm in normalized_map and normalized_map[norm].strip():
            return normalized_map[norm]
        if norm in ("name", "contractorname", "principalcontractorname"):
            for alt in ("contactperson", "principalcontractor", "legalname", "contractorname", "companyname"):
                if alt in normalized_map and normalized_map[alt].strip():
                    return normalized_map[alt]
        return match.group(0)

    return re.sub(r"\{\{([^}]+)\}\}", _replace_match, text)


def replace_placeholders_in_paragraph(paragraph: docx.text.paragraph.Paragraph, replacements: dict[str, str]) -> None:
    """Replaces placeholders inside a paragraph preserving run formatting where possible."""
    original_text = paragraph.text
    if "{{" not in original_text or "}}" not in original_text:
        return

    updated_text = replace_placeholders_in_text(original_text, replacements)
    if updated_text != original_text:
        if len(paragraph.runs) == 1:
            paragraph.runs[0].text = updated_text
            _apply_run_font(paragraph.runs[0], "Calibri", 10.5)
        else:
            font_name = paragraph.runs[0].font.name if paragraph.runs else "Calibri"
            font_size = paragraph.runs[0].font.size if paragraph.runs else Pt(10.5)
            bold = paragraph.runs[0].bold if paragraph.runs else None
            italic = paragraph.runs[0].italic if paragraph.runs else None

            paragraph.text = updated_text
            if paragraph.runs:
                _apply_run_font(paragraph.runs[0], font_name or "Calibri", 10.5)
                if bold is not None:
                    paragraph.runs[0].bold = bold
                if italic is not None:
                    paragraph.runs[0].italic = italic


def find_table_by_keywords(doc: Document, keywords: list[str], occurrence: int = 0) -> Optional[Table]:
    """Finds a table in the document where the first few rows contain all specified keywords."""
    matched = []
    for tbl in doc.tables:
        full_text = " ".join(" ".join(c.text.lower() for c in r.cells) for r in tbl.rows[:4])
        if all(kw.lower() in full_text for kw in keywords):
            matched.append(tbl)
    if len(matched) > occurrence:
        return matched[occurrence]
    return None


def populate_general_information_tables(doc: Document, gen_info: dict[str, Any]) -> None:
    """Populates Table 0, 1, 2, Emergency/General Information, Declaration, Register, and Compliance Action tables."""
    if len(doc.tables) < 3:
        return

    def get_val(*keys: str, default: str = "") -> str:
        norm_keys = [normalize_key(k) for k in keys]
        for k, v in gen_info.items():
            if normalize_key(k) in norm_keys and v is not None and str(v).strip():
                return str(v).strip()
        return default

    contractor_legal = get_val("legal_name", "principal_contractor", "company_name", "contractor_name")
    contractor_trading = get_val("trading_name", "principal_contractor", "trading_as", default=contractor_legal)
    contractor_abn = get_val("abn", "contractor_abn", "company_abn")
    contractor_address = get_val("business_address", "office_address", "contractor_address")
    contractor_contact = get_val("contact_person", "principal_contractor_contact", "contractor_contact")
    contractor_phone = get_val("telephone", "contractor_phone", "phone")
    contractor_email = get_val("email", "contractor_email")

    project_name = get_val("project_name", "site_name")
    scope_of_works = get_val("scope_of_works", "scope", "work_scope")
    contract_type = get_val("contract_type", "residential_commercial", default="")
    project_ref = get_val("project_reference", "project_ref", "job_number")
    project_duration = get_val("project_duration", "duration_weeks", default="")
    contract_date = get_val("contract_date", "commencement_date", "start_date")
    site_address = get_val("site_address", "project_address", "location")
    impl_date = get_val("date_implemented", "commencement_date", default=contract_date)
    rev_date = get_val("revision_date", "review_date")
    person_responsible = get_val("person_responsible", "site_supervisor", "project_manager")
    supervisor_phone = get_val("supervisor_phone", "responsible_phone", default="")
    supervisor_email = get_val("supervisor_email", "responsible_email", default="")
    first_aid_officer = get_val("first_aid_officer", "first_aider", default="")
    first_aid_phone = get_val("first_aid_phone", default="")

    site_manager = get_val("site_manager", "site_mgr", default="")
    site_manager_phone = get_val("site_manager_phone", "site_mgr_phone", default="")
    supervisor_2 = get_val("supervisor_2", "site_supervisor_2", "supervisor2", default="")
    supervisor_2_phone = get_val("supervisor_2_phone", "site_supervisor_2_phone", "supervisor2_phone", default="")
    first_aid_officer_2 = get_val("first_aid_officer_2", "first_aid_officer2", default="")
    first_aid_phone_2 = get_val("first_aid_phone_2", "first_aid_phone2", default="")
    first_aid_officer_3 = get_val("first_aid_officer_3", "first_aid_officer3", default="")
    first_aid_phone_3 = get_val("first_aid_phone_3", "first_aid_phone3", default="")
    first_aid_officer_4 = get_val("first_aid_officer_4", "first_aid_officer4", default="")
    first_aid_phone_4 = get_val("first_aid_phone_4", "first_aid_phone4", default="")
    er_leader = get_val("emergency_response_leader", "er_leader", default="")
    er_phone = get_val("emergency_response_phone", "er_phone", default="")
    aer_leader = get_val("assistant_er_leader", "aer_leader", default="")
    aer_phone = get_val("assistant_er_phone", "aer_phone", default="")
    hospital_name = get_val("hospital_name", "nearest_hospital", default="")
    hospital_address = get_val("hospital_address", default="")
    hospital_phone = get_val("hospital_phone", default="")
    medical_centre_name = get_val("medical_centre_name", "nearest_medical_centre", default="")
    medical_centre_address = get_val("medical_centre_address", default="")
    medical_centre_phone = get_val("medical_centre_phone", default="")
    whs_regulator = get_val("whs_regulator", "regulator", default="")
    whs_regulator_phone = get_val("whs_regulator_phone", default="")
    whs_consultant = get_val("whs_consultant", "safety_consultant", default="")
    whs_consultant_phone = get_val("whs_consultant_phone", default="")

    doc_control_issued = get_val("doc_control_issued", "issued_date", default="")
    doc_control_name = get_val("doc_control_name", "whsmp_doc_name", default="WHSMP01")
    doc_control_version = get_val("doc_control_version", "whsmp_version", default="1.0")

    site_inductions_info = get_val("site_inductions_info", "site_inductions", default="")
    site_access_info = get_val("site_access_info", "site_access", default="")
    emergency_response_info = get_val("emergency_response_info", "site_emergency_response", default="")
    additional_site_safety_info = get_val("additional_site_safety_info", "additional_safety_notes", default="")

    sub_legal = get_val("subcontractor_legal_name", "subcontractor_name", "sub_contractor")
    sub_trading = get_val("subcontractor_trading_name", default=sub_legal)
    sub_abn = get_val("subcontractor_abn", "sub_abn")
    sub_address = get_val("subcontractor_business_address", "subcontractor_address")
    sub_contact = get_val("subcontractor_contact_person", "subcontractor_contact")
    sub_phone = get_val("subcontractor_telephone", "subcontractor_phone")
    sub_email = get_val("subcontractor_email")

    # 1. Table 0: Principal Contractor Cover & Site Information
    try:
        t0 = find_table_by_keywords(doc, ["legal name", "abn"], 0) or (doc.tables[0] if len(doc.tables) > 0 else None)
        if t0 and len(t0.rows) >= 5 and len(t0.columns) >= 2:
            if contractor_legal:
                set_cell_text(t0.rows[0].cells[1], contractor_legal, font_name="Calibri", font_size_pt=10.0)
            if contractor_abn and len(t0.rows[0].cells) > 5:
                set_cell_text(t0.rows[0].cells[5], contractor_abn, font_name="Calibri", font_size_pt=10.0)
            if contractor_trading:
                set_cell_text(t0.rows[1].cells[1], contractor_trading, font_name="Calibri", font_size_pt=10.0)
            if contractor_address:
                set_cell_text(t0.rows[2].cells[1], contractor_address, font_name="Calibri", font_size_pt=10.0)
            if contractor_contact:
                set_cell_text(t0.rows[3].cells[1], contractor_contact, font_name="Calibri", font_size_pt=10.0)
            if contractor_phone:
                set_cell_text(t0.rows[4].cells[1], contractor_phone, font_name="Calibri", font_size_pt=10.0)
            if contractor_email and len(t0.rows[4].cells) > 3:
                set_cell_text(t0.rows[4].cells[3], contractor_email, font_name="Calibri", font_size_pt=10.0)

            # Extended role rows (Site Manager, Supervisors, First Aid Officers,
            # ER Leader/Assistant, WHS Consultant), present on templates using
            # the expanded Principal Contractor table (15 rows). Each row
            # follows row 0's pattern: label | name value | "Mb:" | phone value.
            if len(t0.rows) >= 15:
                role_rows = [
                    (5, site_manager, site_manager_phone),
                    (6, person_responsible, supervisor_phone),
                    (7, supervisor_2, supervisor_2_phone),
                    (8, first_aid_officer, first_aid_phone),
                    (9, first_aid_officer_2, first_aid_phone_2),
                    (10, first_aid_officer_3, first_aid_phone_3),
                    (11, first_aid_officer_4, first_aid_phone_4),
                    (12, er_leader, er_phone),
                    (13, aer_leader, aer_phone),
                    (14, whs_consultant, whs_consultant_phone),
                ]
                for row_idx, name_val, phone_val in role_rows:
                    row_cells = t0.rows[row_idx].cells
                    if name_val and len(row_cells) > 1:
                        set_cell_text(row_cells[1], name_val, font_name="Calibri", font_size_pt=10.0)
                    if phone_val and len(row_cells) > 5:
                        set_cell_text(row_cells[5], phone_val, font_name="Calibri", font_size_pt=10.0)
    except Exception as exc:  # noqa: BLE001
        logger.warning("Could not populate Table 0: %s", exc)

    # 2. WHSMP Doc Control & Project Details (Table 1)
    try:
        t_dc = find_table_by_keywords(doc, ["whsmp doc control"])
        if t_dc and len(t_dc.rows) >= 3:
            if doc_control_issued:
                set_cell_text(t_dc.rows[0].cells[1], f"Issued: {doc_control_issued}", font_name="Calibri", font_size_pt=10.0)
            if doc_control_name:
                set_cell_text(t_dc.rows[0].cells[2], f"Doc name: {doc_control_name}", font_name="Calibri", font_size_pt=10.0)
            if doc_control_version:
                set_cell_text(t_dc.rows[0].cells[3], f"Version: {doc_control_version}", font_name="Calibri", font_size_pt=10.0)
            if project_name:
                set_cell_text(t_dc.rows[1].cells[1], project_name, font_name="Calibri", font_size_pt=10.0)
            if site_address:
                set_cell_text(t_dc.rows[2].cells[1], site_address, font_name="Calibri", font_size_pt=10.0)
    except Exception as exc:  # noqa: BLE001
        logger.warning("Could not populate WHSMP Doc Control Table: %s", exc)

    # 3. SITE SAFETY INFORMATION (Table 2)
    try:
        t_ss = find_table_by_keywords(doc, ["site safety information"])
        if t_ss and len(t_ss.rows) >= 4:
            if site_inductions_info:
                set_cell_text(t_ss.rows[1].cells[1], site_inductions_info, font_name="Calibri", font_size_pt=10.0)
            if site_access_info:
                set_cell_text(t_ss.rows[2].cells[1], site_access_info, font_name="Calibri", font_size_pt=10.0)
            if emergency_response_info:
                set_cell_text(t_ss.rows[3].cells[1], emergency_response_info, font_name="Calibri", font_size_pt=10.0)
            if additional_site_safety_info and len(t_ss.rows) >= 5:
                set_cell_text(t_ss.rows[4].cells[1], additional_site_safety_info, font_name="Calibri", font_size_pt=10.0)
    except Exception as exc:  # noqa: BLE001
        logger.warning("Could not populate Site Safety Information Table: %s", exc)

    # 4. Sub-Contractor/PCBU Business Details (Table 3)
    try:
        t1 = (
            find_table_by_keywords(doc, ["sub-contractor", "abn"])
            or find_table_by_keywords(doc, ["subcontractor", "abn"])
            or find_table_by_keywords(doc, ["legal name", "abn"], 1)
        )
        if t1 and len(t1.rows) >= 5:
            if sub_legal:
                set_cell_text(t1.rows[0].cells[1], sub_legal, font_name="Calibri", font_size_pt=10.0)
            if sub_abn and len(t1.rows[0].cells) > 5:
                set_cell_text(t1.rows[0].cells[5], sub_abn, font_name="Calibri", font_size_pt=10.0)
            if sub_trading:
                set_cell_text(t1.rows[1].cells[1], sub_trading, font_name="Calibri", font_size_pt=10.0)
            if sub_address:
                set_cell_text(t1.rows[2].cells[1], sub_address, font_name="Calibri", font_size_pt=10.0)
            if sub_contact:
                set_cell_text(t1.rows[3].cells[1], sub_contact, font_name="Calibri", font_size_pt=10.0)
            if sub_phone:
                set_cell_text(t1.rows[4].cells[1], sub_phone, font_name="Calibri", font_size_pt=10.0)
            if sub_email and len(t1.rows[4].cells) > 3:
                set_cell_text(t1.rows[4].cells[3], sub_email, font_name="Calibri", font_size_pt=10.0)
    except Exception as exc:  # noqa: BLE001
        logger.warning("Could not populate Sub-Contractor Table: %s", exc)

    # 5. Project Information table (Scope of Works, Contract Type, Project Reference, etc.)
    try:
        t2 = (
            find_table_by_keywords(doc, ["scope of works"])
            or find_table_by_keywords(doc, ["contract type"])
            or find_table_by_keywords(doc, ["project reference"])
            or find_table_by_keywords(doc, ["project name"], 1)
        )
        if t2 and len(t2.rows) >= 9:
            if project_name:
                set_cell_text(t2.rows[0].cells[1], project_name, font_name="Calibri", font_size_pt=10.0)
            if scope_of_works:
                set_cell_text(t2.rows[1].cells[1], scope_of_works, font_name="Calibri", font_size_pt=10.0)
            if contract_type:
                set_cell_text(t2.rows[2].cells[1], contract_type, font_name="Calibri", font_size_pt=10.0)
            if project_ref:
                set_cell_text(t2.rows[3].cells[1], project_ref, font_name="Calibri", font_size_pt=10.0)
            if project_duration:
                set_cell_text(t2.rows[4].cells[1], project_duration, font_name="Calibri", font_size_pt=10.0)
            if contract_date and len(t2.rows[4].cells) > 6:
                set_cell_text(t2.rows[4].cells[6], contract_date, font_name="Calibri", font_size_pt=10.0)
            if site_address:
                set_cell_text(t2.rows[5].cells[1], site_address, font_name="Calibri", font_size_pt=10.0)
            if impl_date:
                set_cell_text(t2.rows[6].cells[1], impl_date, font_name="Calibri", font_size_pt=10.0)
            if rev_date and len(t2.rows[6].cells) > 4:
                set_cell_text(t2.rows[6].cells[4], rev_date, font_name="Calibri", font_size_pt=10.0)
            if person_responsible:
                set_cell_text(t2.rows[7].cells[1], person_responsible, font_name="Calibri", font_size_pt=10.0)
            if supervisor_phone:
                set_cell_text(t2.rows[8].cells[1], supervisor_phone, font_name="Calibri", font_size_pt=10.0)
            if supervisor_email and len(t2.rows[8].cells) > 5:
                set_cell_text(t2.rows[8].cells[5], supervisor_email, font_name="Calibri", font_size_pt=10.0)
    except Exception as exc:  # noqa: BLE001
        logger.warning("Could not populate Project Details Table: %s", exc)

    # 6. Emergency Numbers and General Information (Table 3 in 10-table docformate, Table 4/6 in legacy)
    try:
        t_gi = (
            # "general information" is checked first: on templates where the
            # emergency quick-reference numbers and the role/phone table are
            # split into two separate tables, the static Emergency Services
            # table would otherwise match first and have no dynamic rows to
            # populate. On older single-table templates this keyword only
            # appears past the keyword-scan window (first 4 rows), so the
            # lookup falls through to "emergency services" there as before.
            find_table_by_keywords(doc, ["general information"])
            or find_table_by_keywords(doc, ["emergency services"])
            or (doc.tables[4] if len(doc.tables) > 4 else None)
            or (doc.tables[3] if len(doc.tables) > 3 else None)
        )
        if t_gi and len(t_gi.columns) == 3 and len(t_gi.rows) >= 11:
            contractor_display = contractor_contact or contractor_legal
            if contractor_display:
                set_cell_text(t_gi.rows[7].cells[1], contractor_display, font_name="Calibri", font_size_pt=10.0)
                if contractor_phone and len(t_gi.rows[7].cells) > 2:
                    set_cell_text(t_gi.rows[7].cells[2], contractor_phone, font_name="Calibri", font_size_pt=10.0)
            supervisor_display = person_responsible or contractor_contact
            if supervisor_display:
                set_cell_text(t_gi.rows[8].cells[1], supervisor_display, font_name="Calibri", font_size_pt=10.0)
                phone_display = supervisor_phone or contractor_phone
                if phone_display and len(t_gi.rows[8].cells) > 2:
                    set_cell_text(t_gi.rows[8].cells[2], phone_display, font_name="Calibri", font_size_pt=10.0)
            if first_aid_officer:
                set_cell_text(t_gi.rows[9].cells[1], first_aid_officer, font_name="Calibri", font_size_pt=10.0)
                if first_aid_phone and len(t_gi.rows[9].cells) > 2:
                    set_cell_text(t_gi.rows[9].cells[2], first_aid_phone, font_name="Calibri", font_size_pt=10.0)
            if first_aid_officer_2:
                set_cell_text(t_gi.rows[10].cells[1], first_aid_officer_2, font_name="Calibri", font_size_pt=10.0)
                if first_aid_phone_2 and len(t_gi.rows[10].cells) > 2:
                    set_cell_text(t_gi.rows[10].cells[2], first_aid_phone_2, font_name="Calibri", font_size_pt=10.0)

            extra_roles = [
                ("SITE MANAGER", site_manager, site_manager_phone),
                ("SITE SUPERVISOR #2", supervisor_2, supervisor_2_phone),
                ("FIRST AID OFFICER #3", first_aid_officer_3, first_aid_phone_3),
                ("FIRST AID OFFICER #4", first_aid_officer_4, first_aid_phone_4),
                ("EMERGENCY RESPONSE (ER) LEADER", er_leader, er_phone),
                ("ASSISTANT ER LEADER", aer_leader, aer_phone),
                ("NEAREST HOSPITAL", hospital_name, hospital_phone),
                ("NEAREST MEDICAL CENTRE", medical_centre_name, medical_centre_phone),
                ("DIAL BEFORE YOU DIG", "DBYD", get_val("dbyd_number", default="1100") or "1100"),
                ("GOVERNMENT WHS / OHS REGULATOR", whs_regulator, whs_regulator_phone),
                ("WORK HEALTH & SAFETY CONSULTANT", whs_consultant, whs_consultant_phone),
            ]
            row_cursor = 11
            for role_title, person_name, ph in extra_roles:
                if (person_name or ph) and row_cursor < len(t_gi.rows):
                    set_cell_text(t_gi.rows[row_cursor].cells[0], role_title, font_name="Calibri", font_size_pt=10.0)
                    set_cell_text(t_gi.rows[row_cursor].cells[1], person_name or "", font_name="Calibri", font_size_pt=10.0)
                    if len(t_gi.rows[row_cursor].cells) > 2:
                        set_cell_text(t_gi.rows[row_cursor].cells[2], ph or "", font_name="Calibri", font_size_pt=10.0)
                    row_cursor += 1
        elif t_gi and len(t_gi.columns) >= 4 and len(t_gi.rows) >= 14:
            contractor_display = contractor_contact or contractor_legal
            if contractor_display:
                set_cell_text(t_gi.rows[1].cells[1], contractor_display, font_name="Calibri", font_size_pt=10.0)
            if contractor_phone:
                set_cell_text(t_gi.rows[1].cells[3], contractor_phone, font_name="Calibri", font_size_pt=10.0)

            if site_manager:
                set_cell_text(t_gi.rows[2].cells[1], site_manager, font_name="Calibri", font_size_pt=10.0)
            if site_manager_phone:
                set_cell_text(t_gi.rows[2].cells[3], site_manager_phone, font_name="Calibri", font_size_pt=10.0)

            supervisor_display = person_responsible or get_val("site_supervisor")
            if supervisor_display:
                set_cell_text(t_gi.rows[3].cells[1], supervisor_display, font_name="Calibri", font_size_pt=10.0)
                phone_display = supervisor_phone or contractor_phone
                if phone_display:
                    set_cell_text(t_gi.rows[3].cells[3], phone_display, font_name="Calibri", font_size_pt=10.0)

            if first_aid_officer:
                set_cell_text(t_gi.rows[4].cells[1], first_aid_officer, font_name="Calibri", font_size_pt=10.0)
            if first_aid_phone:
                set_cell_text(t_gi.rows[4].cells[3], first_aid_phone, font_name="Calibri", font_size_pt=10.0)

            if first_aid_officer_2:
                set_cell_text(t_gi.rows[5].cells[1], first_aid_officer_2, font_name="Calibri", font_size_pt=10.0)
            if first_aid_phone_2:
                set_cell_text(t_gi.rows[5].cells[3], first_aid_phone_2, font_name="Calibri", font_size_pt=10.0)

            if er_leader:
                set_cell_text(t_gi.rows[6].cells[1], er_leader, font_name="Calibri", font_size_pt=10.0)
            if er_phone:
                set_cell_text(t_gi.rows[6].cells[3], er_phone, font_name="Calibri", font_size_pt=10.0)

            if aer_leader:
                set_cell_text(t_gi.rows[7].cells[1], aer_leader, font_name="Calibri", font_size_pt=10.0)
            if aer_phone:
                set_cell_text(t_gi.rows[7].cells[3], aer_phone, font_name="Calibri", font_size_pt=10.0)

            for r_idx in [9, 10, 11, 12]:
                if r_idx < len(t_gi.rows) and len(t_gi.rows[r_idx].cells) > 2:
                    c_lbl = t_gi.rows[r_idx].cells[1]
                    c_lbl.width = Pt(65)
                    tcPr_lbl = c_lbl._tc.get_or_add_tcPr()
                    tcMar = parse_xml(f'<w:tcMar {nsdecls("w")}><w:left w:w="40" w:type="dxa"/><w:right w:w="40" w:type="dxa"/></w:tcMar>')
                    tcPr_lbl.append(tcMar)
                    c_val = t_gi.rows[r_idx].cells[2]
                    c_val.width = Pt(162)

            if hospital_name and len(t_gi.rows) > 9:
                set_cell_text(t_gi.rows[9].cells[2], hospital_name, font_name="Calibri", font_size_pt=10.0)
            if hospital_address and len(t_gi.rows) > 10:
                set_cell_text(t_gi.rows[10].cells[2], hospital_address, font_name="Calibri", font_size_pt=10.0)
            if hospital_phone and len(t_gi.rows) > 9:
                set_cell_text(t_gi.rows[9].cells[3], hospital_phone, font_name="Calibri", font_size_pt=10.0)

            if medical_centre_name and len(t_gi.rows) > 11:
                set_cell_text(t_gi.rows[11].cells[2], medical_centre_name, font_name="Calibri", font_size_pt=10.0)
            if medical_centre_address and len(t_gi.rows) > 12:
                set_cell_text(t_gi.rows[12].cells[2], medical_centre_address, font_name="Calibri", font_size_pt=10.0)
            if medical_centre_phone and len(t_gi.rows) > 11:
                set_cell_text(t_gi.rows[11].cells[3], medical_centre_phone, font_name="Calibri", font_size_pt=10.0)

            if whs_regulator and len(t_gi.rows) > 14:
                set_cell_text(t_gi.rows[14].cells[1], whs_regulator, font_name="Calibri", font_size_pt=10.0)
            if whs_regulator_phone and len(t_gi.rows) > 14:
                set_cell_text(t_gi.rows[14].cells[3], whs_regulator_phone, font_name="Calibri", font_size_pt=10.0)

            if whs_consultant and len(t_gi.rows) > 17:
                set_cell_text(t_gi.rows[17].cells[1], whs_consultant, font_name="Calibri", font_size_pt=10.0)
            if whs_consultant_phone and len(t_gi.rows) > 17:
                set_cell_text(t_gi.rows[17].cells[3], whs_consultant_phone, font_name="Calibri", font_size_pt=10.0)
    except Exception as exc:  # noqa: BLE001
        logger.warning("Could not populate Emergency / General Information table: %s", exc)

    # 7. Table 5: Authorised Person in Control of Business (Section 1.4 Declaration)
    try:
        t5 = find_table_by_keywords(doc, ["person in control of business"]) or (doc.tables[6] if len(doc.tables) > 6 else (doc.tables[5] if len(doc.tables) > 5 else None))
        if t5 and len(t5.rows) >= 3:
            auth_person = contractor_contact or contractor_legal or ""
            if auth_person:
                set_cell_text(t5.rows[0].cells[1], auth_person, font_name="Calibri", font_size_pt=10.0)
            comp_pos = get_val("company_position")
            if comp_pos and len(t5.rows[1].cells) >= 2:
                set_cell_text(t5.rows[1].cells[1], comp_pos, font_name="Calibri", font_size_pt=10.0)
            if len(t5.rows[2].cells) >= 4:
                if auth_person:
                    set_cell_text(t5.rows[2].cells[1], auth_person, font_name="Calibri", font_size_pt=10.0)
                sig_date = contract_date or impl_date or ""
                if sig_date:
                    set_cell_text(t5.rows[2].cells[3], sig_date, font_name="Calibri", font_size_pt=10.0)
    except Exception as exc:  # noqa: BLE001
        logger.warning("Could not populate Declaration Table: %s", exc)

    # 8. Table 6: Register of All Workers with Specific WHS Responsibilities
    try:
        t6 = find_table_by_keywords(doc, ["whs responsibility"]) or (doc.tables[7] if len(doc.tables) > 7 else (doc.tables[6] if len(doc.tables) > 6 else None))
        if t6 and len(t6.rows) >= 5:
            auth_name = contractor_contact or contractor_legal
            if auth_name:
                set_cell_text(t6.rows[1].cells[0], auth_name, font_name="Calibri", font_size_pt=10.0)
            if person_responsible and person_responsible != auth_name:
                set_cell_text(t6.rows[2].cells[0], person_responsible, font_name="Calibri", font_size_pt=10.0)
            if sub_contact or sub_legal:
                row_idx = 3 if (person_responsible and person_responsible != auth_name) else 2
                set_cell_text(t6.rows[row_idx].cells[0], sub_contact or sub_legal, font_name="Calibri", font_size_pt=10.0)
            if first_aid_officer and len(t6.rows) >= 5:
                set_cell_text(t6.rows[4].cells[0], first_aid_officer, font_name="Calibri", font_size_pt=10.0)
    except Exception as exc:  # noqa: BLE001
        logger.warning("Could not populate Register of Workers Table: %s", exc)


def get_default_emergency_facilities(state_or_address: str = "") -> dict:
    """Returns verified Australian emergency facilities for state/territory to prevent placeholder mock data."""
    text = (state_or_address or "").upper()

    if any(k in text for k in ["QLD", "QUEENSLAND", "BRISBANE", "GOLD COAST", "SUNSHINE COAST"]):
        return {
            "hospital": {
                "name": "The Prince Charles Hospital",
                "address": "627 Rode Rd, Chermside QLD 4032",
                "phone": "(07) 3139 4000",
                "mapUrl": "https://maps.google.com/?q=The+Prince+Charles+Hospital+Chermside+QLD",
            },
            "medicalCentre": {
                "name": "Chermside Medical Centre",
                "address": "Gympie Rd & Hamilton Rd, Chermside QLD 4032",
                "phone": "(07) 3359 3444",
                "mapUrl": "https://maps.google.com/?q=Chermside+Medical+Centre+QLD",
            },
        }

    if any(k in text for k in ["NSW", "NEW SOUTH WALES", "SYDNEY", "PARRAMATTA", "NEWCASTLE"]):
        return {
            "hospital": {
                "name": "Royal Prince Alfred Hospital",
                "address": "Missenden Rd, Camperdown NSW 2050",
                "phone": "(02) 9515 6111",
                "mapUrl": "https://maps.google.com/?q=Royal+Prince+Alfred+Hospital+Camperdown+NSW",
            },
            "medicalCentre": {
                "name": "Sydney Medical Centre",
                "address": "580 George St, Sydney NSW 2000",
                "phone": "(02) 9261 1135",
                "mapUrl": "https://maps.google.com/?q=Sydney+Medical+Centre+580+George+St+NSW",
            },
        }

    if any(k in text for k in ["VIC", "VICTORIA", "MELBOURNE", "GEELONG", "BENDIGO"]):
        return {
            "hospital": {
                "name": "The Royal Melbourne Hospital",
                "address": "300 Grattan St, Parkville VIC 3050",
                "phone": "(03) 9342 7000",
                "mapUrl": "https://maps.google.com/?q=The+Royal+Melbourne+Hospital+Parkville+VIC",
            },
            "medicalCentre": {
                "name": "Melbourne City Medical Centre",
                "address": "68 Lonsdale St, Melbourne VIC 3000",
                "phone": "(03) 9639 9600",
                "mapUrl": "https://maps.google.com/?q=Melbourne+City+Medical+Centre+VIC",
            },
        }

    if any(k in text for k in ["WA", "WESTERN AUSTRALIA", "PERTH", "FREMANTLE"]):
        return {
            "hospital": {
                "name": "Royal Perth Hospital",
                "address": "Victoria Sq, Perth WA 6000",
                "phone": "(08) 9224 2244",
                "mapUrl": "https://maps.google.com/?q=Royal+Perth+Hospital+Perth+WA",
            },
            "medicalCentre": {
                "name": "Perth Central Medical Centre",
                "address": "447 Hay St, Perth WA 6000",
                "phone": "(08) 9325 3855",
                "mapUrl": "https://maps.google.com/?q=Perth+Central+Medical+Centre+WA",
            },
        }

    if any(k in text for k in ["SA", "SOUTH AUSTRALIA", "ADELAIDE"]):
        return {
            "hospital": {
                "name": "Royal Adelaide Hospital",
                "address": "Port Rd, Adelaide SA 5000",
                "phone": "(08) 7074 0000",
                "mapUrl": "https://maps.google.com/?q=Royal+Adelaide+Hospital+SA",
            },
            "medicalCentre": {
                "name": "Adelaide City General Practice",
                "address": "29 King William St, Adelaide SA 5000",
                "phone": "(08) 8410 1300",
                "mapUrl": "https://maps.google.com/?q=Adelaide+City+General+Practice+SA",
            },
        }

    if any(k in text for k in ["ACT", "CANBERRA"]):
        return {
            "hospital": {
                "name": "Canberra Hospital",
                "address": "Yamba Dr, Garran ACT 2605",
                "phone": "(02) 5124 0000",
                "mapUrl": "https://maps.google.com/?q=Canberra+Hospital+Garran+ACT",
            },
            "medicalCentre": {
                "name": "City West Medical Centre",
                "address": "33 Allara St, Canberra ACT 2601",
                "phone": "(02) 6247 5833",
                "mapUrl": "https://maps.google.com/?q=City+West+Medical+Centre+Canberra+ACT",
            },
        }

    if any(k in text for k in ["TAS", "TASMANIA", "HOBART"]):
        return {
            "hospital": {
                "name": "Royal Hobart Hospital",
                "address": "48 Liverpool St, Hobart TAS 7000",
                "phone": "(03) 6166 8308",
                "mapUrl": "https://maps.google.com/?q=Royal+Hobart+Hospital+TAS",
            },
            "medicalCentre": {
                "name": "Hobart City Doctors",
                "address": "174 Macquarie St, Hobart TAS 7000",
                "phone": "(03) 6231 3003",
                "mapUrl": "https://maps.google.com/?q=Hobart+City+Doctors+TAS",
            },
        }

    if any(k in text for k in ["NT", "NORTHERN TERRITORY", "DARWIN"]):
        return {
            "hospital": {
                "name": "Royal Darwin Hospital",
                "address": "105 Rocklands Dr, Tiwi NT 0810",
                "phone": "(08) 8922 8888",
                "mapUrl": "https://maps.google.com/?q=Royal+Darwin+Hospital+Tiwi+NT",
            },
            "medicalCentre": {
                "name": "Darwin City Medical Centre",
                "address": "71 Smith St, Darwin City NT 0800",
                "phone": "(08) 8941 0369",
                "mapUrl": "https://maps.google.com/?q=Darwin+City+Medical+Centre+NT",
            },
        }

    # Default fallback: Royal Prince Alfred Hospital, Sydney
    return {
        "hospital": {
            "name": "Royal Prince Alfred Hospital",
            "address": "Missenden Rd, Camperdown NSW 2050",
            "phone": "(02) 9515 6111",
            "mapUrl": "https://maps.google.com/?q=Royal+Prince+Alfred+Hospital+Camperdown+NSW",
        },
        "medicalCentre": {
            "name": "Sydney Medical Centre",
            "address": "580 George St, Sydney NSW 2000",
            "phone": "(02) 9261 1135",
            "mapUrl": "https://maps.google.com/?q=Sydney+Medical+Centre+580+George+St+NSW",
        },
    }


def fix_emergency_table_formatting(t_gi: Any) -> None:
    """Fixes row heights, column widths, margins, and vertical merges for Table 6 so facility labels and addresses do not wrap or duplicate."""
    tblGrid = t_gi._tbl.find(qn("w:tblGrid"))
    if tblGrid is not None:
        cols = tblGrid.findall(qn("w:gridCol"))
        if len(cols) >= 4:
            cols[0].set(qn("w:w"), "3681")
            cols[1].set(qn("w:w"), "1200")
            cols[2].set(qn("w:w"), "3336")
            cols[3].set(qn("w:w"), "1903")

    for r_idx in [9, 10, 11, 12]:
        if r_idx >= len(t_gi.rows):
            continue
        row = t_gi.rows[r_idx]
        trPr = row._tr.get_or_add_trPr()
        trHeight = trPr.find(qn("w:trHeight"))
        if trHeight is not None:
            trHeight.set(qn("w:hRule"), "atLeast")
        else:
            new_th = OxmlElement("w:trHeight")
            new_th.set(qn("w:hRule"), "atLeast")
            new_th.set(qn("w:val"), "563")
            trPr.append(new_th)

        seen_cells = []
        for c in row.cells:
            if c._tc not in seen_cells:
                seen_cells.append(c._tc)

        if len(seen_cells) >= 3:
            c_lbl = seen_cells[1]
            tcPr_lbl = c_lbl.get_or_add_tcPr()
            tcW_lbl = tcPr_lbl.find(qn("w:tcW"))
            if tcW_lbl is not None:
                tcW_lbl.set(qn("w:w"), "1200")
            tcMar = parse_xml(f'<w:tcMar {nsdecls("w")}><w:left w:w="30" w:type="dxa"/><w:right w:w="30" w:type="dxa"/></w:tcMar>')
            tcPr_lbl.append(tcMar)
            for p in c_lbl.findall(qn("w:p")):
                pPr = p.find(qn("w:pPr"))
                if pPr is not None:
                    ind = pPr.find(qn("w:ind"))
                    if ind is not None:
                        pPr.remove(ind)

            c_val = seen_cells[2]
            tcPr_val = c_val.get_or_add_tcPr()
            tcW_val = tcPr_val.find(qn("w:tcW"))
            if tcW_val is not None:
                tcW_val.set(qn("w:w"), "3336")
            tcMar_val = parse_xml(f'<w:tcMar {nsdecls("w")}><w:left w:w="40" w:type="dxa"/><w:right w:w="40" w:type="dxa"/></w:tcMar>')
            tcPr_val.append(tcMar_val)
            for p in c_val.findall(qn("w:p")):
                pPr = p.find(qn("w:pPr"))
                if pPr is not None:
                    ind = pPr.find(qn("w:ind"))
                    if ind is not None:
                        pPr.remove(ind)

    # Clean vertical merges on Table 6 rows 10 & 12 (Hospital and Medical Centre)
    if len(t_gi.rows) > 10:
        c10_0 = t_gi.rows[10].cells[0]._tc
        tcPr10_0 = c10_0.get_or_add_tcPr()
        vMerge10_0 = tcPr10_0.find(qn("w:vMerge"))
        if vMerge10_0 is not None:
            vMerge10_0.attrib.pop(qn("w:val"), None)
        else:
            tcPr10_0.append(OxmlElement("w:vMerge"))
        for p in c10_0.findall(qn("w:p")):
            for t_node in p.findall(f".//{qn('w:t')}"):
                t_node.text = ""

        if len(t_gi.rows[10].cells) > 3:
            c10_3 = t_gi.rows[10].cells[3]._tc
            tcPr10_3 = c10_3.get_or_add_tcPr()
            vMerge10_3 = tcPr10_3.find(qn("w:vMerge"))
            if vMerge10_3 is not None:
                vMerge10_3.attrib.pop(qn("w:val"), None)
            else:
                tcPr10_3.append(OxmlElement("w:vMerge"))

    if len(t_gi.rows) > 12:
        c12_0 = t_gi.rows[12].cells[0]._tc
        tcPr12_0 = c12_0.get_or_add_tcPr()
        vMerge12_0 = tcPr12_0.find(qn("w:vMerge"))
        if vMerge12_0 is not None:
            vMerge12_0.attrib.pop(qn("w:val"), None)
        else:
            tcPr12_0.append(OxmlElement("w:vMerge"))
        for p in c12_0.findall(qn("w:p")):
            for t_node in p.findall(f".//{qn('w:t')}"):
                t_node.text = ""

        if len(t_gi.rows[12].cells) > 3:
            c12_3 = t_gi.rows[12].cells[3]._tc
            tcPr12_3 = c12_3.get_or_add_tcPr()
            vMerge12_3 = tcPr12_3.find(qn("w:vMerge"))
            if vMerge12_3 is not None:
                vMerge12_3.attrib.pop(qn("w:val"), None)
            else:
                tcPr12_3.append(OxmlElement("w:vMerge"))


def populate_location_table(
    doc: Document,
    locations: list[LocationItem],
    site_address: str = "",
    state_code: str = "",
) -> None:
    """Populates Emergency Hospital and Emergency Medical Centre locations with verified data."""
    clean_site = (site_address or "").strip()
    defaults = get_default_emergency_facilities(state_code or clean_site)
    def_hosp = defaults["hospital"]
    def_med = defaults["medicalCentre"]

    valid_locations = [
        loc for loc in locations
        if loc.isSelected
        and "(near " not in loc.name
        and loc.address.strip() != clean_site
    ]

    hospitals = [loc for loc in valid_locations if loc.type == "hospital"]
    medical_centres = [loc for loc in valid_locations if loc.type == "medical_centre"]

    hosp_name = hospitals[0].name if hospitals else def_hosp["name"]
    hosp_addr = hospitals[0].address if hospitals else def_hosp["address"]
    hosp_phone = hospitals[0].phone if hospitals and hospitals[0].phone else def_hosp.get("phone", "")
    hosp_map = hospitals[0].mapUrl if hospitals and hospitals[0].mapUrl else def_hosp["mapUrl"]

    med_name = medical_centres[0].name if medical_centres else def_med["name"]
    med_addr = medical_centres[0].address if medical_centres else def_med["address"]
    med_phone = medical_centres[0].phone if medical_centres and medical_centres[0].phone else def_med.get("phone", "")
    med_map = medical_centres[0].mapUrl if medical_centres and medical_centres[0].mapUrl else def_med["mapUrl"]

    # Sync into separated General Information table (FireInformation.docx format)
    t_gi = find_table_by_keywords(doc, ["general information"])
    if t_gi and len(t_gi.rows) >= 13:
        fix_emergency_table_formatting(t_gi)

        if len(t_gi.rows) > 9 and len(t_gi.rows[9].cells) > 2:
            set_cell_text(t_gi.rows[9].cells[2], hosp_name, font_name="Calibri", font_size_pt=10.0)
        if len(t_gi.rows) > 10 and len(t_gi.rows[10].cells) > 2:
            set_cell_text(t_gi.rows[10].cells[2], hosp_addr, font_name="Calibri", font_size_pt=10.0)
        if len(t_gi.rows) > 9 and len(t_gi.rows[9].cells) > 3:
            c3_h = t_gi.rows[9].cells[3]
            c3_h.text = ""
            p3_h = c3_h.paragraphs[0]
            p3_h.paragraph_format.space_before = Pt(0)
            p3_h.paragraph_format.space_after = Pt(0)
            p3_h.paragraph_format.line_spacing = 1.05
            if hosp_phone:
                r_ph = p3_h.add_run(f"{hosp_phone}\n")
                _apply_run_font(r_ph, "Calibri", 10.0)
            add_hyperlink(p3_h, hosp_map, "View on Maps", color_hex="004B87", underline=True)

        if len(t_gi.rows) > 11 and len(t_gi.rows[11].cells) > 2:
            set_cell_text(t_gi.rows[11].cells[2], med_name, font_name="Calibri", font_size_pt=10.0)
        if len(t_gi.rows) > 12 and len(t_gi.rows[12].cells) > 2:
            set_cell_text(t_gi.rows[12].cells[2], med_addr, font_name="Calibri", font_size_pt=10.0)
        if len(t_gi.rows) > 11 and len(t_gi.rows[11].cells) > 3:
            c3_m = t_gi.rows[11].cells[3]
            c3_m.text = ""
            p3_m = c3_m.paragraphs[0]
            p3_m.paragraph_format.space_before = Pt(0)
            p3_m.paragraph_format.space_after = Pt(0)
            p3_m.paragraph_format.line_spacing = 1.05
            if med_phone:
                r_mp = p3_m.add_run(f"{med_phone}\n")
                _apply_run_font(r_mp, "Calibri", 10.0)
            add_hyperlink(p3_m, med_map, "View on Maps", color_hex="004B87", underline=True)

    # Populate Location Maps table (Table 4/5)
    t4 = find_table_by_keywords(doc, ["emergency hospital locations"])
    if not t4:
        if len(doc.tables) > 5 and len(doc.tables[5].rows) >= 4:
            t4 = doc.tables[5]
        elif len(doc.tables) > 4 and len(doc.tables[4].rows) >= 4:
            t4 = doc.tables[4]

    if not t4 or len(t4.rows) < 4:
        return

    # Populate Row 1 (Hospitals)
    try:
        cell_hosp = t4.rows[1].cells[0]
        cell_hosp.text = ""
        active_hospitals = hospitals if hospitals else [{
            "name": hosp_name, "address": hosp_addr, "phone": hosp_phone, "mapUrl": hosp_map
        }]
        for idx, h in enumerate(active_hospitals):
            p = cell_hosp.paragraphs[0] if idx == 0 else cell_hosp.add_paragraph()
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(4)
            p.paragraph_format.line_spacing = 1.05
            h_name = h.name if hasattr(h, "name") else h["name"]
            h_addr = h.address if hasattr(h, "address") else h["address"]
            h_phone = h.phone if hasattr(h, "phone") else h.get("phone", "")
            h_map = h.mapUrl if hasattr(h, "mapUrl") else h.get("mapUrl", "")

            r_name = p.add_run(f"• {h_name}\n")
            r_name.bold = True
            _apply_run_font(r_name, "Calibri", 10.0)

            r_addr = p.add_run(f"  Address: {h_addr}\n")
            r_addr.italic = True
            _apply_run_font(r_addr, "Calibri", 10.0)

            if h_phone:
                r_ph = p.add_run(f"  Phone: {h_phone}\n")
                _apply_run_font(r_ph, "Calibri", 10.0)

            if h_map:
                r_lbl = p.add_run("  Map: ")
                _apply_run_font(r_lbl, "Calibri", 10.0)
                add_hyperlink(p, h_map, "Open in Google Maps", color_hex="004B87", underline=True)
            p.add_run("\n")
    except Exception as exc:  # noqa: BLE001
        logger.warning("Failed to populate hospital locations in Table 4: %s", exc)

    # Populate Row 3 (Medical Centres)
    try:
        cell_mc = t4.rows[3].cells[0]
        cell_mc.text = ""
        active_med = medical_centres if medical_centres else [{
            "name": med_name, "address": med_addr, "phone": med_phone, "mapUrl": med_map
        }]
        for idx, mc in enumerate(active_med):
            p = cell_mc.paragraphs[0] if idx == 0 else cell_mc.add_paragraph()
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(4)
            p.paragraph_format.line_spacing = 1.05
            m_name = mc.name if hasattr(mc, "name") else mc["name"]
            m_addr = mc.address if hasattr(mc, "address") else mc["address"]
            m_phone = mc.phone if hasattr(mc, "phone") else mc.get("phone", "")
            m_map = mc.mapUrl if hasattr(mc, "mapUrl") else mc.get("mapUrl", "")

            r_name = p.add_run(f"• {m_name}\n")
            r_name.bold = True
            _apply_run_font(r_name, "Calibri", 10.0)

            r_addr = p.add_run(f"  Address: {m_addr}\n")
            r_addr.italic = True
            _apply_run_font(r_addr, "Calibri", 10.0)

            if m_phone:
                r_ph = p.add_run(f"  Phone: {m_phone}\n")
                _apply_run_font(r_ph, "Calibri", 10.0)

            if m_map:
                r_lbl = p.add_run("  Map: ")
                _apply_run_font(r_lbl, "Calibri", 10.0)
                add_hyperlink(p, m_map, "Open in Google Maps", color_hex="004B87", underline=True)
            p.add_run("\n")
    except Exception as exc:  # noqa: BLE001
        logger.warning("Failed to populate medical centre locations in Table 4: %s", exc)


def replace_all_placeholders(doc: Document, replacements: dict[str, str]) -> None:
    """Replaces placeholders in all document paragraphs, tables, headers, and footers."""
    if not replacements:
        return

    for p in doc.paragraphs:
        replace_placeholders_in_paragraph(p, replacements)

    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    replace_placeholders_in_paragraph(p, replacements)

    for section in doc.sections:
        # Only touch header/footer if the template already defines one; merely
        # accessing section.header/section.footer otherwise makes python-docx
        # create and attach an empty header1.xml/footer1.xml part.
        if section._sectPr.find(qn("w:headerReference")) is not None:
            for p in section.header.paragraphs:
                replace_placeholders_in_paragraph(p, replacements)
        if section._sectPr.find(qn("w:footerReference")) is not None:
            for p in section.footer.paragraphs:
                replace_placeholders_in_paragraph(p, replacements)


def format_markdown_runs_into_paragraph(paragraph: docx.text.paragraph.Paragraph, text: str) -> None:
    """
    Parses both Markdown (**bold**, *italic*) and HTML (<b>, <strong>, <i>, <em>, <u>)
    formatting into styled docx runs, enforcing explicit Calibri font properties.
    """
    if not text:
        return

    cleaned = re.sub(r"</?(?:p|div|span)[^>]*>", "", text, flags=re.IGNORECASE)

    token_pattern = re.compile(
        r"(\*\*[^*]+\*\*|\*[^*]+\*|<(?:b|strong)>.*?</(?:b|strong)>|<(?:i|em)>.*?</(?:i|em)>|<u>.*?</u>)",
        re.IGNORECASE | re.DOTALL,
    )
    parts = token_pattern.split(cleaned)

    for part in parts:
        if not part:
            continue
        lower_part = part.lower()

        if (part.startswith("**") and part.endswith("**") and len(part) >= 4) or \
           (lower_part.startswith("<b>") and lower_part.endswith("</b>")) or \
           (lower_part.startswith("<strong>") and lower_part.endswith("</strong>")):
            inner = re.sub(r"^(?:\*\*|<b>|<strong>)|(?:\*\*|</b>|</strong>)$", "", part, flags=re.IGNORECASE)
            run = paragraph.add_run(inner)
            run.bold = True
            _apply_run_font(run, "Calibri", 10.5)
        elif (part.startswith("*") and part.endswith("*") and len(part) >= 2) or \
             (lower_part.startswith("<i>") and lower_part.endswith("</i>")) or \
             (lower_part.startswith("<em>") and lower_part.endswith("</em>")):
            inner = re.sub(r"^(?:\*|<i>|<em>)|(?:\*|</i>|</em>)$", "", part, flags=re.IGNORECASE)
            run = paragraph.add_run(inner)
            run.italic = True
            _apply_run_font(run, "Calibri", 10.5)
        elif lower_part.startswith("<u>") and lower_part.endswith("</u>"):
            inner = re.sub(r"^(?:<u>)|(?:</u>)$", "", part, flags=re.IGNORECASE)
            run = paragraph.add_run(inner)
            run.underline = True
            _apply_run_font(run, "Calibri", 10.5)
        else:
            plain = re.sub(r"<[^>]+>", "", part)
            if plain:
                run = paragraph.add_run(plain)
                _apply_run_font(run, "Calibri", 10.5)


def extract_html_table_rows(table_html: str) -> list[list[str]]:
    """Extracts rows and cell texts from an HTML table."""
    rows: list[list[str]] = []
    tr_matches = re.findall(r"<tr[^>]*>(.*?)</tr>", table_html, flags=re.IGNORECASE | re.DOTALL)
    for tr in tr_matches:
        cells = re.findall(r"<(?:td|th)[^>]*>(.*?)</(?:td|th)>", tr, flags=re.IGNORECASE | re.DOTALL)
        clean_cells = [re.sub(r"<[^>]+>", "", c).strip() for c in cells]
        if any(clean_cells):
            rows.append(clean_cells)
    return rows


def extract_pipe_table_rows(pipe_text: str) -> list[list[str]]:
    """Parses markdown pipe-table rows, filtering delimiter rows like |---|---|."""
    rows: list[list[str]] = []
    lines = pipe_text.strip().split("\n")
    for line in lines:
        line_clean = line.strip()
        if not line_clean or "|" not in line_clean:
            continue
        if re.match(r"^\|?[\s\-:|]+\|?$", line_clean):
            continue
        parts = [re.sub(r"<[^>]+>", "", p).strip() for p in line_clean.split("|")]
        if parts and parts[0] == "":
            parts.pop(0)
        if parts and parts[-1] == "":
            parts.pop()
        if any(parts):
            rows.append(parts)
    return rows


def split_content_blocks(content: str) -> list[tuple[str, str]]:
    """
    Splits content into ordered blocks of:
    - ('table_html', html_table_str)
    - ('table_md', pipe_table_str)
    - ('text', text_str)
    """
    blocks: list[tuple[str, str]] = []
    lines = content.split("\n")
    current_text_lines: list[str] = []
    current_pipe_lines: list[str] = []
    html_table_lines: list[str] = []
    in_html_table = False

    i = 0
    while i < len(lines):
        line = lines[i]
        stripped = line.strip()

        if "<table" in stripped.lower() or in_html_table:
            if current_text_lines:
                blocks.append(("text", "\n".join(current_text_lines)))
                current_text_lines = []
            html_table_lines.append(line)
            in_html_table = True
            if "</table>" in stripped.lower():
                blocks.append(("table_html", "\n".join(html_table_lines)))
                html_table_lines = []
                in_html_table = False
            i += 1
            continue

        if "|" in stripped:
            current_pipe_lines.append(line)
            i += 1
            while i < len(lines) and "|" in lines[i].strip():
                current_pipe_lines.append(lines[i])
                i += 1

            if len(current_pipe_lines) >= 2 or any(re.match(r"^\|?[\s\-:|]+\|?$", l.strip()) for l in current_pipe_lines):
                if current_text_lines:
                    blocks.append(("text", "\n".join(current_text_lines)))
                    current_text_lines = []
                blocks.append(("table_md", "\n".join(current_pipe_lines)))
            else:
                current_text_lines.extend(current_pipe_lines)
            current_pipe_lines = []
            continue

        current_text_lines.append(line)
        i += 1

    if html_table_lines:
        blocks.append(("table_html", "\n".join(html_table_lines)))
    if current_text_lines:
        blocks.append(("text", "\n".join(current_text_lines)))

    return [(b[0], b[1].strip()) for b in blocks if b[1].strip()]


def create_styled_table(doc: Document, rows_data: list[list[str]], last_elem: Any) -> Any:
    """Creates a native Word table with master template styling (#EBF1F5 header, Calibri 9.5pt)."""
    if not rows_data:
        return last_elem

    num_rows = len(rows_data)
    num_cols = max(len(r) for r in rows_data)
    if num_cols == 0:
        return last_elem

    tbl = doc.add_table(rows=num_rows, cols=num_cols)
    tbl.style = "Table Grid"
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    last_elem.addnext(tbl._tbl)

    for r_idx, row in enumerate(rows_data):
        is_header = (r_idx == 0)
        tr = tbl.rows[r_idx]._tr
        trPr = tr.get_or_add_trPr()
        trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
        if is_header:
            trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))

        for c_idx in range(num_cols):
            val = row[c_idx] if c_idx < len(row) else ""
            cell = tbl.cell(r_idx, c_idx)
            set_cell_text(
                cell,
                val,
                bold=is_header,
                font_name="Calibri",
                font_size_pt=9.5,
                color_rgb=RGBColor(0x1B, 0x36, 0x5D) if is_header else None,
                space_before_pt=2.0 if is_header else 1.0,
                space_after_pt=2.0 if is_header else 1.0,
            )
            tcPr = cell._tc.get_or_add_tcPr()
            if is_header:
                shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="EBF1F5"/>')
                tcPr.append(shd)
            tcMar = parse_xml(
                f'<w:tcMar {nsdecls("w")}>'
                f'<w:top w:w="60" w:type="dxa"/>'
                f'<w:left w:w="100" w:type="dxa"/>'
                f'<w:bottom w:w="60" w:type="dxa"/>'
                f'<w:right w:w="100" w:type="dxa"/>'
                f'</w:tcMar>'
            )
            tcPr.append(tcMar)

    new_p_elem = OxmlElement("w:p")
    tbl._tbl.addnext(new_p_elem)
    return new_p_elem


def _sync_table_from_markdown(table: docx.table.Table, markdown_lines: list[str]) -> None:
    """Parses markdown pipe-table rows and updates the corresponding DOCX table cells with Calibri 9.5pt."""
    parsed_rows = extract_pipe_table_rows("\n".join(markdown_lines))
    if not parsed_rows:
        return

    start_row = 1 if len(parsed_rows) > 1 and any("NAME" in p.upper() or "ITEM" in p.upper() or "EMERGENCY" in p.upper() for p in parsed_rows[0]) else 0

    target_row_idx = 1
    for r_idx in range(start_row, len(parsed_rows)):
        row_vals = parsed_rows[r_idx]
        if target_row_idx >= len(table.rows):
            try:
                target_row = table.add_row()
            except Exception:
                break
        else:
            target_row = table.rows[target_row_idx]
        for c_idx, val in enumerate(row_vals):
            if c_idx < len(target_row.cells) and val:
                set_cell_text(target_row.cells[c_idx], val, font_name="Calibri", font_size_pt=9.5)
        target_row_idx += 1


def update_edited_sections(
    doc: Document,
    sections: list[DynamicSectionItem],
    site_address: str = "",
    state_code: str = "",
) -> None:
    """
    Updates document sections with edited content from the user.
    Preserves all master sections, headings, styles, diagrams, and formatting
    without duplicating or appending to the end of the document.
    """
    if not sections:
        return

    # Flatten input sections and subsections for comprehensive matching
    flat_sections: list[DynamicSectionItem] = []
    for s in sections:
        flat_sections.append(s)
        for sub in s.subSections:
            sub_item = DynamicSectionItem(
                sectionKey=sub.sectionKey,
                sectionNumber=sub.sectionNumber,
                level=sub.level,
                title=sub.title,
                content=sub.content,
                orderIndex=sub.orderIndex,
                isIncluded=sub.isIncluded,
                isEdited=sub.isEdited,
            )
            flat_sections.append(sub_item)

    # 1. Sync structured tables if corresponding sections were edited
    for sec in flat_sections:
        if not sec.isEdited or not sec.content:
            continue

        norm_title = normalize_section_title(sec.title)
        sec_num = (sec.sectionNumber or "").strip()
        lines = sec.content.strip().split("\n")

        # Section 1.4 Declaration
        if ("sitesafetyplan" in norm_title and "14" in sec_num) or sec_num == "1.4" or "declaration" in norm_title:
            t5 = find_table_by_keywords(doc, ["person in control of business"]) or (doc.tables[6] if len(doc.tables) > 6 else (doc.tables[5] if len(doc.tables) > 5 else None))
            if t5 and len(t5.rows) >= 3:
                for line in lines:
                    if "Authorised" in line and "|" in line:
                        parts = [p.strip() for p in line.split("|")]
                        if len(parts) >= 2 and parts[1]:
                            set_cell_text(t5.rows[0].cells[1], parts[1], font_name="Calibri", font_size_pt=10.0)
                    elif "Company Position" in line and "|" in line:
                        parts = [p.strip() for p in line.split("|")]
                        if len(parts) >= 2 and parts[1]:
                            set_cell_text(t5.rows[1].cells[1], parts[1], font_name="Calibri", font_size_pt=10.0)
                    elif "Signature" in line and "|" in line:
                        parts = [p.strip() for p in line.split("|")]
                        if len(parts) >= 2 and parts[1]:
                            set_cell_text(t5.rows[2].cells[1], parts[1], font_name="Calibri", font_size_pt=10.0)
                        if len(parts) >= 4 and parts[3]:
                            set_cell_text(t5.rows[2].cells[3], parts[3], font_name="Calibri", font_size_pt=10.0)

        # Section 5.1 Register of all workers
        elif "registerofallworkers" in norm_title or (sec_num == "5.1" and "register" in norm_title):
            t6 = find_table_by_keywords(doc, ["whs responsibility"]) or (doc.tables[7] if len(doc.tables) > 7 else (doc.tables[6] if len(doc.tables) > 6 else None))
            if t6:
                _sync_table_from_markdown(t6, lines)

        # Compliance Action Required
        elif "complianceactionrequired" in norm_title or sec_num == "14" or "complianceaction" in norm_title:
            t9 = find_table_by_keywords(doc, ["action required", "item no"]) or (doc.tables[10] if len(doc.tables) > 10 else (doc.tables[9] if len(doc.tables) > 9 else None))
            if t9:
                _sync_table_from_markdown(t9, lines)

        # Emergency Numbers and General Information
        elif "emergencynumbers" in norm_title or "generalinformation" in norm_title:
            t_gi = (
                find_table_by_keywords(doc, ["general information"])
                or find_table_by_keywords(doc, ["emergency services"])
                or (doc.tables[4] if len(doc.tables) > 4 else None)
                or (doc.tables[3] if len(doc.tables) > 3 else None)
            )
            if t_gi and len(t_gi.columns) == 3 and len(t_gi.rows) >= 11:
                row_cursor = 11
                for line in lines:
                    if "|" in line:
                        parts = [p.strip() for p in line.split("|")]
                        if len(parts) >= 2:
                            role = parts[0].upper()
                            name = parts[1]
                            phone = parts[2] if len(parts) > 2 else ""
                            if any(k in role for k in ["PRINCIPAL", "GENERAL MANAGER"]):
                                if name:
                                    set_cell_text(t_gi.rows[7].cells[1], name, font_name="Calibri", font_size_pt=10.0)
                                if phone:
                                    set_cell_text(t_gi.rows[7].cells[2], phone, font_name="Calibri", font_size_pt=10.0)
                            elif "SUPERVISOR" in role and "2" not in role and "#2" not in role:
                                if name:
                                    set_cell_text(t_gi.rows[8].cells[1], name, font_name="Calibri", font_size_pt=10.0)
                                if phone:
                                    set_cell_text(t_gi.rows[8].cells[2], phone, font_name="Calibri", font_size_pt=10.0)
                            elif "FIRST AID" in role:
                                if "2" in role or "#2" in role:
                                    if name:
                                        set_cell_text(t_gi.rows[10].cells[1], name, font_name="Calibri", font_size_pt=10.0)
                                    if phone:
                                        set_cell_text(t_gi.rows[10].cells[2], phone, font_name="Calibri", font_size_pt=10.0)
                                else:
                                    if name:
                                        set_cell_text(t_gi.rows[9].cells[1], name, font_name="Calibri", font_size_pt=10.0)
                                    if phone:
                                        set_cell_text(t_gi.rows[9].cells[2], phone, font_name="Calibri", font_size_pt=10.0)
                            else:
                                if (name or phone) and row_cursor < len(t_gi.rows):
                                    set_cell_text(t_gi.rows[row_cursor].cells[0], parts[0], font_name="Calibri", font_size_pt=10.0)
                                    set_cell_text(t_gi.rows[row_cursor].cells[1], name, font_name="Calibri", font_size_pt=10.0)
                                    if len(t_gi.rows[row_cursor].cells) > 2:
                                        set_cell_text(t_gi.rows[row_cursor].cells[2], phone, font_name="Calibri", font_size_pt=10.0)
                                    row_cursor += 1
            elif t_gi and len(t_gi.rows) >= 14:
                fix_emergency_table_formatting(t_gi)
                for line in lines:
                    if "|" in line:
                        parts = [p.strip() for p in line.split("|")]
                        if len(parts) >= 2:
                            role = parts[0].upper()
                            name = parts[1]
                            phone = parts[2] if len(parts) > 2 else ""
                            if any(k in role for k in ["PRINCIPAL", "GENERAL MANAGER"]):
                                if name:
                                    set_cell_text(t_gi.rows[1].cells[1], name, font_name="Calibri", font_size_pt=10.0)
                                if phone:
                                    set_cell_text(t_gi.rows[1].cells[3], phone, font_name="Calibri", font_size_pt=10.0)
                            elif "SITE MANAGER" in role:
                                if name:
                                    set_cell_text(t_gi.rows[2].cells[1], name, font_name="Calibri", font_size_pt=10.0)
                                if phone:
                                    set_cell_text(t_gi.rows[2].cells[3], phone, font_name="Calibri", font_size_pt=10.0)
                            elif "SUPERVISOR" in role:
                                if name:
                                    set_cell_text(t_gi.rows[3].cells[1], name, font_name="Calibri", font_size_pt=10.0)
                                if phone:
                                    set_cell_text(t_gi.rows[3].cells[3], phone, font_name="Calibri", font_size_pt=10.0)
                            elif "FIRST AID" in role:
                                if "2" in role or "#2" in role:
                                    if name:
                                        set_cell_text(t_gi.rows[5].cells[1], name, font_name="Calibri", font_size_pt=10.0)
                                    if phone:
                                        set_cell_text(t_gi.rows[5].cells[3], phone, font_name="Calibri", font_size_pt=10.0)
                                else:
                                    if name:
                                        set_cell_text(t_gi.rows[4].cells[1], name, font_name="Calibri", font_size_pt=10.0)
                                    if phone:
                                        set_cell_text(t_gi.rows[4].cells[3], phone, font_name="Calibri", font_size_pt=10.0)
                            elif "EMERGENCY RESPONSE" in role or "ER LEADER" in role:
                                if name:
                                    set_cell_text(t_gi.rows[6].cells[1], name, font_name="Calibri", font_size_pt=10.0)
                                if phone:
                                    set_cell_text(t_gi.rows[6].cells[3], phone, font_name="Calibri", font_size_pt=10.0)
                            elif "ASSISTANT" in role and ("EMERGENCY" in role or "ER" in role):
                                if name:
                                    set_cell_text(t_gi.rows[7].cells[1], name, font_name="Calibri", font_size_pt=10.0)
                                if phone:
                                    set_cell_text(t_gi.rows[7].cells[3], phone, font_name="Calibri", font_size_pt=10.0)
                            elif "REGULATOR" in role or "OHS" in role or "WHS" in role:
                                if len(t_gi.rows) > 14:
                                    if name:
                                        set_cell_text(t_gi.rows[14].cells[1], name, font_name="Calibri", font_size_pt=10.0)
                                    if phone:
                                        set_cell_text(t_gi.rows[14].cells[3], phone, font_name="Calibri", font_size_pt=10.0)
                            elif "CONSULTANT" in role:
                                if len(t_gi.rows) > 17:
                                    if name:
                                        set_cell_text(t_gi.rows[17].cells[1], name, font_name="Calibri", font_size_pt=10.0)
                                    if phone:
                                        set_cell_text(t_gi.rows[17].cells[3], phone, font_name="Calibri", font_size_pt=10.0)

    # 2. Extract template headings and match with input sections
    template_headings: list[dict[str, Any]] = []
    for idx, p in enumerate(doc.paragraphs):
        p_text = p.text.strip()
        if not p_text:
            continue
        is_heading = (p.style and "Heading" in p.style.name) or bool(re.match(r"^\d+(\.\d+)*[\s\t]", p_text))
        if is_heading:
            template_headings.append({
                "idx": idx,
                "text": p_text,
                "sec_num": extract_sec_num(p_text),
                "norm_title": normalize_section_title(p_text),
            })

    heading_indices: list[tuple[int, str, DynamicSectionItem]] = []
    already_matched_keys: set[str] = set()

    for th in template_headings:
        p_num = th["sec_num"]
        p_norm = th["norm_title"]
        matched_sec: Optional[DynamicSectionItem] = None

        # 1. Exact normalized title match
        for s in flat_sections:
            if s.sectionKey not in already_matched_keys:
                s_norm = normalize_section_title(s.title)
                if s_norm and s_norm == p_norm:
                    matched_sec = s
                    break

        # 2. Section number match
        if not matched_sec and p_num:
            for s in flat_sections:
                if s.sectionKey not in already_matched_keys:
                    s_num = (s.sectionNumber or "").strip()
                    if s_num and s_num == p_num:
                        matched_sec = s
                        break

        # 3. Substring / fuzzy match
        if not matched_sec and len(p_norm) > 8:
            for s in flat_sections:
                if s.sectionKey not in already_matched_keys:
                    s_norm = normalize_section_title(s.title)
                    if s_norm and (s_norm in p_norm or p_norm in s_norm):
                        matched_sec = s
                        break

        if matched_sec:
            already_matched_keys.add(matched_sec.sectionKey)
            heading_indices.append((th["idx"], th["text"], matched_sec))

    # 3. Update edited textual sections in-place (from bottom up to keep paragraph indices stable)
    for i in range(len(heading_indices) - 1, -1, -1):
        idx, title, sec = heading_indices[i]
        # Strictly bound section content to the very next template heading so intermediate sections are not wiped out
        next_template_idx = len(doc.paragraphs)
        for th in template_headings:
            if th["idx"] > idx:
                next_template_idx = th["idx"]
                break
        next_idx = min(next_template_idx, idx + 50)

        norm_title = normalize_section_title(sec.title)
        # Skip sections handled via dedicated table sync
        if any(kw in norm_title for kw in [
            "registerofallworkerswithspecificwhsresponsibilities",
            "complianceactionrequired",
            "emergencynumbersandgeneralinformation",
        ]):
            continue

        if sec.isEdited and sec.content:
            blocks = split_content_blocks(sec.content)
            if not blocks:
                continue

            available_paras = [
                p_i
                for p_i in range(idx + 1, next_idx)
                if "w:drawing" not in doc.paragraphs[p_i]._p.xml and "w:pict" not in doc.paragraphs[p_i]._p.xml
            ]
            last_elem = doc.paragraphs[idx]._p
            avail_p_idx = 0

            for b_type, b_content in blocks:
                if b_type in ("table_html", "table_md"):
                    rows_data = extract_html_table_rows(b_content) if b_type == "table_html" else extract_pipe_table_rows(b_content)
                    last_elem = create_styled_table(doc, rows_data, last_elem)
                else:
                    norm_content = b_content.replace("<br>", "\n").replace("<br/>", "\n").replace("<br />", "\n")
                    norm_content = re.sub(r"</(?:p|div|li|h1|h2|h3|h4)>", "\n", norm_content, flags=re.IGNORECASE)
                    raw_lines = [l.strip() for l in norm_content.split("\n") if l.strip()]

                    for line_str in raw_lines:
                        if avail_p_idx < len(available_paras):
                            p = doc.paragraphs[available_paras[avail_p_idx]]
                            p.text = ""
                            avail_p_idx += 1
                        else:
                            new_p_elem = OxmlElement("w:p")
                            last_elem.addnext(new_p_elem)
                            p = docx.text.paragraph.Paragraph(new_p_elem, doc)

                        last_elem = p._p

                        clean_line = re.sub(r"^<li>|</li>$", "", line_str, flags=re.IGNORECASE).strip()
                        if line_str.startswith("- ") or line_str.startswith("* ") or line_str.startswith("• ") or line_str.lower().startswith("<li>"):
                            clean_item = re.sub(r"^[-*•]\s*|^<li>|</li>$", "", line_str, flags=re.IGNORECASE).strip()
                            p.paragraph_format.left_indent = Inches(0.25)
                            p.paragraph_format.space_before = Pt(0)
                            p.paragraph_format.space_after = Pt(2)
                            p.paragraph_format.line_spacing = 1.05
                            r_b = p.add_run("• ")
                            r_b.bold = True
                            _apply_run_font(r_b, "Calibri", 10.5)
                            format_markdown_runs_into_paragraph(p, clean_item)
                        elif clean_line.lower().startswith("<h2") or clean_line.startswith("## "):
                            clean_heading = re.sub(r"^##\s*|^<h2[^>]*>|</h2>$", "", clean_line, flags=re.IGNORECASE).strip()
                            p.paragraph_format.space_before = Pt(6)
                            p.paragraph_format.space_after = Pt(2)
                            r_h2 = p.add_run(clean_heading)
                            r_h2.bold = True
                            _apply_run_font(r_h2, "Calibri", 12.0)
                        elif clean_line.lower().startswith("<h3") or clean_line.startswith("### "):
                            clean_heading = re.sub(r"^###\s*|^<h3[^>]*>|</h3>$", "", clean_line, flags=re.IGNORECASE).strip()
                            p.paragraph_format.space_before = Pt(4)
                            p.paragraph_format.space_after = Pt(2)
                            r_h3 = p.add_run(clean_heading)
                            r_h3.bold = True
                            _apply_run_font(r_h3, "Calibri", 11.0)
                        elif re.match(r"^\d+\.\s+", clean_line):
                            m = re.match(r"^(\d+\.)\s+(.*)$", clean_line)
                            if m:
                                num, rest = m.group(1), m.group(2)
                                p.paragraph_format.left_indent = Inches(0.25)
                                p.paragraph_format.space_before = Pt(0)
                                p.paragraph_format.space_after = Pt(2)
                                p.paragraph_format.line_spacing = 1.05
                                r_n = p.add_run(f"{num} ")
                                r_n.bold = True
                                _apply_run_font(r_n, "Calibri", 10.5)
                                format_markdown_runs_into_paragraph(p, rest)
                            else:
                                p.paragraph_format.space_before = Pt(0)
                                p.paragraph_format.space_after = Pt(3)
                                p.paragraph_format.line_spacing = 1.05
                                format_markdown_runs_into_paragraph(p, clean_line)
                        else:
                            p.paragraph_format.space_before = Pt(0)
                            p.paragraph_format.space_after = Pt(4)
                            p.paragraph_format.line_spacing = 1.05
                            format_markdown_runs_into_paragraph(p, clean_line)

            for rem_idx in range(avail_p_idx, len(available_paras)):
                p_rem = doc.paragraphs[available_paras[rem_idx]]
                p_elem = p_rem._p
                xml = p_elem.xml
                has_break = ('w:type="page"' in xml) or ('<w:pageBreakBefore' in xml)
                has_drawing = ('w:drawing' in xml) or ('w:pict' in xml)
                if not has_break and not has_drawing:
                    parent = p_elem.getparent()
                    if parent is not None:
                        parent.remove(p_elem)
                else:
                    p_rem.text = ""

    # 4. Append ONLY genuinely user-created custom sections (created explicitly via 'Add Section' in the UI)
    template_full_text = " ".join(normalize_section_title(p.text) for p in doc.paragraphs if p.text.strip())

    for sec in sections:
        sec_key = getattr(sec, "sectionKey", "") or ""
        sec_id = getattr(sec, "id", "") or ""
        is_user_custom = (
            (isinstance(sec_key, str) and sec_key.startswith("custom_"))
            or (isinstance(sec_id, str) and sec_id.startswith("custom_"))
        )
        if not is_user_custom:
            continue

        sec_norm = normalize_section_title(sec.title)
        if not sec_norm or sec_norm in template_full_text or sec_norm in STANDARD_TEMPLATE_TITLES:
            continue

        if sec.sectionKey in already_matched_keys:
            continue

        if not sec.isIncluded:
            continue

        heading_text = f"{sec.sectionNumber + ' ' if sec.sectionNumber else ''}{sec.title}".strip()
        p_head = doc.add_heading(heading_text, level=min(sec.level, 3) if sec.level > 0 else 1)
        p_head.paragraph_format.space_before = Pt(12)
        p_head.paragraph_format.space_after = Pt(4)

        # Avoid duplicating parent content if subsection content is already present
        if sec.content and not sec.subSections:
            blocks = split_content_blocks(sec.content)
            last_elem = p_head._p
            for b_type, b_content in blocks:
                if b_type in ("table_html", "table_md"):
                    rows_data = extract_html_table_rows(b_content) if b_type == "table_html" else extract_pipe_table_rows(b_content)
                    last_elem = create_styled_table(doc, rows_data, last_elem)
                else:
                    lines = [l.strip() for l in b_content.split("\n") if l.strip()]
                    for line in lines:
                        p_body = doc.add_paragraph()
                        p_body.paragraph_format.space_after = Pt(4)
                        p_body.paragraph_format.line_spacing = 1.05
                        format_markdown_runs_into_paragraph(p_body, line)
                        last_elem = p_body._p

        for sub in sec.subSections:
            if sub.isIncluded:
                sub_head = f"{sub.sectionNumber + ' ' if sub.sectionNumber else ''}{sub.title}".strip()
                p_sub = doc.add_heading(sub_head, level=min(sub.level, 3) if sub.level > 0 else 2)
                p_sub.paragraph_format.space_before = Pt(8)
                p_sub.paragraph_format.space_after = Pt(3)
                last_sub_elem = p_sub._p

                if sub.content:
                    sub_blocks = split_content_blocks(sub.content)
                    for b_type, b_content in sub_blocks:
                        if b_type in ("table_html", "table_md"):
                            rows_data = extract_html_table_rows(b_content) if b_type == "table_html" else extract_pipe_table_rows(b_content)
                            last_sub_elem = create_styled_table(doc, rows_data, last_sub_elem)
                        else:
                            sub_lines = [l.strip() for l in b_content.split("\n") if l.strip()]
                            for sline in sub_lines:
                                p_sbody = doc.add_paragraph()
                                p_sbody.paragraph_format.space_after = Pt(4)
                                p_sbody.paragraph_format.line_spacing = 1.05
                                format_markdown_runs_into_paragraph(p_sbody, sline)
                                last_sub_elem = p_sbody._p


def remove_unnecessary_blank_pages(doc: Document) -> None:
    """
    Removes redundant consecutive page breaks, trailing blank lines, and excessive vertical
    space between document sections, while strictly preserving standard template structure,
    margins, tables, and section headings.
    """
    body = doc._body._body

    def is_empty_p(elem) -> bool:
        tag = elem.tag.split("}")[-1]
        if tag != "p":
            return False
        txt = "".join(t.text or "" for t in elem.iter(qn("w:t"))).strip()
        if txt:
            return False
        xml = etree.tostring(elem).decode("utf-8")
        has_pb = ('w:type="page"' in xml) or ("<w:pageBreakBefore" in xml)
        has_draw = ("w:drawing" in xml) or ("w:pict" in xml)
        return not has_pb and not has_draw

    def has_page_break(elem) -> bool:
        xml = etree.tostring(elem).decode("utf-8")
        return ('w:type="page"' in xml) or ("<w:pageBreakBefore" in xml)

    # 1. Identify cover section end
    first_content_idx = 0
    for idx, elem in enumerate(body):
        tag = elem.tag.split("}")[-1]
        txt = "".join(t.text or "" for t in elem.iter(qn("w:t"))).strip()
        if tag == "tbl" or "principal contractor" in txt.lower():
            first_content_idx = idx
            break

    # Condense excessive cover empty paragraphs (e.g. 29 empty paragraphs) to 4 for clean spacing
    cover_empty = [body[i] for i in range(first_content_idx) if is_empty_p(body[i])]
    if len(cover_empty) > 4:
        for e in cover_empty[4:]:
            if e in body:
                body.remove(e)

    # 2. Collapse consecutive empty paragraphs throughout document body
    to_remove = set()
    consecutive_empty = []

    for idx in range(len(body)):
        elem = body[idx]
        if is_empty_p(elem):
            consecutive_empty.append(elem)
        else:
            if has_page_break(elem) and consecutive_empty:
                for e in consecutive_empty:
                    to_remove.add(e)
            elif len(consecutive_empty) > 1:
                # Keep at most 1 empty line between content blocks, eliminate runs of 2..20 empty lines
                for e in consecutive_empty[1:]:
                    to_remove.add(e)
            consecutive_empty = []

    # 3. Remove empty paragraphs immediately following a page break
    for idx in range(len(body) - 1):
        elem = body[idx]
        if has_page_break(elem):
            for next_idx in range(idx + 1, min(idx + 5, len(body))):
                next_elem = body[next_idx]
                if is_empty_p(next_elem):
                    to_remove.add(next_elem)
                else:
                    break

    # 4. Remove consecutive duplicate page breaks
    for idx in range(len(body) - 1):
        elem = body[idx]
        if has_page_break(elem) and elem not in to_remove:
            for next_idx in range(idx + 1, min(idx + 5, len(body))):
                next_elem = body[next_idx]
                if next_elem in to_remove:
                    continue
                next_txt = "".join(t.text or "" for t in next_elem.iter(qn("w:t"))).strip()
                if has_page_break(next_elem):
                    to_remove.add(elem)
                    break
                elif next_txt:
                    break

    for elem in to_remove:
        if elem in body:
            body.remove(elem)


def generate_document_bytes(request: RenderDocumentRequest) -> bytes:
    """
    Main entry point: renders dynamic document from static DOCX template
    preserving formatting, margins, fonts, headers, and footers.
    """
    template_filename = str(request.templateName or DEFAULT_TEMPLATE)
    if Path(template_filename).is_file():
        template_path = Path(template_filename)
    elif (TEMPLATES_DIR / template_filename).is_file():
        template_path = TEMPLATES_DIR / template_filename
    elif (TEMPLATES_DIR / "docformate_updated.docx").is_file():
        template_path = TEMPLATES_DIR / "docformate_updated.docx"
    elif (TEMPLATES_DIR / "docformate.docx").is_file():
        template_path = TEMPLATES_DIR / "docformate.docx"
    else:
        template_path = TEMPLATES_DIR / DEFAULT_TEMPLATE

    if not template_path.is_file():
        raise DocumentRenderError(
            f"Master template '{template_filename}' not found",
            detail=f"Searched in: {TEMPLATES_DIR}",
        )

    try:
        doc = Document(str(template_path))
    except Exception as exc:  # noqa: BLE001
        raise DocumentRenderError(
            "Failed to load master DOCX template",
            detail=f"{type(exc).__name__}: {exc}",
        ) from exc

    # 1. Populate General Information structured tables (Table 0, 1, 2, 3, 5, 6, 9)
    populate_general_information_tables(doc, request.generalInformation)

    site_addr = str(request.generalInformation.get("site_address") or "")
    state_cd = str(request.stateCode or request.generalInformation.get("state_code") or request.generalInformation.get("state") or "")

    # 2. Populate Emergency Hospital & Medical Centre Locations (Table 4)
    populate_location_table(
        doc,
        request.locations,
        site_addr,
        state_cd,
    )

    # 3. Replace all inline placeholders {{field_key}} throughout text, tables, headers, footers
    replacements: dict[str, str] = {
        "document_title": request.documentTitle,
        "documentTitle": request.documentTitle,
        "title": request.documentTitle,
        "trade_name": request.tradeName or "",
        "state_code": request.stateCode or "",
        "state": request.stateCode or "",
    }
    for k, v in request.generalInformation.items():
        if v is not None:
            replacements[k] = str(v)

    contractor_val = (
        request.generalInformation.get("contact_person")
        or request.generalInformation.get("legal_name")
        or request.generalInformation.get("principal_contractor")
        or ""
    )
    if contractor_val:
        replacements["Name"] = contractor_val
        replacements["name"] = contractor_val
        replacements["principal_contractor"] = contractor_val

    hospitals = [
        loc for loc in request.locations
        if loc.type == "hospital" and loc.isSelected and "(near " not in loc.name and loc.address.strip() != site_addr
    ]
    def_facilities = get_default_emergency_facilities(state_cd or site_addr)
    if hospitals:
        replacements["nearest_hospital"] = hospitals[0].name
        replacements["hospital_address"] = hospitals[0].address
        if hospitals[0].phone:
            replacements["nearest_hospital_phone"] = hospitals[0].phone
        if hospitals[0].mapUrl:
            replacements["hospital_map_url"] = hospitals[0].mapUrl
    else:
        replacements["nearest_hospital"] = def_facilities["hospital"]["name"]
        replacements["hospital_address"] = def_facilities["hospital"]["address"]
        if def_facilities["hospital"].get("phone"):
            replacements["nearest_hospital_phone"] = def_facilities["hospital"]["phone"]
        replacements["hospital_map_url"] = def_facilities["hospital"]["mapUrl"]

    replace_all_placeholders(doc, replacements)

    # 4. Apply dynamic sections updates (edited content)
    if request.sections:
        update_edited_sections(
            doc,
            request.sections,
            site_address=site_addr,
            state_code=state_cd,
        )

    # 5. Ensure Section 1 title is properly formatted as "1. WHS Policy and Commitment"
    for p in doc.paragraphs:
        txt = p.text.strip()
        if "whs policy and commitment" in txt.lower() and (
            (p.style and "Heading" in p.style.name) or txt.startswith("1")
        ):
            for r in p.runs:
                if r.text.strip() == "1":
                    r.text = "1."
                elif r.text.startswith("\t"):
                    r.text = " " + r.text.lstrip("\t")
            if not p.text.startswith("1."):
                p.text = "1. WHS Policy and Commitment"
            break

    # 6. Remove unnecessary blank pages between sections
    remove_unnecessary_blank_pages(doc)

    # 6.1 Stamp the organization's uploaded logo into the page header, if configured
    apply_header_logo(doc, request.organizationLogo)

    # 7. Save to memory buffer
    buffer = io.BytesIO()
    try:
        doc.save(buffer)
    except Exception as exc:  # noqa: BLE001
        raise DocumentRenderError(
            "Failed to serialize generated DOCX document",
            detail=f"{type(exc).__name__}: {exc}",
        ) from exc

    return buffer.getvalue()
