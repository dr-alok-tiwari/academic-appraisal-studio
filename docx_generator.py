"""DOCX generation and template filling."""
from __future__ import annotations

import io
import re
from copy import deepcopy
from pathlib import Path
from typing import Any

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches, Pt, RGBColor

from utils import academic_years_from_cycle, total_teaching_credits


def _set_cell_text(cell, text: Any) -> None:
    cell.text = ""
    p = cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    run = p.add_run(str(text or ""))
    run.font.size = Pt(9)


def _replace_in_runs(paragraph, replacements: dict[str, str]) -> None:
    full = "".join(run.text for run in paragraph.runs)
    new = full
    for old, val in replacements.items():
        new = new.replace(old, val)
    if new != full:
        for run in paragraph.runs:
            run.text = ""
        if paragraph.runs:
            paragraph.runs[0].text = new
        else:
            paragraph.add_run(new)


def _replace_everywhere(doc: Document, replacements: dict[str, str]) -> None:
    for p in doc.paragraphs:
        _replace_in_runs(p, replacements)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    _replace_in_runs(p, replacements)
    for section in doc.sections:
        for part in [section.header, section.footer]:
            for p in part.paragraphs:
                _replace_in_runs(p, replacements)
            for table in part.tables:
                for row in table.rows:
                    for cell in row.cells:
                        for p in cell.paragraphs:
                            _replace_in_runs(p, replacements)


def _table_text(table) -> str:
    return " | ".join(cell.text.strip() for row in table.rows for cell in row.cells)


def _fill_table(table, rows: list[dict[str, Any]], columns: list[str], keep_header_rows: int = 1) -> None:
    if not rows:
        return
    # Remove existing data rows while preserving header rows.
    while len(table.rows) > keep_header_rows:
        tr = table.rows[-1]._tr
        tr.getparent().remove(tr)
    for row_data in rows:
        cells = table.add_row().cells
        for i, col in enumerate(columns[:len(cells)]):
            _set_cell_text(cells[i], row_data.get(col, ""))


def _find_and_fill_tables(doc: Document, data: dict[str, Any]) -> None:
    table_specs = [
        (["Program", "Term", "Course"], data.get("courses", []), ["Program", "Term", "Course Planned", "Course Delivered", "Credits", "Number of Sections Taught", "Total Credits", "Student Feedback", "Remarks/Comments"]),
        (["Research Project", "Progress Made"], data.get("research_plan", []), ["Research Project / Paper / Case Planned", "Progress Made", "SDG Alignment", "Mission Dimension", "Remarks"]),
        (["Type of Publication", "Title"], data.get("publications", []), ["Type of Publication", "Title in APA Citation Form", "SDG Alignment", "Mission Dimension", "Status", "Credit", "Journal Tiering as per GIM List", "Remarks"]),
        (["Committees", "contribution"], data.get("administration", []), ["Committee / Role", "Contribution", "Achievements"]),
        (["Initiative", "Description of involvement"], data.get("give_goa", []), ["Initiative", "Description of Involvement", "Number of Field Visits", "Number of Groups Guided", "Publications/Videos/Outputs"]),
        (["Title of", "MDP"], data.get("mdp_consultancy", []), ["Title", "Organisation", "Duration", "Revenue", "Other Faculty Members", "Mission Dimension", "SDG Alignment"]),
        (["Faculty Track", "Criteria"], data.get("workplan", []), ["Faculty Track", "Criteria", "Planned Workload", "Deliverables", "Timeline", "Metrics"]),
        (["Professional Development", "Planned"], data.get("development_plan", []), ["Professional Development Area", "Planned Effort", "Status", "Dates", "Cost", "Outcome", "Mission Dimension", "SDG Alignment"]),
    ]
    used = set()
    for table in doc.tables:
        txt = _table_text(table)
        for keys, rows, cols in table_specs:
            if id(table) in used:
                continue
            if all(k.lower() in txt.lower() for k in keys):
                _fill_table(table, rows, cols, keep_header_rows=1)
                used.add(id(table))


def _append_section(doc: Document, title: str, body: str) -> None:
    p = doc.add_paragraph()
    r = p.add_run(title)
    r.bold = True
    r.font.color.rgb = RGBColor(0, 112, 166)
    r.font.size = Pt(12)
    if body:
        for part in str(body).split("\n"):
            if part.strip():
                doc.add_paragraph(part.strip(), style=None)


def _add_simple_table(doc: Document, title: str, rows: list[dict[str, Any]], columns: list[str]) -> None:
    _append_section(doc, title, "")
    table = doc.add_table(rows=1, cols=len(columns))
    table.style = "Table Grid"
    for idx, col in enumerate(columns):
        _set_cell_text(table.rows[0].cells[idx], col)
        table.rows[0].cells[idx].paragraphs[0].runs[0].bold = True
    for row in rows or []:
        cells = table.add_row().cells
        for idx, col in enumerate(columns):
            _set_cell_text(cells[idx], row.get(col, ""))


def _create_fallback_document(data: dict[str, Any]) -> Document:
    profile = data.get("profile", {})
    appraisal_year, workplan_year = academic_years_from_cycle(profile.get("appraisal_cycle", ""), profile.get("custom_appraisal_year", "2025-26"), profile.get("custom_workplan_year", "2026-27"))
    doc = Document()
    section = doc.sections[0]
    section.top_margin = Inches(0.5)
    section.bottom_margin = Inches(0.5)
    section.left_margin = Inches(0.5)
    section.right_margin = Inches(0.5)
    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = title.add_run(f"PERFORMANCE APPRAISAL ({appraisal_year})\n& ANNUAL ACADEMIC WORK PLAN ({workplan_year})")
    run.bold = True
    run.font.size = Pt(18)
    run.font.color.rgb = RGBColor(47, 62, 78)
    doc.add_paragraph()
    prof = doc.add_table(rows=2, cols=3)
    prof.style = "Table Grid"
    for i, h in enumerate(["Faculty Name", "Designation", "Area"]):
        _set_cell_text(prof.rows[0].cells[i], h)
        prof.rows[0].cells[i].paragraphs[0].runs[0].bold = True
    for i, v in enumerate([profile.get("faculty_name"), profile.get("designation"), profile.get("area")]):
        _set_cell_text(prof.rows[1].cells[i], v)

    _append_section(doc, f"Section A: Work done during {appraisal_year}", "")
    _add_simple_table(doc, "A.1 Courses planned Vs Courses taught", data.get("courses", []), ["Program", "Term", "Course Planned", "Course Delivered", "Credits", "Number of Sections Taught", "Total Credits", "Student Feedback", "Remarks/Comments"])
    _append_section(doc, "Contribution to Teaching Excellence Forum (TEF)", data.get("tef", "NA"))
    _append_section(doc, "TOTAL CREDITS EARNED FROM TEACHING", str(total_teaching_credits(data.get("courses", []))))
    _add_simple_table(doc, "A.2 Planned vs Actuals", data.get("research_plan", []), ["Research Project / Paper / Case Planned", "Progress Made", "SDG Alignment", "Mission Dimension", "Remarks"])
    _add_simple_table(doc, "A.2 Publication Details", data.get("publications", []), ["Type of Publication", "Title in APA Citation Form", "SDG Alignment", "Mission Dimension", "Status", "Credit", "Journal Tiering as per GIM List", "Remarks"])
    _append_section(doc, "Conference Presentations and Internal Research Seminars (IRS)", data.get("conference_irs", "NA"))
    _append_section(doc, "Sponsored research projects", data.get("sponsored_research", "NA"))
    _append_section(doc, "Total workload credit/remuneration from sponsored research", data.get("sponsored_research_credit", "NA"))
    _append_section(doc, "Any other research and publication related information", data.get("research_other_info", "NA"))
    _add_simple_table(doc, "A.3 Contribution to Institute administration", data.get("administration", []), ["Committee / Role", "Contribution", "Achievements"])
    _append_section(doc, "Other Administrative Duties", data.get("other_administrative_duties", ""))
    _add_simple_table(doc, "A.4 Give Goa", data.get("give_goa", []), ["Initiative", "Description of Involvement", "Number of Field Visits", "Number of Groups Guided", "Publications/Videos/Outputs"])
    _add_simple_table(doc, "A.5 Contribution to MDPs & Consultancy", data.get("mdp_consultancy", []), ["Title", "Organisation", "Duration", "Revenue", "Other Faculty Members", "Mission Dimension", "SDG Alignment"])
    _append_section(doc, "A.6 Any other contribution", data.get("other_contributions", "NA"))
    _add_simple_table(doc, "A.7 Dissemination efforts", data.get("outreach", []), ["Channel / Platform", "Activity", "Evidence / Link", "Impact / Traction"])
    _add_simple_table(doc, "A.8 New initiatives", data.get("initiatives", []), ["Initiative", "Description", "Outcome"])
    _add_simple_table(doc, "A.9 Teaching innovations", data.get("innovations", []), ["Innovation", "Description", "Tools / Method", "Outcome"])
    _append_section(doc, "A.10 Reflection of performance", data.get("reflection", ""))
    _append_section(doc, f"Section B: Work Plan for {workplan_year}", "")
    _append_section(doc, "B.1 Faculty Track Selected", profile.get("selected_track", ""))
    _add_simple_table(doc, "B.2 Work plan", data.get("workplan", []), ["Faculty Track", "Criteria", "Planned Workload", "Deliverables", "Timeline", "Metrics"])
    _add_simple_table(doc, "D. Individual Planning and Development", data.get("development_plan", []), ["Professional Development Area", "Planned Effort", "Status", "Dates", "Cost", "Outcome", "Mission Dimension", "SDG Alignment"])
    _append_section(doc, "Mid-Term and Long-Term Research and Career Goals", data.get("career_goals", ""))
    return doc


def generate_appraisal_docx(data: dict[str, Any], template_path: str | Path | None = None) -> bytes:
    profile = data.get("profile", {})
    appraisal_year, workplan_year = academic_years_from_cycle(profile.get("appraisal_cycle", ""), profile.get("custom_appraisal_year", "2025-26"), profile.get("custom_workplan_year", "2026-27"))
    if template_path and Path(template_path).exists():
        doc = Document(str(template_path))
        replacements = {
            "2023-24": appraisal_year,
            "2024-25": workplan_year if appraisal_year == "2023-24" else appraisal_year,
            "2025-26": workplan_year,
            "Dr. Alok Tiwari": profile.get("faculty_name", "Dr. Alok Tiwari"),
            "Assistant Professor": profile.get("designation", "Assistant Professor"),
            "BDA": profile.get("area", "BDA"),
        }
        # Title replacements are intentionally simple; table filling preserves layout as far as python-docx allows.
        _replace_everywhere(doc, replacements)
        _find_and_fill_tables(doc, data)
        _append_section(doc, "Generated Appraisal Summary / Additional Notes", data.get("reflection", ""))
        _append_section(doc, "Mid-Term and Long-Term Research and Career Goals", data.get("career_goals", ""))
    else:
        doc = _create_fallback_document(data)
    bio = io.BytesIO()
    doc.save(bio)
    bio.seek(0)
    return bio.getvalue()
