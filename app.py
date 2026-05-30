from __future__ import annotations

import tempfile
from pathlib import Path

import pandas as pd
import plotly.express as px
import streamlit as st

from data_defaults import (
    ACADEMIC_CYCLES, COURSE_OPTIONS, DEVELOPMENT_DEFAULT, INITIATIVES_DEFAULT,
    INNOVATIONS_DEFAULT, JOURNAL_TIER_OPTIONS, MISSION_OPTIONS, PROGRAM_OPTIONS,
    PUBLICATION_TYPE_OPTIONS, RESEARCH_PROGRESS_OPTIONS, SDG_OPTIONS, TERM_OPTIONS,
    TONE_OPTIONS, TRACK_OPTIONS, default_data,
)
from docx_generator import generate_appraisal_docx
from ppt_generator import generate_appraisal_pptx
from utils import (
    academic_years_from_cycle, bullets_to_paragraph, df_to_records, extract_docx_text,
    get_counts, json_bytes, list_to_df, load_json_upload, paragraph_to_bullets,
    recalculate_course_credits, rewrite_text_rule_based, safe_filename,
)
from validators import status_score, validate_appraisal_data

st.set_page_config(
    page_title="Academic Performance Appraisal Studio",
    page_icon="🎓",
    layout="wide",
    initial_sidebar_state="expanded",
)

st.markdown(
    """
    <style>
    .main {background: #f7fbff;}
    .block-container {padding-top: 1.2rem; padding-bottom: 2rem;}
    .hero {background: linear-gradient(135deg,#ffffff 0%,#eef7ff 100%); border: 1px solid #d9ecff; padding: 1.2rem 1.4rem; border-radius: 18px; box-shadow: 0 5px 18px rgba(24,78,119,.07);}
    .hero h1 {margin-bottom: .2rem; color: #243447;}
    .hero p {color: #4a5568;}
    .small-note {font-size: .86rem; color: #4a5568;}
    .metric-card {background: #ffffff; border: 1px solid #e2edf7; padding: 1rem; border-radius: 16px; box-shadow: 0 3px 14px rgba(24,78,119,.06);}
    .section-help {background: #fff; border-left: 5px solid #0072a8; padding: .75rem 1rem; border-radius: 10px; margin-bottom: .8rem;}
    div[data-testid="stMetricValue"] {color: #00629b;}
    </style>
    """,
    unsafe_allow_html=True,
)

if "data" not in st.session_state:
    st.session_state.data = default_data()

if "template_bytes" not in st.session_state:
    st.session_state.template_bytes = None
    st.session_state.template_name = None


def sync_profile_sidebar() -> None:
    profile = st.session_state.data.setdefault("profile", {})
    profile["faculty_name"] = st.sidebar.text_input("Faculty Name", profile.get("faculty_name", ""))
    profile["designation"] = st.sidebar.text_input("Designation", profile.get("designation", ""))
    profile["area"] = st.sidebar.text_input("Area", profile.get("area", ""))
    profile["institute"] = st.sidebar.text_input("Institute", profile.get("institute", ""))
    cycle = st.sidebar.selectbox("Appraisal Cycle", ACADEMIC_CYCLES, index=ACADEMIC_CYCLES.index(profile.get("appraisal_cycle", ACADEMIC_CYCLES[1])) if profile.get("appraisal_cycle", ACADEMIC_CYCLES[1]) in ACADEMIC_CYCLES else 1)
    profile["appraisal_cycle"] = cycle
    if cycle == "Custom year":
        c1, c2 = st.sidebar.columns(2)
        profile["custom_appraisal_year"] = c1.text_input("Appraisal year", profile.get("custom_appraisal_year", "2025-26"))
        profile["custom_workplan_year"] = c2.text_input("Work plan year", profile.get("custom_workplan_year", "2026-27"))
    profile["selected_track"] = st.sidebar.selectbox("Faculty Track", TRACK_OPTIONS, index=TRACK_OPTIONS.index(profile.get("selected_track", "Teaching/Academic")) if profile.get("selected_track") in TRACK_OPTIONS else 0)


with st.sidebar:
    logo_path = Path("assets/gim_logo.jpeg")
    if logo_path.exists():
        st.image(str(logo_path), width=90)
    st.title("Appraisal Studio")
    sync_profile_sidebar()
    appraisal_year, workplan_year = academic_years_from_cycle(
        st.session_state.data["profile"].get("appraisal_cycle", ""),
        st.session_state.data["profile"].get("custom_appraisal_year", "2025-26"),
        st.session_state.data["profile"].get("custom_workplan_year", "2026-27"),
    )
    st.caption(f"Current cycle: {appraisal_year} → {workplan_year}")
    st.divider()
    uploaded_json = st.file_uploader("Load saved JSON", type=["json"], key="json_upload")
    if uploaded_json and st.button("Load JSON data"):
        try:
            st.session_state.data = load_json_upload(uploaded_json)
            st.success("JSON loaded. Refreshing form data.")
            st.rerun()
        except Exception as exc:
            st.error(f"Could not load JSON: {exc}")
    uploaded_template = st.file_uploader("Upload appraisal DOCX template", type=["docx"], key="template_upload")
    if uploaded_template:
        st.session_state.template_bytes = uploaded_template.getvalue()
        st.session_state.template_name = uploaded_template.name
        st.success(f"Template loaded: {uploaded_template.name}")
    if st.button("Reset all sample data"):
        st.session_state.data = default_data()
        st.rerun()



SELECT_OPTIONS = {
    "Program": PROGRAM_OPTIONS,
    "Term": TERM_OPTIONS,
    "Course Planned": COURSE_OPTIONS,
    "Course Delivered": COURSE_OPTIONS,
    "Progress Made": RESEARCH_PROGRESS_OPTIONS,
    "SDG Alignment": SDG_OPTIONS,
    "Mission Dimension": MISSION_OPTIONS,
    "Type of Publication": PUBLICATION_TYPE_OPTIONS,
    "Status": RESEARCH_PROGRESS_OPTIONS,
    "Journal Tiering as per GIM List": JOURNAL_TIER_OPTIONS + ["A/A*"],
    "Faculty Track": TRACK_OPTIONS,
}
NUMERIC_COLUMNS = {"Credits", "Number of Sections Taught", "Total Credits", "Number of Field Visits", "Number of Groups Guided"}
LONG_TEXT_MARKERS = [
    "Description", "Remarks", "Contribution", "Achievements", "Evidence", "Activity", "Outcome",
    "Criteria", "Planned Workload", "Deliverables", "Metrics", "Title in APA", "Research Project",
    "Professional Development Area", "Planned Effort", "Tools / Method", "Other Faculty Members"
]


def _as_number(value, default=0.0):
    try:
        if value in (None, ""):
            return default
        return float(value)
    except Exception:
        return default


def _blank_record(columns: list[str]) -> dict:
    return {c: "" for c in columns}


def _normalise_rows(rows: list[dict], columns: list[str]) -> list[dict]:
    clean = []
    for row in rows or []:
        clean.append({c: row.get(c, "") for c in columns})
    return clean


def _row_label(row: dict, idx: int) -> str:
    for candidate in ["Course Delivered", "Course Planned", "Title in APA Citation Form", "Title", "Initiative", "Committee / Role", "Research Project / Paper / Case Planned", "Innovation", "Faculty Track", "Professional Development Area"]:
        if str(row.get(candidate, "")).strip():
            return f"Row {idx + 1}: {str(row.get(candidate))[:90]}"
    return f"Row {idx + 1}"


def _field_widget(col: str, value, key: str):
    if col == "Total Credits":
        return st.number_input(col, min_value=0.0, step=0.5, value=_as_number(value), key=key, disabled=True)
    if col in NUMERIC_COLUMNS:
        return st.number_input(col, min_value=0.0, step=0.5, value=_as_number(value), key=key)
    if col in SELECT_OPTIONS:
        options = list(SELECT_OPTIONS[col])
        current = str(value or "")
        if current and current not in options:
            options = [current] + options
        idx = options.index(current) if current in options else 0
        selected = st.selectbox(col, options=options, index=idx, key=key)
        if selected in {"Custom", "Custom Course", "Other"}:
            return st.text_input(f"Custom value for {col}", value="" if current in {"Custom", "Custom Course", "Other"} else current, key=f"{key}_custom") or selected
        return selected
    if any(marker in col for marker in LONG_TEXT_MARKERS) or len(str(value or "")) > 60:
        return st.text_area(col, value=str(value or ""), height=80, key=key)
    return st.text_input(col, value=str(value or ""), key=key)


def data_editor_section(title: str, key: str, columns: list[str], help_text: str, column_config=None) -> None:
    """Arrow-safe replacement for st.data_editor.

    Some Anaconda/macOS Python 3.13 environments have a pyarrow/protobuf ABI mismatch.
    Streamlit's st.dataframe and st.data_editor import pyarrow, so this app uses normal
    Streamlit widgets to edit rows and remains functional even when pyarrow is broken.
    """
    st.markdown(f"<div class='section-help'><b>{title}</b><br>{help_text}</div>", unsafe_allow_html=True)
    rows = _normalise_rows(st.session_state.data.get(key, []), columns)
    if not rows:
        rows = [_blank_record(columns)]

    top1, top2, top3 = st.columns([1, 1, 4])
    if top1.button("➕ Add row", key=f"add_{key}"):
        rows.append(_blank_record(columns))
        st.session_state.data[key] = rows
        st.rerun()
    if top2.button("📄 Duplicate last", key=f"dup_last_{key}") and rows:
        rows.append(rows[-1].copy())
        st.session_state.data[key] = rows
        st.rerun()
    top3.caption("Arrow-safe editor: works even when pyarrow is broken in Anaconda/Python 3.13.")

    updated_rows = []
    delete_idx = None
    duplicate_idx = None

    for i, row in enumerate(rows):
        with st.expander(_row_label(row, i), expanded=(i == 0)):
            row_update = {}
            if {"Credits", "Number of Sections Taught", "Total Credits"}.issubset(set(columns)):
                credits = _as_number(row.get("Credits"))
                sections = _as_number(row.get("Number of Sections Taught"))
                row["Total Credits"] = credits * sections

            for col in columns:
                row_update[col] = _field_widget(col, row.get(col, ""), key=f"{key}_{i}_{col}")

            if {"Credits", "Number of Sections Taught", "Total Credits"}.issubset(set(columns)):
                row_update["Total Credits"] = _as_number(row_update.get("Credits")) * _as_number(row_update.get("Number of Sections Taught"))

            b1, b2, _ = st.columns([1, 1, 5])
            if b1.button("🗑️ Delete", key=f"delete_{key}_{i}"):
                delete_idx = i
            if b2.button("📄 Duplicate", key=f"duplicate_{key}_{i}"):
                duplicate_idx = i
            updated_rows.append(row_update)

    if delete_idx is not None:
        updated_rows.pop(delete_idx)
        if not updated_rows:
            updated_rows = [_blank_record(columns)]
        st.session_state.data[key] = updated_rows
        st.rerun()
    if duplicate_idx is not None:
        updated_rows.insert(duplicate_idx + 1, updated_rows[duplicate_idx].copy())
        st.session_state.data[key] = updated_rows
        st.rerun()

    st.session_state.data[key] = updated_rows


def render_validation_list(checks: list[dict[str, str]]) -> None:
    st.markdown("<div class='section-help'><b>Validation Panel</b><br>Green = complete, Yellow = needs review, Red = missing.</div>", unsafe_allow_html=True)
    color_map = {"Complete": "#e8f5e9", "Needs Review": "#fff8e1", "Missing": "#ffebee"}
    border_map = {"Complete": "#2e7d32", "Needs Review": "#f9a825", "Missing": "#c62828"}
    for item in checks:
        status = item.get("Status", "Needs Review")
        st.markdown(
            f"""
            <div style='background:{color_map.get(status, "#fff")}; border-left:6px solid {border_map.get(status, "#999")}; padding:.65rem .85rem; border-radius:10px; margin:.35rem 0;'>
                <b>{item.get('Section', '')}</b> — {item.get('Check', '')}<br>
                <span style='font-weight:700;'>Status:</span> {status}<br>
                <span style='color:#4a5568;'>{item.get('Action', '')}</span>
            </div>
            """,
            unsafe_allow_html=True,
        )

def render_text_tools(label: str, key: str) -> None:
    st.markdown(f"<div class='section-help'><b>{label}</b><br>Draft, refine, convert between bullets and paragraph, and keep all content editable.</div>", unsafe_allow_html=True)
    tone = st.selectbox(f"Tone for {label}", TONE_OPTIONS, key=f"tone_{key}")
    st.session_state.data[key] = st.text_area(label, value=st.session_state.data.get(key, ""), height=240, key=f"txt_{key}")
    c1, c2, c3 = st.columns(3)
    if c1.button("Improve wording", key=f"improve_{key}"):
        st.session_state.data[key] = rewrite_text_rule_based(st.session_state.data.get(key, ""), tone)
        st.rerun()
    if c2.button("Bullets → Paragraph", key=f"b2p_{key}"):
        st.session_state.data[key] = bullets_to_paragraph(st.session_state.data.get(key, ""))
        st.rerun()
    if c3.button("Paragraph → Bullets", key=f"p2b_{key}"):
        st.session_state.data[key] = paragraph_to_bullets(st.session_state.data.get(key, ""))
        st.rerun()


st.markdown(
    f"""
    <div class='hero'>
    <h1>🎓 Academic Performance Appraisal Studio</h1>
    <p>Interactive appraisal and work-plan builder for <b>{st.session_state.data['profile'].get('faculty_name')}</b>. Selected cycle: <b>{appraisal_year}</b> appraisal and <b>{workplan_year}</b> work plan.</p>
    </div>
    """,
    unsafe_allow_html=True,
)

checks = validate_appraisal_data(st.session_state.data)
score = status_score(checks)
st.progress(score / 100, text=f"Completion readiness: {score}%")

(tab_home, tab_profile, tab_teaching, tab_research, tab_admin, tab_givegoa, tab_mdp, tab_other,
 tab_outreach, tab_initiatives, tab_innovations, tab_reflection, tab_workplan, tab_dev,
 tab_preview, tab_downloads, tab_attachments) = st.tabs([
    "Home Dashboard", "Faculty Profile", "A.1 Teaching", "A.2 Research", "A.3 Administration",
    "A.4 Give Goa", "A.5 MDP/Consultancy", "A.6 Other", "A.7 Outreach", "A.8 Initiatives",
    "A.9 Innovations", "A.10 Reflection", "B. Work Plan", "D. Development", "Preview", "Download Centre", "Attachments"
])

with tab_home:
    meeting_mode = st.toggle("Meeting Mode: clean executive-summary view", value=False)
    counts = get_counts(st.session_state.data)
    cols = st.columns(6)
    cols[0].metric("Teaching Credits", counts["teaching_credits"])
    cols[1].metric("Courses", counts["courses"])
    cols[2].metric("Sections", int(counts["sections"]))
    cols[3].metric("Research Items", counts["research_items"])
    cols[4].metric("Publications", counts["publications"])
    cols[5].metric("MDP/Consultancy", counts["mdps"])

    c1, c2 = st.columns(2)
    with c1:
        courses_df = pd.DataFrame(st.session_state.data.get("courses", []))
        if not courses_df.empty:
            fig = px.bar(courses_df, x="Course Delivered", y="Total Credits", title="Teaching Workload by Course")
            st.plotly_chart(fig, use_container_width=True)
    with c2:
        res_df = pd.DataFrame(st.session_state.data.get("research_plan", []))
        if not res_df.empty:
            fig = px.pie(res_df, names="Progress Made", title="Research Status Distribution", hole=.45)
            st.plotly_chart(fig, use_container_width=True)

    c3, c4 = st.columns(2)
    with c3:
        effort = st.session_state.data.get("effort_distribution", {})
        effort_df = pd.DataFrame({"Area": list(effort.keys()), "Effort %": list(effort.values())})
        fig = px.pie(effort_df, names="Area", values="Effort %", title="Effort Distribution")
        st.plotly_chart(fig, use_container_width=True)
    with c4:
        mission_vals = []
        for section in ["research_plan", "publications", "mdp_consultancy", "development_plan"]:
            mission_vals += [r.get("Mission Dimension", "Not stated") for r in st.session_state.data.get(section, [])]
        if mission_vals:
            mission_df = pd.DataFrame({"Mission Dimension": mission_vals})
            fig = px.histogram(mission_df, x="Mission Dimension", title="Mission-Dimension Coverage")
            st.plotly_chart(fig, use_container_width=True)

    if meeting_mode:
        st.subheader("Executive Summary")
        st.write(f"**Track:** {st.session_state.data['profile'].get('selected_track')} | **Cycle:** {appraisal_year} → {workplan_year}")
        st.write("**Key teaching courses:**", ", ".join([r.get("Course Delivered", "") for r in st.session_state.data.get("courses", []) if r.get("Course Delivered")][:5]))
        st.write("**Research focus:** AI in healthcare, computational psychiatry, bioinformatics, responsible analytics, and medical-imaging AI.")
        st.write("**Support requested:** GPU-enabled computational resources, research enablement, and appropriate publication alignment support.")

    st.subheader("Validation Panel")
    render_validation_list(checks)

with tab_profile:
    p = st.session_state.data.setdefault("profile", {})
    c1, c2, c3 = st.columns(3)
    p["faculty_name"] = c1.text_input("Faculty Name", p.get("faculty_name", ""), key="profile_name")
    p["designation"] = c2.text_input("Designation", p.get("designation", ""), key="profile_designation")
    p["area"] = c3.text_input("Area", p.get("area", ""), key="profile_area")
    p["institute"] = st.text_input("Institute", p.get("institute", ""), key="profile_institute")
    p["domains"] = st.multiselect("Key Domains", sorted(set(p.get("domains", []) + ["AI", "Big Data Analytics", "Healthcare Analytics", "MLOps", "Generative AI", "Data Visualization", "Computational Psychiatry", "Bioinformatics"])), default=p.get("domains", []), key="profile_domains")
    st.session_state.data["profile"] = p
    c1, c2, c3, c4 = st.columns(4)
    c1.number_input("Teaching %", min_value=0, max_value=100, value=int(st.session_state.data["effort_distribution"].get("Teaching", 45)), key="eff_teaching")
    c2.number_input("Research %", min_value=0, max_value=100, value=int(st.session_state.data["effort_distribution"].get("Research", 25)), key="eff_research")
    c3.number_input("Institutional Service %", min_value=0, max_value=100, value=int(st.session_state.data["effort_distribution"].get("Institutional Service", 15)), key="eff_admin")
    c4.number_input("Industry Engagement %", min_value=0, max_value=100, value=int(st.session_state.data["effort_distribution"].get("Industry Engagement", 15)), key="eff_industry")
    st.session_state.data["effort_distribution"] = {"Teaching": st.session_state.eff_teaching, "Research": st.session_state.eff_research, "Institutional Service": st.session_state.eff_admin, "Industry Engagement": st.session_state.eff_industry}

with tab_teaching:
    cols = ["Program", "Term", "Course Planned", "Course Delivered", "Credits", "Number of Sections Taught", "Total Credits", "Student Feedback", "Remarks/Comments"]
    data_editor_section(
        "A.1 Courses Planned vs Courses Taught",
        "courses",
        cols,
        "Use dropdown-like suggestions when typing; total credits are recalculated after editing.",
    )
    st.session_state.data["courses"] = recalculate_course_credits(st.session_state.data.get("courses", []))
    st.session_state.data["tef"] = st.text_area("Contribution to Teaching Excellence Forum (TEF)", st.session_state.data.get("tef", "NA"), height=100)
    st.metric("Total Credits Earned from Teaching", sum(float(r.get("Total Credits", 0) or 0) for r in st.session_state.data.get("courses", [])))

with tab_research:
    data_editor_section(
        "A.2(a) Research & Publication Planned vs Achieved",
        "research_plan",
        ["Research Project / Paper / Case Planned", "Progress Made", "SDG Alignment", "Mission Dimension", "Remarks"],
        "Track planned research, progress made, SDG alignment, mission alignment, and remarks.",
    )
    data_editor_section(
        "A.2(b) Publication Details",
        "publications",
        ["Type of Publication", "Title in APA Citation Form", "SDG Alignment", "Mission Dimension", "Status", "Credit", "Journal Tiering as per GIM List", "Remarks"],
        "Use APA-style title/citation and include the current publication status truthfully.",
    )
    st.session_state.data["conference_irs"] = st.text_area("Conference Presentations and Internal Research Seminars", st.session_state.data.get("conference_irs", "NA"), height=90)
    st.session_state.data["sponsored_research"] = st.text_area("Sponsored Research Projects", st.session_state.data.get("sponsored_research", "NA"), height=90)
    st.session_state.data["sponsored_research_credit"] = st.text_input("Total workload credit / remuneration from sponsored research", st.session_state.data.get("sponsored_research_credit", "NA"))
    st.session_state.data["research_other_info"] = st.text_area("Any other research and publication related information", st.session_state.data.get("research_other_info", "NA"), height=110)

with tab_admin:
    data_editor_section("A.3 Contribution to Institute Administration", "administration", ["Committee / Role", "Contribution", "Achievements"], "Document committee roles, contributions, and outcomes.")
    st.session_state.data["other_administrative_duties"] = st.text_area("Other Administrative Duties", st.session_state.data.get("other_administrative_duties", ""), height=120)

with tab_givegoa:
    data_editor_section("A.4 Give Goa / Community Engagement", "give_goa", ["Initiative", "Description of Involvement", "Number of Field Visits", "Number of Groups Guided", "Publications/Videos/Outputs"], "Record social/community engagement and student-team mentoring.")

with tab_mdp:
    data_editor_section(
        "A.5 MDPs and Consultancy",
        "mdp_consultancy",
        ["Title", "Organisation", "Duration", "Revenue", "Other Faculty Members", "Mission Dimension", "SDG Alignment"],
        "Add MDP/FDP/consultancy assignments with organisation, duration, mission dimension, and SDG alignment.",
    )

with tab_other:
    st.session_state.data["other_contributions"] = st.text_area("A.6 Any other contribution", st.session_state.data.get("other_contributions", "NA"), height=230)

with tab_outreach:
    data_editor_section("A.7 Dissemination / Social Media / Outreach", "outreach", ["Channel / Platform", "Activity", "Evidence / Link", "Impact / Traction"], "Capture LinkedIn, newsletters, blogs, YouTube, website, and public-facing academic outreach.")

with tab_initiatives:
    data_editor_section("A.8 New Initiatives", "initiatives", ["Initiative", "Description", "Outcome"], "Add new courses, initiatives, centers, committees, or research directions initiated during the year.")

with tab_innovations:
    data_editor_section("A.9 New Innovations in Teaching", "innovations", ["Innovation", "Description", "Tools / Method", "Outcome"], "Add pedagogy, hybrid learning, simulations, gamification, websites, MOOCs, or AI-enabled learning innovations.")

with tab_reflection:
    render_text_tools("A.10 Reflection of Performance", "reflection")

with tab_workplan:
    st.markdown("### B.1 Faculty Track")
    selected_track = st.session_state.data["profile"].get("selected_track", "Teaching/Academic")
    if selected_track not in TRACK_OPTIONS:
        selected_track = "Teaching/Academic"
    st.session_state.data["profile"]["selected_track"] = st.radio("Preferred track", TRACK_OPTIONS, index=TRACK_OPTIONS.index(selected_track), horizontal=True)
    data_editor_section(
        f"B.2 Work Plan Snapshot for {workplan_year}",
        "workplan",
        ["Faculty Track", "Criteria", "Planned Workload", "Deliverables", "Timeline", "Metrics"],
        "Plan teaching, research, institutional, and industry engagement deliverables for the coming academic year.",
    )

with tab_dev:
    data_editor_section(
        "D. Individual Planning and Development",
        "development_plan",
        ["Professional Development Area", "Planned Effort", "Status", "Dates", "Cost", "Outcome", "Mission Dimension", "SDG Alignment"],
        "Plan competencies under development, certifications, leadership growth, and research capacity-building.",
    )
    render_text_tools("Mid-Term and Long-Term Research and Career Goals", "career_goals")

with tab_preview:
    st.subheader("Preview Completed Form Data")
    st.json(st.session_state.data, expanded=False)
    st.subheader("Validation Summary")
    render_validation_list(validate_appraisal_data(st.session_state.data))

with tab_downloads:
    st.subheader("Download Centre")
    st.write("Generate the completed appraisal DOCX and meeting PPT from the current form entries.")
    base = safe_filename(f"Appraisal_{appraisal_year}_Workplan_{workplan_year}_Dr_Alok_Tiwari")
    st.download_button("Download Saved Data (.json)", data=json_bytes(st.session_state.data), file_name=f"{base}.json", mime="application/json")
    if st.button("Generate DOCX and PPT"):
        try:
            template_path = None
            if st.session_state.template_bytes:
                temp = tempfile.NamedTemporaryFile(delete=False, suffix=".docx")
                temp.write(st.session_state.template_bytes); temp.close()
                template_path = temp.name
            else:
                default_template = Path("templates/GIM_Appraisal_Template_2024_25.docx")
                template_path = default_template if default_template.exists() else None
            docx_bytes = generate_appraisal_docx(st.session_state.data, template_path)
            pptx_bytes = generate_appraisal_pptx(st.session_state.data)
            st.session_state.generated_docx = docx_bytes
            st.session_state.generated_pptx = pptx_bytes
            st.success("Files generated successfully.")
        except Exception as exc:
            st.error(f"Generation failed: {exc}")
    if "generated_docx" in st.session_state:
        st.download_button("Download Completed Appraisal Form (.docx)", data=st.session_state.generated_docx, file_name=f"{base}.docx", mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document")
    if "generated_pptx" in st.session_state:
        st.download_button("Download Appraisal Meeting PPT (.pptx)", data=st.session_state.generated_pptx, file_name=f"{base}.pptx", mime="application/vnd.openxmlformats-officedocument.presentationml.presentation")
    st.info("For the closest match to the GIM layout, upload the official appraisal DOCX template in the sidebar before generating the document.")

with tab_attachments:
    st.subheader("Supporting Attachments")
    st.write("Upload previous appraisals, competency statements, career-goal statements, evidence files, publication lists, MDP/FDP evidence, or student-feedback summaries. DOCX text is previewed for manual use; no paid API is required.")
    files = st.file_uploader("Upload supporting files", type=["docx", "pdf", "txt", "csv", "xlsx"], accept_multiple_files=True)
    for f in files or []:
        with st.expander(f.name):
            st.write(f"Size: {len(f.getvalue())/1024:.1f} KB")
            if f.name.lower().endswith(".docx"):
                st.text_area(f"Extracted text preview – {f.name}", extract_docx_text(f), height=220)

st.caption("Academic Performance Appraisal Studio | Local-first | No paid API key required")
