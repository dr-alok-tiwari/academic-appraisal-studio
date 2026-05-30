"""PowerPoint generation for appraisal meeting."""
from __future__ import annotations

import io
from collections import Counter
from typing import Any

from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor

from utils import academic_years_from_cycle, total_teaching_credits, summarize_records

BLUE = RGBColor(0, 98, 155)
ORANGE = RGBColor(237, 125, 49)
DARK = RGBColor(45, 55, 72)
LIGHT = RGBColor(245, 249, 252)


def _add_header(slide, title: str):
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = RGBColor(255, 255, 255)
    shape = slide.shapes.add_shape(1, Inches(0), Inches(0), Inches(13.33), Inches(0.12))
    shape.fill.solid(); shape.fill.fore_color.rgb = ORANGE; shape.line.color.rgb = ORANGE
    tx = slide.shapes.add_textbox(Inches(0.55), Inches(0.28), Inches(12.0), Inches(0.45))
    p = tx.text_frame.paragraphs[0]
    p.text = title
    p.font.bold = True; p.font.size = Pt(24); p.font.color.rgb = DARK
    line = slide.shapes.add_shape(1, Inches(0.55), Inches(0.85), Inches(12.0), Inches(0.02))
    line.fill.solid(); line.fill.fore_color.rgb = BLUE; line.line.color.rgb = BLUE


def _add_bullets(slide, bullets: list[str], x=0.75, y=1.15, w=12.0, h=5.5, font_size=17):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.word_wrap = True
    tf.clear()
    for idx, bullet in enumerate(bullets or ["NA"]):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.text = str(bullet)
        p.level = 0
        p.font.size = Pt(font_size)
        p.font.color.rgb = DARK
        p.space_after = Pt(8)


def _add_metric(slide, label: str, value: str, x: float, y: float):
    box = slide.shapes.add_shape(5, Inches(x), Inches(y), Inches(2.75), Inches(1.0))
    box.fill.solid(); box.fill.fore_color.rgb = LIGHT
    box.line.color.rgb = BLUE
    tf = box.text_frame
    tf.clear()
    p = tf.paragraphs[0]
    p.text = str(value); p.font.bold = True; p.font.size = Pt(24); p.font.color.rgb = BLUE; p.alignment = PP_ALIGN.CENTER
    p2 = tf.add_paragraph()
    p2.text = label; p2.font.size = Pt(10); p2.font.color.rgb = DARK; p2.alignment = PP_ALIGN.CENTER


def _add_chart(slide, title: str, categories: list[str], values: list[float], chart_type, x: float, y: float, w: float, h: float):
    data = CategoryChartData()
    data.categories = categories or ["NA"]
    data.add_series(title, values or [0])
    slide.shapes.add_chart(chart_type, Inches(x), Inches(y), Inches(w), Inches(h), data)


def _text_head(text: str, max_chars: int = 600) -> str:
    text = " ".join(str(text or "").split())
    return text[:max_chars] + ("..." if len(text) > max_chars else "")


def generate_appraisal_pptx(data: dict[str, Any]) -> bytes:
    profile = data.get("profile", {})
    appraisal_year, workplan_year = academic_years_from_cycle(profile.get("appraisal_cycle", ""), profile.get("custom_appraisal_year", "2025-26"), profile.get("custom_workplan_year", "2026-27"))
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    # Slide 1
    slide = prs.slides.add_slide(blank)
    slide.background.fill.solid(); slide.background.fill.fore_color.rgb = RGBColor(255,255,255)
    stripe = slide.shapes.add_shape(1, Inches(0), Inches(0), Inches(0.16), Inches(7.5))
    stripe.fill.solid(); stripe.fill.fore_color.rgb = ORANGE; stripe.line.color.rgb = ORANGE
    title = slide.shapes.add_textbox(Inches(1.0), Inches(2.6), Inches(11.5), Inches(1.2))
    tf = title.text_frame
    tf.text = f"Performance Appraisal ({appraisal_year})\n& Annual Academic Work Plan ({workplan_year})"
    for p in tf.paragraphs:
        p.font.size = Pt(34); p.font.bold = True; p.font.color.rgb = DARK; p.alignment = PP_ALIGN.CENTER
    sub = slide.shapes.add_textbox(Inches(2.2), Inches(4.2), Inches(8.8), Inches(0.6))
    sub.text_frame.text = f"{profile.get('faculty_name', '')} | {profile.get('designation', '')} | {profile.get('area', '')}"
    sub.text_frame.paragraphs[0].font.size = Pt(18); sub.text_frame.paragraphs[0].font.color.rgb = BLUE; sub.text_frame.paragraphs[0].alignment = PP_ALIGN.CENTER

    # Slide 2
    slide = prs.slides.add_slide(blank); _add_header(slide, "Profile and Academic Positioning")
    domains = profile.get("domains", [])
    bullets = [
        f"Faculty: {profile.get('faculty_name')} | {profile.get('designation')} | {profile.get('area')}",
        f"Institute: {profile.get('institute')}",
        "Academic positioning: AI, analytics, healthcare applications, computational decision support, and management education.",
        "Core domains: " + ", ".join(domains[:10]),
        f"Faculty track preference: {profile.get('selected_track')}",
    ]
    _add_bullets(slide, bullets)

    # Slide 3
    slide = prs.slides.add_slide(blank); _add_header(slide, "Teaching Contributions")
    courses = data.get("courses", [])
    _add_metric(slide, "Total Credits", str(total_teaching_credits(courses)), 0.8, 1.2)
    _add_metric(slide, "Courses", str(len(courses)), 3.8, 1.2)
    sections = sum(float(r.get("Number of Sections Taught", 0) or 0) for r in courses)
    _add_metric(slide, "Sections", str(int(sections)), 6.8, 1.2)
    _add_metric(slide, "TEF", data.get("tef", "NA"), 9.8, 1.2)
    course_names = [str(r.get("Course Delivered") or r.get("Course Planned"))[:24] for r in courses]
    course_credits = [float(r.get("Total Credits", 0) or 0) for r in courses]
    _add_chart(slide, "Credits", course_names, course_credits, XL_CHART_TYPE.COLUMN_CLUSTERED, 1.0, 2.55, 11.5, 3.8)

    # Slide 4
    slide = prs.slides.add_slide(blank); _add_header(slide, "Research and Publication Progress")
    statuses = Counter(str(r.get("Progress Made", "Not stated")) for r in data.get("research_plan", []))
    _add_chart(slide, "Research Status", list(statuses.keys()), list(statuses.values()), XL_CHART_TYPE.DOUGHNUT, 0.8, 1.3, 5.3, 4.7)
    bullets = summarize_records(data.get("publications", []), "Title in APA Citation Form", 5)
    _add_bullets(slide, ["Publication pipeline:" ] + bullets, 6.4, 1.3, 6.2, 4.8, 15)

    # Slide 5
    slide = prs.slides.add_slide(blank); _add_header(slide, "MDP, FDP, Consultancy, and Executive Education")
    mdps = data.get("mdp_consultancy", [])
    bullets = [f"{r.get('Title', '')} — {r.get('Organisation', '')} ({r.get('Duration', '')})" for r in mdps]
    _add_bullets(slide, bullets, 0.8, 1.2, 11.8, 5.4)

    # Slide 6
    slide = prs.slides.add_slide(blank); _add_header(slide, "Institutional Administration and Give Goa Contributions")
    bullets = ["Administration:"] + [f"{r.get('Committee / Role', '')}: {r.get('Contribution', '')}" for r in data.get("administration", [])]
    bullets += ["Community engagement / Give Goa:"] + [f"{r.get('Initiative', '')}: {r.get('Description of Involvement', '')}" for r in data.get("give_goa", [])]
    _add_bullets(slide, bullets, 0.8, 1.2, 11.8, 5.4, 15)

    # Slide 7
    slide = prs.slides.add_slide(blank); _add_header(slide, "Outreach, Brand Building, and Dissemination")
    bullets = [f"{r.get('Channel / Platform', '')}: {r.get('Activity', '')} — {r.get('Impact / Traction', '')}" for r in data.get("outreach", [])]
    _add_bullets(slide, bullets)

    # Slide 8
    slide = prs.slides.add_slide(blank); _add_header(slide, "Pedagogical Innovations and New Initiatives")
    bullets = [f"{r.get('Initiative', '')}: {r.get('Description', '')}" for r in data.get("initiatives", [])]
    bullets += [f"{r.get('Innovation', '')}: {r.get('Description', '')}" for r in data.get("innovations", [])]
    _add_bullets(slide, bullets, 0.8, 1.2, 11.8, 5.4, 15)

    # Slide 9
    slide = prs.slides.add_slide(blank); _add_header(slide, "Reflection: What Went Well, Challenges, and Support Needed")
    _add_bullets(slide, [_text_head(data.get("reflection", ""), 1000)], 0.8, 1.2, 11.8, 5.4, 17)

    # Slide 10
    slide = prs.slides.add_slide(blank); _add_header(slide, f"Work Plan for {workplan_year}")
    bullets = [f"{r.get('Criteria', '')}: {r.get('Planned Workload', '')}" for r in data.get("workplan", [])]
    _add_bullets(slide, bullets, 0.8, 1.2, 11.8, 5.4, 15)

    # Slide 11
    slide = prs.slides.add_slide(blank); _add_header(slide, "Mid-Term and Long-Term Career Goals")
    _add_bullets(slide, [_text_head(data.get("career_goals", ""), 1000)], 0.8, 1.2, 11.8, 5.4, 17)

    # Slide 12
    slide = prs.slides.add_slide(blank); _add_header(slide, "Closing Summary / Key Discussion Points")
    effort = data.get("effort_distribution", {})
    _add_chart(slide, "Effort Distribution", list(effort.keys()), list(effort.values()), XL_CHART_TYPE.PIE, 0.8, 1.4, 5.3, 4.7)
    bullets = [
        "Sustained focus on teaching excellence and programme contribution.",
        "Research pipeline positioned at the interface of AI, healthcare, bioinformatics, and responsible analytics.",
        "Continued scope for MDP/FDP, executive education, and industry-facing engagement.",
        "Support needed: computational resources, research enablement, and aligned publication pathways.",
    ]
    _add_bullets(slide, bullets, 6.4, 1.3, 6.2, 4.8, 16)

    bio = io.BytesIO()
    prs.save(bio)
    bio.seek(0)
    return bio.getvalue()
