"""Default data and selectable options for Academic Performance Appraisal Studio."""
from __future__ import annotations

from copy import deepcopy
from datetime import datetime

ACADEMIC_CYCLES = [
    "2023-24 appraisal and 2024-25 work plan",
    "2024-25 appraisal and 2025-26 work plan",
    "2025-26 appraisal and 2026-27 work plan",
    "Custom year",
]

PROFILE_DEFAULTS = {
    "faculty_name": "Dr. Alok Tiwari",
    "designation": "Assistant Professor",
    "area": "BDA / Big Data Analytics",
    "institute": "Goa Institute of Management",
    "appraisal_cycle": "2024-25 appraisal and 2025-26 work plan",
    "custom_appraisal_year": "2025-26",
    "custom_workplan_year": "2026-27",
    "selected_track": "Teaching/Academic",
    "domains": [
        "Big Data Analytics", "AI", "Machine Learning", "Data Science",
        "Healthcare Analytics", "AI in Healthcare", "Computational Psychiatry",
        "MLOps", "Data Visualization", "AR/VR", "Generative AI",
    ],
}

PROGRAM_OPTIONS = ["PGDM-BDA", "PGDM-HCM", "PGDM-Core", "FPM", "Executive Education", "MDP/FDP", "Other"]
TERM_OPTIONS = ["Induction", "Term 1", "Term 2", "Term 3", "Term 4", "Term 5", "Term 6", "Custom"]
COURSE_OPTIONS = [
    "Introduction to Programming and Tools",
    "Logic, Reasoning and Critical Thinking",
    "Healthcare Analytics",
    "Operations Strategy in the Era of AI",
    "Visionary Management: Navigating Business Realities with AR and VR",
    "Intelligent Research: AI Applications and Techniques",
    "Storytelling Using Data Visualization",
    "MLOps",
    "Custom Course",
]
TRACK_OPTIONS = ["Teaching/Academic", "Scholarly/Research", "Institutional/Leadership", "Industry Engagement"]
RESEARCH_PROGRESS_OPTIONS = [
    "Completed / Published", "Accepted", "Submitted", "Rejected", "Under Review", "Revision Submitted",
    "Approximately 75% Complete", "Approximately 50% Complete", "Approximately 25% Complete", "Started", "Shelved / Withdrawn",
]
PUBLICATION_TYPE_OPTIONS = ["Journal Article", "Conference Paper", "Case", "Book", "Book Chapter", "Review Article", "Working Paper", "Other"]
JOURNAL_TIER_OPTIONS = ["FT50", "A*", "A", "B", "C", "ABDC A*", "ABDC A", "ABDC B", "Scopus Q1", "Scopus Q2", "Scopus Q3", "Scopus Q4", "ESCI", "Under Evaluation", "Not Applicable"]
MISSION_OPTIONS = [
    "1 – Agile",
    "2 – Forefront of cutting-edge business practices",
    "3 – Responsible management",
    "4 – Leadership",
]
SDG_OPTIONS = [
    "SDG 3 – Good Health and Well-being",
    "SDG 4 – Quality Education",
    "SDG 8 – Decent Work and Economic Growth",
    "SDG 9 – Industry, Innovation and Infrastructure",
    "SDG 10 – Reduced Inequalities",
    "SDG 11 – Sustainable Cities and Communities",
    "SDG 16 – Peace, Justice and Strong Institutions",
    "SDG 17 – Partnerships for the Goals",
    "Other",
]
TONE_OPTIONS = ["Formal", "Balanced", "Appreciative", "Assertive but polite", "Concise"]

COURSES_DEFAULT = [
    {"Program": "PGDM-BDA", "Term": "Term 4", "Course Planned": "Visionary Management: Navigating Business Realities with AR and VR", "Course Delivered": "Visionary Management: Navigating Business Realities with AR and VR", "Credits": 1.0, "Number of Sections Taught": 2, "Total Credits": 2.0, "Student Feedback": "", "Remarks/Comments": "Delivered using emerging-technology and business-application orientation."},
    {"Program": "PGDM-BDA", "Term": "Term 2", "Course Planned": "Logic, Reasoning and Critical Thinking", "Course Delivered": "Logic, Reasoning and Critical Thinking", "Credits": 2.0, "Number of Sections Taught": 3, "Total Credits": 6.0, "Student Feedback": "", "Remarks/Comments": "Focused on structured reasoning, argument evaluation, and decision-making."},
    {"Program": "PGDM-BDA", "Term": "Term 1", "Course Planned": "Introduction to Programming and Tools", "Course Delivered": "Introduction to Programming and Tools", "Credits": 0.5, "Number of Sections Taught": 4, "Total Credits": 2.0, "Student Feedback": "", "Remarks/Comments": "Introduced Python/R and foundational analytical tools."},
    {"Program": "PGDM-HCM", "Term": "Term 3", "Course Planned": "Healthcare Analytics", "Course Delivered": "Healthcare Analytics", "Credits": 3.0, "Number of Sections Taught": 1, "Total Credits": 3.0, "Student Feedback": "", "Remarks/Comments": "Integrated healthcare decision-making with analytics applications."},
    {"Program": "PGDM-Core", "Term": "Term 6", "Course Planned": "Operations Strategy in the Era of AI", "Course Delivered": "Operations Strategy in the Era of AI", "Credits": 2.0, "Number of Sections Taught": 1, "Total Credits": 2.0, "Student Feedback": "", "Remarks/Comments": "Connected operations strategy with AI-enabled transformation."},
]

RESEARCH_PLAN_DEFAULT = [
    {"Research Project / Paper / Case Planned": "Artificial Intelligence in Psychiatry: A Comprehensive Review of Computational Approaches to Depression", "Progress Made": "Submitted", "SDG Alignment": "SDG 3 – Good Health and Well-being", "Mission Dimension": "3 – Responsible management", "Remarks": "Targeted toward high-quality computational healthcare research."},
    {"Research Project / Paper / Case Planned": "Screen-VarCal: An Interpretable Probabilistic Framework for Recalibrating ACMG Rule-Based Variant Classification in Preventive Medicine", "Progress Made": "Submitted", "SDG Alignment": "SDG 3 – Good Health and Well-being", "Mission Dimension": "2 – Forefront of cutting-edge business practices", "Remarks": "AI-enabled decision-support work at the bioinformatics-healthcare interface."},
    {"Research Project / Paper / Case Planned": "PANOMIQ: Unifying Whole-Genome, Exome, and Microbiome Analysis for Integrated Biological Discovery", "Progress Made": "Submitted", "SDG Alignment": "SDG 3 – Good Health and Well-being", "Mission Dimension": "2 – Forefront of cutting-edge business practices", "Remarks": "Interdisciplinary analytics and biological-discovery research."},
]

PUBLICATIONS_DEFAULT = [
    {"Type of Publication": "Journal Article", "Title in APA Citation Form": "Artificial Intelligence in Psychiatry: A Comprehensive Review of Computational Approaches to Depression", "SDG Alignment": "SDG 3 – Good Health and Well-being", "Mission Dimension": "3 – Responsible management", "Status": "Submitted", "Credit": "", "Journal Tiering as per GIM List": "A/A*", "Remarks": "Under development/resubmission pathway."},
    {"Type of Publication": "Journal Article", "Title in APA Citation Form": "Screen-VarCal: An Interpretable Probabilistic Framework for Recalibrating ACMG Rule-Based Variant Classification in Preventive Medicine", "SDG Alignment": "SDG 3 – Good Health and Well-being", "Mission Dimension": "2 – Forefront of cutting-edge business practices", "Status": "Submitted", "Credit": "", "Journal Tiering as per GIM List": "A/A*", "Remarks": "Targeted at computational biology / bioinformatics outlet."},
    {"Type of Publication": "Journal Article", "Title in APA Citation Form": "PANOMIQ: Unifying Whole-Genome, Exome, and Microbiome Analysis for Integrated Biological Discovery", "SDG Alignment": "SDG 3 – Good Health and Well-being", "Mission Dimension": "2 – Forefront of cutting-edge business practices", "Status": "Submitted", "Credit": "", "Journal Tiering as per GIM List": "A/A*", "Remarks": "Research pipeline item."},
]

ADMIN_DEFAULT = [
    {"Committee / Role": "Library Committee (Member)", "Contribution": "Attended committee meetings and provided suggestions to strengthen academic resources and access.", "Achievements": "Contributed as a faculty member to institutional academic-resource discussions."}
]

GIVE_GOA_DEFAULT = [
    {"Initiative": "Payment Gateway and ERP integration for Anand Niketan, Khorlim, Mapusa, Goa", "Description of Involvement": "Mentored three BDA student teams and supported project planning and implementation.", "Number of Field Visits": "1", "Number of Groups Guided": "3", "Publications/Videos/Outputs": "NA"}
]

MDP_DEFAULT = [
    {"Title": "AI in Finance and Accounts", "Organisation": "MetLife", "Duration": "2 days (twice)", "Revenue": "NA", "Other Faculty Members": "Anup Kumar Maurya, Sumit Tripathi", "Mission Dimension": "2 – Forefront of cutting-edge business practices", "SDG Alignment": "SDG 9 – Industry, Innovation and Infrastructure"},
    {"Title": "Data Analytics for Decision Making", "Organisation": "IOCL", "Duration": "3 days", "Revenue": "NA", "Other Faculty Members": "Sumit Tripathi, Abhishek Naresh", "Mission Dimension": "2 – Forefront of cutting-edge business practices", "SDG Alignment": "SDG 9 – Industry, Innovation and Infrastructure"},
    {"Title": "Adopting AI for KRCL Business Needs", "Organisation": "Konkan Railway", "Duration": "2 batches", "Revenue": "NA", "Other Faculty Members": "", "Mission Dimension": "2 – Forefront of cutting-edge business practices", "SDG Alignment": "SDG 9 – Industry, Innovation and Infrastructure"},
]

OUTREACH_DEFAULT = [
    {"Channel / Platform": "LinkedIn", "Activity": "Administration of official BDA group", "Evidence / Link": "", "Impact / Traction": "Brand-building and professional engagement for BDA programme."},
    {"Channel / Platform": "LinkedIn Newsletter", "Activity": "AIML_TipsTricks (By Alok Tiwari)", "Evidence / Link": "", "Impact / Traction": "Knowledge-sharing on AI/ML concepts and tools."},
    {"Channel / Platform": "Website", "Activity": "AI-HUB: Demystifying Artificial Intelligence for Everyone", "Evidence / Link": "https://dr-alok-tiwari.github.io/ai4edu.github.io/", "Impact / Traction": "Open learning resource for students and AI enthusiasts."},
]

INITIATIVES_DEFAULT = [
    {"Initiative": "Visionary Management: Navigating Business Realities with AR and VR", "Description": "Introduced a course on AR/VR applications in business-management contexts.", "Outcome": "Expanded emerging-technology exposure for management students."}
]

INNOVATIONS_DEFAULT = [
    {"Innovation": "AI-HUB learning resource", "Description": "Created curated resources on AI and domain applications for accessible student learning.", "Tools / Method": "GitHub Pages, curated resources, self-paced learning structure", "Outcome": "Improved access to beginner-friendly AI resources."},
    {"Innovation": "Case-based analytics pedagogy", "Description": "Used real-world, management-oriented examples in analytics and AI courses.", "Tools / Method": "Cases, demonstrations, low/no-code orientation", "Outcome": "Improved practical relevance of classroom learning."},
]

WORKPLAN_DEFAULT = [
    {"Faculty Track": "Teaching/Academic", "Criteria": "Total teaching courses and credits", "Planned Workload": "At least 150 hours / 15 credits depending on institutional allocation", "Deliverables": "High-quality teaching, course updates, mentoring, assessment innovation", "Timeline": "Academic year", "Metrics": "Credits delivered, student feedback, course completion, new learning resources"},
    {"Faculty Track": "Scholarly/Research", "Criteria": "Research publications planned", "Planned Workload": "Develop and submit AI-healthcare, computational psychiatry, and bioinformatics manuscripts", "Deliverables": "Journal submissions, revisions, conference/IRS presentations where possible", "Timeline": "Academic year", "Metrics": "Submissions, revisions, acceptances, pipeline maturity"},
    {"Faculty Track": "Industry Engagement", "Criteria": "MDP/FDP/consultancy", "Planned Workload": "Continue MDP/FDP engagement in AI, GenAI, analytics, and healthcare analytics", "Deliverables": "Executive sessions, training materials, possible consulting projects", "Timeline": "As scheduled", "Metrics": "Sessions delivered, participant feedback, institutional revenue where available"},
]

DEVELOPMENT_DEFAULT = [
    {"Professional Development Area": "Biomedical Visualization", "Planned Effort": "Structured learning and application to healthcare analytics research", "Status": "Planned", "Dates": "Academic year", "Cost": "NA", "Outcome": "Improved medical-visualization competence", "Mission Dimension": "2 – Forefront of cutting-edge business practices", "SDG Alignment": "SDG 3 – Good Health and Well-being"},
    {"Professional Development Area": "Bioinformatics", "Planned Effort": "Strengthen computational-biology and data-analysis foundations", "Status": "In Progress", "Dates": "Academic year", "Cost": "NA", "Outcome": "Stronger publication pipeline in AI-healthcare/bioinformatics", "Mission Dimension": "2 – Forefront of cutting-edge business practices", "SDG Alignment": "SDG 3 – Good Health and Well-being"},
    {"Professional Development Area": "IBM Data Science / Data Engineering Professional Certificates", "Planned Effort": "Continue certification-oriented skill development", "Status": "Planned", "Dates": "Academic year", "Cost": "NA", "Outcome": "Updated data-science and engineering teaching examples", "Mission Dimension": "1 – Agile", "SDG Alignment": "SDG 4 – Quality Education"},
]

REFLECTION_DEFAULT = """I remained focused on high-quality teaching, executive education, institutional contribution, and the development of an applied research pipeline in AI, healthcare analytics, computational psychiatry, and bioinformatics. My classroom and MDP/FDP contributions were designed to connect analytical rigour with practical managerial relevance. At the same time, my research agenda requires sustained computational resources, especially GPU-enabled infrastructure, to convert data-intensive work into high-impact publications. Going forward, I intend to strengthen the balance between teaching excellence, research productivity, industry engagement, and institutional service while aligning my work with GIM's mission and emerging societal needs."""

GOALS_DEFAULT = """Mid-term goals include advancing AI for healthcare, computational psychiatry, bioinformatics, healthcare analytics, and responsible AI research; publishing in high-quality journals; developing interdisciplinary collaborations; and designing innovative courses in analytics, AI, AR/VR, and GenAI. Long-term goals include establishing a strong AI-healthcare research identity, contributing to institutional analytics initiatives, developing student and executive-learning capacity, and supporting responsible, ethical, and socially useful AI adoption."""

OTHER_CONTRIBUTIONS_DEFAULT = "NA"
TEF_DEFAULT = "NA"
IRS_DEFAULT = "NA"
SPONSORED_RESEARCH_DEFAULT = "NA"
SPONSORED_RESEARCH_CREDIT_DEFAULT = "NA"
RESEARCH_OTHER_INFO_DEFAULT = "Research pipeline is focused on AI in healthcare, computational psychiatry, medical imaging AI, bioinformatics, and responsible analytics. GPU-based computational support would accelerate high-quality research output."


def default_data() -> dict:
    return deepcopy({
        "created_at": datetime.now().isoformat(timespec="seconds"),
        "profile": PROFILE_DEFAULTS,
        "tef": TEF_DEFAULT,
        "courses": COURSES_DEFAULT,
        "research_plan": RESEARCH_PLAN_DEFAULT,
        "publications": PUBLICATIONS_DEFAULT,
        "conference_irs": IRS_DEFAULT,
        "sponsored_research": SPONSORED_RESEARCH_DEFAULT,
        "sponsored_research_credit": SPONSORED_RESEARCH_CREDIT_DEFAULT,
        "research_other_info": RESEARCH_OTHER_INFO_DEFAULT,
        "administration": ADMIN_DEFAULT,
        "other_administrative_duties": "",
        "give_goa": GIVE_GOA_DEFAULT,
        "mdp_consultancy": MDP_DEFAULT,
        "other_contributions": OTHER_CONTRIBUTIONS_DEFAULT,
        "outreach": OUTREACH_DEFAULT,
        "initiatives": INITIATIVES_DEFAULT,
        "innovations": INNOVATIONS_DEFAULT,
        "reflection": REFLECTION_DEFAULT,
        "workplan": WORKPLAN_DEFAULT,
        "development_plan": DEVELOPMENT_DEFAULT,
        "career_goals": GOALS_DEFAULT,
        "effort_distribution": {"Teaching": 45, "Research": 25, "Institutional Service": 15, "Industry Engagement": 15},
    })
