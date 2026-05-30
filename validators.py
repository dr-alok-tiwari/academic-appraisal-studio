"""Completeness and consistency checks."""
from __future__ import annotations

from typing import Any

from utils import total_teaching_credits


def _nonempty(value: Any) -> bool:
    return bool(str(value or "").strip())


def validate_appraisal_data(data: dict[str, Any]) -> list[dict[str, str]]:
    checks: list[dict[str, str]] = []
    profile = data.get("profile", {})
    for field in ["faculty_name", "designation", "area", "institute", "selected_track"]:
        checks.append({
            "Section": "Profile",
            "Check": f"{field.replace('_', ' ').title()} provided",
            "Status": "Complete" if _nonempty(profile.get(field)) else "Missing",
            "Action": "" if _nonempty(profile.get(field)) else "Fill the profile field.",
        })

    courses = data.get("courses", [])
    checks.append({
        "Section": "A.1 Teaching",
        "Check": "At least one course row is present",
        "Status": "Complete" if courses else "Missing",
        "Action": "Add courses taught/planned.",
    })
    credits = total_teaching_credits(courses)
    checks.append({
        "Section": "A.1 Teaching",
        "Check": "Total teaching credits calculated",
        "Status": "Complete" if credits > 0 else "Needs Review",
        "Action": f"Current total credits: {credits}",
    })

    for idx, row in enumerate(data.get("research_plan", []), start=1):
        status = "Complete" if _nonempty(row.get("Progress Made")) and _nonempty(row.get("SDG Alignment")) and _nonempty(row.get("Mission Dimension")) else "Needs Review"
        checks.append({"Section": "A.2 Research", "Check": f"Research row {idx} has progress, SDG and mission alignment", "Status": status, "Action": "Complete missing alignment/status fields." if status != "Complete" else ""})

    for idx, row in enumerate(data.get("mdp_consultancy", []), start=1):
        status = "Complete" if _nonempty(row.get("Organisation")) and _nonempty(row.get("Duration")) else "Needs Review"
        checks.append({"Section": "A.5 MDP/Consultancy", "Check": f"MDP row {idx} has organisation and duration", "Status": status, "Action": "Add organisation and duration." if status != "Complete" else ""})

    effort = data.get("effort_distribution", {})
    effort_total = sum(float(v or 0) for v in effort.values()) if effort else 0
    checks.append({
        "Section": "Dashboard",
        "Check": "Effort distribution adds up to 100%",
        "Status": "Complete" if abs(effort_total - 100) < 0.01 else "Missing" if effort_total == 0 else "Needs Review",
        "Action": f"Current total: {effort_total:.1f}%",
    })

    track = profile.get("selected_track", "")
    track_hint = ""
    track_status = "Complete"
    if track == "Teaching/Academic" and credits < 15:
        track_status = "Needs Review"
        track_hint = "Teaching/Academic track usually expects strong teaching workload; verify credits/hours."
    checks.append({"Section": "B. Work Plan", "Check": "Faculty track broadly consistent with workload", "Status": track_status, "Action": track_hint})
    return checks


def status_score(checks: list[dict[str, str]]) -> float:
    if not checks:
        return 0.0
    weights = {"Complete": 1.0, "Needs Review": 0.5, "Missing": 0.0}
    return round(100 * sum(weights.get(c.get("Status", ""), 0) for c in checks) / len(checks), 1)
