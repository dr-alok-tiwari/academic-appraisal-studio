"""Utility functions for Academic Performance Appraisal Studio."""
from __future__ import annotations

import json
import re
from copy import deepcopy
from datetime import datetime
from pathlib import Path
from typing import Any

import pandas as pd


def academic_years_from_cycle(cycle: str, custom_appraisal: str = "2025-26", custom_workplan: str = "2026-27") -> tuple[str, str]:
    if cycle.startswith("2023-24"):
        return "2023-24", "2024-25"
    if cycle.startswith("2024-25"):
        return "2024-25", "2025-26"
    if cycle.startswith("2025-26"):
        return "2025-26", "2026-27"
    return custom_appraisal, custom_workplan


def safe_filename(text: str) -> str:
    text = re.sub(r"[^A-Za-z0-9._-]+", "_", text.strip())
    return re.sub(r"_+", "_", text).strip("_") or "file"


def list_to_df(rows: list[dict[str, Any]], columns: list[str] | None = None) -> pd.DataFrame:
    df = pd.DataFrame(deepcopy(rows or []))
    if columns:
        for col in columns:
            if col not in df.columns:
                df[col] = ""
        df = df[columns]
    return df


def df_to_records(df: pd.DataFrame) -> list[dict[str, Any]]:
    if df is None or df.empty:
        return []
    clean = df.fillna("")
    return clean.to_dict(orient="records")


def recalculate_course_credits(courses: list[dict[str, Any]]) -> list[dict[str, Any]]:
    out = []
    for row in courses or []:
        r = dict(row)
        try:
            credits = float(r.get("Credits", 0) or 0)
            sections = float(r.get("Number of Sections Taught", 0) or 0)
            r["Total Credits"] = round(credits * sections, 2)
        except Exception:
            r["Total Credits"] = r.get("Total Credits", "")
        out.append(r)
    return out


def total_teaching_credits(courses: list[dict[str, Any]]) -> float:
    total = 0.0
    for row in courses or []:
        try:
            total += float(row.get("Total Credits", 0) or 0)
        except Exception:
            pass
    return round(total, 2)


def json_bytes(data: dict[str, Any]) -> bytes:
    return json.dumps(data, indent=2, ensure_ascii=False).encode("utf-8")


def load_json_upload(uploaded_file) -> dict[str, Any]:
    return json.loads(uploaded_file.getvalue().decode("utf-8"))


def summarize_records(rows: list[dict[str, Any]], key: str, limit: int = 5) -> list[str]:
    items = []
    for row in rows or []:
        val = str(row.get(key, "")).strip()
        if val:
            items.append(val)
    return items[:limit]


def extract_docx_text(uploaded_file) -> str:
    try:
        import docx2txt
        tmp = Path("outputs") / f"upload_{datetime.now().strftime('%Y%m%d%H%M%S')}.docx"
        tmp.parent.mkdir(exist_ok=True)
        tmp.write_bytes(uploaded_file.getvalue())
        return docx2txt.process(str(tmp))[:6000]
    except Exception as exc:
        return f"Text extraction unavailable: {exc}"


def rewrite_text_rule_based(text: str, tone: str = "Balanced") -> str:
    base = " ".join(str(text or "").replace("\n", " ").split())
    if not base:
        return ""
    tone = tone.lower()
    if "concise" in tone:
        sentences = re.split(r"(?<=[.!?])\s+", base)
        return " ".join(sentences[:3]).strip()
    prefix = ""
    if "appreciative" in tone:
        prefix = "I appreciate the institutional support and academic environment that enabled these contributions. "
    elif "assertive" in tone:
        prefix = "The following reflection presents my contributions, constraints, and support needs with clarity and professional candour. "
    elif "formal" in tone:
        prefix = "During the review period, my academic work remained aligned with teaching excellence, research development, institutional contribution, and external engagement. "
    improved = prefix + base
    replacements = {
        "I think": "I believe",
        "a lot of": "substantial",
        "good": "strong",
        "very": "highly",
        "things": "activities",
    }
    for old, new in replacements.items():
        improved = improved.replace(old, new)
    return improved.strip()


def bullets_to_paragraph(text: str) -> str:
    lines = [re.sub(r"^[\-•*\d.)\s]+", "", line).strip() for line in str(text or "").splitlines() if line.strip()]
    return " ".join(lines)


def paragraph_to_bullets(text: str) -> str:
    sentences = [s.strip() for s in re.split(r"(?<=[.!?])\s+", str(text or "")) if s.strip()]
    return "\n".join(f"• {s}" for s in sentences)


def get_counts(data: dict[str, Any]) -> dict[str, Any]:
    return {
        "teaching_credits": total_teaching_credits(data.get("courses", [])),
        "courses": len(data.get("courses", [])),
        "sections": sum(float(r.get("Number of Sections Taught", 0) or 0) for r in data.get("courses", [])),
        "research_items": len(data.get("research_plan", [])),
        "publications": len(data.get("publications", [])),
        "mdps": len(data.get("mdp_consultancy", [])),
        "admin": len(data.get("administration", [])),
        "outreach": len(data.get("outreach", [])),
    }
