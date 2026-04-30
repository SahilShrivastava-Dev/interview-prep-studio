"""
Extract all questions from the three Python cheatsheets into a single
JSON file consumed by the Next.js webapp.

Reads:
  - 01_dsa_sql_cheatsheet.py
  - 02_interview_prep_cheatsheet.py
  - 03_google_ms_ds_ai_cheatsheet.py
  - (also pulls STUDY_PLAN from 03 into the same JSON)

Writes:
  - webapp/public/data/questions.json
"""
from __future__ import annotations

import importlib.util
import json
from pathlib import Path
from typing import Any

SOURCES = {
    "dsa_sql":         "01_dsa_sql_cheatsheet.py",
    "interview_prep":  "02_interview_prep_cheatsheet.py",
    "google_ms_ds_ai": "03_google_ms_ds_ai_cheatsheet.py",
}

SOURCE_LABELS = {
    "dsa_sql":         "DSA & SQL Foundations",
    "interview_prep":  "Interview Prep (Resume + Cloud)",
    "google_ms_ds_ai": "Google / Microsoft DS & AI",
}


def load_module(file_path: Path):
    spec = importlib.util.spec_from_file_location(file_path.stem, file_path)
    if spec is None or spec.loader is None:
        raise ImportError(f"cannot load {file_path}")
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


def tag_for(source: str, title: str, subtitle: str) -> list[str]:
    t = (title + " " + subtitle).lower()
    tags: list[str] = []

    if "sql" in t:
        tags.append("sql")
    if "system design" in t:
        tags.append("system_design")
    if "stat" in t or "probab" in t:
        tags.append("stats")
    if "ml" in t or "machine learning" in t or "algorithm coding" in t or "algorithms" in t:
        tags.append("ml")
    if "dsa" in t or "data structure" in t or "array" in t or "tree" in t \
            or "graph" in t or "linked list" in t or "dynamic programming" in t \
            or "sorting" in t or "hash map" in t:
        tags.append("dsa")
    if "cloud" in t or "mlops" in t:
        tags.append("cloud")
    if "azure" in t:
        tags.append("cloud:azure")
    if "gcp" in t or "google cloud" in t or "vertex" in t or "bigquery" in t:
        tags.append("cloud:gcp")
    if "aws" in t or "sagemaker" in t:
        tags.append("cloud:aws")
    if "resume" in t:
        tags.append("resume")
    if "genai" in t or "gen ai" in t or "llm" in t:
        tags.append("genai")
    if "business" in t:
        tags.append("business")

    if not tags:
        tags.append(source)

    seen = set()
    out: list[str] = []
    for tag in tags:
        if tag not in seen:
            out.append(tag)
            seen.add(tag)
    return out


def normalize_question(q: dict, source: str, sec_idx: int, q_idx: int,
                       sec_title: str, sec_subtitle: str) -> dict[str, Any]:
    return {
        "id":              f"{source}-s{sec_idx}-q{q_idx}",
        "source":          source,
        "source_label":    SOURCE_LABELS[source],
        "section_idx":     sec_idx,
        "q_idx":           q_idx,
        "section_title":   sec_title,
        "section_subtitle": sec_subtitle,
        "question":        q.get("q", ""),
        "difficulty":      q.get("difficulty"),
        "pattern":         q.get("pattern"),
        "importance":      q.get("importance"),
        "frequency":       q.get("frequency"),
        "why":             q.get("why", ""),
        "key_points":      list(q.get("key_points", [])),
        "code":            q.get("code"),
        "leetcode":        q.get("leetcode"),
        "tags":            tag_for(source, sec_title, sec_subtitle),
    }


def normalize_study_plan(plan: list[tuple]) -> list[dict[str, str]]:
    return [
        {"day": d, "theme": theme, "questions": qs, "count": count, "time": time}
        for (d, theme, qs, count, time) in plan
    ]


def main() -> None:
    here    = Path(__file__).resolve()
    webapp  = here.parents[1]
    project = here.parents[2]

    questions: list[dict[str, Any]] = []
    sections_index: list[dict[str, Any]] = []

    for source, filename in SOURCES.items():
        mod = load_module(project / filename)
        sections = getattr(mod, "SECTIONS", [])
        for sec_idx, sec in enumerate(sections, start=1):
            sec_title    = sec.get("title", "")
            sec_subtitle = sec.get("subtitle", "")
            for q_idx, q in enumerate(sec.get("questions", []), start=1):
                questions.append(normalize_question(
                    q, source, sec_idx, q_idx, sec_title, sec_subtitle,
                ))
            sections_index.append({
                "source":       source,
                "source_label": SOURCE_LABELS[source],
                "section_idx":  sec_idx,
                "title":        sec_title,
                "subtitle":     sec_subtitle,
                "count":        len(sec.get("questions", [])),
                "tags":         tag_for(source, sec_title, sec_subtitle),
            })

    # 7-day study plan only exists in the 03 file
    study_plan: list[dict[str, str]] = []
    try:
        mod = load_module(project / SOURCES["google_ms_ds_ai"])
        study_plan = normalize_study_plan(getattr(mod, "STUDY_PLAN", []))
    except Exception as exc:
        print(f"[warn] could not load STUDY_PLAN: {exc}")

    payload = {
        "version":    1,
        "generated":  "build-time",
        "totals": {
            "questions": len(questions),
            "sections":  len(sections_index),
            "by_source": {s: sum(1 for q in questions if q["source"] == s) for s in SOURCES},
        },
        "sources":    SOURCE_LABELS,
        "sections":   sections_index,
        "study_plan": study_plan,
        "questions":  questions,
    }

    target = webapp / "public" / "data" / "questions.json"
    target.parent.mkdir(parents=True, exist_ok=True)
    target.write_text(
        json.dumps(payload, indent=2, ensure_ascii=False),
        encoding="utf-8",
    )

    print(f"[ok] wrote {len(questions)} questions across "
          f"{len(sections_index)} sections -> {target}")
    for src, count in payload["totals"]["by_source"].items():
        print(f"     - {src:18s}: {count:3d}")


if __name__ == "__main__":
    main()
