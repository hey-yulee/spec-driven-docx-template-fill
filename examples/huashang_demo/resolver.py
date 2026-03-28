"""Sanitized resolver for the Huashang-style public demo."""

from __future__ import annotations

import json
from datetime import datetime
from pathlib import Path
from typing import Any


BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = BASE_DIR / "data"


def _load_json(path: Path) -> Any:
    with path.open("r", encoding="utf-8") as handle:
        return json.load(handle)


def load_students() -> list[dict[str, Any]]:
    return _load_json(DATA_DIR / "students.json")


def load_courses() -> dict[str, dict[str, str]]:
    return _load_json(DATA_DIR / "courses.json")


def find_student(identifier: str) -> dict[str, Any] | None:
    for student in load_students():
        if student["student_id"] == identifier or student["name"] == identifier:
            return student
    return None


def find_teacher(course_name: str, class_name: str) -> str | None:
    return load_courses().get(class_name, {}).get(course_name)


def resolve_fill_input(
    *,
    identifier: str,
    experiment_name: str,
    course_name: str,
    experiment_date: str | None = None,
    teacher: str | None = None,
    extra_fields: dict[str, Any] | None = None,
) -> dict[str, Any]:
    student = find_student(identifier)
    if not student:
        raise ValueError(f"Student not found: {identifier}")

    resolved_teacher = teacher or find_teacher(course_name, student["class_name"])
    if not resolved_teacher:
        raise ValueError(
            "Teacher could not be resolved from the demo mapping. "
            "Pass an explicit teacher value."
        )

    fill_input = {
        "experiment_name": experiment_name,
        "course_name": course_name,
        "experiment_date": experiment_date or datetime.now().strftime("%Y-%m-%d"),
        "group_members": student["name"],
        "student_name": student["name"],
        "student_id": student["student_id"],
        "class_name": student["class_name"],
        "teacher": resolved_teacher,
    }
    if extra_fields:
        fill_input.update({key: value for key, value in extra_fields.items() if value not in (None, "")})
    return fill_input
