#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Resolve sanitized demo data and render the Huashang-style report."""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

from docx_template_fill import fill_template, load_template_spec

REPO_ROOT = Path(__file__).resolve().parents[2]
if str(REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(REPO_ROOT))

from examples.huashang_demo.resolver import resolve_fill_input


BASE_DIR = Path(__file__).resolve().parent


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Resolve demo data and fill the Huashang-style template.")
    parser.add_argument("identifier", help="Student name or student ID from the demo data")
    parser.add_argument("experiment_name", help="Experiment name")
    parser.add_argument("course_name", help="Course name")
    parser.add_argument("--date", help="Experiment date")
    parser.add_argument("--teacher", help="Manual instructor override")
    parser.add_argument("--output", help="Output DOCX path")
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    spec = load_template_spec(BASE_DIR / "template_spec.json")
    fill_input = resolve_fill_input(
        identifier=args.identifier,
        experiment_name=args.experiment_name,
        course_name=args.course_name,
        experiment_date=args.date,
        teacher=args.teacher,
    )
    report = fill_template(
        spec=spec,
        fill_input=fill_input,
        output_path=Path(args.output).resolve() if args.output else None,
    )
    print(report["output_path"])


if __name__ == "__main__":
    main()
