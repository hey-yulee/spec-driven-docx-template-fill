#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""CLI for generic Word template filling."""

from __future__ import annotations

import argparse
from pathlib import Path

from .framework import fill_template, load_json, load_template_spec, save_json


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Fill a DOCX template from template_spec.json")
    parser.add_argument("spec", help="Path to template_spec.json")
    parser.add_argument("fill_input", help="Path to fill_input.json")
    parser.add_argument("--output", help="Output DOCX path")
    parser.add_argument("--report", help="Write render report JSON to this path")
    parser.add_argument("--allow-read-only", action="store_true", help="Fill fields listed in read_only_fields")
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    spec_path = Path(args.spec).resolve()
    fill_input_path = Path(args.fill_input).resolve()

    spec = load_template_spec(spec_path)
    fill_input = load_json(fill_input_path)
    output_path = Path(args.output).resolve() if args.output else None

    report = fill_template(
        spec=spec,
        fill_input=fill_input,
        output_path=output_path,
        allow_read_only=args.allow_read_only,
    )

    if args.report:
        save_json(Path(args.report).resolve(), report)

    print(report["output_path"])


if __name__ == "__main__":
    main()
