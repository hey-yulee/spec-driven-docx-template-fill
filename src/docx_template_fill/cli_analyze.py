#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""CLI for template inventory and spec-aware analysis."""

from __future__ import annotations

import argparse
from pathlib import Path

from .framework import analyze_template, load_template_spec, resolve_path, save_json


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Analyze a DOCX template and optional reference template")
    parser.add_argument("--template", help="Template DOCX path")
    parser.add_argument("--reference", help="Reference DOCX path")
    parser.add_argument("--spec", help="Path to template_spec.json")
    parser.add_argument("--output", required=True, help="Write analysis JSON to this path")
    return parser.parse_args()


def main() -> None:
    args = parse_args()

    spec = None
    template_path = Path(args.template).resolve() if args.template else None
    reference_path = Path(args.reference).resolve() if args.reference else None

    if args.spec:
        spec_path = Path(args.spec).resolve()
        spec = load_template_spec(spec_path)
        spec_dir = Path(spec["_spec_dir"])
        template_path = template_path or resolve_path(spec_dir, spec["template_source"])
        reference_path = reference_path or resolve_path(spec_dir, spec["reference_source"])

    if template_path is None:
        raise SystemExit("--template or --spec is required")

    analysis = analyze_template(
        template_source=template_path,
        reference_source=reference_path,
        spec=spec,
    )
    save_json(Path(args.output).resolve(), analysis)
    print(Path(args.output).resolve())


if __name__ == "__main__":
    main()
