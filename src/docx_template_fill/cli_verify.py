#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""CLI for spec validation and rendered DOCX verification."""

from __future__ import annotations

import argparse
from pathlib import Path

from .framework import (
    load_json,
    load_template_spec,
    save_json,
    verify_rendered_output,
    verify_spec,
)


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Verify a template spec and optional rendered output")
    parser.add_argument("spec", help="Path to template_spec.json")
    parser.add_argument("--output-docx", help="Rendered DOCX to verify")
    parser.add_argument("--render-report", help="Render report JSON from fill_template.py")
    parser.add_argument("--fill-input", help="fill_input.json for text verification when no render report is available")
    parser.add_argument("--write", help="Write verification JSON to this path")
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    spec = load_template_spec(Path(args.spec).resolve())

    result = {"spec_verification": verify_spec(spec)}

    if args.output_docx:
        render_report = (
            load_json(Path(args.render_report).resolve()) if args.render_report else None
        )
        fill_input = load_json(Path(args.fill_input).resolve()) if args.fill_input else None
        result["output_verification"] = verify_rendered_output(
            spec=spec,
            output_path=Path(args.output_docx).resolve(),
            render_report=render_report,
            fill_input=fill_input,
        )

    if args.write:
        save_json(Path(args.write).resolve(), result)

    if result["spec_verification"]["errors"]:
        raise SystemExit("\n".join(result["spec_verification"]["errors"]))

    output_verification = result.get("output_verification")
    if output_verification and output_verification["errors"]:
        raise SystemExit("\n".join(output_verification["errors"]))

    print("OK")


if __name__ == "__main__":
    main()
