# Huashang-Style Demo

This example keeps the workflow of a school-issued training report while replacing all real names, school labels, and supporting data with fictional content.

## What is included

- `assets/template.docx`: fictional blank report template
- `assets/reference.docx`: fictional reference document for long-field style cloning
- `template_spec.json`: spec-driven field mapping
- `fill_input.json`: fully explicit example input
- `data/students.json` and `data/courses.json`: fictional resolver data
- `resolver.py`: example adapter for student/course lookup
- `resolve_and_fill.py`: helper script for the demo workflow

## Commands

Fill from explicit JSON:

```bash
docx-template-fill examples/huashang_demo/template_spec.json examples/huashang_demo/fill_input.json --output examples/huashang_demo/output.docx --report examples/huashang_demo/render-report.json
```

Resolve student/course data first:

```bash
python examples/huashang_demo/resolve_and_fill.py HV-2026-017 "Digital Vital Sign Observation" "Clinical Practice Design" --output examples/huashang_demo/output.docx
```

Verify output:

```bash
docx-template-verify examples/huashang_demo/template_spec.json --output-docx examples/huashang_demo/output.docx --render-report examples/huashang_demo/render-report.json
```
