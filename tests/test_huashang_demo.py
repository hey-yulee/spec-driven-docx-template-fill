from __future__ import annotations

from pathlib import Path

from docx_template_fill import fill_template, load_template_spec, verify_rendered_output

from examples.huashang_demo.resolver import resolve_fill_input


ROOT = Path(__file__).resolve().parents[1]


def test_huashang_demo_resolver_and_fill(tmp_path: Path) -> None:
    spec = load_template_spec(ROOT / "examples" / "huashang_demo" / "template_spec.json")
    fill_input = resolve_fill_input(
        identifier="HV-2026-017",
        experiment_name="Digital Vital Sign Observation",
        course_name="Clinical Practice Design",
        experiment_date="2026-03-28",
    )
    output_path = tmp_path / "resolved-output.docx"

    report = fill_template(spec=spec, fill_input=fill_input, output_path=output_path)
    verification = verify_rendered_output(
        spec=spec,
        output_path=output_path,
        render_report=report,
    )

    assert fill_input["teacher"] == "Prof. Adrian Lin"
    assert output_path.exists()
    assert not verification["errors"]
