from __future__ import annotations

from pathlib import Path

from docx_template_fill import (
    fill_template,
    load_json,
    load_template_spec,
    verify_rendered_output,
)


ROOT = Path(__file__).resolve().parents[1]


def test_minimal_demo_fill_and_verify(tmp_path: Path) -> None:
    spec = load_template_spec(ROOT / "examples" / "minimal_demo" / "template_spec.json")
    fill_input = load_json(ROOT / "examples" / "minimal_demo" / "fill_input.json")
    output_path = tmp_path / "minimal-output.docx"

    report = fill_template(spec=spec, fill_input=fill_input, output_path=output_path)
    verification = verify_rendered_output(
        spec=spec,
        output_path=output_path,
        render_report=report,
    )

    assert output_path.exists()
    assert not verification["errors"]


def test_huashang_demo_fill_and_verify(tmp_path: Path) -> None:
    spec = load_template_spec(ROOT / "examples" / "huashang_demo" / "template_spec.json")
    fill_input = load_json(ROOT / "examples" / "huashang_demo" / "fill_input.json")
    output_path = tmp_path / "huashang-output.docx"

    report = fill_template(spec=spec, fill_input=fill_input, output_path=output_path)
    verification = verify_rendered_output(
        spec=spec,
        output_path=output_path,
        render_report=report,
    )

    assert output_path.exists()
    assert not verification["errors"]
