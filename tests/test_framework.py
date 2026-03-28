from __future__ import annotations

import json
from pathlib import Path

import pytest

from docx_template_fill import load_template_spec, verify_spec
from docx_template_fill.framework import DocxWorkspace, load_json


def build_unpacked_doc(root: Path) -> Path:
    work = root / "unpacked"
    word_dir = work / "word"
    word_dir.mkdir(parents=True)
    xml = """<?xml version="1.0" encoding="UTF-8"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
            xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">
  <w:body>
    <w:p w14:paraId="11111111" w14:textId="11111112"><w:r><w:t>Direct Para</w:t></w:r></w:p>
    <w:p w14:paraId="22222222" w14:textId="22222223"><w:r><w:t>Anchor Label</w:t></w:r></w:p>
    <w:p w14:paraId="33333333" w14:textId="33333334"><w:r><w:t>Anchor Value</w:t></w:r></w:p>
    <w:p w14:paraId="44444444" w14:textId="44444445"><w:bookmarkStart w:id="0" w:name="field_bookmark"/><w:r><w:t>Bookmarked Value</w:t></w:r><w:bookmarkEnd w:id="0"/></w:p>
    <w:sdt>
      <w:sdtPr><w:tag w:val="demo-control"/></w:sdtPr>
      <w:sdtContent>
        <w:p w14:paraId="55555555" w14:textId="55555556"><w:r><w:t>Structured Value</w:t></w:r></w:p>
      </w:sdtContent>
    </w:sdt>
    <w:sectPr/>
  </w:body>
</w:document>
"""
    (word_dir / "document.xml").write_text(xml, encoding="utf-8")
    return work


def test_load_json_supports_utf8_bom(tmp_path: Path) -> None:
    path = tmp_path / "bom.json"
    path.write_text('{"hello":"world"}', encoding="utf-8-sig")
    assert load_json(path) == {"hello": "world"}


def test_all_locator_types_can_resolve(tmp_path: Path) -> None:
    unpacked = build_unpacked_doc(tmp_path)
    workspace = DocxWorkspace(unpacked)
    try:
        assert workspace.resolve_locator("paraId", {"para_id": "11111111"}).paragraphs
        assert workspace.resolve_locator(
            "text_anchor", {"text": "Anchor Label", "target": "next_paragraph"}
        ).paragraphs
        assert workspace.resolve_locator(
            "bookmark", {"name": "field_bookmark"}
        ).paragraphs
        assert workspace.resolve_locator(
            "content_control", {"tag": "demo-control"}
        ).paragraphs
        assert workspace.resolve_locator(
            "xpath", {"path": ".//w:p[@w14:paraId='11111111']"}
        ).paragraphs
    finally:
        workspace.cleanup()


def test_verify_spec_reports_missing_locator(tmp_path: Path) -> None:
    spec_path = Path(__file__).resolve().parents[1] / "examples" / "minimal_demo" / "template_spec.json"
    spec = load_template_spec(spec_path)
    broken = json.loads(json.dumps(spec))
    broken["_spec_dir"] = spec["_spec_dir"]
    broken["_spec_path"] = spec["_spec_path"]
    for field in broken["fields"]:
        if field["key"] == "notes":
            field["locator"] = {}
            break
    result = verify_spec(broken)
    assert any("notes" in error for error in result["errors"])
