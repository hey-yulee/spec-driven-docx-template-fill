#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Reusable DOCX template analysis, fill, and verification helpers."""

from __future__ import annotations

import importlib
import json
import re
import shutil
import tempfile
import zipfile
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Iterable
from xml.dom import Node, minidom
from xml.etree import ElementTree as ET


NAMESPACES = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "w14": "http://schemas.microsoft.com/office/word/2010/wordml",
    "w15": "http://schemas.microsoft.com/office/word/2012/wordml",
}

for prefix, uri in NAMESPACES.items():
    ET.register_namespace(prefix, uri)


class TemplateFrameworkError(RuntimeError):
    """Base exception for framework failures."""


class SpecValidationError(TemplateFrameworkError):
    """Raised when a template spec is invalid."""


class RenderError(TemplateFrameworkError):
    """Raised when filling a template fails."""


def _safe_text(value: Any) -> str:
    if value is None:
        return ""
    return str(value)


def _normalize_line_endings(value: str) -> str:
    return value.replace("\r\n", "\n").replace("\r", "\n")


def _normalize_compare_text(value: str) -> str:
    return re.sub(r"\s+", " ", _normalize_line_endings(value)).strip()


def _ensure_parent(path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)


def load_json(path: Path) -> Any:
    with path.open("r", encoding="utf-8-sig") as handle:
        return json.load(handle)


def save_json(path: Path, data: Any) -> None:
    _ensure_parent(path)
    with path.open("w", encoding="utf-8") as handle:
        json.dump(data, handle, ensure_ascii=False, indent=2)
        handle.write("\n")


def resolve_path(base_dir: Path, value: str | None) -> Path | None:
    if not value:
        return None
    path = Path(value)
    if not path.is_absolute():
        path = (base_dir / path).resolve()
    return path


def _generate_hex_id(existing_ids: set[str]) -> str:
    used = {value.upper() for value in existing_ids if value}
    candidate = 1
    if used:
        try:
            candidate = max(int(value, 16) for value in used) + 1
        except ValueError:
            candidate = 1

    while True:
        if candidate >= 0x80000000:
            candidate = 1
        value = f"{candidate:08X}"
        if value not in used:
            return value
        candidate += 1


def _split_value_into_paragraphs(
    multiline_mode: str, value: str, expected_count: int | None = None
) -> list[str]:
    text = _normalize_line_endings(_safe_text(value)).strip()
    if not text:
        return [""]

    if multiline_mode == "single_paragraph":
        return [text]

    if multiline_mode == "line_breaks":
        return [text]

    if multiline_mode != "paragraphs":
        raise RenderError(f"Unsupported multiline_mode: {multiline_mode}")

    blocks = [
        block.strip()
        for block in re.split(r"\n\s*\n", text)
        if block.strip()
    ]

    if len(blocks) == 1 and "\n" in text:
        blocks = [line.strip() for line in text.split("\n") if line.strip()]

    if not blocks:
        blocks = [text]

    if expected_count and len(blocks) == 1 and expected_count > 1:
        blocks = [line.strip() for line in text.split("\n") if line.strip()] or [text]

    return blocks


class SafeFormatDict(dict):
    """str.format_map helper that leaves unknown keys intact."""

    def __missing__(self, key: str) -> str:
        return "{" + key + "}"


def format_output_name(pattern: str, fill_input: dict[str, Any]) -> str:
    return pattern.format_map(SafeFormatDict(fill_input))


def _call_generator(
    generator: str,
    fill_input: dict[str, Any],
    field: dict[str, Any],
    context: dict[str, Any],
) -> Any:
    module_name, _, function_name = generator.partition(":")
    if not module_name or not function_name:
        raise RenderError(
            f"Invalid generator '{generator}'. Expected module:function format."
        )
    module = importlib.import_module(module_name)
    function = getattr(module, function_name)
    return function(fill_input=fill_input, field=field, context=context)


@dataclass
class ResolvedLocation:
    action: str
    paragraphs: list[Any] | None = None
    anchor: Any | None = None
    matched_by: str | None = None


class DocxWorkspace:
    """Loads a DOCX or unpacked directory into a temporary editable workspace."""

    def __init__(self, source: Path):
        self.source = source.resolve()
        self.temp_dir = Path(tempfile.mkdtemp(prefix="docx_tpl_"))
        self.work_dir = self.temp_dir / "work"

        if self.source.is_dir():
            shutil.copytree(self.source, self.work_dir)
        elif self.source.suffix.lower() == ".docx":
            self.work_dir.mkdir(parents=True, exist_ok=True)
            with zipfile.ZipFile(self.source) as archive:
                archive.extractall(self.work_dir)
        else:
            raise RenderError(f"Unsupported template source: {self.source}")

        self.document_xml_path = self.work_dir / "word" / "document.xml"
        if not self.document_xml_path.exists():
            raise RenderError(
                f"Template source is missing word/document.xml: {self.source}"
            )
        self.dom = minidom.parse(str(self.document_xml_path))

    def cleanup(self) -> None:
        if self.temp_dir.exists():
            shutil.rmtree(self.temp_dir)

    def __del__(self) -> None:
        try:
            self.cleanup()
        except Exception:
            pass

    def save_document_xml(self) -> None:
        xml_bytes = self.dom.toxml(encoding="utf-8")
        with self.document_xml_path.open("wb") as handle:
            handle.write(xml_bytes)

    def pack(self, output_path: Path) -> None:
        self.save_document_xml()
        _ensure_parent(output_path)
        if output_path.exists():
            output_path.unlink()
        with zipfile.ZipFile(output_path, "w", zipfile.ZIP_DEFLATED) as archive:
            for file_path in self.work_dir.rglob("*"):
                if file_path.is_file():
                    archive.write(file_path, file_path.relative_to(self.work_dir))

    def paragraphs(self) -> list[Any]:
        return [
            node
            for node in self.dom.getElementsByTagName("w:p")
            if node.nodeType == Node.ELEMENT_NODE
        ]

    @staticmethod
    def paragraph_text(paragraph: Any) -> str:
        texts = []
        for node in paragraph.getElementsByTagName("w:t"):
            if node.firstChild:
                texts.append(node.firstChild.data)
        return "".join(texts)

    @staticmethod
    def _element_children(node: Any, tag_name: str | None = None) -> list[Any]:
        children = [
            child for child in node.childNodes if child.nodeType == Node.ELEMENT_NODE
        ]
        if tag_name:
            children = [child for child in children if child.tagName == tag_name]
        return children

    @classmethod
    def _first_direct_child(cls, node: Any, tag_name: str) -> Any | None:
        matches = cls._element_children(node, tag_name)
        return matches[0] if matches else None

    @staticmethod
    def _paragraph_for_node(node: Any) -> Any | None:
        current = node
        while current is not None:
            if (
                current.nodeType == Node.ELEMENT_NODE
                and getattr(current, "tagName", None) == "w:p"
            ):
                return current
            current = current.parentNode
        return None

    @staticmethod
    def _get_attr(node: Any, attr_name: str) -> str:
        if node.nodeType != Node.ELEMENT_NODE:
            return ""
        return node.getAttribute(attr_name)

    def all_para_ids(self) -> set[str]:
        return {
            self._get_attr(paragraph, "w14:paraId")
            for paragraph in self.paragraphs()
            if self._get_attr(paragraph, "w14:paraId")
        }

    def all_text_ids(self) -> set[str]:
        return {
            self._get_attr(paragraph, "w14:textId")
            for paragraph in self.paragraphs()
            if self._get_attr(paragraph, "w14:textId")
        }

    def find_paragraph_by_para_id(self, para_id: str) -> Any | None:
        for paragraph in self.paragraphs():
            if self._get_attr(paragraph, "w14:paraId") == para_id:
                return paragraph
        return None

    def find_paragraphs_by_para_ids(self, para_ids: Iterable[str]) -> list[Any]:
        matches = []
        for para_id in para_ids:
            paragraph = self.find_paragraph_by_para_id(para_id)
            if not paragraph:
                return []
            matches.append(paragraph)
        return matches

    def find_paragraph_by_text(self, text: str, match: str = "contains") -> Any | None:
        target = _normalize_compare_text(text)
        for paragraph in self.paragraphs():
            content = _normalize_compare_text(self.paragraph_text(paragraph))
            if match == "exact" and content == target:
                return paragraph
            if match == "contains" and target and target in content:
                return paragraph
            if match == "regex" and re.search(text, content):
                return paragraph
        return None

    def _next_paragraph(self, paragraph: Any) -> Any | None:
        paragraphs = self.paragraphs()
        for index, candidate in enumerate(paragraphs):
            if candidate is paragraph:
                if index + 1 < len(paragraphs):
                    return paragraphs[index + 1]
                return None
        return None

    def resolve_text_anchor(self, locator: dict[str, Any]) -> ResolvedLocation | None:
        anchor_text = locator.get("text") or locator.get("anchor_text")
        if not anchor_text:
            return None
        match = locator.get("match", "contains")
        anchor = self.find_paragraph_by_text(anchor_text, match=match)
        if not anchor:
            return None

        target = locator.get("target", "self")
        if target == "self":
            return ResolvedLocation(
                action="replace", paragraphs=[anchor], matched_by="text_anchor:self"
            )
        if target == "next_paragraph":
            next_paragraph = self._next_paragraph(anchor)
            if next_paragraph:
                return ResolvedLocation(
                    action="replace",
                    paragraphs=[next_paragraph],
                    matched_by="text_anchor:next_paragraph",
                )
            return None
        if target == "after":
            return ResolvedLocation(
                action="insert_after",
                anchor=anchor,
                matched_by="text_anchor:after",
            )
        return None

    def resolve_bookmark(self, locator: dict[str, Any]) -> ResolvedLocation | None:
        bookmark_name = locator.get("name")
        if not bookmark_name:
            return None
        for bookmark in self.dom.getElementsByTagName("w:bookmarkStart"):
            if bookmark.getAttribute("w:name") != bookmark_name:
                continue
            paragraph = self._paragraph_for_node(bookmark)
            if paragraph:
                return ResolvedLocation(
                    action="replace",
                    paragraphs=[paragraph],
                    matched_by="bookmark",
                )
        return None

    def resolve_content_control(self, locator: dict[str, Any]) -> ResolvedLocation | None:
        desired_tag = locator.get("tag")
        desired_alias = locator.get("alias")
        for sdt in self.dom.getElementsByTagName("w:sdt"):
            sdt_pr = self._first_direct_child(sdt, "w:sdtPr")
            if not sdt_pr:
                continue
            tag_match = True
            alias_match = True
            if desired_tag:
                tag_node = self._first_direct_child(sdt_pr, "w:tag")
                tag_match = bool(tag_node and tag_node.getAttribute("w:val") == desired_tag)
            if desired_alias:
                alias_node = self._first_direct_child(sdt_pr, "w:alias")
                alias_match = bool(
                    alias_node and alias_node.getAttribute("w:val") == desired_alias
                )
            if not (tag_match and alias_match):
                continue
            content = self._first_direct_child(sdt, "w:sdtContent")
            if not content:
                continue
            paragraph = None
            for child in self._element_children(content):
                if child.tagName == "w:p":
                    paragraph = child
                    break
            if paragraph:
                return ResolvedLocation(
                    action="replace",
                    paragraphs=[paragraph],
                    matched_by="content_control",
                )
        return None

    def resolve_xpath(self, locator: dict[str, Any]) -> ResolvedLocation | None:
        path = locator.get("path")
        if not path:
            return None
        tree = ET.fromstring(self.dom.toxml())
        matches = tree.findall(path, NAMESPACES)
        para_ids = []
        for match in matches:
            if match.tag == f"{{{NAMESPACES['w']}}}p":
                para_id = match.attrib.get(f"{{{NAMESPACES['w14']}}}paraId")
                if para_id:
                    para_ids.append(para_id)
        if not para_ids:
            return None
        paragraphs = self.find_paragraphs_by_para_ids(para_ids)
        if not paragraphs:
            return None
        return ResolvedLocation(action="replace", paragraphs=paragraphs, matched_by="xpath")

    def resolve_locator(
        self, locator_type: str, locator: dict[str, Any]
    ) -> ResolvedLocation | None:
        if locator_type == "paraId":
            para_ids = (
                locator.get("para_ids")
                or locator.get("template_para_ids")
                or locator.get("current_para_ids")
                or locator.get("reference_para_ids")
            )
            if locator.get("para_id"):
                para_ids = [locator["para_id"]]
            if para_ids:
                paragraphs = self.find_paragraphs_by_para_ids(para_ids)
                if paragraphs:
                    return ResolvedLocation(
                        action="replace",
                        paragraphs=paragraphs,
                        matched_by=f"paraId:{','.join(para_ids)}",
                    )
            return None
        if locator_type == "text_anchor":
            return self.resolve_text_anchor(locator)
        if locator_type == "bookmark":
            return self.resolve_bookmark(locator)
        if locator_type == "content_control":
            return self.resolve_content_control(locator)
        if locator_type == "xpath":
            return self.resolve_xpath(locator)
        raise RenderError(f"Unsupported locator_type: {locator_type}")

    def resolve_field_location(self, field: dict[str, Any]) -> ResolvedLocation | None:
        locator = field.get("locator", {})
        locator_type = field.get("locator_type")
        if not locator_type:
            raise RenderError(f"Field '{field.get('key')}' is missing locator_type")

        if locator_type == "paraId":
            for key in (
                "template_para_ids",
                "current_para_ids",
                "reference_para_ids",
                "para_ids",
            ):
                if locator.get(key):
                    result = self.resolve_locator(
                        "paraId", {"para_ids": locator.get(key)}
                    )
                    if result:
                        result.matched_by = key
                        return result
            if locator.get("para_id"):
                result = self.resolve_locator("paraId", {"para_id": locator["para_id"]})
                if result:
                    return result

        result = self.resolve_locator(locator_type, locator)
        if result:
            return result

        for fallback in locator.get("fallbacks", []):
            fallback_type = fallback.get("locator_type")
            if not fallback_type:
                continue
            result = self.resolve_locator(fallback_type, fallback)
            if result:
                result.matched_by = f"fallback:{fallback_type}"
                return result
        return None

    def paragraph_inventory(self) -> list[dict[str, Any]]:
        inventory = []
        for index, paragraph in enumerate(self.paragraphs()):
            inventory.append(
                {
                    "index": index,
                    "para_id": self._get_attr(paragraph, "w14:paraId"),
                    "text_id": self._get_attr(paragraph, "w14:textId"),
                    "text": self.paragraph_text(paragraph).strip(),
                    "parent_tag": getattr(paragraph.parentNode, "tagName", ""),
                }
            )
        return inventory

    def _clone_into_document(self, node: Any) -> Any:
        return self.dom.importNode(node, True)

    def _style_seed_from_paragraph(self, paragraph: Any) -> tuple[Any, Any | None]:
        cloned = self._clone_into_document(paragraph)
        direct_runs = self._element_children(cloned, "w:r")
        first_run_pr = None
        for run in direct_runs:
            run_pr = self._first_direct_child(run, "w:rPr")
            if run_pr is not None:
                first_run_pr = run_pr.cloneNode(True)
                break

        for child in list(cloned.childNodes):
            if child.nodeType != Node.ELEMENT_NODE:
                cloned.removeChild(child)
                continue
            if child.tagName != "w:pPr":
                cloned.removeChild(child)
        return cloned, first_run_pr

    def _append_text_run(self, paragraph: Any, text: str, run_pr: Any | None) -> None:
        run = self.dom.createElement("w:r")
        if run_pr is not None:
            run.appendChild(run_pr.cloneNode(True))
        text_node = self.dom.createElement("w:t")
        if text.startswith(" ") or text.endswith(" ") or not text:
            text_node.setAttribute("xml:space", "preserve")
        text_node.appendChild(self.dom.createTextNode(text))
        run.appendChild(text_node)
        paragraph.appendChild(run)

    def _append_break(self, paragraph: Any, run_pr: Any | None) -> None:
        run = self.dom.createElement("w:r")
        if run_pr is not None:
            run.appendChild(run_pr.cloneNode(True))
        run.appendChild(self.dom.createElement("w:br"))
        paragraph.appendChild(run)

    def build_paragraph_from_source(self, source_paragraph: Any, text: str) -> Any:
        paragraph, run_pr = self._style_seed_from_paragraph(source_paragraph)
        lines = _normalize_line_endings(text).split("\n")
        if not lines:
            lines = [""]
        for index, line in enumerate(lines):
            if index > 0:
                self._append_break(paragraph, run_pr)
            self._append_text_run(paragraph, line, run_pr)
        return paragraph

    def build_output_paragraphs(
        self,
        source_paragraphs: list[Any],
        paragraph_texts: list[str],
        preserve_para_ids: bool = True,
    ) -> list[Any]:
        if not source_paragraphs:
            raise RenderError("At least one source paragraph is required for rendering.")

        existing_para_ids = self.all_para_ids()
        existing_text_ids = self.all_text_ids()
        output = []
        for index, text in enumerate(paragraph_texts):
            source_paragraph = source_paragraphs[min(index, len(source_paragraphs) - 1)]
            paragraph = self.build_paragraph_from_source(source_paragraph, text)
            if not preserve_para_ids or index >= len(source_paragraphs):
                paragraph.setAttribute(
                    "w14:paraId", _generate_hex_id(existing_para_ids)
                )
                existing_para_ids.add(paragraph.getAttribute("w14:paraId"))
                paragraph.setAttribute(
                    "w14:textId", _generate_hex_id(existing_text_ids)
                )
                existing_text_ids.add(paragraph.getAttribute("w14:textId"))
            else:
                para_id = paragraph.getAttribute("w14:paraId")
                text_id = paragraph.getAttribute("w14:textId")
                if para_id:
                    existing_para_ids.add(para_id)
                if text_id:
                    existing_text_ids.add(text_id)
            output.append(paragraph)
        return output

    @staticmethod
    def _assert_same_parent(paragraphs: list[Any]) -> Any:
        parents = {id(paragraph.parentNode): paragraph.parentNode for paragraph in paragraphs}
        if len(parents) != 1:
            raise RenderError("Target paragraphs must share the same parent node.")
        return next(iter(parents.values()))

    def replace_paragraphs(self, old_paragraphs: list[Any], new_paragraphs: list[Any]) -> None:
        if not old_paragraphs:
            raise RenderError("replace_paragraphs requires at least one target paragraph.")
        parent = self._assert_same_parent(old_paragraphs)
        anchor = old_paragraphs[0]
        for paragraph in new_paragraphs:
            parent.insertBefore(paragraph, anchor)
        for paragraph in old_paragraphs:
            parent.removeChild(paragraph)

    def insert_after(self, anchor: Any, new_paragraphs: list[Any]) -> None:
        parent = anchor.parentNode
        next_sibling = anchor.nextSibling
        for paragraph in new_paragraphs:
            if next_sibling is None:
                parent.appendChild(paragraph)
            else:
                parent.insertBefore(paragraph, next_sibling)

    @staticmethod
    def paragraph_style_signature(paragraph: Any) -> dict[str, str]:
        p_pr = DocxWorkspace._first_direct_child(paragraph, "w:pPr")
        first_r_pr = None
        for run in DocxWorkspace._element_children(paragraph, "w:r"):
            first_r_pr = DocxWorkspace._first_direct_child(run, "w:rPr")
            if first_r_pr is not None:
                break
        return {
            "pPr": p_pr.toxml() if p_pr is not None else "",
            "rPr": first_r_pr.toxml() if first_r_pr is not None else "",
        }


def load_template_spec(spec_path: Path) -> dict[str, Any]:
    spec = load_json(spec_path)
    if not isinstance(spec, dict):
        raise SpecValidationError("Template spec must be a JSON object.")

    fields = spec.get("fields")
    if not isinstance(fields, list) or not fields:
        raise SpecValidationError("Template spec must include a non-empty fields list.")

    for key in ("template_source", "reference_source", "output_naming"):
        if not spec.get(key):
            raise SpecValidationError(f"Template spec is missing '{key}'.")

    spec = dict(spec)
    spec["_spec_path"] = str(spec_path.resolve())
    spec["_spec_dir"] = str(spec_path.resolve().parent)
    return spec


def _field_locator_ids(field: dict[str, Any], key: str) -> list[str]:
    locator = field.get("locator", {})
    value = locator.get(key)
    if not value:
        return []
    if isinstance(value, str):
        return [value]
    return list(value)


def analyze_template(
    *,
    template_source: Path,
    reference_source: Path | None = None,
    spec: dict[str, Any] | None = None,
) -> dict[str, Any]:
    template_ws = DocxWorkspace(template_source)
    reference_ws = DocxWorkspace(reference_source) if reference_source else None
    try:
        result = {
            "template_source": str(template_source),
            "reference_source": str(reference_source) if reference_source else None,
            "template": {"paragraphs": template_ws.paragraph_inventory()},
        }

        if reference_ws:
            template_ids = {
                row["para_id"]: row for row in result["template"]["paragraphs"] if row["para_id"]
            }
            reference_inventory = reference_ws.paragraph_inventory()
            reference_ids = {row["para_id"]: row for row in reference_inventory if row["para_id"]}

            inserted = [
                row for para_id, row in reference_ids.items() if para_id not in template_ids
            ]
            changed = []
            for para_id, row in reference_ids.items():
                if para_id not in template_ids:
                    continue
                if _normalize_compare_text(row["text"]) != _normalize_compare_text(
                    template_ids[para_id]["text"]
                ):
                    changed.append(
                        {
                            "para_id": para_id,
                            "template_text": template_ids[para_id]["text"],
                            "reference_text": row["text"],
                        }
                    )

            result["reference"] = {"paragraphs": reference_inventory}
            result["diff"] = {
                "inserted_reference_paragraphs": inserted,
                "changed_shared_paragraphs": changed,
            }

        if spec:
            field_analysis = []
            read_only_fields = set(spec.get("read_only_fields", []))
            for field in spec["fields"]:
                field_info = {
                    "key": field.get("key"),
                    "label": field.get("label"),
                    "required": bool(field.get("required")),
                    "read_only": field.get("key") in read_only_fields,
                    "style_strategy": field.get("style_strategy"),
                    "multiline_mode": field.get("multiline_mode"),
                    "template_para_ids": _field_locator_ids(field, "template_para_ids"),
                    "reference_para_ids": _field_locator_ids(field, "reference_para_ids"),
                }
                template_matches = template_ws.resolve_field_location(field)
                field_info["template_location"] = {
                    "resolved": bool(template_matches),
                    "matched_by": template_matches.matched_by if template_matches else None,
                }
                if template_matches and template_matches.paragraphs:
                    field_info["template_texts"] = [
                        template_ws.paragraph_text(paragraph).strip()
                        for paragraph in template_matches.paragraphs
                    ]
                if reference_ws:
                    reference_matches = reference_ws.resolve_field_location(field)
                    field_info["reference_location"] = {
                        "resolved": bool(reference_matches),
                        "matched_by": reference_matches.matched_by if reference_matches else None,
                    }
                    if reference_matches and reference_matches.paragraphs:
                        field_info["reference_texts"] = [
                            reference_ws.paragraph_text(paragraph).strip()
                            for paragraph in reference_matches.paragraphs
                        ]
                field_analysis.append(field_info)
            result["fields"] = field_analysis

        return result
    finally:
        template_ws.cleanup()
        if reference_ws:
            reference_ws.cleanup()


def verify_spec(spec: dict[str, Any]) -> dict[str, Any]:
    spec_dir = Path(spec["_spec_dir"])
    template_source = resolve_path(spec_dir, spec["template_source"])
    reference_source = resolve_path(spec_dir, spec["reference_source"])
    if template_source is None or not template_source.exists():
        raise SpecValidationError(f"Missing template_source: {spec['template_source']}")
    if reference_source is None or not reference_source.exists():
        raise SpecValidationError(f"Missing reference_source: {spec['reference_source']}")

    analysis = analyze_template(
        template_source=template_source,
        reference_source=reference_source,
        spec=spec,
    )

    errors = []
    warnings = []
    for field_info in analysis.get("fields", []):
        key = field_info["key"]
        if not field_info["template_location"]["resolved"]:
            errors.append(f"Field '{key}' could not be resolved in template_source.")
        if field_info.get("reference_para_ids") and not field_info.get("reference_location", {}).get(
            "resolved"
        ):
            errors.append(f"Field '{key}' could not be resolved in reference_source.")

    long_fields = [
        field["key"]
        for field in spec["fields"]
        if field.get("style_strategy") == "clone_reference_paragraphs"
    ]
    if long_fields and not spec.get("reference_source"):
        errors.append("reference_source is required when clone_reference_paragraphs is used.")

    return {
        "analysis": analysis,
        "errors": errors,
        "warnings": warnings,
    }


def _style_source_paragraphs(
    field: dict[str, Any],
    target_ws: DocxWorkspace,
    reference_ws: DocxWorkspace,
    location: ResolvedLocation | None,
) -> list[Any]:
    strategy = field.get("style_strategy")
    if strategy == "clone_target_paragraph":
        if location and location.paragraphs:
            return location.paragraphs
        target_ids = _field_locator_ids(field, "template_para_ids")
        source_paragraphs = target_ws.find_paragraphs_by_para_ids(target_ids)
        if source_paragraphs:
            return source_paragraphs
    elif strategy == "clone_reference_paragraphs":
        reference_ids = _field_locator_ids(field, "reference_para_ids")
        source_paragraphs = reference_ws.find_paragraphs_by_para_ids(reference_ids)
        if source_paragraphs:
            return source_paragraphs
    raise RenderError(
        f"Unable to find style source paragraphs for field '{field.get('key')}'."
    )


def fill_template(
    *,
    spec: dict[str, Any],
    fill_input: dict[str, Any],
    output_path: Path | None = None,
    template_override: Path | None = None,
    reference_override: Path | None = None,
    allow_read_only: bool = False,
) -> dict[str, Any]:
    spec_dir = Path(spec["_spec_dir"])
    template_source = template_override or resolve_path(spec_dir, spec["template_source"])
    reference_source = reference_override or resolve_path(spec_dir, spec["reference_source"])
    if template_source is None or reference_source is None:
        raise RenderError("Template spec paths could not be resolved.")

    verification = verify_spec(spec)
    if verification["errors"]:
        raise SpecValidationError("\n".join(verification["errors"]))

    target_ws = DocxWorkspace(template_source)
    reference_ws = DocxWorkspace(reference_source)
    read_only_fields = set(spec.get("read_only_fields", []))

    render_report = {
        "spec_path": spec["_spec_path"],
        "template_source": str(template_source),
        "reference_source": str(reference_source),
        "output_path": None,
        "fields": [],
    }

    try:
        context = {
            "spec": spec,
            "template_source": template_source,
            "reference_source": reference_source,
            "spec_dir": spec_dir,
        }
        working_input = dict(fill_input)

        for field in spec["fields"]:
            key = field["key"]
            report_entry = {
                "key": key,
                "status": "skipped",
                "read_only": key in read_only_fields,
            }

            value = working_input.get(key)
            if value in (None, "") and field.get("generator"):
                value = _call_generator(field["generator"], working_input, field, context)
                if value not in (None, ""):
                    working_input[key] = value

            if key in read_only_fields and not allow_read_only:
                render_report["fields"].append(report_entry)
                continue

            if value in (None, ""):
                if field.get("required"):
                    raise RenderError(f"Missing required field: {key}")
                render_report["fields"].append(report_entry)
                continue

            location = target_ws.resolve_field_location(field)
            if not location:
                raise RenderError(f"Unable to locate field '{key}' in the target template.")

            source_paragraphs = _style_source_paragraphs(field, target_ws, reference_ws, location)
            split_value = _split_value_into_paragraphs(
                field.get("multiline_mode", "single_paragraph"),
                _safe_text(value),
                expected_count=len(source_paragraphs),
            )
            preserve_ids = len(split_value) <= len(source_paragraphs)
            new_paragraphs = target_ws.build_output_paragraphs(
                source_paragraphs,
                split_value,
                preserve_para_ids=preserve_ids,
            )

            if location.action == "replace":
                target_ws.replace_paragraphs(location.paragraphs or [], new_paragraphs)
            elif location.action == "insert_after":
                if location.anchor is None:
                    raise RenderError(f"Field '{key}' resolved to insert_after without anchor.")
                target_ws.insert_after(location.anchor, new_paragraphs)
            else:
                raise RenderError(f"Unsupported render action '{location.action}' for field '{key}'.")

            report_entry.update(
                {
                    "status": "filled",
                    "matched_by": location.matched_by,
                    "input_value": _safe_text(value),
                    "rendered_paragraphs": split_value,
                    "output_para_ids": [
                        target_ws._get_attr(paragraph, "w14:paraId")
                        for paragraph in new_paragraphs
                    ],
                    "style_source_para_ids": [
                        target_ws._get_attr(paragraph, "w14:paraId")
                        if paragraph.ownerDocument is target_ws.dom
                        else reference_ws._get_attr(paragraph, "w14:paraId")
                        for paragraph in source_paragraphs
                    ],
                    "style_signatures": [
                        DocxWorkspace.paragraph_style_signature(paragraph)
                        for paragraph in source_paragraphs
                    ],
                }
            )
            render_report["fields"].append(report_entry)

        resolved_output = output_path
        if resolved_output is None:
            output_name = format_output_name(spec["output_naming"], working_input)
            resolved_output = (Path.cwd() / output_name).resolve()
        target_ws.pack(resolved_output)
        render_report["output_path"] = str(resolved_output)
        render_report["fill_input"] = working_input
        return render_report
    finally:
        target_ws.cleanup()
        reference_ws.cleanup()


def verify_rendered_output(
    *,
    spec: dict[str, Any],
    output_path: Path,
    render_report: dict[str, Any] | None = None,
    fill_input: dict[str, Any] | None = None,
) -> dict[str, Any]:
    if not output_path.exists():
        raise RenderError(f"Output path does not exist: {output_path}")

    spec_dir = Path(spec["_spec_dir"])
    reference_source = resolve_path(spec_dir, spec["reference_source"])
    if reference_source is None:
        raise RenderError("reference_source is required for verification.")

    output_ws = DocxWorkspace(output_path)
    reference_ws = DocxWorkspace(reference_source)
    try:
        errors = []
        warnings = []
        checks = []

        if render_report:
            for field_report in render_report.get("fields", []):
                if field_report.get("status") != "filled":
                    continue
                key = field_report["key"]
                actual_paragraphs = output_ws.find_paragraphs_by_para_ids(
                    field_report["output_para_ids"]
                )
                if len(actual_paragraphs) != len(field_report["output_para_ids"]):
                    errors.append(
                        f"Field '{key}' is missing rendered paragraphs in output."
                    )
                    continue

                expected_texts = field_report["rendered_paragraphs"]
                actual_texts = [
                    output_ws.paragraph_text(paragraph).strip()
                    for paragraph in actual_paragraphs
                ]
                if [
                    _normalize_compare_text(text) for text in actual_texts
                ] != [
                    _normalize_compare_text(text) for text in expected_texts
                ]:
                    errors.append(
                        f"Field '{key}' text mismatch. Expected {expected_texts}, got {actual_texts}."
                    )

                style_signatures = field_report.get("style_signatures", [])
                for index, paragraph in enumerate(actual_paragraphs):
                    expected_signature = style_signatures[min(index, len(style_signatures) - 1)]
                    actual_signature = DocxWorkspace.paragraph_style_signature(paragraph)
                    if actual_signature != expected_signature:
                        errors.append(
                            f"Field '{key}' style drift detected at paragraph {index + 1}."
                        )
                        break

                checks.append({"field": key, "status": "ok"})

        if fill_input and not render_report:
            for field in spec["fields"]:
                key = field["key"]
                if key not in fill_input or fill_input[key] in (None, ""):
                    continue
                paragraphs = output_ws.resolve_field_location(field)
                if not paragraphs or not paragraphs.paragraphs:
                    errors.append(f"Field '{key}' could not be located in output.")
                    continue
                actual = "\n".join(
                    output_ws.paragraph_text(paragraph).strip()
                    for paragraph in paragraphs.paragraphs
                )
                expected_parts = _split_value_into_paragraphs(
                    field.get("multiline_mode", "single_paragraph"),
                    _safe_text(fill_input[key]),
                )
                expected = "\n".join(expected_parts)
                if _normalize_compare_text(actual) != _normalize_compare_text(expected):
                    errors.append(f"Field '{key}' text mismatch in output.")
                checks.append({"field": key, "status": "ok"})

        return {
            "output_path": str(output_path),
            "errors": errors,
            "warnings": warnings,
            "checks": checks,
        }
    finally:
        output_ws.cleanup()
        reference_ws.cleanup()
