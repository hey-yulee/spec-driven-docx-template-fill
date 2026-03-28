#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Generate fully fictional DOCX assets for the public demos."""

from __future__ import annotations

from datetime import datetime, timezone
from pathlib import Path
from xml.sax.saxutils import escape
from zipfile import ZipFile, ZIP_DEFLATED


ROOT = Path(__file__).resolve().parents[1]


def text_id_from_para_id(para_id: str) -> str:
    return f"{(int(para_id, 16) ^ 0x77777777) & 0x7FFFFFFF:08X}"


def rpr(*, font: str = "Aptos", size: int = 22, bold: bool = False) -> str:
    bold_xml = "<w:b/>" if bold else ""
    return (
        "<w:rPr>"
        f'<w:rFonts w:ascii="{escape(font)}" w:eastAsia="{escape(font)}" w:hAnsi="{escape(font)}"/>'
        f"{bold_xml}"
        f'<w:sz w:val="{size}"/><w:szCs w:val="{size}"/>'
        "</w:rPr>"
    )


def ppr(
    *,
    align: str | None = None,
    first_line: int | None = None,
    spacing_line: int | None = None,
    bold: bool = False,
    font: str = "Aptos",
    size: int = 22,
) -> str:
    parts = ["<w:pPr>"]
    if align:
        parts.append(f'<w:jc w:val="{align}"/>')
    if first_line is not None:
        parts.append(f'<w:ind w:firstLine="{first_line}"/>')
    if spacing_line is not None:
        parts.append(f'<w:spacing w:line="{spacing_line}" w:lineRule="auto"/>')
    parts.append(rpr(font=font, size=size, bold=bold))
    parts.append("</w:pPr>")
    return "".join(parts)


def paragraph(
    para_id: str,
    text: str = "",
    *,
    align: str | None = None,
    first_line: int | None = None,
    spacing_line: int | None = None,
    bold: bool = False,
    font: str = "Aptos",
    size: int = 22,
) -> str:
    runs = []
    for idx, line in enumerate(text.split("\n")):
        if idx > 0:
            runs.append(f"<w:r>{rpr(font=font, size=size, bold=bold)}<w:br/></w:r>")
        xml_space = ' xml:space="preserve"' if (
            line.startswith(" ") or line.endswith(" ") or line == ""
        ) else ""
        runs.append(
            "<w:r>"
            f"{rpr(font=font, size=size, bold=bold)}"
            f"<w:t{xml_space}>{escape(line)}</w:t>"
            "</w:r>"
        )
    if not runs:
        runs.append(f"<w:r>{rpr(font=font, size=size, bold=bold)}<w:t></w:t></w:r>")
    return (
        f'<w:p w14:paraId="{para_id}" w14:textId="{text_id_from_para_id(para_id)}">'
        f"{ppr(align=align, first_line=first_line, spacing_line=spacing_line, bold=bold, font=font, size=size)}"
        f"{''.join(runs)}"
        "</w:p>"
    )


def cell(paragraphs: list[str], *, width: int = 4500) -> str:
    return (
        "<w:tc>"
        f'<w:tcPr><w:tcW w:w="{width}" w:type="dxa"/></w:tcPr>'
        f"{''.join(paragraphs)}"
        "</w:tc>"
    )


def table(rows: list[list[str]], widths: list[int]) -> str:
    grid = "".join(f'<w:gridCol w:w="{width}"/>' for width in widths)
    row_xml = []
    for row in rows:
        cells = [cell([paragraph_xml], width=widths[index]) for index, paragraph_xml in enumerate(row)]
        row_xml.append("<w:tr>" + "".join(cells) + "</w:tr>")
    return (
        "<w:tbl>"
        "<w:tblPr>"
        '<w:tblW w:w="0" w:type="auto"/>'
        "<w:tblBorders>"
        '<w:top w:val="single" w:sz="4" w:color="auto"/>'
        '<w:left w:val="single" w:sz="4" w:color="auto"/>'
        '<w:bottom w:val="single" w:sz="4" w:color="auto"/>'
        '<w:right w:val="single" w:sz="4" w:color="auto"/>'
        '<w:insideH w:val="single" w:sz="4" w:color="auto"/>'
        '<w:insideV w:val="single" w:sz="4" w:color="auto"/>'
        "</w:tblBorders>"
        "</w:tblPr>"
        f"<w:tblGrid>{grid}</w:tblGrid>"
        f"{''.join(row_xml)}"
        "</w:tbl>"
    )


def document_xml(blocks: list[str]) -> str:
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:document xmlns:wpc="http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas" '
        'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" '
        'xmlns:o="urn:schemas-microsoft-com:office:office" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" '
        'xmlns:v="urn:schemas-microsoft-com:vml" '
        'xmlns:wp14="http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing" '
        'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
        'xmlns:w10="urn:schemas-microsoft-com:office:word" '
        'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
        'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" '
        'xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" '
        'mc:Ignorable="w14 w15">'
        "<w:body>"
        f"{''.join(blocks)}"
        '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>'
        "</w:body>"
        "</w:document>"
    )


def styles_xml() -> str:
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>'
        "</w:styles>"
    )


def content_types_xml() -> str:
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
        '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
        '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>'
        '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>'
        "</Types>"
    )


def rels_xml() -> str:
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>'
        '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>'
        "</Relationships>"
    )


def document_rels_xml() -> str:
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>'
    )


def core_xml(title: str) -> str:
    created = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
        'xmlns:dc="http://purl.org/dc/elements/1.1/" '
        'xmlns:dcterms="http://purl.org/dc/terms/" '
        'xmlns:dcmitype="http://purl.org/dc/dcmitype/" '
        'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
        f"<dc:title>{escape(title)}</dc:title>"
        "<dc:creator>spec-driven-docx-template-fill</dc:creator>"
        "<cp:lastModifiedBy>spec-driven-docx-template-fill</cp:lastModifiedBy>"
        f'<dcterms:created xsi:type="dcterms:W3CDTF">{created}</dcterms:created>'
        f'<dcterms:modified xsi:type="dcterms:W3CDTF">{created}</dcterms:modified>'
        "</cp:coreProperties>"
    )


def app_xml() -> str:
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" '
        'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">'
        "<Application>spec-driven-docx-template-fill</Application>"
        "</Properties>"
    )


def pack_docx(output_path: Path, document_body: list[str], title: str) -> None:
    output_path.parent.mkdir(parents=True, exist_ok=True)
    with ZipFile(output_path, "w", ZIP_DEFLATED) as archive:
        archive.writestr("[Content_Types].xml", content_types_xml())
        archive.writestr("_rels/.rels", rels_xml())
        archive.writestr("docProps/core.xml", core_xml(title))
        archive.writestr("docProps/app.xml", app_xml())
        archive.writestr("word/document.xml", document_xml(document_body))
        archive.writestr("word/styles.xml", styles_xml())
        archive.writestr("word/_rels/document.xml.rels", document_rels_xml())


def build_minimal_docs() -> None:
    template_blocks = [
        paragraph("0A000001", "Demo Intake Form", align="center", bold=True, size=30),
        paragraph("0A000010", "Project Name", bold=True, size=24),
        paragraph("0A000011", "", size=22),
        paragraph("0A000020", "Owner", bold=True, size=24),
        paragraph("0A000021", "", size=22),
        paragraph("0A000030", "Notes", bold=True, size=24),
        paragraph("0A000031", "", first_line=420, spacing_line=360, size=22),
    ]
    reference_blocks = [
        paragraph("0A000001", "Demo Intake Form", align="center", bold=True, size=30),
        paragraph("0A000010", "Project Name", bold=True, size=24),
        paragraph("0A000011", "Community Garden Rollout", size=22),
        paragraph("0A000020", "Owner", bold=True, size=24),
        paragraph("0A000021", "Ava Chen", size=22),
        paragraph("0A000030", "Notes", bold=True, size=24),
        paragraph("0A000131", "The pilot covers two neighborhoods and one volunteer team.", first_line=420, spacing_line=360, size=22),
        paragraph("0A000132", "Success depends on preserving the original form layout while changing only the content.", first_line=420, spacing_line=360, size=22),
    ]

    base = ROOT / "examples" / "minimal_demo" / "assets"
    pack_docx(base / "template.docx", template_blocks, "Demo Intake Form")
    pack_docx(base / "reference.docx", reference_blocks, "Demo Intake Form")


def build_huashang_style_docs() -> None:
    title = paragraph("1A000001", "Harborview Applied College Training Report", align="center", bold=True, size=30)
    meta_table_template = table(
        [
            [
                paragraph("1A000010", "Experiment Name", bold=True, size=22),
                paragraph("1A000011", "", size=22),
                paragraph("1A000020", "Course", bold=True, size=22),
                paragraph("1A000021", "", size=22),
            ],
            [
                paragraph("1A000030", "Date", bold=True, size=22),
                paragraph("1A000031", "", size=22),
                paragraph("1A000080", "Group Members", bold=True, size=22),
                paragraph("1A000081", "", size=22),
            ],
        ],
        [1800, 2700, 1400, 2900],
    )
    meta_table_reference = table(
        [
            [
                paragraph("1A000010", "Experiment Name", bold=True, size=22),
                paragraph("1A000011", "Digital Vital Sign Observation", size=22),
                paragraph("1A000020", "Course", bold=True, size=22),
                paragraph("1A000021", "Clinical Practice Design", size=22),
            ],
            [
                paragraph("1A000030", "Date", bold=True, size=22),
                paragraph("1A000031", "2026-03-28", size=22),
                paragraph("1A000080", "Group Members", bold=True, size=22),
                paragraph("1A000081", "Mia Zhou, Leo Tang, Iris Shen", size=22),
            ],
        ],
        [1800, 2700, 1400, 2900],
    )

    student_table_template = table(
        [
            [
                paragraph("1A000040", "Student Name", bold=True, size=22),
                paragraph("1A000041", "", size=22),
                paragraph("1A000050", "Student ID", bold=True, size=22),
                paragraph("1A000051", "", size=22),
            ],
            [
                paragraph("1A000060", "Class", bold=True, size=22),
                paragraph("1A000061", "", size=22),
                paragraph("1A000070", "Instructor", bold=True, size=22),
                paragraph("1A000071", "", size=22),
            ],
        ],
        [1600, 2900, 1600, 2700],
    )
    student_table_reference = table(
        [
            [
                paragraph("1A000040", "Student Name", bold=True, size=22),
                paragraph("1A000041", "Mia Zhou", size=22),
                paragraph("1A000050", "Student ID", bold=True, size=22),
                paragraph("1A000051", "HV-2026-017", size=22),
            ],
            [
                paragraph("1A000060", "Class", bold=True, size=22),
                paragraph("1A000061", "Nursing Innovation Cohort 3", size=22),
                paragraph("1A000070", "Instructor", bold=True, size=22),
                paragraph("1A000071", "Prof. Adrian Lin", size=22),
            ],
        ],
        [1600, 2900, 1600, 2700],
    )

    long_section_template = [
        paragraph("1A000090", "I. Training Plan", bold=True, size=26),
        paragraph("1A0000A0", "Purpose", bold=True, size=24),
        paragraph("1A0000A1", "", first_line=420, spacing_line=360, size=22),
        paragraph("1A0000B0", "Location, Equipment, and Materials", bold=True, size=24),
        paragraph("1A0000B1", "", first_line=420, spacing_line=360, size=22),
        paragraph("1A0000C0", "Training Content", bold=True, size=24),
        paragraph("1A0000C1", "", first_line=420, spacing_line=360, size=22),
        paragraph("1A0000D0", "II. Summary and Reflection", bold=True, size=26),
        paragraph("1A0000D1", "Summary", bold=True, size=24),
        paragraph("1A0000D2", "", first_line=420, spacing_line=360, size=22),
        paragraph("1A0000E0", "Self Evaluation", bold=True, size=24),
        paragraph("1A0000E1", "", first_line=420, spacing_line=360, size=22),
        paragraph("1A0000F0", "Instructor Comment", bold=True, size=24),
        paragraph("1A0000F1", "", first_line=420, spacing_line=360, size=22),
    ]
    long_section_reference = [
        paragraph("1A000090", "I. Training Plan", bold=True, size=26),
        paragraph("1A0000A0", "Purpose", bold=True, size=24),
        paragraph("1A0001A1", "Understand how a pre-defined institution template can be filled from user intent.", first_line=420, spacing_line=360, size=22),
        paragraph("1A0001A2", "Practice preserving layout, table structure, and paragraph rhythm while updating only the content.", first_line=420, spacing_line=360, size=22),
        paragraph("1A0000B0", "Location, Equipment, and Materials", bold=True, size=24),
        paragraph("1A0001B1", "Location: Skills Simulation Lab 2", first_line=420, spacing_line=360, size=22),
        paragraph("1A0001B2", "Equipment: tablet monitor, pulse oximeter, digital thermometer, training checklist", first_line=420, spacing_line=360, size=22),
        paragraph("1A0001B3", "Materials: scenario cards, observation sheet, feedback notes", first_line=420, spacing_line=360, size=22),
        paragraph("1A0000C0", "Training Content", bold=True, size=24),
        paragraph("1A0001C1", "Principle: The report captures how students convert clinical observations into structured documentation.", first_line=420, spacing_line=360, size=22),
        paragraph("1A0001C2", "Steps: prepare equipment, observe indicators, log findings, compare results, and summarize key risks.", first_line=420, spacing_line=360, size=22),
        paragraph("1A0000D0", "II. Summary and Reflection", bold=True, size=26),
        paragraph("1A0000D1", "Summary", bold=True, size=24),
        paragraph("1A0001D2", "The exercise showed that template-based reporting can stay readable even when several fields are filled automatically.", first_line=420, spacing_line=360, size=22),
        paragraph("1A0001D3", "The main challenge was keeping long text aligned with the reference style rather than forcing one generic paragraph format.", first_line=420, spacing_line=360, size=22),
        paragraph("1A0000E0", "Self Evaluation", bold=True, size=24),
        paragraph("1A0001E1", "I completed the workflow carefully and checked each section against the expected structure.", first_line=420, spacing_line=360, size=22),
        paragraph("1A0001E2", "I still need to improve how I break long notes into clean paragraph groups for reviewers.", first_line=420, spacing_line=360, size=22),
        paragraph("1A0001E3", "This demo confirms that a school-style report can be automated without flattening the original layout.", first_line=420, spacing_line=360, size=22),
        paragraph("1A0000F0", "Instructor Comment", bold=True, size=24),
        paragraph("1A0000F1", "", first_line=420, spacing_line=360, size=22),
    ]

    template_blocks = [title, meta_table_template, student_table_template, *long_section_template]
    reference_blocks = [title, meta_table_reference, student_table_reference, *long_section_reference]

    base = ROOT / "examples" / "huashang_demo" / "assets"
    pack_docx(base / "template.docx", template_blocks, "Harborview Applied College Training Report")
    pack_docx(base / "reference.docx", reference_blocks, "Harborview Applied College Training Report")


def main() -> None:
    build_minimal_docs()
    build_huashang_style_docs()
    print("Demo assets generated.")


if __name__ == "__main__":
    main()
