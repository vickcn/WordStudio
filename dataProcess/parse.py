#!/usr/bin/env python3
# -*- coding: utf-8 -*-
from __future__ import annotations

import argparse
import copy
import json
import posixpath
import zipfile
from pathlib import Path
from typing import Any, Optional
from xml.etree import ElementTree as ET

from docx import Document


NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "pic": "http://schemas.openxmlformats.org/drawingml/2006/picture",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "v": "urn:schemas-microsoft-com:vml",
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "wp": "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
    "wps": "http://schemas.microsoft.com/office/word/2010/wordprocessingShape",
}
EMU_PER_INCH = 914400
ML_HOME_PREFIX = "C:\\ML_HOME\\"
ML_HOME_UNC_PREFIX = r"\\10.1.3.127\ml_home\\"


if __package__ in {None, ""}:
    from docx_stdio import (
        get_core_properties_dict,
        iter_block_items,
        paragraph_to_dict,
        run_to_dict,
        safe_style_name,
    )
else:
    from .docx_stdio import (
        get_core_properties_dict,
        iter_block_items,
        paragraph_to_dict,
        run_to_dict,
        safe_style_name,
    )


def emu_to_inches(value: int | None) -> Optional[float]:
    if value is None:
        return None
    return round(int(value) / EMU_PER_INCH, 4)


def qn(prefix: str, tag: str) -> str:
    return "{%s}%s" % (NS[prefix], tag)


def xml_to_string(node: Any) -> str:
    return ET.tostring(node, encoding="unicode")


def first_child(node: Any, path: str) -> Any | None:
    return node.find(path, NS)


def child_text(node: Any, path: str) -> str | None:
    child = first_child(node, path)
    return child.text if child is not None else None


def on_off_value(node: Any, path: str) -> bool | None:
    child = first_child(node, path)
    if child is None:
        return None
    value = child.get(qn("w", "val"))
    return value not in {"0", "false", "False"}


def paragraph_properties_xml(paragraph: Any) -> str | None:
    p_pr = paragraph._p.pPr
    if p_pr is None:
        return None
    cloned = copy.deepcopy(p_pr)
    sect_pr = cloned.find(qn("w", "sectPr"))
    if sect_pr is not None:
        cloned.remove(sect_pr)
    return xml_to_string(cloned)


def resolve_ml_home_display_path(path: str) -> str:
    normalized = str(path)
    if normalized.startswith(ML_HOME_UNC_PREFIX):
        return ML_HOME_PREFIX + normalized[len(ML_HOME_UNC_PREFIX):].replace("/", "\\")
    return normalized


def read_rels(zf: zipfile.ZipFile, rels_path: str) -> dict[str, dict[str, str | None]]:
    rels: dict[str, dict[str, str | None]] = {}
    if rels_path not in zf.namelist():
        return rels
    root = ET.fromstring(zf.read(rels_path))
    for rel in root:
        rels[rel.get("Id", "")] = {
            "type": rel.get("Type"),
            "target": rel.get("Target"),
        }
    return rels


def resolve_zip_target(base_part: str, target: str) -> str:
    base_dir = posixpath.dirname(base_part)
    normalized = posixpath.normpath(posixpath.join(base_dir, target))
    return normalized.lstrip("/")


def export_zip_asset(
    zf: zipfile.ZipFile,
    zip_path: str | None,
    export_dir: Path | None,
    output_name: str,
) -> str | None:
    if not export_dir or not zip_path or zip_path not in zf.namelist():
        return None
    export_dir.mkdir(parents=True, exist_ok=True)
    out_file = export_dir / output_name
    if not out_file.exists():
        out_file.write_bytes(zf.read(zip_path))
    return str(out_file)


def parse_tab_stops(paragraph: Any) -> list[dict[str, Any]]:
    result: list[dict[str, Any]] = []
    tabs = paragraph._p.find("w:pPr/w:tabs", NS)
    if tabs is None:
        return result
    for idx, tab in enumerate(tabs.findall("w:tab", NS)):
        result.append(
            {
                "tab_index": idx,
                "position": int(tab.get(qn("w", "pos"), "0")),
                "alignment": tab.get(qn("w", "val")),
                "leader": tab.get(qn("w", "leader")),
            }
        )
    return result


def parse_section_columns(section: Any) -> dict[str, Any]:
    cols = section._sectPr.find("w:cols", NS)
    if cols is None:
        return {"count": 1}
    return {
        "count": int(cols.get(qn("w", "num"), "1")),
        "space": int(cols.get(qn("w", "space"), "0")) if cols.get(qn("w", "space")) else None,
        "separator": cols.get(qn("w", "sep")) in {"1", "true", "True"},
        "equal_width": cols.get(qn("w", "equalWidth")) not in {"0", "false", "False"},
        "raw_xml": xml_to_string(cols),
    }


def parse_story_paragraphs(paragraphs: list[Any]) -> list[dict[str, Any]]:
    items: list[dict[str, Any]] = []
    for idx, paragraph in enumerate(paragraphs):
        payload = paragraph_to_dict(paragraph, idx)
        p_pr_xml = paragraph_properties_xml(paragraph)
        if p_pr_xml:
            payload["paragraph_properties_xml"] = p_pr_xml
        payload["runs"] = parse_paragraph_runs(paragraph)
        items.append(payload)
    return items


def get_section_columns_count(sections: list[dict[str, Any]], section_index: int) -> int | None:
    if 0 <= section_index < len(sections):
        return sections[section_index].get("columns", {}).get("count")
    return None


def parse_rfonts(r_pr: Any | None) -> dict[str, str]:
    if r_pr is None:
        return {}
    r_fonts = r_pr.find(qn("w", "rFonts"))
    if r_fonts is None:
        return {}
    result: dict[str, str] = {}
    for attr in ("ascii", "eastAsia", "hAnsi", "cs", "hint", "asciiTheme", "eastAsiaTheme", "hAnsiTheme", "cstheme"):
        value = r_fonts.get(qn("w", attr))
        if value is not None:
            result[attr] = value
    return result


def parse_run_node(run_node: Any, index: int, hyperlink_id: str | None = None) -> dict[str, Any]:
    r_pr = run_node.find(qn("w", "rPr"))
    color = first_child(r_pr, qn("w", "color")) if r_pr is not None else None
    size = first_child(r_pr, qn("w", "sz")) if r_pr is not None else None
    size_cs = first_child(r_pr, qn("w", "szCs")) if r_pr is not None else None
    style = first_child(r_pr, qn("w", "rStyle")) if r_pr is not None else None
    underline = first_child(r_pr, qn("w", "u")) if r_pr is not None else None
    vert_align = first_child(r_pr, qn("w", "vertAlign")) if r_pr is not None else None
    payload: dict[str, Any] = {
        "index": index,
        "text": "".join(t.text or "" for t in run_node.findall(".//w:t", NS)),
        "bold": on_off_value(run_node, "w:rPr/w:b"),
        "italic": on_off_value(run_node, "w:rPr/w:i"),
        "underline": None if underline is None else underline.get(qn("w", "val"), "single"),
        "style": style.get(qn("w", "val")) if style is not None else None,
        "font_name": None,
        "font_size": None,
        "font_color_rgb": color.get(qn("w", "val")) if color is not None else None,
        "font_size_half_points": int(size.get(qn("w", "val"))) if size is not None else None,
        "font_size_cs_half_points": int(size_cs.get(qn("w", "val"))) if size_cs is not None else None,
        "font_names": parse_rfonts(r_pr),
        "vertical_align": vert_align.get(qn("w", "val")) if vert_align is not None else None,
    }
    if r_pr is not None:
        payload["run_properties_xml"] = xml_to_string(r_pr)
    if hyperlink_id:
        payload["hyperlink_id"] = hyperlink_id
    return payload


def parse_paragraph_runs(paragraph: Any) -> list[dict[str, Any]]:
    runs: list[dict[str, Any]] = []
    for child in paragraph._p:
        if child.tag == qn("w", "r"):
            runs.append(parse_run_node(child, len(runs)))
            continue
        if child.tag == qn("w", "hyperlink"):
            hyperlink_id = child.get(qn("r", "id"))
            for run_node in child.findall("w:r", NS):
                runs.append(parse_run_node(run_node, len(runs), hyperlink_id))
    return runs


def classify_drawing(node: Any) -> str:
    if node.find(".//pic:pic", NS) is not None or node.find(".//a:blip", NS) is not None:
        return "picture"
    if node.find(".//w:txbxContent", NS) is not None or node.find(".//wps:txbx", NS) is not None:
        return "text_box"
    if node.find(".//a:prstTxWarp", NS) is not None:
        return "word_art"
    if node.find(".//v:shape", NS) is not None:
        return "shape"
    return "drawing"


def parse_picture_extent(node: Any) -> dict[str, Any]:
    extent = node.find(".//wp:extent", NS)
    if extent is None:
        return {}
    cx = int(extent.get("cx", "0"))
    cy = int(extent.get("cy", "0"))
    return {
        "width_emu": cx,
        "height_emu": cy,
        "width_in": emu_to_inches(cx),
        "height_in": emu_to_inches(cy),
    }


def parse_inline_objects(
    paragraph: Any,
    paragraph_index: int,
    document_part: str,
    rels: dict[str, dict[str, str | None]],
    zf: zipfile.ZipFile,
    export_dir: Path | None,
    exported_media: list[dict[str, Any]],
    exported_index: dict[str, dict[str, Any]],
) -> list[dict[str, Any]]:
    items: list[dict[str, Any]] = []
    for run_index, run in enumerate(paragraph.runs):
        xml_run = run._r
        drawing_nodes = list(xml_run.findall("w:drawing", NS)) + list(xml_run.findall("w:pict", NS))
        for object_index, drawing in enumerate(drawing_nodes):
            object_type = classify_drawing(drawing)
            payload: dict[str, Any] = {
                "paragraph_index": paragraph_index,
                "run_index": run_index,
                "object_index": object_index,
                "object_type": object_type,
                "raw_xml": xml_to_string(drawing),
            }
            payload.update(parse_picture_extent(drawing))

            blip = drawing.find(".//a:blip", NS)
            rel_id = blip.get(qn("r", "embed")) if blip is not None else None
            target = rels.get(rel_id, {}).get("target") if rel_id else None
            zip_path = resolve_zip_target(document_part, target) if target else None
            if zip_path:
                export_name = f"paragraph_{paragraph_index:04d}_run_{run_index:03d}_{Path(zip_path).name}"
                export_path = export_zip_asset(zf, zip_path, export_dir, export_name)
                if zip_path not in exported_index:
                    media_info = {
                        "rel_id": rel_id,
                        "zip_path": zip_path,
                        "export_path": export_path,
                        "path_hint": resolve_ml_home_display_path(export_path) if export_path else None,
                    }
                    exported_index[zip_path] = media_info
                    exported_media.append(media_info)
                payload.update(
                    {
                        "rel_id": rel_id,
                        "zip_path": zip_path,
                        "export_path": export_path,
                        "path_hint": resolve_ml_home_display_path(export_path) if export_path else None,
                    }
                )
            items.append(payload)
    return items


def parse_paragraph(
    paragraph: Any,
    paragraph_index: int,
    section_index: int,
    sections: list[dict[str, Any]],
    document_part: str,
    rels: dict[str, dict[str, str | None]],
    zf: zipfile.ZipFile,
    export_dir: Path | None,
    exported_media: list[dict[str, Any]],
    exported_index: dict[str, dict[str, Any]],
) -> dict[str, Any]:
    payload = paragraph_to_dict(paragraph, paragraph_index)
    p_pr_xml = paragraph_properties_xml(paragraph)
    payload.update(
        {
            "type": "paragraph",
            "paragraph_index": paragraph_index,
            "section_index": section_index,
            "section_columns_count": get_section_columns_count(sections, section_index),
            "runs": parse_paragraph_runs(paragraph),
            "tab_stops": parse_tab_stops(paragraph),
        }
    )
    if p_pr_xml:
        payload["paragraph_properties_xml"] = p_pr_xml
    inline_objects = parse_inline_objects(
        paragraph,
        paragraph_index,
        document_part,
        rels,
        zf,
        export_dir,
        exported_media,
        exported_index,
    )
    if inline_objects:
        payload["inline_objects"] = inline_objects
    sect_pr = paragraph._p.find("w:pPr/w:sectPr", NS)
    if sect_pr is not None:
        payload["section_break_after"] = True
        payload["section_break_xml"] = xml_to_string(sect_pr)
        payload["section_columns_count_after"] = get_section_columns_count(sections, section_index + 1)
    return payload


def parse_table(
    table: Any,
    table_index: int,
    section_index: int,
    sections: list[dict[str, Any]],
) -> dict[str, Any]:
    rows: list[dict[str, Any]] = []
    for row_index, row in enumerate(table.rows):
        cells: list[dict[str, Any]] = []
        for col_index, cell in enumerate(row.cells):
            cell_paragraphs = []
            for paragraph_index, paragraph in enumerate(cell.paragraphs):
                cell_paragraphs.append(
                    {
                        **paragraph_to_dict(paragraph, paragraph_index),
                        "paragraph_properties_xml": paragraph_properties_xml(paragraph),
                        "runs": parse_paragraph_runs(paragraph),
                    }
                )
            cells.append(
                {
                    "row_index": row_index,
                    "col_index": col_index,
                    "text": cell.text,
                    "paragraphs": cell_paragraphs,
                }
            )
        rows.append({"row_index": row_index, "cells": cells})
    return {
        "type": "table",
        "table_index": table_index,
        "section_index": section_index,
        "section_columns_count": get_section_columns_count(sections, section_index),
        "style": safe_style_name(table.style),
        "row_count": len(table.rows),
        "col_count": len(table.columns) if table.rows else 0,
        "rows": rows,
    }


def parse_sections(document: Document) -> list[dict[str, Any]]:
    items: list[dict[str, Any]] = []
    for index, section in enumerate(document.sections):
        items.append(
            {
                "section_index": index,
                "start_type": getattr(section.start_type, "name", None),
                "page_width": int(section.page_width) if section.page_width is not None else None,
                "page_height": int(section.page_height) if section.page_height is not None else None,
                "page_width_in": emu_to_inches(int(section.page_width)) if section.page_width is not None else None,
                "page_height_in": emu_to_inches(int(section.page_height)) if section.page_height is not None else None,
                "left_margin": int(section.left_margin) if section.left_margin is not None else None,
                "right_margin": int(section.right_margin) if section.right_margin is not None else None,
                "top_margin": int(section.top_margin) if section.top_margin is not None else None,
                "bottom_margin": int(section.bottom_margin) if section.bottom_margin is not None else None,
                "header_distance": int(section.header_distance) if section.header_distance is not None else None,
                "footer_distance": int(section.footer_distance) if section.footer_distance is not None else None,
                "columns": parse_section_columns(section),
                "header_paragraphs": parse_story_paragraphs(section.header.paragraphs),
                "footer_paragraphs": parse_story_paragraphs(section.footer.paragraphs),
                "raw_sectPr_xml": xml_to_string(section._sectPr),
            }
        )
    return items


def parse_document(doc_path: Path, export_media_dir: Path | None = None) -> dict[str, Any]:
    document = Document(str(doc_path))
    exported_media: list[dict[str, Any]] = []
    exported_index: dict[str, dict[str, Any]] = {}
    blocks: list[dict[str, Any]] = []
    detected_objects: list[dict[str, Any]] = []
    sections = parse_sections(document)

    with zipfile.ZipFile(doc_path) as zf:
        rels = read_rels(zf, "word/_rels/document.xml.rels")
        document_part = "word/document.xml"
        paragraph_index = 0
        table_index = 0
        section_index = 0

        for block_index, (kind, obj) in enumerate(iter_block_items(document)):
            if kind == "paragraph":
                block = parse_paragraph(
                    obj,
                    paragraph_index,
                    section_index,
                    sections,
                    document_part,
                    rels,
                    zf,
                    export_media_dir,
                    exported_media,
                    exported_index,
                )
                block["block_index"] = block_index
                blocks.append(block)
                for item in block.get("inline_objects", []):
                    detected_objects.append({"block_index": block_index, **item})
                paragraph_index += 1
                if block.get("section_break_after") and section_index + 1 < len(sections):
                    block["section_index_after"] = section_index + 1
                    section_index += 1
                continue

            block = parse_table(obj, table_index, section_index, sections)
            block["block_index"] = block_index
            blocks.append(block)
            table_index += 1

    unsupported_objects = [
        item for item in detected_objects if item.get("object_type") not in {"picture"}
    ]
    feature_flags = sorted({item.get("object_type") for item in detected_objects if item.get("object_type")})

    return {
        "schema_version": "wordstudio.structure.v1",
        "file_path": str(doc_path),
        "source_file_path": str(doc_path),
        "build_strategy": "update_existing",
        "exported_media_dir": str(export_media_dir) if export_media_dir else None,
        "exported_media": exported_media,
        "document_stats": {
            "paragraph_count": len(document.paragraphs),
            "table_count": len(document.tables),
            "section_count": len(document.sections),
            "block_count": len(blocks),
        },
        "core_properties": get_core_properties_dict(document),
        "sections": sections,
        "blocks": blocks,
        "detected_objects": detected_objects,
        "unsupported_objects": unsupported_objects,
        "capabilities": {
            "recommended_build_mode": "update_existing",
            "build_supported": [
                "core_properties",
                "sections.page_size",
                "sections.margins",
                "sections.columns",
                "header_paragraphs",
                "footer_paragraphs",
                "paragraph_text",
                "paragraph_runs",
                "paragraph_tabs",
                "table_text",
                "inline_picture_append",
            ],
            "preserve_by_update_existing": [
                "text_box",
                "word_art",
                "shape",
                "drawing",
            ],
            "detected_feature_flags": feature_flags,
        },
    }


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Parse DOCX structure and export layout JSON.")
    parser.add_argument("file_path", help="Target .docx file path")
    parser.add_argument("-o", "--output", help="Output JSON path; default is sibling .json", default=None)
    parser.add_argument(
        "--export-media-dir",
        help="Directory to export inline picture assets; default is <json_stem>_assets beside output JSON",
    )
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    doc_path = Path(args.file_path).resolve()
    if not doc_path.exists():
        raise SystemExit(f"File not found: {doc_path}")
    if doc_path.suffix.lower() != ".docx":
        raise SystemExit(f"Only .docx is supported: {doc_path}")

    output_path = Path(args.output).resolve() if args.output else doc_path.with_suffix(".json")
    export_media_dir = (
        Path(args.export_media_dir).resolve()
        if args.export_media_dir
        else output_path.with_name(f"{output_path.stem}_assets")
    )

    layout = parse_document(doc_path, export_media_dir=export_media_dir)
    output_path.write_text(json.dumps(layout, ensure_ascii=False, indent=2), encoding="utf-8")
    print(output_path)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
