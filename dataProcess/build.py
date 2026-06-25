#!/usr/bin/env python3
# -*- coding: utf-8 -*-
from __future__ import annotations

import argparse
import copy
import json
import sys
from pathlib import Path
from typing import Any, Optional

from docx import Document
from docx.enum.section import WD_SECTION
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn
from docx.shared import Emu, Inches, RGBColor


ML_HOME_PREFIX = "C:\\ML_HOME\\"
ML_HOME_UNC_PREFIX = r"\\10.1.3.127\ml_home\\"


if __package__ in {None, ""}:
    from docx_stdio import clear_paragraph_runs, para_alignment_from_name
else:
    from .docx_stdio import clear_paragraph_runs, para_alignment_from_name


def read_json(path: Path) -> dict[str, Any]:
    return json.loads(path.read_text(encoding="utf-8-sig"))


def resolve_ml_home_path(value: str | None) -> Optional[Path]:
    if not value:
        return None
    candidate = Path(str(value))
    if candidate.exists():
        return candidate
    normalized = str(value)
    if normalized.startswith(ML_HOME_PREFIX):
        alt = Path(ML_HOME_UNC_PREFIX + normalized[len(ML_HOME_PREFIX):].lstrip("\\/"))
        if alt.exists():
            return alt
    return None


def section_start_from_name(name: Optional[str]) -> WD_SECTION:
    mapping = {
        "NEW_PAGE": WD_SECTION.NEW_PAGE,
        "CONTINUOUS": WD_SECTION.CONTINUOUS,
        "EVEN_PAGE": WD_SECTION.EVEN_PAGE,
        "ODD_PAGE": WD_SECTION.ODD_PAGE,
        "new_page": WD_SECTION.NEW_PAGE,
        "continuous": WD_SECTION.CONTINUOUS,
        "even_page": WD_SECTION.EVEN_PAGE,
        "odd_page": WD_SECTION.ODD_PAGE,
    }
    return mapping.get(str(name or "new_page"), WD_SECTION.NEW_PAGE)


def set_length_attr(obj: Any, attr_name: str, value: Any) -> None:
    if value is None:
        return
    setattr(obj, attr_name, Emu(int(value)))


def set_section_columns(section: Any, columns: dict[str, Any]) -> None:
    if not isinstance(columns, dict):
        return
    sect_pr = section._sectPr
    cols = sect_pr.find(qn("w:cols"))
    if cols is None:
        cols = OxmlElement("w:cols")
        sect_pr.append(cols)
    if columns.get("count") is not None:
        cols.set(qn("w:num"), str(int(columns["count"])))
    if columns.get("space") is not None:
        cols.set(qn("w:space"), str(int(columns["space"])))
    if columns.get("separator") is not None:
        cols.set(qn("w:sep"), "1" if columns.get("separator") else "0")
    if columns.get("equal_width") is not None:
        cols.set(qn("w:equalWidth"), "1" if columns.get("equal_width") else "0")


def apply_section(section: Any, spec: dict[str, Any]) -> None:
    set_length_attr(section, "page_width", spec.get("page_width"))
    set_length_attr(section, "page_height", spec.get("page_height"))
    set_length_attr(section, "left_margin", spec.get("left_margin"))
    set_length_attr(section, "right_margin", spec.get("right_margin"))
    set_length_attr(section, "top_margin", spec.get("top_margin"))
    set_length_attr(section, "bottom_margin", spec.get("bottom_margin"))
    set_length_attr(section, "header_distance", spec.get("header_distance"))
    set_length_attr(section, "footer_distance", spec.get("footer_distance"))
    set_section_columns(section, spec.get("columns") or {})


def apply_run_style(run: Any, run_spec: dict[str, Any]) -> None:
    if run_spec.get("run_properties_xml"):
        apply_run_properties_xml(run, str(run_spec["run_properties_xml"]))
        return

    run.bold = run_spec.get("bold")
    run.italic = run_spec.get("italic")
    run.underline = run_spec.get("underline")

    font = run.font
    if run_spec.get("font_name"):
        font.name = str(run_spec["font_name"])
    if run_spec.get("font_size") is not None:
        font.size = Emu(int(run_spec["font_size"]))
    color = run_spec.get("font_color_rgb")
    if color:
        font.color.rgb = RGBColor.from_string(str(color).strip().lstrip("#").upper())


def apply_run_properties_xml(run: Any, r_pr_xml: str) -> None:
    try:
        r_pr = parse_xml(r_pr_xml)
    except Exception:
        return
    existing = run._r.rPr
    if existing is not None:
        run._r.remove(existing)
    run._r.insert(0, r_pr)


def apply_tab_stops(paragraph: Any, spec: dict[str, Any]) -> None:
    tabs = spec.get("tab_stops") or []
    if not tabs:
        return
    p_pr = paragraph._p.get_or_add_pPr()
    old_tabs = p_pr.find(qn("w:tabs"))
    if old_tabs is not None:
        p_pr.remove(old_tabs)
    tabs_el = OxmlElement("w:tabs")
    for tab in tabs:
        tab_el = OxmlElement("w:tab")
        if tab.get("alignment"):
            tab_el.set(qn("w:val"), str(tab["alignment"]))
        if tab.get("leader"):
            tab_el.set(qn("w:leader"), str(tab["leader"]))
        if tab.get("position") is not None:
            tab_el.set(qn("w:pos"), str(int(tab["position"])))
        tabs_el.append(tab_el)
    p_pr.append(tabs_el)


def apply_paragraph_format(paragraph: Any, spec: dict[str, Any]) -> None:
    apply_paragraph_properties_xml(paragraph, spec.get("paragraph_properties_xml"))
    if spec.get("style"):
        try:
            paragraph.style = spec["style"]
        except Exception:
            pass
    paragraph.alignment = para_alignment_from_name(spec.get("alignment"))
    fmt = paragraph.paragraph_format
    for key in ("space_before", "space_after", "left_indent", "right_indent", "first_line_indent"):
        value = spec.get(key)
        if value is not None:
            setattr(fmt, key, Emu(int(value)))
    apply_tab_stops(paragraph, spec)


def apply_paragraph_properties_xml(paragraph: Any, p_pr_xml: Any) -> None:
    if not p_pr_xml:
        return
    try:
        p_pr = parse_xml(str(p_pr_xml))
    except Exception:
        return
    existing = paragraph._p.pPr
    if existing is not None:
        paragraph._p.remove(existing)
    paragraph._p.insert(0, p_pr)


def resolve_picture_path(inline_object: dict[str, Any]) -> Optional[Path]:
    for key in ("export_path", "path_hint"):
        resolved = resolve_ml_home_path(inline_object.get(key))
        if resolved:
            return resolved
    return None


def append_inline_objects(paragraph: Any, spec: dict[str, Any], warnings: list[str]) -> None:
    for inline_object in spec.get("inline_objects", []) or []:
        object_type = inline_object.get("object_type")
        if object_type != "picture":
            warnings.append(
                f"skip unsupported inline object type={object_type} paragraph_index={spec.get('paragraph_index')}"
            )
            continue
        image_path = resolve_picture_path(inline_object)
        if not image_path:
            warnings.append(
                f"missing picture asset paragraph_index={spec.get('paragraph_index')} rel_id={inline_object.get('rel_id')}"
            )
            continue
        run = paragraph.add_run()
        width = inline_object.get("width_in")
        height = inline_object.get("height_in")
        kwargs: dict[str, Any] = {}
        if width:
            kwargs["width"] = Inches(float(width))
        if height:
            kwargs["height"] = Inches(float(height))
        run.add_picture(str(image_path), **kwargs)


def apply_paragraph_content(paragraph: Any, spec: dict[str, Any], warnings: list[str]) -> None:
    clear_paragraph_runs(paragraph)
    runs = spec.get("runs") or []
    runs_text = "".join(str(run_spec.get("text", "")) for run_spec in runs)
    if runs and runs_text == str(spec.get("text", "")):
        for run_spec in runs:
            run = paragraph.add_run(str(run_spec.get("text", "")))
            apply_run_style(run, run_spec)
    else:
        paragraph.add_run(str(spec.get("text", "")))
    append_inline_objects(paragraph, spec, warnings)


def clear_story(story: Any) -> None:
    for paragraph in list(story.paragraphs):
        p = paragraph._element
        parent = p.getparent()
        if parent is not None:
            parent.remove(p)
    if not story.paragraphs:
        story.add_paragraph("")


def apply_story_paragraphs(story: Any, paragraphs: list[dict[str, Any]], warnings: list[str]) -> None:
    clear_story(story)
    if not paragraphs:
        story.paragraphs[0].text = ""
        return
    first = story.paragraphs[0]
    for idx, paragraph_spec in enumerate(paragraphs):
        paragraph = first if idx == 0 else story.add_paragraph("")
        apply_paragraph_format(paragraph, paragraph_spec)
        apply_paragraph_content(paragraph, paragraph_spec, warnings)


def build_table(doc: Document, spec: dict[str, Any], warnings: list[str]) -> Any:
    row_count = int(spec.get("row_count") or len(spec.get("rows", [])) or 0)
    col_count = int(spec.get("col_count") or 0)
    table = doc.add_table(rows=max(row_count, 1), cols=max(col_count, 1))
    if spec.get("style"):
        try:
            table.style = spec["style"]
        except Exception:
            warnings.append(f"table style not found: {spec['style']}")
    for row_spec in spec.get("rows", []) or []:
        row_index = int(row_spec.get("row_index", 0))
        while row_index >= len(table.rows):
            table.add_row()
        for cell_spec in row_spec.get("cells", []) or []:
            col_index = int(cell_spec.get("col_index", 0))
            if col_index >= len(table.columns):
                warnings.append(
                    f"skip extra table column table_index={spec.get('table_index')} col_index={col_index}"
                )
                continue
            cell = table.cell(row_index, col_index)
            cell.text = str(cell_spec.get("text", ""))
    return table


def clear_body(document: Document) -> None:
    body = document.element.body
    for child in list(body):
        if child.tag != qn("w:sectPr"):
            body.remove(child)


def remove_paragraph(paragraph: Any) -> None:
    p = paragraph._element
    parent = p.getparent()
    if parent is not None:
        parent.remove(p)


def get_or_add_paragraph_for_block(document: Document) -> Any:
    if document.paragraphs:
        last = document.paragraphs[-1]
        if not last.text and len(last.runs) == 0:
            return last
    return document.add_paragraph("")


def normalize_section_break_paragraph(content_paragraph: Any, break_paragraph: Any) -> None:
    break_ppr = break_paragraph._p.pPr
    if break_ppr is None:
        return
    sect_pr = break_ppr.find(qn("w:sectPr"))
    if sect_pr is None:
        return
    content_ppr = content_paragraph._p.get_or_add_pPr()
    existing = content_ppr.find(qn("w:sectPr"))
    if existing is not None:
        content_ppr.remove(existing)
    content_ppr.append(copy.deepcopy(sect_pr))
    remove_paragraph(break_paragraph)


def build_from_scratch(
    layout: dict[str, Any],
    output_path: Path,
    template_path: Optional[Path] = None,
) -> dict[str, Any]:
    document = Document(str(template_path)) if template_path is not None else Document()
    clear_body(document)
    warnings: list[str] = []
    sections = layout.get("sections") or []
    if sections:
        apply_section(document.sections[0], sections[0])
    next_section_index = 1

    for block in layout.get("blocks", []) or []:
        current_paragraph = None
        if block.get("type") == "table":
            build_table(document, block, warnings)
        else:
            current_paragraph = document.add_paragraph("")
            apply_paragraph_format(current_paragraph, block)
            apply_paragraph_content(current_paragraph, block, warnings)

        if block.get("section_break_after") and next_section_index < len(sections):
            new_section = document.add_section(section_start_from_name(sections[next_section_index].get("start_type")))
            apply_section(new_section, sections[next_section_index])
            if current_paragraph is not None and document.paragraphs:
                normalize_section_break_paragraph(current_paragraph, document.paragraphs[-1])
            next_section_index += 1

    for section_spec, section in zip(sections, document.sections):
        apply_story_paragraphs(section.header, section_spec.get("header_paragraphs") or [], warnings)
        apply_story_paragraphs(section.footer, section_spec.get("footer_paragraphs") or [], warnings)

    apply_core_properties(document, layout.get("core_properties") or {})
    output_path.parent.mkdir(parents=True, exist_ok=True)
    document.save(str(output_path))
    return {
        "ok": True,
        "mode": "rebuild",
        "output_path": str(output_path),
        "template_path": str(template_path) if template_path else None,
        "warnings": warnings,
        "paragraph_count": len(document.paragraphs),
        "table_count": len(document.tables),
        "section_count": len(document.sections),
    }


def ensure_paragraph(document: Document, index: int) -> Any:
    while index >= len(document.paragraphs):
        document.add_paragraph("")
    return document.paragraphs[index]


def ensure_table_rows(table: Any, row_count: int) -> None:
    while len(table.rows) < row_count:
        table.add_row()


def update_existing(layout: dict[str, Any], source_path: Path, output_path: Path) -> dict[str, Any]:
    document = Document(str(source_path))
    warnings: list[str] = []
    apply_core_properties(document, layout.get("core_properties") or {})

    sections = layout.get("sections") or []
    for section_spec, section in zip(sections, document.sections):
        apply_section(section, section_spec)
        apply_story_paragraphs(section.header, section_spec.get("header_paragraphs") or [], warnings)
        apply_story_paragraphs(section.footer, section_spec.get("footer_paragraphs") or [], warnings)

    for block in layout.get("blocks", []) or []:
        if block.get("type") == "table":
            table_index = int(block.get("table_index", -1))
            if table_index < 0 or table_index >= len(document.tables):
                warnings.append(f"skip missing table table_index={table_index}")
                continue
            table = document.tables[table_index]
            target_rows = max(int(block.get("row_count") or 0), len(block.get("rows", []) or []))
            ensure_table_rows(table, target_rows)
            for row_spec in block.get("rows", []) or []:
                row_index = int(row_spec.get("row_index", 0))
                if row_index >= len(table.rows):
                    warnings.append(f"skip missing table row table_index={table_index} row_index={row_index}")
                    continue
                for cell_spec in row_spec.get("cells", []) or []:
                    col_index = int(cell_spec.get("col_index", 0))
                    if col_index >= len(table.rows[row_index].cells):
                        warnings.append(
                            f"skip missing table cell table_index={table_index} row_index={row_index} col_index={col_index}"
                        )
                        continue
                    table.cell(row_index, col_index).text = str(cell_spec.get("text", ""))
            continue

        paragraph_index = int(block.get("paragraph_index", -1))
        if paragraph_index < 0:
            continue
        if block.get("inline_objects"):
            warnings.append(f"preserve paragraph with inline objects paragraph_index={paragraph_index}")
            continue
        paragraph = ensure_paragraph(document, paragraph_index)
        apply_paragraph_format(paragraph, block)
        apply_paragraph_content(paragraph, block, warnings)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    document.save(str(output_path))
    return {
        "ok": True,
        "mode": "update_existing",
        "output_path": str(output_path),
        "source_path": str(source_path),
        "warnings": warnings,
        "paragraph_count": len(document.paragraphs),
        "table_count": len(document.tables),
        "section_count": len(document.sections),
    }


def apply_core_properties(document: Document, spec: dict[str, Any]) -> None:
    props = document.core_properties
    for key, value in spec.items():
        if value is None or not hasattr(props, key):
            continue
        try:
            setattr(props, key, value)
        except Exception:
            continue


def determine_source_path(layout: dict[str, Any], override: str | None) -> Optional[Path]:
    for candidate in (override, layout.get("source_file_path"), layout.get("file_path")):
        resolved = resolve_ml_home_path(candidate)
        if resolved and resolved.exists():
            return resolved
    return None


def build_document(layout: dict[str, Any], output_path: Path, mode: str, source_override: str | None) -> dict[str, Any]:
    source_path = determine_source_path(layout, source_override)
    if mode == "update_existing":
        if source_path is None:
            raise FileNotFoundError("update_existing mode requires source_file_path")
        return update_existing(layout, source_path, output_path)
    if mode == "rebuild":
        return build_from_scratch(layout, output_path, source_path)
    if source_path is not None:
        return update_existing(layout, source_path, output_path)
    return build_from_scratch(layout, output_path)


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Build DOCX from parsed JSON layout data.")
    parser.add_argument("json_path", help="Input layout JSON path")
    parser.add_argument(
        "-o",
        "--output",
        help="Output DOCX path; default is <json_stem>_rebuild.docx beside the JSON",
        default=None,
    )
    parser.add_argument(
        "--mode",
        choices=["auto", "update_existing", "rebuild"],
        default="auto",
        help="Build mode. auto prefers update_existing when source_file_path exists.",
    )
    parser.add_argument("--source", help="Override source .docx path for update_existing mode")
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    json_path = Path(args.json_path).resolve()
    if not json_path.exists():
        raise SystemExit(f"JSON file not found: {json_path}")

    layout = read_json(json_path)
    output_path = Path(args.output).resolve() if args.output else json_path.with_name(f"{json_path.stem}_rebuild.docx")
    result = build_document(layout, output_path, args.mode, args.source)
    print(json.dumps(result, ensure_ascii=False, indent=2))
    print(str(output_path))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
