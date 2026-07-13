#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
docx_stdio.py

更完整的 DOCX stdio 工具，設計風格比照常見 ppt_stdio.py：
- stdin 一行一筆 JSON request
- stdout 回傳 JSON response
- 單一 session 持有目前開啟的 document
- command/args 風格穩定，適合被外部 agent / MCP wrapper / Cursor / Claude 呼叫

依賴：
    pip install python-docx

可支援的操作（本版）：
- 文件：new/open/save/close/summary/full_text/stats
- 結構：list_blocks/list_paragraphs/list_tables/list_sections/list_headers_footers
- 段落：get/set/insert/append/delete/move/clear/style/alignment/space/indent
- Runs：list_runs/get_run/set_run_text/add_run/set_run_style/clear_runs
- 搜尋取代：find_text/replace_text/replace_in_paragraph
- 標題：add_heading/get_outline
- 表格：add/get/set_cell/append_row/insert_row/delete_row/delete_table
- 頁首頁尾：get/set_header_text/get/set_footer_text
- 圖片：add_picture
- section：get/set_page_size/set_margins/add_page_break/add_section_break
- metadata：set/get custom metadata (session-only)

Request 範例：
    {"id":"1","command":"open_document","args":{"path":"C:/temp/a.docx"}}
    {"id":"2","command":"list_paragraphs","args":{"start":0,"limit":20}}
    {"id":"3","command":"set_paragraph_text","args":{"index":0,"text":"Hello"}}

Response 範例：
    {"id":"1","ok":true,"result":{...}}
    {"id":"2","ok":false,"error":{"type":"ValueError","message":"..."}}
"""

from __future__ import annotations

import copy
import json
import os
import sys
import traceback
from dataclasses import dataclass, field
from typing import Any, Dict, List, Optional, Tuple

from docx import Document
from docx.document import Document as DocumentObject
from docx.enum.section import WD_SECTION
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn
from docx.oxml.table import CT_Tbl
from docx.oxml.text.paragraph import CT_P
from docx.section import Section
from docx.shared import Cm, Inches, Mm, Pt, RGBColor
from docx.table import Table, _Cell, _Row
from docx.text.paragraph import Paragraph
from docx.text.run import Run


# ============================================================
# 基礎工具
# ============================================================

def eprint(*args, **kwargs):
    print(*args, file=sys.stderr, **kwargs)


def ensure_parent_dir(path: str) -> None:
    parent = os.path.dirname(os.path.abspath(path))
    if parent and not os.path.exists(parent):
        os.makedirs(parent, exist_ok=True)


def read_json_line(line: str) -> Dict[str, Any]:
    data = json.loads(line)
    if not isinstance(data, dict):
        raise ValueError("request 必須是 JSON object")
    return data


def json_response(req_id: Any, ok: bool, *, result: Any = None, error: Any = None) -> str:
    payload = {"id": req_id, "ok": ok}
    if ok:
        payload["result"] = result
    else:
        payload["error"] = error
    return json.dumps(payload, ensure_ascii=False)


def optional_int(value: Any) -> Optional[int]:
    if value is None:
        return None
    return int(value)


def optional_float(value: Any) -> Optional[float]:
    if value is None:
        return None
    return float(value)


def parse_length(value: Any, unit: str = "pt"):
    if value is None:
        return None
    unit = (unit or "pt").lower()
    v = float(value)
    if unit == "pt":
        return Pt(v)
    if unit == "cm":
        return Cm(v)
    if unit == "mm":
        return Mm(v)
    if unit == "inch":
        return Inches(v)
    if unit == "in":
        return Inches(v)
    raise ValueError(f"不支援的長度單位: {unit}")


def para_alignment_from_name(name: Optional[str]):
    if name is None:
        return None
    aliases = {
        "start": "left",
        "end": "right",
    }
    mapping = {
        "left": WD_ALIGN_PARAGRAPH.LEFT,
        "center": WD_ALIGN_PARAGRAPH.CENTER,
        "right": WD_ALIGN_PARAGRAPH.RIGHT,
        "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
        "distribute": WD_ALIGN_PARAGRAPH.DISTRIBUTE,
    }
    key = aliases.get(str(name).strip().lower(), str(name).strip().lower())
    if key not in mapping:
        raise ValueError(f"不支援的 alignment: {name}")
    return mapping[key]


def section_start_from_name(name: str):
    mapping = {
        "new_page": WD_SECTION.NEW_PAGE,
        "continuous": WD_SECTION.CONTINUOUS,
        "even_page": WD_SECTION.EVEN_PAGE,
        "odd_page": WD_SECTION.ODD_PAGE,
    }
    key = (name or "new_page").strip().lower()
    if key not in mapping:
        raise ValueError(f"不支援的 section start: {name}")
    return mapping[key]


def set_cell_text(cell: _Cell, text: str) -> None:
    cell.text = text if text is not None else ""


def safe_style_name(style_obj) -> Optional[str]:
    try:
        return style_obj.name if style_obj is not None else None
    except Exception:
        return None


def normalize_alignment_name(name: Optional[str]) -> Optional[str]:
    if name is None:
        return None
    key = str(name).strip().lower()
    if key == "start":
        return "left"
    if key == "end":
        return "right"
    return key


def safe_paragraph_alignment_name(paragraph: Paragraph) -> Optional[str]:
    try:
        alignment = paragraph.alignment
    except ValueError:
        alignment = None
    if alignment is not None:
        return normalize_alignment_name(getattr(alignment, "name", None))
    p_pr = paragraph._p.pPr
    if p_pr is None:
        return None
    jc = p_pr.find(qn("w:jc"))
    if jc is None:
        return None
    return normalize_alignment_name(jc.get(qn("w:val")))


# ============================================================
# 區塊 / 段落 / run 工具
# ============================================================

def iter_block_items(parent: DocumentObject):
    parent_elm = parent.element.body
    for child in parent_elm.iterchildren():
        if isinstance(child, CT_P):
            yield ("paragraph", Paragraph(child, parent))
        elif isinstance(child, CT_Tbl):
            yield ("table", Table(child, parent))


def paragraph_full_text(p: Paragraph) -> str:
    texts: List[str] = []
    for node in p._p.iter():
        if node.tag == qn("w:t") and node.text:
            texts.append(node.text)
    return "".join(texts)


def paragraph_to_dict(p: Paragraph, index: int) -> Dict[str, Any]:
    fmt = p.paragraph_format
    return {
        "index": index,
        "text": paragraph_full_text(p),
        "style": safe_style_name(p.style),
        "alignment": safe_paragraph_alignment_name(p),
        "run_count": len(p.runs),
        "space_before": int(fmt.space_before) if fmt.space_before is not None else None,
        "space_after": int(fmt.space_after) if fmt.space_after is not None else None,
        "left_indent": int(fmt.left_indent) if fmt.left_indent is not None else None,
        "right_indent": int(fmt.right_indent) if fmt.right_indent is not None else None,
        "first_line_indent": int(fmt.first_line_indent) if fmt.first_line_indent is not None else None,
    }


def run_to_dict(r: Run, index: int) -> Dict[str, Any]:
    font = r.font
    rgb = None
    try:
        if font.color is not None and font.color.rgb is not None:
            rgb = str(font.color.rgb)
    except Exception:
        rgb = None
    return {
        "index": index,
        "text": r.text,
        "bold": r.bold,
        "italic": r.italic,
        "underline": r.underline,
        "style": safe_style_name(r.style),
        "font_name": font.name,
        "font_size": int(font.size) if font.size is not None else None,
        "font_color_rgb": rgb,
    }


def table_to_dict(tbl: Table, index: int, preview_rows: int = 5) -> Dict[str, Any]:
    rows_preview = []
    for row in tbl.rows[:preview_rows]:
        rows_preview.append([cell.text for cell in row.cells])
    return {
        "index": index,
        "row_count": len(tbl.rows),
        "col_count": len(tbl.columns) if tbl.rows else 0,
        "style": safe_style_name(tbl.style),
        "preview_rows": rows_preview,
    }


def delete_paragraph(paragraph: Paragraph) -> None:
    p = paragraph._element
    parent = p.getparent()
    if parent is not None:
        parent.remove(p)


def delete_table(table: Table) -> None:
    tbl = table._element
    parent = tbl.getparent()
    if parent is not None:
        parent.remove(tbl)


def clone_paragraph_after(paragraph: Paragraph, text: str = "") -> Paragraph:
    new_p = copy.deepcopy(paragraph._p)
    paragraph._p.addnext(new_p)
    new_para = Paragraph(new_p, paragraph._parent)
    new_para.text = text
    return new_para


def move_paragraph_element(paragraph: Paragraph, before_paragraph: Paragraph) -> None:
    p = paragraph._p
    ref = before_paragraph._p
    parent = p.getparent()
    if parent is None or ref.getparent() is None or parent != ref.getparent():
        raise ValueError("段落不在相同父節點下，無法移動")
    parent.remove(p)
    ref.addprevious(p)


def clear_paragraph_runs(paragraph: Paragraph) -> None:
    p = paragraph._p
    for child in list(p):
        if child.tag.endswith("}r") or child.tag.endswith("}hyperlink"):
            p.remove(child)


def ensure_run_index(paragraph: Paragraph, run_index: int) -> Run:
    if run_index < 0 or run_index >= len(paragraph.runs):
        raise IndexError(f"run index 超出範圍: {run_index}")
    return paragraph.runs[run_index]


def set_font_color_hex(run: Run, hex_color: Optional[str]) -> None:
    if not hex_color:
        return
    c = str(hex_color).strip().lstrip("#").upper()
    if len(c) != 6:
        raise ValueError("font_color_hex 必須是 6 碼 HEX")
    run.font.color.rgb = bytes.fromhex(c)


def remove_row(table: Table, row: _Row) -> None:
    tbl = table._tbl
    tr = row._tr
    tbl.remove(tr)


def get_or_add_child(parent, child_tag_local: str):
    for child in parent:
        if child.tag == qn(f"w:{child_tag_local}"):
            return child
    child = OxmlElement(f"w:{child_tag_local}")
    parent.append(child)
    return child


def remove_child(parent, child_tag_local: str) -> None:
    for child in list(parent):
        if child.tag == qn(f"w:{child_tag_local}"):
            parent.remove(child)


def set_on_off_element(parent, child_tag_local: str, enabled: bool = True):
    if enabled:
        el = get_or_add_child(parent, child_tag_local)
        el.set(qn("w:val"), "1")
        return el
    remove_child(parent, child_tag_local)
    return None


def set_xml_attr(el, attr_qname: str, value: Any):
    if value is None:
        if attr_qname in el.attrib:
            del el.attrib[attr_qname]
    else:
        el.set(attr_qname, str(value))


def get_tcPr(cell: _Cell):
    tc = cell._tc
    return get_or_add_child(tc, "tcPr")


def get_trPr(row: _Row):
    tr = row._tr
    return get_or_add_child(tr, "trPr")


def get_tblPr(table: Table):
    tbl = table._tbl
    return get_or_add_child(tbl, "tblPr")


def get_pPr(paragraph: Paragraph):
    p = paragraph._p
    return get_or_add_child(p, "pPr")


def get_rPr(run: Run):
    r = run._r
    return get_or_add_child(r, "rPr")


def set_cell_background(cell: _Cell, fill_hex: Optional[str]) -> None:
    tcPr = get_tcPr(cell)
    remove_child(tcPr, "shd")
    if not fill_hex:
        return
    fill = str(fill_hex).strip().lstrip("#").upper()
    if len(fill) != 6:
        raise ValueError("fill_hex 必須是 6 碼 HEX")
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill)
    tcPr.append(shd)


def set_cell_vertical_align(cell: _Cell, align: Optional[str]) -> None:
    tcPr = get_tcPr(cell)
    remove_child(tcPr, "vAlign")
    if align is None:
        return
    key = str(align).strip().lower()
    allowed = {"top", "center", "bottom"}
    if key not in allowed:
        raise ValueError("cell vertical align 只支援 top/center/bottom")
    v = OxmlElement("w:vAlign")
    v.set(qn("w:val"), key)
    tcPr.append(v)


def set_cell_width(cell: _Cell, width: float, unit: str = "cm", width_type: str = "dxa") -> None:
    tcPr = get_tcPr(cell)
    remove_child(tcPr, "tcW")
    w = OxmlElement("w:tcW")
    length = parse_length(width, unit)
    w.set(qn("w:w"), str(int(length)))
    w.set(qn("w:type"), width_type)
    tcPr.append(w)


def set_row_height(row: _Row, height: float, unit: str = "cm", rule: str = "atLeast") -> None:
    trPr = get_trPr(row)
    remove_child(trPr, "trHeight")
    h = OxmlElement("w:trHeight")
    length = parse_length(height, unit)
    h.set(qn("w:val"), str(int(length)))
    h.set(qn("w:hRule"), rule)
    trPr.append(h)


def set_table_layout_fixed(table: Table, fixed: bool = True) -> None:
    tblPr = get_tblPr(table)
    remove_child(tblPr, "tblLayout")
    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed" if fixed else "autofit")
    tblPr.append(layout)


def set_table_borders(
    table: Table,
    *,
    top: Optional[Dict[str, Any]] = None,
    bottom: Optional[Dict[str, Any]] = None,
    left: Optional[Dict[str, Any]] = None,
    right: Optional[Dict[str, Any]] = None,
    insideH: Optional[Dict[str, Any]] = None,
    insideV: Optional[Dict[str, Any]] = None,
) -> None:
    tblPr = get_tblPr(table)
    remove_child(tblPr, "tblBorders")
    tblBorders = OxmlElement("w:tblBorders")

    def add_edge(name: str, spec: Optional[Dict[str, Any]]):
        if spec is None:
            return
        edge = OxmlElement(f"w:{name}")
        edge.set(qn("w:val"), str(spec.get("val", "single")))
        if spec.get("sz") is not None:
            edge.set(qn("w:sz"), str(spec["sz"]))
        if spec.get("space") is not None:
            edge.set(qn("w:space"), str(spec["space"]))
        if spec.get("color") is not None:
            edge.set(qn("w:color"), str(spec["color"]).strip().lstrip("#").upper())
        tblBorders.append(edge)

    add_edge("top", top)
    add_edge("bottom", bottom)
    add_edge("left", left)
    add_edge("right", right)
    add_edge("insideH", insideH)
    add_edge("insideV", insideV)
    tblPr.append(tblBorders)


def set_run_font_color(run: Run, hex_color: Optional[str]) -> None:
    if not hex_color:
        return
    c = str(hex_color).strip().lstrip("#").upper()
    if len(c) != 6:
        raise ValueError("font_color_hex 必須是 6 碼 HEX")
    run.font.color.rgb = RGBColor.from_string(c)


def set_run_highlight(run: Run, color_name: Optional[str]) -> None:
    rPr = get_rPr(run)
    remove_child(rPr, "highlight")
    if not color_name:
        return
    hl = OxmlElement("w:highlight")
    hl.set(qn("w:val"), str(color_name))
    rPr.append(hl)


def set_run_char_spacing(run: Run, value_twips: Optional[int]) -> None:
    rPr = get_rPr(run)
    remove_child(rPr, "spacing")
    if value_twips is None:
        return
    sp = OxmlElement("w:spacing")
    sp.set(qn("w:val"), str(int(value_twips)))
    rPr.append(sp)


def set_paragraph_keep_options(paragraph: Paragraph, *, keep_next=None, keep_lines=None, page_break_before=None, widow_control=None):
    pPr = get_pPr(paragraph)
    if keep_next is not None:
        set_on_off_element(pPr, "keepNext", bool(keep_next))
    if keep_lines is not None:
        set_on_off_element(pPr, "keepLines", bool(keep_lines))
    if page_break_before is not None:
        set_on_off_element(pPr, "pageBreakBefore", bool(page_break_before))
    if widow_control is not None:
        set_on_off_element(pPr, "widowControl", bool(widow_control))


def set_paragraph_shading(paragraph: Paragraph, fill_hex: Optional[str]) -> None:
    pPr = get_pPr(paragraph)
    remove_child(pPr, "shd")
    if not fill_hex:
        return
    fill = str(fill_hex).strip().lstrip("#").upper()
    if len(fill) != 6:
        raise ValueError("fill_hex 必須是 6 碼 HEX")
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill)
    pPr.append(shd)


def set_paragraph_border(
    paragraph: Paragraph,
    *,
    top: Optional[Dict[str, Any]] = None,
    bottom: Optional[Dict[str, Any]] = None,
    left: Optional[Dict[str, Any]] = None,
    right: Optional[Dict[str, Any]] = None,
    between: Optional[Dict[str, Any]] = None,
) -> None:
    pPr = get_pPr(paragraph)
    remove_child(pPr, "pBdr")
    pBdr = OxmlElement("w:pBdr")

    def add_edge(name: str, spec: Optional[Dict[str, Any]]):
        if spec is None:
            return
        edge = OxmlElement(f"w:{name}")
        edge.set(qn("w:val"), str(spec.get("val", "single")))
        if spec.get("sz") is not None:
            edge.set(qn("w:sz"), str(spec["sz"]))
        if spec.get("space") is not None:
            edge.set(qn("w:space"), str(spec["space"]))
        if spec.get("color") is not None:
            edge.set(qn("w:color"), str(spec["color"]).strip().lstrip("#").upper())
        pBdr.append(edge)

    add_edge("top", top)
    add_edge("bottom", bottom)
    add_edge("left", left)
    add_edge("right", right)
    add_edge("between", between)
    pPr.append(pBdr)


def merge_table_cells(table: Table, row1: int, col1: int, row2: int, col2: int) -> _Cell:
    return table.cell(row1, col1).merge(table.cell(row2, col2))


def set_core_property(document: DocumentObject, key: str, value: Any) -> None:
    props = document.core_properties
    if not hasattr(props, key):
        raise ValueError(f"不支援的 core property: {key}")
    setattr(props, key, value)


def get_core_properties_dict(document: DocumentObject) -> Dict[str, Any]:
    props = document.core_properties
    keys = [
        "author", "category", "comments", "content_status", "created", "identifier",
        "keywords", "language", "last_modified_by", "last_printed", "modified",
        "revision", "subject", "title", "version",
    ]
    out = {}
    for k in keys:
        try:
            v = getattr(props, k)
            out[k] = v.isoformat() if hasattr(v, "isoformat") and v is not None else v
        except Exception:
            out[k] = None
    return out


# ============================================================
# Header / Footer 工具
# ============================================================

def get_header_footer_paragraphs(section: Section, kind: str) -> List[Paragraph]:
    hf = section.header if kind == "header" else section.footer
    return hf.paragraphs


def set_header_footer_text(section: Section, kind: str, text: str, clear_first: bool = True) -> Dict[str, Any]:
    hf = section.header if kind == "header" else section.footer
    if clear_first:
        for p in list(hf.paragraphs):
            delete_paragraph(p)
    p = hf.paragraphs[0] if hf.paragraphs else hf.add_paragraph()
    p.text = text
    return {
        "kind": kind,
        "text": p.text,
        "paragraph_count": len(hf.paragraphs),
    }


# ============================================================
# Session
# ============================================================

@dataclass
class DocSession:
    path: Optional[str] = None
    document: Optional[DocumentObject] = None
    dirty: bool = False
    metadata: Dict[str, Any] = field(default_factory=dict)

    def is_open(self) -> bool:
        return self.document is not None

    def require_document(self) -> DocumentObject:
        if self.document is None:
            raise RuntimeError("目前尚未開啟任何文件")
        return self.document

    # -------------------- 文件 --------------------
    def open_document(self, path: str) -> Dict[str, Any]:
        if not os.path.exists(path):
            raise FileNotFoundError(f"檔案不存在: {path}")
        self.document = Document(path)
        self.path = path
        self.dirty = False
        self.metadata = {}
        return self.get_document_summary()

    def new_document(self) -> Dict[str, Any]:
        self.document = Document()
        self.path = None
        self.dirty = True
        self.metadata = {}
        return self.get_document_summary()

    def save_document(self, path: Optional[str] = None) -> Dict[str, Any]:
        doc = self.require_document()
        target = path or self.path
        if not target:
            raise ValueError("未提供存檔路徑，且 session 中也沒有原始 path")
        ensure_parent_dir(target)
        doc.save(target)
        self.path = target
        self.dirty = False
        return {
            "path": target,
            "exists": os.path.exists(target),
            "size": os.path.getsize(target) if os.path.exists(target) else None,
        }

    def close_document(self) -> Dict[str, Any]:
        info = {"path": self.path, "dirty": self.dirty, "was_open": self.document is not None}
        self.document = None
        self.path = None
        self.dirty = False
        self.metadata = {}
        return info

    def get_document_summary(self) -> Dict[str, Any]:
        doc = self.require_document()
        paragraph_count = len(doc.paragraphs)
        non_empty = sum(1 for p in doc.paragraphs if p.text.strip())
        word_count = sum(len((p.text or "").split()) for p in doc.paragraphs)
        return {
            "path": self.path,
            "dirty": self.dirty,
            "paragraph_count": paragraph_count,
            "non_empty_paragraph_count": non_empty,
            "table_count": len(doc.tables),
            "section_count": len(doc.sections),
            "estimated_word_count": word_count,
        }

    def get_document_stats(self) -> Dict[str, Any]:
        doc = self.require_document()
        chars = 0
        runs = 0
        for p in doc.paragraphs:
            chars += len(p.text or "")
            runs += len(p.runs)
        table_cells = 0
        for t in doc.tables:
            for row in t.rows:
                table_cells += len(row.cells)
        return {
            "summary": self.get_document_summary(),
            "character_count": chars,
            "run_count": runs,
            "table_cell_count": table_cells,
            "metadata_keys": sorted(self.metadata.keys()),
        }

    def get_full_text(self, joiner: str = "\n") -> Dict[str, Any]:
        doc = self.require_document()
        text = joiner.join(p.text for p in doc.paragraphs)
        return {"text": text, "length": len(text)}

    # -------------------- metadata --------------------
    def set_metadata(self, key: str, value: Any) -> Dict[str, Any]:
        self.metadata[key] = value
        return {"key": key, "value": value, "count": len(self.metadata)}

    def get_metadata(self, key: Optional[str] = None) -> Dict[str, Any]:
        if key is None:
            return {"metadata": self.metadata, "count": len(self.metadata)}
        return {"key": key, "value": self.metadata.get(key), "exists": key in self.metadata}

    def set_core_property(self, key: str, value: Any) -> Dict[str, Any]:
        doc = self.require_document()
        set_core_property(doc, key, value)
        self.dirty = True
        return {"key": key, "value": value}

    def get_core_properties(self) -> Dict[str, Any]:
        doc = self.require_document()
        props = get_core_properties_dict(doc)
        return {"core_properties": props, "count": len(props)}

    # -------------------- 區塊 --------------------
    def list_blocks(self, preview_rows: int = 3) -> Dict[str, Any]:
        doc = self.require_document()
        items = []
        for i, (kind, obj) in enumerate(iter_block_items(doc)):
            if kind == "paragraph":
                items.append({
                    "block_index": i,
                    "type": "paragraph",
                    "text": obj.text,
                    "style": safe_style_name(obj.style),
                })
            else:
                items.append({
                    "block_index": i,
                    "type": "table",
                    "row_count": len(obj.rows),
                    "col_count": len(obj.columns) if obj.rows else 0,
                    "preview_rows": [[c.text for c in row.cells] for row in obj.rows[:preview_rows]],
                })
        return {"count": len(items), "items": items}

    # -------------------- 段落 --------------------
    def list_paragraphs(self, start: int = 0, limit: int = 50, include_empty: bool = True) -> Dict[str, Any]:
        doc = self.require_document()
        items = []
        for idx, p in enumerate(doc.paragraphs):
            if idx < start:
                continue
            if not include_empty and not p.text.strip():
                continue
            items.append(paragraph_to_dict(p, idx))
            if len(items) >= limit:
                break
        return {
            "start": start,
            "limit": limit,
            "count": len(items),
            "total": len(doc.paragraphs),
            "items": items,
        }

    def get_paragraph(self, index: int) -> Dict[str, Any]:
        doc = self.require_document()
        if index < 0 or index >= len(doc.paragraphs):
            raise IndexError(f"paragraph index 超出範圍: {index}")
        p = doc.paragraphs[index]
        return {
            "paragraph": paragraph_to_dict(p, index),
            "runs": [run_to_dict(r, i) for i, r in enumerate(p.runs)],
        }

    def set_paragraph_text(self, index: int, text: str) -> Dict[str, Any]:
        doc = self.require_document()
        p = doc.paragraphs[index]
        old_text = p.text
        p.text = text
        self.dirty = True
        return {"index": index, "old_text": old_text, "new_text": p.text}

    def clear_paragraph(self, index: int) -> Dict[str, Any]:
        doc = self.require_document()
        p = doc.paragraphs[index]
        old = p.text
        p.clear()
        self.dirty = True
        return {"index": index, "old_text": old, "new_text": p.text}

    def insert_paragraph(self, text: str, index: Optional[int] = None, style: Optional[str] = None) -> Dict[str, Any]:
        doc = self.require_document()
        if index is None or index >= len(doc.paragraphs):
            p = doc.add_paragraph(text)
            if style:
                p.style = style
            self.dirty = True
            return {"mode": "append", "index": len(doc.paragraphs) - 1, "text": p.text}
        if index < 0:
            raise IndexError("index 不可小於 0")
        base = doc.paragraphs[index]
        new_p = base.insert_paragraph_before(text)
        if style:
            new_p.style = style
        self.dirty = True
        return {"mode": "insert_before", "index": index, "text": new_p.text}

    def append_paragraph_after(self, index: int, text: str) -> Dict[str, Any]:
        doc = self.require_document()
        new_para = clone_paragraph_after(doc.paragraphs[index], text=text)
        self.dirty = True
        return {"after_index": index, "text": new_para.text}

    def delete_paragraph_by_index(self, index: int) -> Dict[str, Any]:
        doc = self.require_document()
        target = doc.paragraphs[index]
        old_text = target.text
        delete_paragraph(target)
        self.dirty = True
        return {"index": index, "deleted_text": old_text}

    def move_paragraph(self, from_index: int, to_index: int) -> Dict[str, Any]:
        doc = self.require_document()
        if from_index == to_index:
            return {"from_index": from_index, "to_index": to_index, "moved": False}
        paragraphs = doc.paragraphs
        if from_index < 0 or from_index >= len(paragraphs) or to_index < 0 or to_index >= len(paragraphs):
            raise IndexError("paragraph index 超出範圍")
        src = paragraphs[from_index]
        ref = doc.paragraphs[to_index]
        move_paragraph_element(src, ref)
        self.dirty = True
        return {"from_index": from_index, "to_index": to_index, "moved": True}

    def set_paragraph_style(self, index: int, style: str) -> Dict[str, Any]:
        doc = self.require_document()
        p = doc.paragraphs[index]
        old = safe_style_name(p.style)
        p.style = style
        self.dirty = True
        return {"index": index, "old_style": old, "new_style": safe_style_name(p.style)}

    def set_paragraph_alignment(self, index: int, alignment: Optional[str]) -> Dict[str, Any]:
        doc = self.require_document()
        p = doc.paragraphs[index]
        old = safe_paragraph_alignment_name(p)
        p.alignment = para_alignment_from_name(alignment)
        self.dirty = True
        return {"index": index, "old_alignment": old, "new_alignment": safe_paragraph_alignment_name(p)}

    def set_paragraph_spacing(self, index: int, *, space_before=None, space_after=None, unit="pt") -> Dict[str, Any]:
        doc = self.require_document()
        p = doc.paragraphs[index]
        fmt = p.paragraph_format
        if space_before is not None:
            fmt.space_before = parse_length(space_before, unit)
        if space_after is not None:
            fmt.space_after = parse_length(space_after, unit)
        self.dirty = True
        return paragraph_to_dict(p, index)

    def set_paragraph_indent(self, index: int, *, left=None, right=None, first_line=None, unit="pt") -> Dict[str, Any]:
        doc = self.require_document()
        p = doc.paragraphs[index]
        fmt = p.paragraph_format
        if left is not None:
            fmt.left_indent = parse_length(left, unit)
        if right is not None:
            fmt.right_indent = parse_length(right, unit)
        if first_line is not None:
            fmt.first_line_indent = parse_length(first_line, unit)
        self.dirty = True
        return paragraph_to_dict(p, index)

    # -------------------- Runs --------------------
    def list_runs(self, paragraph_index: int) -> Dict[str, Any]:
        doc = self.require_document()
        p = doc.paragraphs[paragraph_index]
        return {
            "paragraph_index": paragraph_index,
            "run_count": len(p.runs),
            "items": [run_to_dict(r, i) for i, r in enumerate(p.runs)],
        }

    def get_run(self, paragraph_index: int, run_index: int) -> Dict[str, Any]:
        doc = self.require_document()
        p = doc.paragraphs[paragraph_index]
        r = ensure_run_index(p, run_index)
        return {"paragraph_index": paragraph_index, "run": run_to_dict(r, run_index)}

    def set_run_text(self, paragraph_index: int, run_index: int, text: str) -> Dict[str, Any]:
        doc = self.require_document()
        p = doc.paragraphs[paragraph_index]
        r = ensure_run_index(p, run_index)
        old = r.text
        r.text = text
        self.dirty = True
        return {"paragraph_index": paragraph_index, "run_index": run_index, "old_text": old, "new_text": r.text}

    def add_run(self, paragraph_index: int, text: str = "") -> Dict[str, Any]:
        doc = self.require_document()
        p = doc.paragraphs[paragraph_index]
        r = p.add_run(text)
        self.dirty = True
        return {"paragraph_index": paragraph_index, "run_index": len(p.runs) - 1, "text": r.text}

    def clear_runs(self, paragraph_index: int) -> Dict[str, Any]:
        doc = self.require_document()
        p = doc.paragraphs[paragraph_index]
        old_count = len(p.runs)
        old_text = p.text
        clear_paragraph_runs(p)
        self.dirty = True
        return {"paragraph_index": paragraph_index, "old_run_count": old_count, "old_text": old_text, "new_run_count": len(p.runs)}

    def set_run_style(
        self,
        paragraph_index: int,
        run_index: int,
        *,
        bold=None,
        italic=None,
        underline=None,
        font_name=None,
        font_size=None,
        font_size_unit="pt",
    ) -> Dict[str, Any]:
        doc = self.require_document()
        p = doc.paragraphs[paragraph_index]
        r = ensure_run_index(p, run_index)
        if bold is not None:
            r.bold = bool(bold)
        if italic is not None:
            r.italic = bool(italic)
        if underline is not None:
            r.underline = bool(underline)
        if font_name is not None:
            r.font.name = str(font_name)
        if font_size is not None:
            r.font.size = parse_length(font_size, font_size_unit)
        self.dirty = True
        return {"paragraph_index": paragraph_index, "run": run_to_dict(r, run_index)}

    # -------------------- 搜尋 / 取代 --------------------
    def find_text(self, keyword: str, ignore_case: bool = True, include_tables: bool = True) -> Dict[str, Any]:
        doc = self.require_document()
        hits = []
        target = keyword.lower() if ignore_case else keyword
        for idx, p in enumerate(doc.paragraphs):
            text = p.text or ""
            source = text.lower() if ignore_case else text
            if target in source:
                hits.append({"type": "paragraph", "index": idx, "text": text})
        if include_tables:
            for t_idx, tbl in enumerate(doc.tables):
                for r_idx, row in enumerate(tbl.rows):
                    for c_idx, cell in enumerate(row.cells):
                        text = cell.text or ""
                        source = text.lower() if ignore_case else text
                        if target in source:
                            hits.append({
                                "type": "table_cell",
                                "table_index": t_idx,
                                "row_index": r_idx,
                                "col_index": c_idx,
                                "text": text,
                            })
        return {"keyword": keyword, "count": len(hits), "hits": hits}

    def replace_text(self, old: str, new: str, count: int = -1, paragraph_only: bool = False) -> Dict[str, Any]:
        doc = self.require_document()
        replaced = 0
        for p in doc.paragraphs:
            if old in p.text:
                occurrences = p.text.count(old)
                if count >= 0:
                    remaining = count - replaced
                    if remaining <= 0:
                        break
                    real_n = min(occurrences, remaining)
                    p.text = p.text.replace(old, new, real_n)
                    replaced += real_n
                else:
                    p.text = p.text.replace(old, new)
                    replaced += occurrences
        if not paragraph_only and (count < 0 or replaced < count):
            stop = False
            for tbl in doc.tables:
                for row in tbl.rows:
                    for cell in row.cells:
                        if old in cell.text:
                            occurrences = cell.text.count(old)
                            if count >= 0:
                                remaining = count - replaced
                                if remaining <= 0:
                                    stop = True
                                    break
                                real_n = min(occurrences, remaining)
                                cell.text = cell.text.replace(old, new, real_n)
                                replaced += real_n
                            else:
                                cell.text = cell.text.replace(old, new)
                                replaced += occurrences
                    if stop:
                        break
                if stop:
                    break
        if replaced > 0:
            self.dirty = True
        return {"old": old, "new": new, "replaced_count": replaced}

    def replace_in_paragraph(self, index: int, old: str, new: str, count: int = -1) -> Dict[str, Any]:
        doc = self.require_document()
        p = doc.paragraphs[index]
        old_text = p.text
        if count >= 0:
            p.text = p.text.replace(old, new, count)
        else:
            p.text = p.text.replace(old, new)
        self.dirty = True
        return {"index": index, "old_text": old_text, "new_text": p.text}

    # -------------------- 標題 --------------------
    def add_heading(self, text: str, level: int = 1) -> Dict[str, Any]:
        doc = self.require_document()
        p = doc.add_heading(text, level=level)
        self.dirty = True
        return {"text": p.text, "level": level, "index": len(doc.paragraphs) - 1}

    def get_outline(self) -> Dict[str, Any]:
        doc = self.require_document()
        items = []
        for idx, p in enumerate(doc.paragraphs):
            style_name = safe_style_name(p.style) or ""
            if style_name.startswith("Heading"):
                level = None
                parts = style_name.split()
                if len(parts) >= 2 and parts[-1].isdigit():
                    level = int(parts[-1])
                items.append({"index": idx, "text": p.text, "style": style_name, "level": level})
        return {"count": len(items), "items": items}

    # -------------------- 表格 --------------------
    def list_tables(self, preview_rows: int = 5) -> Dict[str, Any]:
        doc = self.require_document()
        items = [table_to_dict(tbl, idx, preview_rows=preview_rows) for idx, tbl in enumerate(doc.tables)]
        return {"count": len(items), "items": items}

    def get_table(self, index: int) -> Dict[str, Any]:
        doc = self.require_document()
        tbl = doc.tables[index]
        rows = []
        for r_idx, row in enumerate(tbl.rows):
            rows.append({"row_index": r_idx, "cells": [cell.text for cell in row.cells]})
        return {
            "index": index,
            "row_count": len(tbl.rows),
            "col_count": len(tbl.columns) if tbl.rows else 0,
            "style": safe_style_name(tbl.style),
            "rows": rows,
        }

    def add_table(self, rows: int, cols: int, style: Optional[str] = None, data: Optional[List[List[Any]]] = None) -> Dict[str, Any]:
        doc = self.require_document()
        if rows <= 0 or cols <= 0:
            raise ValueError("rows / cols 必須 > 0")
        tbl = doc.add_table(rows=rows, cols=cols)
        if style:
            tbl.style = style
        if data:
            for r_idx, row in enumerate(data[:rows]):
                for c_idx, value in enumerate(row[:cols]):
                    tbl.cell(r_idx, c_idx).text = "" if value is None else str(value)
        self.dirty = True
        return {"index": len(doc.tables) - 1, "row_count": len(tbl.rows), "col_count": len(tbl.columns)}

    def set_table_cell(self, table_index: int, row_index: int, col_index: int, text: str) -> Dict[str, Any]:
        doc = self.require_document()
        tbl = doc.tables[table_index]
        cell = tbl.cell(row_index, col_index)
        old_text = cell.text
        set_cell_text(cell, text)
        self.dirty = True
        return {
            "table_index": table_index,
            "row_index": row_index,
            "col_index": col_index,
            "old_text": old_text,
            "new_text": cell.text,
        }

    def append_table_row(self, table_index: int, values: List[Any]) -> Dict[str, Any]:
        doc = self.require_document()
        tbl = doc.tables[table_index]
        row = tbl.add_row()
        for i, cell in enumerate(row.cells):
            if i < len(values):
                cell.text = "" if values[i] is None else str(values[i])
        self.dirty = True
        return {"table_index": table_index, "row_count": len(tbl.rows), "appended_values": values}

    def insert_table_row(self, table_index: int, row_index: int, values: Optional[List[Any]] = None) -> Dict[str, Any]:
        doc = self.require_document()
        tbl = doc.tables[table_index]
        col_count = len(tbl.columns)
        data = []
        inserted_values = values or []
        inserted_row = ["" if i >= len(inserted_values) or inserted_values[i] is None else str(inserted_values[i]) for i in range(col_count)]
        for i, row in enumerate(tbl.rows):
            if i == row_index:
                data.append(inserted_row)
            data.append([cell.text for cell in row.cells])
        if row_index >= len(tbl.rows):
            data.append(inserted_row)
        style = safe_style_name(tbl.style)
        delete_table(tbl)
        new_tbl = doc.add_table(rows=len(data), cols=col_count)
        if style:
            new_tbl.style = style
        for r_idx, row_values in enumerate(data):
            for c_idx, value in enumerate(row_values):
                new_tbl.cell(r_idx, c_idx).text = value
        self.dirty = True
        return {"table_index": table_index, "inserted_row_index": row_index, "row_count": len(new_tbl.rows)}

    def delete_table_row(self, table_index: int, row_index: int) -> Dict[str, Any]:
        doc = self.require_document()
        tbl = doc.tables[table_index]
        if row_index < 0 or row_index >= len(tbl.rows):
            raise IndexError("row_index 超出範圍")
        old_values = [cell.text for cell in tbl.rows[row_index].cells]
        remove_row(tbl, tbl.rows[row_index])
        self.dirty = True
        return {"table_index": table_index, "deleted_row_index": row_index, "deleted_values": old_values, "row_count": len(tbl.rows)}

    def delete_table_by_index(self, table_index: int) -> Dict[str, Any]:
        doc = self.require_document()
        tbl = doc.tables[table_index]
        info = {"table_index": table_index, "row_count": len(tbl.rows), "col_count": len(tbl.columns) if tbl.rows else 0}
        delete_table(tbl)
        self.dirty = True
        return info

    # -------------------- sections --------------------
    def get_sections(self) -> Dict[str, Any]:
        doc = self.require_document()
        items = []
        for idx, sec in enumerate(doc.sections):
            items.append({
                "index": idx,
                "start_type": getattr(sec.start_type, "name", None),
                "page_width": int(sec.page_width) if sec.page_width is not None else None,
                "page_height": int(sec.page_height) if sec.page_height is not None else None,
                "left_margin": int(sec.left_margin) if sec.left_margin is not None else None,
                "right_margin": int(sec.right_margin) if sec.right_margin is not None else None,
                "top_margin": int(sec.top_margin) if sec.top_margin is not None else None,
                "bottom_margin": int(sec.bottom_margin) if sec.bottom_margin is not None else None,
                "header_distance": int(sec.header_distance) if sec.header_distance is not None else None,
                "footer_distance": int(sec.footer_distance) if sec.footer_distance is not None else None,
            })
        return {"count": len(items), "items": items}

    def set_page_size(self, section_index: int, width: float, height: float, unit: str = "cm") -> Dict[str, Any]:
        doc = self.require_document()
        sec = doc.sections[section_index]
        sec.page_width = parse_length(width, unit)
        sec.page_height = parse_length(height, unit)
        self.dirty = True
        return self.get_sections()["items"][section_index]

    def set_section_margins(self, section_index: int, *, left=None, right=None, top=None, bottom=None, unit="cm") -> Dict[str, Any]:
        doc = self.require_document()
        sec = doc.sections[section_index]
        if left is not None:
            sec.left_margin = parse_length(left, unit)
        if right is not None:
            sec.right_margin = parse_length(right, unit)
        if top is not None:
            sec.top_margin = parse_length(top, unit)
        if bottom is not None:
            sec.bottom_margin = parse_length(bottom, unit)
        self.dirty = True
        return self.get_sections()["items"][section_index]

    def add_page_break(self) -> Dict[str, Any]:
        doc = self.require_document()
        p = doc.add_paragraph()
        r = p.add_run()
        r.add_break(WD_BREAK.PAGE)
        self.dirty = True
        return {"paragraph_index": len(doc.paragraphs) - 1, "type": "page_break"}

    def add_section_break(self, start_type: str = "new_page") -> Dict[str, Any]:
        doc = self.require_document()
        sec = doc.add_section(section_start_from_name(start_type))
        self.dirty = True
        return {"section_count": len(doc.sections), "start_type": getattr(sec.start_type, "name", None)}

    # -------------------- header / footer --------------------
    def list_headers_footers(self) -> Dict[str, Any]:
        doc = self.require_document()
        items = []
        for idx, sec in enumerate(doc.sections):
            items.append({
                "section_index": idx,
                "header_texts": [p.text for p in sec.header.paragraphs],
                "footer_texts": [p.text for p in sec.footer.paragraphs],
            })
        return {"count": len(items), "items": items}

    def get_header_text(self, section_index: int) -> Dict[str, Any]:
        doc = self.require_document()
        sec = doc.sections[section_index]
        return {"section_index": section_index, "texts": [p.text for p in sec.header.paragraphs]}

    def get_footer_text(self, section_index: int) -> Dict[str, Any]:
        doc = self.require_document()
        sec = doc.sections[section_index]
        return {"section_index": section_index, "texts": [p.text for p in sec.footer.paragraphs]}

    def set_header_text(self, section_index: int, text: str, clear_first: bool = True) -> Dict[str, Any]:
        doc = self.require_document()
        sec = doc.sections[section_index]
        out = set_header_footer_text(sec, "header", text, clear_first=clear_first)
        self.dirty = True
        return {"section_index": section_index, **out}

    def set_footer_text(self, section_index: int, text: str, clear_first: bool = True) -> Dict[str, Any]:
        doc = self.require_document()
        sec = doc.sections[section_index]
        out = set_header_footer_text(sec, "footer", text, clear_first=clear_first)
        self.dirty = True
        return {"section_index": section_index, **out}

    # -------------------- 圖片 --------------------
    def add_picture(
        self,
        image_path: str,
        width: Optional[float] = None,
        height: Optional[float] = None,
        unit: str = "cm",
    ) -> Dict[str, Any]:
        doc = self.require_document()
        if not os.path.exists(image_path):
            raise FileNotFoundError(f"圖片不存在: {image_path}")
        kwargs = {}
        if width is not None:
            kwargs["width"] = parse_length(width, unit)
        if height is not None:
            kwargs["height"] = parse_length(height, unit)
        doc.add_picture(image_path, **kwargs)
        self.dirty = True
        return {
            "image_path": image_path,
            "width": width,
            "height": height,
            "unit": unit,
            "paragraph_count": len(doc.paragraphs),
        }


# ============================================================
# Dispatcher
# ============================================================

class CommandDispatcher:
    def __init__(self):
        self.session = DocSession()
        self.handlers = {
            # basic
            "ping": self.cmd_ping,
            "help": self.cmd_help,
            # document
            "new_document": self.cmd_new_document,
            "open_document": self.cmd_open_document,
            "save_document": self.cmd_save_document,
            "close_document": self.cmd_close_document,
            "get_document_summary": self.cmd_get_document_summary,
            "get_document_stats": self.cmd_get_document_stats,
            "get_full_text": self.cmd_get_full_text,
            # metadata
            "set_metadata": self.cmd_set_metadata,
            "get_metadata": self.cmd_get_metadata,
            "set_core_property": self.cmd_set_core_property,
            "get_core_properties": self.cmd_get_core_properties,
            # structure
            "list_blocks": self.cmd_list_blocks,
            "list_paragraphs": self.cmd_list_paragraphs,
            "list_tables": self.cmd_list_tables,
            "get_sections": self.cmd_get_sections,
            "list_headers_footers": self.cmd_list_headers_footers,
            # paragraph
            "get_paragraph": self.cmd_get_paragraph,
            "set_paragraph_text": self.cmd_set_paragraph_text,
            "clear_paragraph": self.cmd_clear_paragraph,
            "insert_paragraph": self.cmd_insert_paragraph,
            "append_paragraph_after": self.cmd_append_paragraph_after,
            "delete_paragraph": self.cmd_delete_paragraph,
            "move_paragraph": self.cmd_move_paragraph,
            "set_paragraph_style": self.cmd_set_paragraph_style,
            "set_paragraph_alignment": self.cmd_set_paragraph_alignment,
            "set_paragraph_spacing": self.cmd_set_paragraph_spacing,
            "set_paragraph_indent": self.cmd_set_paragraph_indent,
            # runs
            "list_runs": self.cmd_list_runs,
            "get_run": self.cmd_get_run,
            "set_run_text": self.cmd_set_run_text,
            "add_run": self.cmd_add_run,
            "clear_runs": self.cmd_clear_runs,
            "set_run_style": self.cmd_set_run_style,
            # search/replace
            "find_text": self.cmd_find_text,
            "replace_text": self.cmd_replace_text,
            "replace_in_paragraph": self.cmd_replace_in_paragraph,
            # heading
            "add_heading": self.cmd_add_heading,
            "get_outline": self.cmd_get_outline,
            # table
            "get_table": self.cmd_get_table,
            "add_table": self.cmd_add_table,
            "set_table_cell": self.cmd_set_table_cell,
            "append_table_row": self.cmd_append_table_row,
            "insert_table_row": self.cmd_insert_table_row,
            "delete_table_row": self.cmd_delete_table_row,
            "delete_table": self.cmd_delete_table,
            # section
            "set_page_size": self.cmd_set_page_size,
            "set_section_margins": self.cmd_set_section_margins,
            "add_page_break": self.cmd_add_page_break,
            "add_section_break": self.cmd_add_section_break,
            # header/footer
            "get_header_text": self.cmd_get_header_text,
            "get_footer_text": self.cmd_get_footer_text,
            "set_header_text": self.cmd_set_header_text,
            "set_footer_text": self.cmd_set_footer_text,
            # image
            "add_picture": self.cmd_add_picture,
        }

    def dispatch(self, request: Dict[str, Any]) -> Dict[str, Any]:
        command = request.get("command")
        args = request.get("args") or {}
        if not isinstance(command, str) or not command:
            raise ValueError("request.command 必須是非空字串")
        if not isinstance(args, dict):
            raise ValueError("request.args 必須是 object")
        handler = self.handlers.get(command)
        if handler is None:
            raise ValueError(f"未知 command: {command}")
        return handler(args)

    # basic
    def cmd_ping(self, args: Dict[str, Any]) -> Dict[str, Any]:
        return {"message": "pong", "session_open": self.session.is_open(), "path": self.session.path, "dirty": self.session.dirty}

    def cmd_help(self, args: Dict[str, Any]) -> Dict[str, Any]:
        return {"commands": sorted(self.handlers.keys())}

    # document
    def cmd_new_document(self, args: Dict[str, Any]) -> Dict[str, Any]:
        return self.session.new_document()

    def cmd_open_document(self, args: Dict[str, Any]) -> Dict[str, Any]:
        return self.session.open_document(str(args["path"]))

    def cmd_save_document(self, args: Dict[str, Any]) -> Dict[str, Any]:
        return self.session.save_document(args.get("path"))

    def cmd_close_document(self, args: Dict[str, Any]) -> Dict[str, Any]:
        return self.session.close_document()

    def cmd_get_document_summary(self, args: Dict[str, Any]) -> Dict[str, Any]:
        return self.session.get_document_summary()

    def cmd_get_document_stats(self, args: Dict[str, Any]) -> Dict[str, Any]:
        return self.session.get_document_stats()

    def cmd_get_full_text(self, args: Dict[str, Any]) -> Dict[str, Any]:
        return self.session.get_full_text(joiner=str(args.get("joiner", "\n")))

    # metadata
    def cmd_set_metadata(self, args: Dict[str, Any]) -> Dict[str, Any]:
        return self.session.set_metadata(str(args["key"]), args.get("value"))

    def cmd_get_metadata(self, args: Dict[str, Any]) -> Dict[str, Any]:
        key = args.get("key")
        return self.session.get_metadata(None if key is None else str(key))

    def cmd_set_core_property(self, args: Dict[str, Any]) -> Dict[str, Any]:
        return self.session.set_core_property(str(args["key"]), args.get("value"))

    def cmd_get_core_properties(self, args: Dict[str, Any]) -> Dict[str, Any]:
        return self.session.get_core_properties()

    # structure
    def cmd_list_blocks(self, args: Dict[str, Any]) -> Dict[str, Any]:
        return self.session.list_blocks(preview_rows=int(args.get("preview_rows", 3)))

    def cmd_list_paragraphs(self, args: Dict[str, Any]) -> Dict[str, Any]:
        return self.session.list_paragraphs(
            start=int(args.get("start", 0)),
            limit=int(args.get("limit", 50)),
            include_empty=bool(args.get("include_empty", True)),
        )

    def cmd_list_tables(self, args: Dict[str, Any]) -> Dict[str, Any]:
        return self.session.list_tables(preview_rows=int(args.get("preview_rows", 5)))

    def cmd_get_sections(self, args: Dict[str, Any]) -> Dict[str, Any]:
        return self.session.get_sections()

    def cmd_list_headers_footers(self, args: Dict[str, Any]) -> Dict[str, Any]:
        return self.session.list_headers_footers()

    # paragraph
    def cmd_get_paragraph(self, args: Dict[str, Any]) -> Dict[str, Any]:
        return self.session.get_paragraph(int(args["index"]))

    def cmd_set_paragraph_text(self, args: Dict[str, Any]) -> Dict[str, Any]:
        return self.session.set_paragraph_text(int(args["index"]), str(args.get("text", "")))

    def cmd_clear_paragraph(self, args: Dict[str, Any]) -> Dict[str, Any]:
        return self.session.clear_paragraph(int(args["index"]))

    def cmd_insert_paragraph(self, args: Dict[str, Any]) -> Dict[str, Any]:
        index = args.get("index")
        return self.session.insert_paragraph(
            text=str(args.get("text", "")),
            index=None if index is None else int(index),
            style=args.get("style"),
        )

    def cmd_append_paragraph_after(self, args: Dict[str, Any]) -> Dict[str, Any]:
        return self.session.append_paragraph_after(int(args["index"]), str(args.get("text", "")))

    def cmd_delete_paragraph(self, args: Dict[str, Any]) -> Dict[str, Any]:
        return self.session.delete_paragraph_by_index(int(args["index"]))

    def cmd_move_paragraph(self, args: Dict[str, Any]) -> Dict[str, Any]:
        return self.session.move_paragraph(int(args["from_index"]), int(args["to_index"]))

    def cmd_set_paragraph_style(self, args: Dict[str, Any]) -> Dict[str, Any]:
        return self.session.set_paragraph_style(int(args["index"]), str(args["style"]))

    def cmd_set_paragraph_alignment(self, args: Dict[str, Any]) -> Dict[str, Any]:
        return self.session.set_paragraph_alignment(int(args["index"]), args.get("alignment"))

    def cmd_set_paragraph_spacing(self, args: Dict[str, Any]) -> Dict[str, Any]:
        return self.session.set_paragraph_spacing(
            int(args["index"]),
            space_before=args.get("space_before"),
            space_after=args.get("space_after"),
            unit=str(args.get("unit", "pt")),
        )

    def cmd_set_paragraph_indent(self, args: Dict[str, Any]) -> Dict[str, Any]:
        return self.session.set_paragraph_indent(
            int(args["index"]),
            left=args.get("left"),
            right=args.get("right"),
            first_line=args.get("first_line"),
            unit=str(args.get("unit", "pt")),
        )

    # runs
    def cmd_list_runs(self, args: Dict[str, Any]) -> Dict[str, Any]:
        return self.session.list_runs(int(args["paragraph_index"]))

    def cmd_get_run(self, args: Dict[str, Any]) -> Dict[str, Any]:
        return self.session.get_run(int(args["paragraph_index"]), int(args["run_index"]))

    def cmd_set_run_text(self, args: Dict[str, Any]) -> Dict[str, Any]:
        return self.session.set_run_text(int(args["paragraph_index"]), int(args["run_index"]), str(args.get("text", "")))

    def cmd_add_run(self, args: Dict[str, Any]) -> Dict[str, Any]:
        return self.session.add_run(int(args["paragraph_index"]), str(args.get("text", "")))

    def cmd_clear_runs(self, args: Dict[str, Any]) -> Dict[str, Any]:
        return self.session.clear_runs(int(args["paragraph_index"]))

    def cmd_set_run_style(self, args: Dict[str, Any]) -> Dict[str, Any]:
        return self.session.set_run_style(
            int(args["paragraph_index"]),
            int(args["run_index"]),
            bold=args.get("bold"),
            italic=args.get("italic"),
            underline=args.get("underline"),
            font_name=args.get("font_name"),
            font_size=args.get("font_size"),
            font_size_unit=str(args.get("font_size_unit", "pt")),
        )

    # search/replace
    def cmd_find_text(self, args: Dict[str, Any]) -> Dict[str, Any]:
        return self.session.find_text(
            keyword=str(args["keyword"]),
            ignore_case=bool(args.get("ignore_case", True)),
            include_tables=bool(args.get("include_tables", True)),
        )

    def cmd_replace_text(self, args: Dict[str, Any]) -> Dict[str, Any]:
        return self.session.replace_text(
            old=str(args["old"]),
            new=str(args.get("new", "")),
            count=int(args.get("count", -1)),
            paragraph_only=bool(args.get("paragraph_only", False)),
        )

    def cmd_replace_in_paragraph(self, args: Dict[str, Any]) -> Dict[str, Any]:
        return self.session.replace_in_paragraph(
            int(args["index"]),
            str(args["old"]),
            str(args.get("new", "")),
            int(args.get("count", -1)),
        )

    # heading
    def cmd_add_heading(self, args: Dict[str, Any]) -> Dict[str, Any]:
        return self.session.add_heading(str(args["text"]), int(args.get("level", 1)))

    def cmd_get_outline(self, args: Dict[str, Any]) -> Dict[str, Any]:
        return self.session.get_outline()

    # table
    def cmd_get_table(self, args: Dict[str, Any]) -> Dict[str, Any]:
        return self.session.get_table(int(args["index"]))

    def cmd_add_table(self, args: Dict[str, Any]) -> Dict[str, Any]:
        return self.session.add_table(
            rows=int(args["rows"]),
            cols=int(args["cols"]),
            style=args.get("style"),
            data=args.get("data"),
        )

    def cmd_set_table_cell(self, args: Dict[str, Any]) -> Dict[str, Any]:
        return self.session.set_table_cell(
            table_index=int(args["table_index"]),
            row_index=int(args["row_index"]),
            col_index=int(args["col_index"]),
            text=str(args.get("text", "")),
        )

    def cmd_append_table_row(self, args: Dict[str, Any]) -> Dict[str, Any]:
        values = args.get("values") or []
        if not isinstance(values, list):
            raise ValueError("values 必須是 list")
        return self.session.append_table_row(int(args["table_index"]), values)

    def cmd_insert_table_row(self, args: Dict[str, Any]) -> Dict[str, Any]:
        values = args.get("values") or []
        if not isinstance(values, list):
            raise ValueError("values 必須是 list")
        return self.session.insert_table_row(int(args["table_index"]), int(args["row_index"]), values)

    def cmd_delete_table_row(self, args: Dict[str, Any]) -> Dict[str, Any]:
        return self.session.delete_table_row(int(args["table_index"]), int(args["row_index"]))

    def cmd_delete_table(self, args: Dict[str, Any]) -> Dict[str, Any]:
        return self.session.delete_table_by_index(int(args["table_index"]))

    # sections
    def cmd_set_page_size(self, args: Dict[str, Any]) -> Dict[str, Any]:
        return self.session.set_page_size(
            int(args.get("section_index", 0)),
            float(args["width"]),
            float(args["height"]),
            str(args.get("unit", "cm")),
        )

    def cmd_set_section_margins(self, args: Dict[str, Any]) -> Dict[str, Any]:
        return self.session.set_section_margins(
            int(args.get("section_index", 0)),
            left=args.get("left"),
            right=args.get("right"),
            top=args.get("top"),
            bottom=args.get("bottom"),
            unit=str(args.get("unit", "cm")),
        )

    def cmd_add_page_break(self, args: Dict[str, Any]) -> Dict[str, Any]:
        return self.session.add_page_break()

    def cmd_add_section_break(self, args: Dict[str, Any]) -> Dict[str, Any]:
        return self.session.add_section_break(str(args.get("start_type", "new_page")))

    # header/footer
    def cmd_get_header_text(self, args: Dict[str, Any]) -> Dict[str, Any]:
        return self.session.get_header_text(int(args.get("section_index", 0)))

    def cmd_get_footer_text(self, args: Dict[str, Any]) -> Dict[str, Any]:
        return self.session.get_footer_text(int(args.get("section_index", 0)))

    def cmd_set_header_text(self, args: Dict[str, Any]) -> Dict[str, Any]:
        return self.session.set_header_text(
            int(args.get("section_index", 0)),
            str(args.get("text", "")),
            bool(args.get("clear_first", True)),
        )

    def cmd_set_footer_text(self, args: Dict[str, Any]) -> Dict[str, Any]:
        return self.session.set_footer_text(
            int(args.get("section_index", 0)),
            str(args.get("text", "")),
            bool(args.get("clear_first", True)),
        )

    # image
    def cmd_add_picture(self, args: Dict[str, Any]) -> Dict[str, Any]:
        return self.session.add_picture(
            image_path=str(args["image_path"]),
            width=args.get("width"),
            height=args.get("height"),
            unit=str(args.get("unit", "cm")),
        )


# ============================================================
# Main loop
# ============================================================

def main() -> int:
    dispatcher = CommandDispatcher()
    eprint("[docx_stdio] started")
    for raw in sys.stdin:
        line = raw.strip()
        if not line:
            continue
        req_id = None
        try:
            request = read_json_line(line)
            req_id = request.get("id")
            result = dispatcher.dispatch(request)
            print(json_response(req_id, True, result=result), flush=True)
        except Exception as exc:
            err = {
                "type": exc.__class__.__name__,
                "message": str(exc),
                "traceback": traceback.format_exc(limit=10),
            }
            print(json_response(req_id, False, error=err), flush=True)
    eprint("[docx_stdio] stopped")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
