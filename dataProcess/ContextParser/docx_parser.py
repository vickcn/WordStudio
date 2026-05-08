#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
DOCX parser for WordStudio.

DOC-only scope:
- preview / parse
- extract
- segment
- chunk
- process
"""

from __future__ import annotations

import json
import logging
import os
import re
import shutil
import subprocess
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

try:
    from docx import Document
    from docx.document import Document as DocxDocument
    from docx.oxml import CT_P, CT_Tbl

    PYTHON_DOCX_AVAILABLE = True
except Exception:
    Document = None  # type: ignore
    DocxDocument = Any  # type: ignore
    CT_P = object  # type: ignore
    CT_Tbl = object  # type: ignore
    PYTHON_DOCX_AVAILABLE = False


m_fn = os.path.basename(__file__).replace(".py", "")
m_config_file = os.path.join(
    os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__)))),
    "config.json",
)


def _setup_logger() -> logging.Logger:
    logger = logging.getLogger(m_fn)
    if not logger.handlers:
        logger.setLevel(logging.INFO)
        handler = logging.StreamHandler()
        handler.setFormatter(logging.Formatter("[%(levelname)s] %(message)s"))
        logger.addHandler(handler)
    return logger


m_logger = _setup_logger()


def _load_config() -> Dict[str, Any]:
    if not os.path.exists(m_config_file):
        return {}
    try:
        with open(m_config_file, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {}


m_config = _load_config()


# ============================================================
# Helpers
# ============================================================


def _require_docx() -> None:
    if not PYTHON_DOCX_AVAILABLE:
        raise ImportError("python-docx is required: pip install python-docx")


def safe_convert_to_pt(length_obj: Any) -> float:
    if length_obj is None:
        return 0.0
    try:
        return float(length_obj.pt) if hasattr(length_obj, "pt") else 0.0
    except Exception:
        return 0.0


def _find_paragraph(doc: DocxDocument, element: Any) -> Optional[Any]:
    for para in doc.paragraphs:
        if para._element == element:
            return para
    return None


def _find_table(doc: DocxDocument, element: Any) -> Optional[Any]:
    for table in doc.tables:
        if table._element == element:
            return table
    return None


def _normalize_input_to_docx(file_path: str) -> str:
    if not os.path.exists(file_path):
        raise FileNotFoundError(f"file not found: {file_path}")

    suffix = Path(file_path).suffix.lower()
    if suffix == ".docx":
        return file_path
    if suffix in {".doc", ".odt"}:
        return _convert_doc_to_docx(file_path)

    raise ValueError(f"unsupported file type: {file_path}. expected .doc / .docx / .odt")


def _convert_doc_to_docx(doc_file_path: str) -> str:
    src = Path(doc_file_path)
    dst = src.with_suffix(".docx")

    if dst.exists():
        try:
            if os.path.getmtime(dst) >= os.path.getmtime(src):
                return str(dst)
        except Exception:
            pass

    libreoffice_exe = shutil.which("libreoffice") or shutil.which("soffice")
    if not libreoffice_exe:
        cfg_exe = m_config.get("doc_conversion", {}).get("libreoffice_path", "")
        if cfg_exe and os.path.isfile(cfg_exe):
            libreoffice_exe = cfg_exe
    if libreoffice_exe:
        cmd = [
            libreoffice_exe,
            "--headless",
            "--convert-to",
            "docx",
            "--outdir",
            str(src.parent),
            str(src),
        ]
        try:
            proc = subprocess.run(cmd, capture_output=True, text=True, timeout=120)
            if proc.returncode == 0 and dst.exists():
                return str(dst)
            m_logger.warning(f"LibreOffice conversion failed: {proc.stderr}")
        except Exception as e:
            m_logger.warning(f"LibreOffice conversion failed: {e}")

    pandoc_exe = shutil.which("pandoc")
    if pandoc_exe:
        cmd = [pandoc_exe, str(src), "-o", str(dst)]
        try:
            proc = subprocess.run(cmd, capture_output=True, text=True, timeout=120)
            if proc.returncode == 0 and dst.exists():
                return str(dst)
            m_logger.warning(f"Pandoc conversion failed: {proc.stderr}")
        except Exception as e:
            m_logger.warning(f"Pandoc conversion failed: {e}")

    try:
        import win32com.client  # type: ignore

        word = win32com.client.Dispatch("Word.Application")
        word.Visible = False
        doc = word.Documents.Open(str(src.absolute()))
        doc.SaveAs2(str(dst.absolute()), FileFormat=16)
        doc.Close()
        word.Quit()
        if dst.exists():
            return str(dst)
    except Exception as e:
        m_logger.warning(f"Word COM conversion failed: {e}")

    raise ValueError(
        "failed to convert DOC/ODT to DOCX. install LibreOffice, pandoc, or Microsoft Word (COM)."
    )


def _extract_metadata(doc: DocxDocument, file_path: str) -> Dict[str, Any]:
    core = doc.core_properties
    return {
        "file_path": file_path,
        "source_type": "docx",
        "title": core.title,
        "author": core.author,
        "subject": core.subject,
        "created": str(core.created) if core.created else None,
        "modified": str(core.modified) if core.modified else None,
        "paragraph_count": len(doc.paragraphs),
        "table_count": len(doc.tables),
        "image_count": len(getattr(doc, "inline_shapes", []) or []),
    }


def _extract_metadata_text(meta: Dict[str, Any]) -> List[str]:
    lines: List[str] = []
    for key in ("title", "author", "subject", "created", "modified"):
        value = meta.get(key)
        if value:
            lines.append(f"{key}: {value}")
    return lines


def _paragraph_indent_level(para: Any) -> int:
    try:
        left_indent_pt = safe_convert_to_pt(para.paragraph_format.left_indent)
    except Exception:
        left_indent_pt = 0.0
    if left_indent_pt <= 0:
        return 0
    return max(int(round(left_indent_pt / 18.0)), 0)


def _heading_level_from_paragraph(para: Any) -> int:
    style_name = ""
    try:
        style_name = (para.style.name or "").strip()
    except Exception:
        style_name = ""

    match = re.match(r"^heading\s*(\d+)$", style_name, flags=re.IGNORECASE)
    if match:
        try:
            return max(int(match.group(1)), 1)
        except Exception:
            return 1

    try:
        ppr = para._element.pPr
        if ppr is not None and ppr.outlineLvl is not None:
            val = ppr.outlineLvl.val
            if val is not None:
                return int(val) + 1
    except Exception:
        pass
    return 0


def _table_to_rows(table: Any) -> List[List[str]]:
    rows: List[List[str]] = []
    for row in table.rows:
        rows.append([(cell.text or "").strip() for cell in row.cells])
    return rows


def _table_to_text(table: Any, table_format: str = "markdown") -> str:
    rows = _table_to_rows(table)
    if not rows:
        return ""

    table_format = (table_format or "markdown").lower().strip()
    max_cols = max(len(r) for r in rows)
    padded = [r + [""] * (max_cols - len(r)) for r in rows]

    if table_format == "text":
        return "\n".join(" | ".join(r) for r in padded)

    if table_format == "html":
        html_rows = []
        for r in padded:
            html_cells = "".join(f"<td>{c}</td>" for c in r)
            html_rows.append(f"<tr>{html_cells}</tr>")
        return "<table>" + "".join(html_rows) + "</table>"

    header = padded[0]
    sep = ["---"] * max_cols
    body = padded[1:]
    lines = [
        "| " + " | ".join(header) + " |",
        "| " + " | ".join(sep) + " |",
    ]
    lines.extend("| " + " | ".join(r) + " |" for r in body)
    return "\n".join(lines)


def _trim_text(text: str, max_len: int) -> str:
    text = text or ""
    if len(text) <= max_len:
        return text
    return text[:max_len] + "..."


def _dedup_strings(values: List[str]) -> List[str]:
    seen = set()
    result = []
    for value in values:
        if not isinstance(value, str):
            continue
        key = value.strip()
        if not key:
            continue
        lk = key.lower()
        if lk in seen:
            continue
        seen.add(lk)
        result.append(key)
    return result


def _collect_unit_tags(unit: Dict[str, Any]) -> List[str]:
    tags: List[str] = []
    for sc in unit.get("structure_chars", []) or []:
        sc_type = sc.get("type")
        if sc_type == "heading":
            lvl = sc.get("level")
            if lvl:
                tags.append(f"heading_level_{lvl}")
        elif sc_type == "table":
            table_id = sc.get("table_id")
            if table_id is not None:
                tags.append(f"table_{table_id}")

    text = (unit.get("unit_text") or "").strip()
    if text and any(sc.get("type") == "heading" for sc in unit.get("structure_chars", []) or []):
        tags.append(_trim_text(text, 64))

    return _dedup_strings(tags)


# ============================================================
# 1. Preview / Parse
# ============================================================


def preview(
    file_path: str,
    include_tables: bool = True,
    include_metadata: bool = False,
    separator: str = "\n\n",
    table_format: str = "text",
    **kwargs,
) -> str:
    _require_docx()
    docx_path = _normalize_input_to_docx(file_path)
    doc = Document(docx_path)

    lines: List[str] = []
    if include_metadata:
        lines.extend(_extract_metadata_text(_extract_metadata(doc, docx_path)))
        if lines:
            lines.append("")

    for element in doc.element.body:
        if isinstance(element, CT_P):
            para = _find_paragraph(doc, element)
            if para:
                text = (para.text or "").strip()
                if text:
                    lines.append(text)
        elif isinstance(element, CT_Tbl) and include_tables:
            table = _find_table(doc, element)
            if table:
                text = _table_to_text(table, table_format=table_format)
                if text:
                    lines.append(text)

    return separator.join(lines)


def parse(
    file_path: str,
    include_tables: bool = True,
    include_metadata: bool = False,
    separator: str = "\n\n",
    table_format: str = "text",
    **kwargs,
) -> str:
    return preview(
        file_path=file_path,
        include_tables=include_tables,
        include_metadata=include_metadata,
        separator=separator,
        table_format=table_format,
        **kwargs,
    )


# ============================================================
# 2. Extract
# ============================================================


def extract(
    file_path: str,
    include_tables: bool = True,
    table_format: str = "markdown",
    use_outline_level: bool = True,
    include_images: bool = True,
    image_placeholder: bool = True,
    **kwargs,
) -> Dict[str, Any]:
    _require_docx()
    docx_path = _normalize_input_to_docx(file_path)
    doc = Document(docx_path)

    metadata = _extract_metadata(doc, docx_path)
    unit_paras: List[Dict[str, Any]] = []

    order = 0
    table_id = 0
    has_headings = False

    for element in doc.element.body:
        if isinstance(element, CT_P):
            para = _find_paragraph(doc, element)
            if para is None:
                continue
            text = (para.text or "").strip()
            if not text:
                continue

            indent_level = _paragraph_indent_level(para)
            heading_level = _heading_level_from_paragraph(para) if use_outline_level else 0
            structure_chars: List[Dict[str, Any]] = []
            if heading_level > 0:
                has_headings = True
                structure_chars.append(
                    {
                        "type": "heading",
                        "level": heading_level,
                        "style": getattr(getattr(para, "style", None), "name", ""),
                    }
                )

            unit_paras.append(
                {
                    "order": order,
                    "unit_text": text,
                    "indent_level": indent_level,
                    "source": "paragraph",
                    "structure_chars": structure_chars,
                }
            )
            order += 1

        elif isinstance(element, CT_Tbl) and include_tables:
            table = _find_table(doc, element)
            if table is None:
                continue

            table_text = _table_to_text(table, table_format=table_format)
            if not table_text:
                continue

            unit_paras.append(
                {
                    "order": order,
                    "unit_text": table_text,
                    "indent_level": 0,
                    "source": "table",
                    "table_id": table_id,
                    "structure_chars": [
                        {
                            "type": "table",
                            "table_id": table_id,
                        }
                    ],
                }
            )
            table_id += 1
            order += 1

    if include_images:
        image_count = len(getattr(doc, "inline_shapes", []) or [])
        metadata["image_count"] = image_count
        if image_count > 0 and image_placeholder:
            metadata["images"] = [
                {
                    "id": i,
                    "placeholder": f"[IMAGE_PLACEHOLDER_{i}]",
                }
                for i in range(image_count)
            ]

    metadata["has_headings"] = has_headings

    return {
        "unit_paras": unit_paras,
        "metadata": metadata,
        "text": "\n\n".join(unit.get("unit_text", "") for unit in unit_paras),
    }


# ============================================================
# 3. Segment
# ============================================================


def _flush_segment(
    *,
    segments: List[Dict[str, Any]],
    text_parts: List[str],
    source_orders: List[int],
    tags: List[str],
    min_indent: Optional[int],
    separator: str,
) -> Tuple[List[str], List[int], List[str], Optional[int]]:
    if text_parts:
        segments.append(
            {
                "order": len(segments),
                "unit_text": separator.join(text_parts),
                "indent_level": min_indent if min_indent is not None else 0,
                "tags": _dedup_strings(tags),
                "source_orders": list(source_orders),
            }
        )
    return [], [], [], None


def _segment_by_char_count(
    unit_paras: List[Dict[str, Any]],
    suitable_char_count: int,
    max_char_multiplier: float,
    min_char_multiplier: float,
    separator: str,
) -> List[Dict[str, Any]]:
    segments: List[Dict[str, Any]] = []
    max_chars = max(int(suitable_char_count * max_char_multiplier), suitable_char_count)
    min_chars = max(int(suitable_char_count * min_char_multiplier), 1)

    text_parts: List[str] = []
    source_orders: List[int] = []
    tags: List[str] = []
    min_indent: Optional[int] = None
    current_chars = 0

    for idx, unit in enumerate(unit_paras):
        text = (unit.get("unit_text") or "").strip()
        if not text:
            continue

        if text_parts and current_chars >= min_chars and current_chars + len(text) > max_chars:
            text_parts, source_orders, tags, min_indent = _flush_segment(
                segments=segments,
                text_parts=text_parts,
                source_orders=source_orders,
                tags=tags,
                min_indent=min_indent,
                separator=separator,
            )
            current_chars = 0

        text_parts.append(text)
        source_orders.append(unit.get("order", idx))
        tags.extend(_collect_unit_tags(unit))
        indent = unit.get("indent_level", 0)
        min_indent = indent if min_indent is None else min(min_indent, indent)
        current_chars += len(text)

    if text_parts:
        _flush_segment(
            segments=segments,
            text_parts=text_parts,
            source_orders=source_orders,
            tags=tags,
            min_indent=min_indent,
            separator=separator,
        )

    return segments


def _segment_by_structure(
    unit_paras: List[Dict[str, Any]],
    suitable_char_count: int,
    max_char_multiplier: float,
    min_char_multiplier: float,
    separator: str,
) -> List[Dict[str, Any]]:
    segments: List[Dict[str, Any]] = []
    max_chars = max(int(suitable_char_count * max_char_multiplier), suitable_char_count)
    min_chars = max(int(suitable_char_count * min_char_multiplier), 1)

    text_parts: List[str] = []
    source_orders: List[int] = []
    tags: List[str] = []
    min_indent: Optional[int] = None
    current_chars = 0

    for idx, unit in enumerate(unit_paras):
        text = (unit.get("unit_text") or "").strip()
        if not text:
            continue

        structure_chars = unit.get("structure_chars", []) or []
        is_heading = any(sc.get("type") == "heading" for sc in structure_chars)

        if is_heading and text_parts:
            if current_chars >= min_chars:
                text_parts, source_orders, tags, min_indent = _flush_segment(
                    segments=segments,
                    text_parts=text_parts,
                    source_orders=source_orders,
                    tags=tags,
                    min_indent=min_indent,
                    separator=separator,
                )
                current_chars = 0

        if text_parts and current_chars >= min_chars and current_chars + len(text) > max_chars:
            text_parts, source_orders, tags, min_indent = _flush_segment(
                segments=segments,
                text_parts=text_parts,
                source_orders=source_orders,
                tags=tags,
                min_indent=min_indent,
                separator=separator,
            )
            current_chars = 0

        text_parts.append(text)
        source_orders.append(unit.get("order", idx))
        tags.extend(_collect_unit_tags(unit))
        indent = unit.get("indent_level", 0)
        min_indent = indent if min_indent is None else min(min_indent, indent)
        current_chars += len(text)

    if text_parts:
        _flush_segment(
            segments=segments,
            text_parts=text_parts,
            source_orders=source_orders,
            tags=tags,
            min_indent=min_indent,
            separator=separator,
        )

    return segments


def segment(
    unit_paras: List[Dict[str, Any]],
    suitable_char_count: int = 500,
    segment_mode: str = "structure",
    max_char_multiplier: float = 1.5,
    min_char_multiplier: float = 0.5,
    separator: str = "\n",
    use_advanced_structure: bool = True,
    metadata: Optional[Dict[str, Any]] = None,
    **kwargs,
) -> List[Dict[str, Any]]:
    if not unit_paras:
        return []

    mode = (segment_mode or "structure").lower().strip()
    if mode not in {"structure", "char_count"}:
        raise ValueError("segment_mode must be one of: structure, char_count")

    if mode == "char_count":
        return _segment_by_char_count(
            unit_paras=unit_paras,
            suitable_char_count=suitable_char_count,
            max_char_multiplier=max_char_multiplier,
            min_char_multiplier=min_char_multiplier,
            separator=separator,
        )

    return _segment_by_structure(
        unit_paras=unit_paras,
        suitable_char_count=suitable_char_count,
        max_char_multiplier=max_char_multiplier,
        min_char_multiplier=min_char_multiplier,
        separator=separator,
    )


# ============================================================
# 4. Chunk
# ============================================================


_STOPWORDS = {
    "the",
    "and",
    "for",
    "with",
    "that",
    "this",
    "from",
    "are",
    "was",
    "were",
    "have",
    "has",
    "had",
    "not",
    "you",
    "your",
    "but",
    "can",
    "will",
    "shall",
    "to",
    "of",
    "in",
    "on",
    "at",
    "by",
    "as",
    "or",
    "an",
    "a",
}


def _simple_keywords(text: str, max_keywords: int = 8) -> List[str]:
    tokens = re.findall(r"[A-Za-z0-9_\-\u4e00-\u9fff]{2,}", text or "")
    results: List[str] = []
    seen = set()

    for token in tokens:
        clean = token.strip()
        if not clean:
            continue
        lower = clean.lower()
        if lower in _STOPWORDS:
            continue
        if lower in seen:
            continue
        seen.add(lower)
        results.append(clean)
        if len(results) >= max_keywords:
            break
    return results


def _add_docx_metadata(chunk_item: Dict[str, Any], doc_metadata: Dict[str, Any]) -> None:
    tags = list(chunk_item.get("tags") or [])

    field_map = {
        "title": "doc_title",
        "author": "doc_author",
        "subject": "doc_subject",
        "modified": "doc_modified",
    }
    for src_key, dst_key in field_map.items():
        value = doc_metadata.get(src_key)
        if value:
            chunk_item[dst_key] = str(value)
            tags.append(f"{dst_key}:{value}")

    if doc_metadata.get("created"):
        chunk_item["doc_created"] = str(doc_metadata["created"])
    if doc_metadata.get("has_headings") is not None:
        chunk_item["has_headings"] = bool(doc_metadata.get("has_headings"))

    chunk_item["tags"] = _dedup_strings(tags)


def chunk(
    segments: List[Dict[str, Any]],
    extract_kw_lbd: int = 10,
    llm_provider: str = "remote",
    llm_model: str = "remote8b",
    llm_base_url: Optional[str] = None,
    metadata: Optional[Dict[str, Any]] = None,
    **kwargs,
) -> List[Dict[str, Any]]:
    if not segments:
        return []

    doc_metadata = metadata or {}
    results: List[Dict[str, Any]] = []

    for idx, seg in enumerate(segments):
        text = (seg.get("unit_text") or "").strip()
        tags = _dedup_strings([t for t in (seg.get("tags") or []) if isinstance(t, str)])
        keywords = _simple_keywords(text) if len(text) >= extract_kw_lbd else []
        merged_prompts = _dedup_strings([*keywords, *tags])

        chunk_item: Dict[str, Any] = {
            "order": seg.get("order", idx),
            "indent_level": seg.get("indent_level", 0),
            "call_prompt": text,
            "unit_text": text,
            "multi_prompts": merged_prompts,
            "tags": tags,
            "multi_prompts_dedup": {"success": True, "method": "local_simple"},
        }

        _add_docx_metadata(chunk_item, doc_metadata)
        results.append(chunk_item)

    return results


# ============================================================
# 5. Process
# ============================================================


def process(
    file_path: str,
    include_tables: bool = True,
    table_format: str = "markdown",
    use_outline_level: bool = True,
    segment_mode: str = "structure",
    suitable_char_count: int = 500,
    max_char_multiplier: float = 1.5,
    min_char_multiplier: float = 0.5,
    separator: str = "\n",
    extract_kw_lbd: int = 10,
    include_images: bool = True,
    image_placeholder: bool = True,
    **kwargs,
) -> Dict[str, Any]:
    m_logger.info(f"[process] start: {file_path}")

    extract_result = extract(
        file_path=file_path,
        include_tables=include_tables,
        table_format=table_format,
        use_outline_level=use_outline_level,
        include_images=include_images,
        image_placeholder=image_placeholder,
        **kwargs,
    )
    unit_paras = extract_result.get("unit_paras", [])
    metadata = extract_result.get("metadata", {})

    segments = segment(
        unit_paras=unit_paras,
        suitable_char_count=suitable_char_count,
        segment_mode=segment_mode,
        max_char_multiplier=max_char_multiplier,
        min_char_multiplier=min_char_multiplier,
        separator=separator,
        metadata=metadata,
        **kwargs,
    )

    chunks = chunk(
        segments=segments,
        extract_kw_lbd=extract_kw_lbd,
        metadata=metadata,
        **kwargs,
    )

    content_length = sum(len(u.get("unit_text", "") or "") for u in unit_paras)
    stats = {
        "file_path": file_path,
        "content_length": content_length,
        "unit_paras_count": len(unit_paras),
        "segments_count": len(segments),
        "chunks_count": len(chunks),
        "reduction_rate": f"{(1 - len(segments) / len(unit_paras)) * 100:.1f}%" if unit_paras else "N/A",
        "total_keywords": sum(len(c.get("multi_prompts", [])) for c in chunks),
        "chunks_with_keywords": sum(1 for c in chunks if c.get("multi_prompts")),
    }

    return {
        "chunks": chunks,
        "unit_paras": unit_paras,
        "segments": segments,
        "metadata": metadata,
        "stats": stats,
    }


if __name__ == "__main__":
    import argparse

    parser = argparse.ArgumentParser(description="DOCX parser smoke runner")
    parser.add_argument("file_path", help="Path to .doc/.docx/.odt file")
    parser.add_argument("--segment-mode", default="structure", choices=["structure", "char_count"])
    args = parser.parse_args()

    print("=== Preview ===")
    print(preview(args.file_path)[:1500])

    print("\n=== Process Stats ===")
    result = process(args.file_path, segment_mode=args.segment_mode)
    print(json.dumps(result["stats"], ensure_ascii=False, indent=2))
