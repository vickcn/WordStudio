# api_xml_server.py
# -*- coding: utf-8 -*-
from __future__ import annotations

from typing import Any, Dict, Optional

from fastapi import APIRouter, HTTPException
from fastapi.concurrency import run_in_threadpool
from pydantic import BaseModel, Field


router = APIRouter(prefix="/api/docx/xml", tags=["docx-xml"])


# ---------------------------------------------------------
# Shared bridge bind
# ---------------------------------------------------------
_RUN_DOCX_STDIO_COMMAND = None
_HTTP_ERROR = None


def bind_shared(
    run_docx_stdio_command,
    http_error,
) -> None:
    global _RUN_DOCX_STDIO_COMMAND, _HTTP_ERROR
    _RUN_DOCX_STDIO_COMMAND = run_docx_stdio_command
    _HTTP_ERROR = http_error


def _ensure_bound() -> None:
    if _RUN_DOCX_STDIO_COMMAND is None or _HTTP_ERROR is None:
        raise RuntimeError(
            "api_xml_server is not bound. Call bind_shared(_run_docx_stdio_command, _http_error) first."
        )


def _http_error(message: str, status_code: int = 400) -> HTTPException:
    _ensure_bound()
    return _HTTP_ERROR(message, status_code)


async def _dispatch(command: str, args: Dict[str, Any], request_id: Optional[str] = None):
    _ensure_bound()
    try:
        return await run_in_threadpool(_RUN_DOCX_STDIO_COMMAND, command, args, request_id)
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(
            status_code=500,
            detail={
                "message": f"{command} failed",
                "error": str(e),
            },
        )


# ---------------------------------------------------------
# Request models
# ---------------------------------------------------------
class RequestWithId(BaseModel):
    request_id: Optional[str] = None


class TableCellTargetRequest(RequestWithId):
    table_index: int
    row_index: int
    col_index: int


class SetCellBackgroundRequest(TableCellTargetRequest):
    fill_hex: Optional[str] = None


class SetCellVerticalAlignRequest(TableCellTargetRequest):
    align: Optional[str] = None


class SetCellWidthRequest(TableCellTargetRequest):
    width: float
    unit: str = "cm"


class SetRowHeightRequest(RequestWithId):
    table_index: int
    row_index: int
    height: float
    unit: str = "cm"
    rule: str = "atLeast"


class SetTableLayoutFixedRequest(RequestWithId):
    table_index: int
    fixed: bool = True


class BorderSpec(BaseModel):
    val: str = "single"
    sz: Optional[int] = None
    space: Optional[int] = None
    color: Optional[str] = None


class SetTableBordersRequest(RequestWithId):
    table_index: int
    top: Optional[BorderSpec] = None
    bottom: Optional[BorderSpec] = None
    left: Optional[BorderSpec] = None
    right: Optional[BorderSpec] = None
    insideH: Optional[BorderSpec] = None
    insideV: Optional[BorderSpec] = None


class MergeTableCellsRequest(RequestWithId):
    table_index: int
    row1: int
    col1: int
    row2: int
    col2: int


class SetParagraphKeepOptionsRequest(RequestWithId):
    index: int
    keep_next: Optional[bool] = None
    keep_lines: Optional[bool] = None
    page_break_before: Optional[bool] = None
    widow_control: Optional[bool] = None


class SetParagraphShadingRequest(RequestWithId):
    index: int
    fill_hex: Optional[str] = None


class SetParagraphBorderRequest(RequestWithId):
    index: int
    top: Optional[BorderSpec] = None
    bottom: Optional[BorderSpec] = None
    left: Optional[BorderSpec] = None
    right: Optional[BorderSpec] = None
    between: Optional[BorderSpec] = None


class RunTargetRequest(RequestWithId):
    paragraph_index: int
    run_index: int


class SetRunFontColorRequest(RunTargetRequest):
    hex_color: Optional[str] = None


class SetRunHighlightRequest(RunTargetRequest):
    color_name: Optional[str] = None


class SetRunCharSpacingRequest(RunTargetRequest):
    value_twips: Optional[int] = None


class SetCorePropertyRequest(RequestWithId):
    key: str
    value: Any


# ---------------------------------------------------------
# Routes
# ---------------------------------------------------------
@router.get("/health")
def xml_health():
    return {
        "ok": True,
        "service": "docx xml api router",
        "bound": _RUN_DOCX_STDIO_COMMAND is not None,
    }


@router.post("/set-cell-background")
async def api_set_cell_background(req: SetCellBackgroundRequest):
    return await _dispatch(
        "set_cell_background",
        {
            "table_index": req.table_index,
            "row_index": req.row_index,
            "col_index": req.col_index,
            "fill_hex": req.fill_hex,
        },
        req.request_id,
    )


@router.post("/set-cell-vertical-align")
async def api_set_cell_vertical_align(req: SetCellVerticalAlignRequest):
    return await _dispatch(
        "set_cell_vertical_align",
        {
            "table_index": req.table_index,
            "row_index": req.row_index,
            "col_index": req.col_index,
            "align": req.align,
        },
        req.request_id,
    )


@router.post("/set-cell-width")
async def api_set_cell_width(req: SetCellWidthRequest):
    return await _dispatch(
        "set_cell_width",
        {
            "table_index": req.table_index,
            "row_index": req.row_index,
            "col_index": req.col_index,
            "width": req.width,
            "unit": req.unit,
        },
        req.request_id,
    )


@router.post("/set-row-height")
async def api_set_row_height(req: SetRowHeightRequest):
    return await _dispatch(
        "set_row_height",
        {
            "table_index": req.table_index,
            "row_index": req.row_index,
            "height": req.height,
            "unit": req.unit,
            "rule": req.rule,
        },
        req.request_id,
    )


@router.post("/set-table-layout-fixed")
async def api_set_table_layout_fixed(req: SetTableLayoutFixedRequest):
    return await _dispatch(
        "set_table_layout_fixed",
        {
            "table_index": req.table_index,
            "fixed": req.fixed,
        },
        req.request_id,
    )


@router.post("/set-table-borders")
async def api_set_table_borders(req: SetTableBordersRequest):
    borders = {
        "top": req.top.model_dump(exclude_none=True) if req.top else None,
        "bottom": req.bottom.model_dump(exclude_none=True) if req.bottom else None,
        "left": req.left.model_dump(exclude_none=True) if req.left else None,
        "right": req.right.model_dump(exclude_none=True) if req.right else None,
        "insideH": req.insideH.model_dump(exclude_none=True) if req.insideH else None,
        "insideV": req.insideV.model_dump(exclude_none=True) if req.insideV else None,
    }
    return await _dispatch(
        "set_table_borders",
        {
            "table_index": req.table_index,
            "borders": borders,
        },
        req.request_id,
    )


@router.post("/merge-table-cells")
async def api_merge_table_cells(req: MergeTableCellsRequest):
    return await _dispatch(
        "merge_table_cells",
        {
            "table_index": req.table_index,
            "row1": req.row1,
            "col1": req.col1,
            "row2": req.row2,
            "col2": req.col2,
        },
        req.request_id,
    )


@router.post("/set-paragraph-keep-options")
async def api_set_paragraph_keep_options(req: SetParagraphKeepOptionsRequest):
    return await _dispatch(
        "set_paragraph_keep_options",
        {
            "index": req.index,
            "keep_next": req.keep_next,
            "keep_lines": req.keep_lines,
            "page_break_before": req.page_break_before,
            "widow_control": req.widow_control,
        },
        req.request_id,
    )


@router.post("/set-paragraph-shading")
async def api_set_paragraph_shading(req: SetParagraphShadingRequest):
    return await _dispatch(
        "set_paragraph_shading",
        {
            "index": req.index,
            "fill_hex": req.fill_hex,
        },
        req.request_id,
    )


@router.post("/set-paragraph-border")
async def api_set_paragraph_border(req: SetParagraphBorderRequest):
    borders = {
        "top": req.top.model_dump(exclude_none=True) if req.top else None,
        "bottom": req.bottom.model_dump(exclude_none=True) if req.bottom else None,
        "left": req.left.model_dump(exclude_none=True) if req.left else None,
        "right": req.right.model_dump(exclude_none=True) if req.right else None,
        "between": req.between.model_dump(exclude_none=True) if req.between else None,
    }
    return await _dispatch(
        "set_paragraph_border",
        {
            "index": req.index,
            "borders": borders,
        },
        req.request_id,
    )


@router.post("/set-run-font-color")
async def api_set_run_font_color(req: SetRunFontColorRequest):
    return await _dispatch(
        "set_run_font_color",
        {
            "paragraph_index": req.paragraph_index,
            "run_index": req.run_index,
            "hex_color": req.hex_color,
        },
        req.request_id,
    )


@router.post("/set-run-highlight")
async def api_set_run_highlight(req: SetRunHighlightRequest):
    return await _dispatch(
        "set_run_highlight",
        {
            "paragraph_index": req.paragraph_index,
            "run_index": req.run_index,
            "color_name": req.color_name,
        },
        req.request_id,
    )


@router.post("/set-run-char-spacing")
async def api_set_run_char_spacing(req: SetRunCharSpacingRequest):
    return await _dispatch(
        "set_run_char_spacing",
        {
            "paragraph_index": req.paragraph_index,
            "run_index": req.run_index,
            "value_twips": req.value_twips,
        },
        req.request_id,
    )


@router.post("/set-core-property")
async def api_set_core_property(req: SetCorePropertyRequest):
    return await _dispatch(
        "set_core_property",
        {
            "key": req.key,
            "value": req.value,
        },
        req.request_id,
    )


@router.get("/get-core-properties")
async def api_get_core_properties(request_id: Optional[str] = None):
    return await _dispatch(
        "get_core_properties",
        {},
        request_id,
    )


# ---------------------------------------------------------
# Integration hint
# ---------------------------------------------------------
"""
在 api_server.py 中可這樣接：

from api_xml_server import router as docx_xml_router, bind_shared

bind_shared(_run_docx_stdio_command, _http_error)
app.include_router(docx_xml_router)
"""
