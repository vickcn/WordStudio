# api_server.py
# -*- coding: utf-8 -*-
from __future__ import annotations

import json
import os
import shutil
import sys
import threading
import traceback
import uuid
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional

from fastapi import FastAPI, File, HTTPException, UploadFile
from fastapi.concurrency import run_in_threadpool
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse, HTMLResponse
from fastapi.staticfiles import StaticFiles
from fastapi.templating import Jinja2Templates
from pydantic import BaseModel, Field
from starlette.requests import Request


# ---------------------------------------------------------
# Path bootstrap
# ---------------------------------------------------------
CURRENT_DIR = Path(__file__).resolve().parent

if str(CURRENT_DIR) not in sys.path:
    sys.path.insert(0, str(CURRENT_DIR))


# ---------------------------------------------------------
# Existing project imports
# ---------------------------------------------------------
from dataProcess.build import build_document
from dataProcess.docx_stdio import CommandDispatcher
from dataProcess.parse import parse_document
from api_xml_server import bind_shared as bind_xml_shared, router as docx_xml_router


# ---------------------------------------------------------
# FastAPI app
# ---------------------------------------------------------
app = FastAPI(
    title="DocxStudio API Server",
    version="1.0.0",
    description="FastAPI driver for docx_stdio full flow / command bridge / agent-friendly APIs.",
)

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)


# ---------------------------------------------------------
# Config / paths
# ---------------------------------------------------------
def _abs_path(path_value: Optional[str]) -> Optional[str]:
    if path_value is None:
        return None
    p = Path(os.path.expanduser(str(path_value)))
    if not p.is_absolute():
        p = (CURRENT_DIR / p).resolve()
    return str(p)


def _exists(path_value: Optional[str]) -> bool:
    return bool(path_value) and Path(path_value).exists()


def _ensure_parent_dir(path_value: Optional[str]) -> Optional[str]:
    if not path_value:
        return path_value
    p = Path(path_value)
    p.parent.mkdir(parents=True, exist_ok=True)
    return str(p)


def _load_config() -> Dict[str, Any]:
    config_path = CURRENT_DIR / "config.json"
    if not config_path.exists():
        return {}
    try:
        with open(config_path, "r", encoding="utf-8-sig") as f:
            data = json.load(f)
        if isinstance(data, dict):
            return data
    except Exception:
        return {}
    return {}


def _get_config_value(config: Dict[str, Any], *keys: str, default: Any = None) -> Any:
    for key in keys:
        if key in config:
            return config.get(key, default)
    return default


def _safe_outputs_dir() -> Path:
    out_dir = CURRENT_DIR / "outputs"
    out_dir.mkdir(parents=True, exist_ok=True)
    return out_dir


def _safe_uploads_dir() -> Path:
    raw_dir = _get_config_value(
        config,
        "uploads_dir",
        "upload_dir",
        "uploads",
        default=str(CURRENT_DIR / "uploads"),
    )
    abs_dir = _abs_path(raw_dir) if raw_dir else str(CURRENT_DIR / "uploads")
    up_dir = Path(abs_dir)
    up_dir.mkdir(parents=True, exist_ok=True)
    return up_dir


def _safe_exports_dir() -> Path:
    raw_dir = _get_config_value(
        config,
        "exports_dir",
        "export_dir",
        "exports",
        default=str(CURRENT_DIR / "outputs"),
    )
    abs_dir = _abs_path(raw_dir) if raw_dir else str(CURRENT_DIR / "outputs")
    ex_dir = Path(abs_dir)
    ex_dir.mkdir(parents=True, exist_ok=True)
    return ex_dir


def _http_error(message: str, status_code: int = 400) -> HTTPException:
    return HTTPException(status_code=status_code, detail=message)


def _safe_filename(name: str) -> str:
    return Path(name).name


def _read_json_file(path: Path) -> Any:
    if not path.exists():
        raise _http_error(f"file not found: {path}")
    try:
        with open(path, "r", encoding="utf-8-sig") as f:
            return json.load(f)
    except Exception as exc:
        raise _http_error(f"failed to read json: {path}", status_code=500) from exc


def _clear_outputs_dir() -> Dict[str, Any]:
    out_dir = _safe_outputs_dir()
    removed: List[str] = []
    for child in out_dir.iterdir():
        try:
            if child.is_dir():
                shutil.rmtree(child, ignore_errors=True)
            else:
                child.unlink()
            removed.append(str(child))
        except Exception:
            pass
    return {"outputs_dir": str(out_dir), "removed": removed}


config = _load_config()

templates_dir = _get_config_value(
    config,
    "templates_dir",
    "template_dir",
    "templates",
    default=str(CURRENT_DIR / "template"),
)
static_dir = _get_config_value(
    config,
    "static_dir",
    "static",
    default=str(CURRENT_DIR / "static"),
)

templates_path = Path(templates_dir).expanduser()
if not templates_path.is_absolute():
    templates_path = (CURRENT_DIR / templates_path).resolve()
static_path = Path(static_dir).expanduser()
if not static_path.is_absolute():
    static_path = (CURRENT_DIR / static_path).resolve()

templates = Jinja2Templates(directory=str(templates_path))
if static_path.exists():
    app.mount("/static", StaticFiles(directory=str(static_path)), name="static")


# ---------------------------------------------------------
# root page
# ---------------------------------------------------------
@app.get("/ui", response_class=HTMLResponse)
async def ui_root(request: Request):
    index_candidates = ["index.html", "index.htm", "docxstudio_dashboard.html"]
    base_url = str(request.base_url).rstrip("/")
    for name in index_candidates:
        index_path = templates_path / name
        if index_path.exists():
            return templates.TemplateResponse(
                name,
                {
                    "request": request,
                    "api_base_url": base_url,
                    "uploads_dir": str(_safe_uploads_dir()),
                    "outputs_dir": str(_safe_outputs_dir()),
                },
            )
    return HTMLResponse(content="<h1>DocxStudio API Server</h1>", status_code=200)


# ---------------------------------------------------------
# stdio bridge
# ---------------------------------------------------------
_docx_stdio_dispatcher: Optional[CommandDispatcher] = None
_DOCX_STDIO_INIT_LOCK = threading.Lock()
_DOCX_STDIO_PROCESS_LOCK = threading.Lock()


def _get_docx_stdio_dispatcher() -> CommandDispatcher:
    global _docx_stdio_dispatcher
    if _docx_stdio_dispatcher is not None:
        return _docx_stdio_dispatcher
    with _DOCX_STDIO_INIT_LOCK:
        if _docx_stdio_dispatcher is None:
            _docx_stdio_dispatcher = CommandDispatcher()
        return _docx_stdio_dispatcher


def _run_docx_stdio_command(command: str, args: Dict[str, Any], request_id: Optional[str]) -> Dict[str, Any]:
    dispatcher = _get_docx_stdio_dispatcher()
    payload = {
        "id": request_id or uuid.uuid4().hex,
        "command": command,
        "args": dict(args) if args else {},
    }
    with _DOCX_STDIO_PROCESS_LOCK:
        result = dispatcher.dispatch(payload)
    return {
        "id": payload["id"],
        "ok": True,
        "result": result,
    }


# ---------------------------------------------------------
# XML router integration
# ---------------------------------------------------------
bind_xml_shared(_run_docx_stdio_command, _http_error)
app.include_router(docx_xml_router)


# ---------------------------------------------------------
# Task progress tracking
# ---------------------------------------------------------
class _TaskCancelled(Exception):
    pass


TASK_LOCK = threading.Lock()
TASK_STATE: Dict[str, Any] = {
    "task_id": None,
    "status": "idle",
    "action": None,
    "progress": 0,
    "message": "",
    "result": None,
    "error": None,
    "started_at": None,
    "updated_at": None,
    "cancel_event": None,
}


def _utc_now() -> str:
    return datetime.utcnow().isoformat()


def _task_public_state() -> Dict[str, Any]:
    with TASK_LOCK:
        return {
            "task_id": TASK_STATE.get("task_id"),
            "status": TASK_STATE.get("status"),
            "action": TASK_STATE.get("action"),
            "progress": TASK_STATE.get("progress", 0),
            "message": TASK_STATE.get("message"),
            "result": TASK_STATE.get("result"),
            "error": TASK_STATE.get("error"),
            "started_at": TASK_STATE.get("started_at"),
            "updated_at": TASK_STATE.get("updated_at"),
        }


def _set_task_state(**kwargs: Any) -> None:
    with TASK_LOCK:
        TASK_STATE.update(kwargs)
        TASK_STATE["updated_at"] = _utc_now()


def _set_task_progress(progress: int, message: str) -> None:
    _set_task_state(progress=int(progress), message=message)


def _ensure_not_cancelled(cancel_event: threading.Event) -> None:
    if cancel_event.is_set():
        raise _TaskCancelled()


# ---------------------------------------------------------
# request models
# ---------------------------------------------------------
class DocxStdioCommandRequest(BaseModel):
    command: str
    args: Dict[str, Any] = Field(default_factory=dict)
    request_id: Optional[str] = None


class OpenDocumentRequest(BaseModel):
    path: str
    request_id: Optional[str] = None


class SaveDocumentRequest(BaseModel):
    path: Optional[str] = None
    request_id: Optional[str] = None


class UploadAndOpenRequest(BaseModel):
    filename: Optional[str] = None
    request_id: Optional[str] = None


class ReplaceTextRequest(BaseModel):
    old: str
    new: str = ""
    count: int = -1
    paragraph_only: bool = False
    request_id: Optional[str] = None


class AddHeadingRequest(BaseModel):
    text: str
    level: int = 1
    request_id: Optional[str] = None


class ParagraphTextRequest(BaseModel):
    index: int
    text: str = ""
    request_id: Optional[str] = None


class ParagraphStyleRequest(BaseModel):
    index: int
    style: str
    request_id: Optional[str] = None


class ParagraphAlignmentRequest(BaseModel):
    index: int
    alignment: Optional[str] = None
    request_id: Optional[str] = None


class TableCellRequest(BaseModel):
    table_index: int
    row_index: int
    col_index: int
    text: str = ""
    request_id: Optional[str] = None


class AddTableRequest(BaseModel):
    rows: int
    cols: int
    style: Optional[str] = None
    data: Optional[List[List[Any]]] = None
    request_id: Optional[str] = None


class HeaderFooterTextRequest(BaseModel):
    section_index: int = 0
    text: str = ""
    clear_first: bool = True
    request_id: Optional[str] = None


class AddPictureRequest(BaseModel):
    image_path: str
    width: Optional[float] = None
    height: Optional[float] = None
    unit: str = "cm"
    request_id: Optional[str] = None


class CorePropertyRequest(BaseModel):
    key: str
    value: Any
    request_id: Optional[str] = None


class ExportCurrentDocumentRequest(BaseModel):
    filename: Optional[str] = None
    request_id: Optional[str] = None


class ParseStructureRequest(BaseModel):
    file_path: str
    output_path: Optional[str] = None
    export_media_dir: Optional[str] = None
    request_id: Optional[str] = None


class BuildFromStructureRequest(BaseModel):
    json_path: Optional[str] = None
    layout: Optional[Dict[str, Any]] = None
    output_path: Optional[str] = None
    mode: str = "auto"
    source_path: Optional[str] = None
    request_id: Optional[str] = None


class TaskStartRequest(BaseModel):
    action: str
    payload: Dict[str, Any] = Field(default_factory=dict)


class TaskStopRequest(BaseModel):
    task_id: Optional[str] = None


# ---------------------------------------------------------
# higher-level runners
# ---------------------------------------------------------
def _run_open_document(req: OpenDocumentRequest) -> Dict[str, Any]:
    path = _abs_path(req.path)
    if not _exists(path):
        raise _http_error(f"docx file not found: {path}")
    return _run_docx_stdio_command("open_document", {"path": path}, req.request_id)


def _run_save_document(req: SaveDocumentRequest) -> Dict[str, Any]:
    path = _abs_path(req.path) if req.path else None
    if path:
        _ensure_parent_dir(path)
    return _run_docx_stdio_command("save_document", {"path": path} if path else {}, req.request_id)


def _run_replace_text(req: ReplaceTextRequest) -> Dict[str, Any]:
    return _run_docx_stdio_command(
        "replace_text",
        {
            "old": req.old,
            "new": req.new,
            "count": req.count,
            "paragraph_only": req.paragraph_only,
        },
        req.request_id,
    )


def _run_add_heading(req: AddHeadingRequest) -> Dict[str, Any]:
    return _run_docx_stdio_command(
        "add_heading",
        {"text": req.text, "level": req.level},
        req.request_id,
    )


def _run_set_paragraph_text(req: ParagraphTextRequest) -> Dict[str, Any]:
    return _run_docx_stdio_command(
        "set_paragraph_text",
        {"index": req.index, "text": req.text},
        req.request_id,
    )


def _run_set_paragraph_style(req: ParagraphStyleRequest) -> Dict[str, Any]:
    return _run_docx_stdio_command(
        "set_paragraph_style",
        {"index": req.index, "style": req.style},
        req.request_id,
    )


def _run_set_paragraph_alignment(req: ParagraphAlignmentRequest) -> Dict[str, Any]:
    return _run_docx_stdio_command(
        "set_paragraph_alignment",
        {"index": req.index, "alignment": req.alignment},
        req.request_id,
    )


def _run_add_table(req: AddTableRequest) -> Dict[str, Any]:
    args: Dict[str, Any] = {"rows": req.rows, "cols": req.cols}
    if req.style is not None:
        args["style"] = req.style
    if req.data is not None:
        args["data"] = req.data
    return _run_docx_stdio_command("add_table", args, req.request_id)


def _run_set_table_cell(req: TableCellRequest) -> Dict[str, Any]:
    return _run_docx_stdio_command(
        "set_table_cell",
        {
            "table_index": req.table_index,
            "row_index": req.row_index,
            "col_index": req.col_index,
            "text": req.text,
        },
        req.request_id,
    )


def _run_set_header_text(req: HeaderFooterTextRequest) -> Dict[str, Any]:
    return _run_docx_stdio_command(
        "set_header_text",
        {
            "section_index": req.section_index,
            "text": req.text,
            "clear_first": req.clear_first,
        },
        req.request_id,
    )


def _run_set_footer_text(req: HeaderFooterTextRequest) -> Dict[str, Any]:
    return _run_docx_stdio_command(
        "set_footer_text",
        {
            "section_index": req.section_index,
            "text": req.text,
            "clear_first": req.clear_first,
        },
        req.request_id,
    )


def _run_add_picture(req: AddPictureRequest) -> Dict[str, Any]:
    return _run_docx_stdio_command(
        "add_picture",
        {
            "image_path": _abs_path(req.image_path),
            "width": req.width,
            "height": req.height,
            "unit": req.unit,
        },
        req.request_id,
    )


def _run_set_core_property(req: CorePropertyRequest) -> Dict[str, Any]:
    return _run_docx_stdio_command(
        "set_core_property",
        {"key": req.key, "value": req.value},
        req.request_id,
    )


def _run_export_current_document(req: ExportCurrentDocumentRequest) -> Dict[str, Any]:
    export_dir = _safe_exports_dir()
    filename = req.filename or f"docx_export_{uuid.uuid4().hex[:8]}.docx"
    if not filename.lower().endswith(".docx"):
        filename += ".docx"
    out_path = export_dir / _safe_filename(filename)
    ret = _run_docx_stdio_command("save_document", {"path": str(out_path)}, req.request_id)
    ret["download_path"] = f"/api/docx/download?path={out_path.as_posix()}"
    return ret


def _run_parse_structure(req: ParseStructureRequest) -> Dict[str, Any]:
    file_path = _abs_path(req.file_path)
    if not _exists(file_path):
        raise _http_error(f"docx file not found: {file_path}")
    path_obj = Path(file_path)
    if path_obj.suffix.lower() != ".docx":
        raise _http_error("parse structure currently supports only .docx")

    output_path = Path(_abs_path(req.output_path)) if req.output_path else path_obj.with_suffix(".json")
    export_media_dir = (
        Path(_abs_path(req.export_media_dir))
        if req.export_media_dir
        else output_path.with_name(f"{output_path.stem}_assets")
    )
    _ensure_parent_dir(str(output_path))
    export_media_dir.mkdir(parents=True, exist_ok=True)

    layout = parse_document(path_obj, export_media_dir=export_media_dir)
    output_path.write_text(json.dumps(layout, ensure_ascii=False, indent=2), encoding="utf-8")
    return {
        "id": req.request_id or uuid.uuid4().hex,
        "ok": True,
        "result": {
            "file_path": str(path_obj),
            "json_path": str(output_path),
            "export_media_dir": str(export_media_dir),
            "document_stats": layout.get("document_stats"),
            "feature_flags": (layout.get("capabilities") or {}).get("detected_feature_flags", []),
            "download_path": f"/api/docx/download?path={output_path.as_posix()}",
        },
    }


def _run_build_from_structure(req: BuildFromStructureRequest) -> Dict[str, Any]:
    layout = req.layout
    json_path: Optional[Path] = None
    if layout is None:
        if not req.json_path:
            raise _http_error("json_path or layout is required")
        resolved_json = _abs_path(req.json_path)
        if not _exists(resolved_json):
            raise _http_error(f"json file not found: {resolved_json}")
        json_path = Path(resolved_json)
        layout = _read_json_file(json_path)

    if req.output_path:
        output_path = Path(_abs_path(req.output_path))
    elif json_path is not None:
        output_path = json_path.with_name(f"{json_path.stem}_rebuild.docx")
    else:
        output_path = _safe_exports_dir() / f"docx_build_{uuid.uuid4().hex[:8]}.docx"
    _ensure_parent_dir(str(output_path))

    result = build_document(layout, output_path, req.mode, _abs_path(req.source_path) if req.source_path else None)
    return {
        "id": req.request_id or uuid.uuid4().hex,
        "ok": True,
        "result": {
            **result,
            "download_path": f"/api/docx/download?path={output_path.as_posix()}",
        },
    }


# ---------------------------------------------------------
# task runners
# ---------------------------------------------------------
def _run_task_action(action: str, payload: Dict[str, Any], cancel_event: threading.Event) -> Dict[str, Any]:
    _ensure_not_cancelled(cancel_event)

    if action == "openDocument":
        _set_task_progress(20, "Opening document")
        req = OpenDocumentRequest(**payload)
        result = _run_open_document(req)
        _set_task_progress(90, "Document opened")
        return result

    if action == "replaceText":
        _set_task_progress(20, "Replacing text")
        req = ReplaceTextRequest(**payload)
        result = _run_replace_text(req)
        _set_task_progress(90, "Text replaced")
        return result

    if action == "saveDocument":
        _set_task_progress(20, "Saving document")
        req = SaveDocumentRequest(**payload)
        result = _run_save_document(req)
        _set_task_progress(90, "Document saved")
        return result

    if action == "exportDocument":
        _set_task_progress(20, "Exporting document")
        req = ExportCurrentDocumentRequest(**payload)
        result = _run_export_current_document(req)
        _set_task_progress(90, "Document exported")
        return result

    if action == "parseStructure":
        _set_task_progress(20, "Parsing document structure")
        req = ParseStructureRequest(**payload)
        result = _run_parse_structure(req)
        _set_task_progress(90, "Document structure parsed")
        return result

    if action == "buildFromStructure":
        _set_task_progress(20, "Building document from structure")
        req = BuildFromStructureRequest(**payload)
        result = _run_build_from_structure(req)
        _set_task_progress(90, "Document built from structure")
        return result

    raise _http_error(f"unsupported task action: {action}")


def _task_worker(task_id: str, action: str, payload: Dict[str, Any], cancel_event: threading.Event) -> None:
    try:
        _set_task_state(
            task_id=task_id,
            status="running",
            action=action,
            progress=5,
            message="Task started",
            result=None,
            error=None,
            started_at=_utc_now(),
            cancel_event=cancel_event,
        )
        result = _run_task_action(action, payload, cancel_event)
        if cancel_event.is_set():
            raise _TaskCancelled()
        _set_task_state(status="done", progress=100, message="Task completed", result=result)
    except _TaskCancelled:
        _set_task_state(status="cancelled", progress=0, message="Task cancelled", result=None)
    except Exception as exc:
        _set_task_state(status="error", progress=100, message=str(exc), error=traceback.format_exc())


def _start_task(action: str, payload: Dict[str, Any]) -> str:
    supported_actions = {
        "openDocument",
        "replaceText",
        "saveDocument",
        "exportDocument",
        "parseStructure",
        "buildFromStructure",
    }
    with TASK_LOCK:
        if TASK_STATE.get("status") in {"running", "cancel_requested"}:
            raise _http_error("task already running", status_code=409)
        if action not in supported_actions:
            raise _http_error(f"unsupported task action: {action}")
        task_id = str(uuid.uuid4())
        cancel_event = threading.Event()
        TASK_STATE.update(
            {
                "task_id": task_id,
                "status": "running",
                "action": action,
                "progress": 0,
                "message": "Task created",
                "result": None,
                "error": None,
                "started_at": _utc_now(),
                "updated_at": _utc_now(),
                "cancel_event": cancel_event,
            }
        )
    thread = threading.Thread(target=_task_worker, args=(task_id, action, payload, cancel_event), daemon=True)
    thread.start()
    return task_id


# ---------------------------------------------------------
# API routes
# ---------------------------------------------------------
@app.get("/")
def root():
    return {
        "service": "DocxStudio API Server",
        "version": "1.0.0",
        "endpoints": [
            "GET /health",
            "GET /ui",
            "POST /api/task/start",
            "GET /api/task/progress",
            "POST /api/task/stop",
            "POST /api/outputs/clear",
            "POST /api/docx/upload",
            "POST /api/docx/open",
            "POST /api/docx/save",
            "GET /api/docx/current/summary",
            "GET /api/docx/current/stats",
            "GET /api/docx/current/full-text",
            "POST /api/docx/export-current",
            "POST /api/docx/parse-structure",
            "POST /api/docx/build-from-structure",
            "GET /api/docx/download",
            "POST /api/docx/command",
            "POST /api/docx/replace-text",
            "POST /api/docx/add-heading",
            "POST /api/docx/set-paragraph-text",
            "POST /api/docx/set-paragraph-style",
            "POST /api/docx/set-paragraph-alignment",
            "POST /api/docx/add-table",
            "POST /api/docx/set-table-cell",
            "POST /api/docx/set-header-text",
            "POST /api/docx/set-footer-text",
            "POST /api/docx/add-picture",
            "POST /api/docx/set-core-property",
            "GET /api/docx/xml/health",
            "POST /api/docx/xml/set-cell-background",
            "POST /api/docx/xml/set-cell-vertical-align",
            "POST /api/docx/xml/set-cell-width",
            "POST /api/docx/xml/set-row-height",
            "POST /api/docx/xml/set-table-layout-fixed",
            "POST /api/docx/xml/set-table-borders",
            "POST /api/docx/xml/merge-table-cells",
            "POST /api/docx/xml/set-paragraph-keep-options",
            "POST /api/docx/xml/set-paragraph-shading",
            "POST /api/docx/xml/set-paragraph-border",
            "POST /api/docx/xml/set-run-font-color",
            "POST /api/docx/xml/set-run-highlight",
            "POST /api/docx/xml/set-run-char-spacing",
            "POST /api/docx/xml/set-core-property",
            "GET /api/docx/xml/get-core-properties",
        ],
    }


@app.get("/health")
def health():
    return {
        "ok": True,
        "cwd": str(CURRENT_DIR),
        "outputs_dir": str(_safe_outputs_dir()),
        "uploads_dir": str(_safe_uploads_dir()),
        "docx_stdio_py": str(CURRENT_DIR / "docx_stdio.py"),
    }


@app.post("/api/task/start")
async def api_task_start(req: TaskStartRequest):
    task_id = _start_task(req.action, req.payload or {})
    return {"success": True, "task_id": task_id}


@app.get("/api/task/progress")
def api_task_progress(task_id: Optional[str] = None):
    state = _task_public_state()
    if task_id and state.get("task_id") != task_id:
        raise _http_error("task_id not found", status_code=404)
    return {"success": True, **state}


@app.post("/api/task/stop")
async def api_task_stop(req: TaskStopRequest):
    with TASK_LOCK:
        if TASK_STATE.get("status") != "running":
            return {
                "success": True,
                "status": TASK_STATE.get("status"),
                "task_id": TASK_STATE.get("task_id"),
            }
        if req.task_id and req.task_id != TASK_STATE.get("task_id"):
            raise _http_error("task_id not found", status_code=404)
        cancel_event = TASK_STATE.get("cancel_event")
        if cancel_event:
            cancel_event.set()
        TASK_STATE["status"] = "cancel_requested"
        TASK_STATE["message"] = "Cancellation requested"
        TASK_STATE["updated_at"] = _utc_now()
    return {"success": True, "status": "cancel_requested", "task_id": TASK_STATE.get("task_id")}


@app.post("/api/outputs/clear")
def api_outputs_clear():
    result = _clear_outputs_dir()
    return {"success": True, **result}


@app.post("/api/docx/upload")
async def api_docx_upload(file: UploadFile = File(...)):
    if not file.filename:
        raise _http_error("missing file")
    filename = _safe_filename(file.filename)
    ext = Path(filename).suffix.lower()
    if ext not in {".docx", ".doc", ".rtf", ".odt"}:
        raise _http_error("document file must be .docx/.doc/.rtf/.odt")

    content = await file.read()
    uploads_dir = _safe_uploads_dir()
    target = uploads_dir / filename
    with open(target, "wb") as f:
        f.write(content)
    return {"success": True, "path": str(target), "size": len(content)}


@app.post("/api/docx/open")
async def api_docx_open(req: OpenDocumentRequest):
    try:
        return await run_in_threadpool(_run_open_document, req)
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(status_code=500, detail={"message": "open document failed", "error": str(e), "traceback": traceback.format_exc()})


@app.post("/api/docx/save")
async def api_docx_save(req: SaveDocumentRequest):
    try:
        return await run_in_threadpool(_run_save_document, req)
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(status_code=500, detail={"message": "save document failed", "error": str(e), "traceback": traceback.format_exc()})


@app.get("/api/docx/current/summary")
async def api_docx_current_summary(request_id: Optional[str] = None):
    try:
        return await run_in_threadpool(_run_docx_stdio_command, "get_document_summary", {}, request_id)
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(status_code=500, detail={"message": "get summary failed", "error": str(e), "traceback": traceback.format_exc()})


@app.get("/api/docx/current/stats")
async def api_docx_current_stats(request_id: Optional[str] = None):
    try:
        return await run_in_threadpool(_run_docx_stdio_command, "get_document_stats", {}, request_id)
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(status_code=500, detail={"message": "get stats failed", "error": str(e), "traceback": traceback.format_exc()})


@app.get("/api/docx/current/full-text")
async def api_docx_current_full_text(joiner: str = "\n", request_id: Optional[str] = None):
    try:
        return await run_in_threadpool(_run_docx_stdio_command, "get_full_text", {"joiner": joiner}, request_id)
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(status_code=500, detail={"message": "get full text failed", "error": str(e), "traceback": traceback.format_exc()})


@app.post("/api/docx/export-current")
async def api_docx_export_current(req: ExportCurrentDocumentRequest):
    try:
        return await run_in_threadpool(_run_export_current_document, req)
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(status_code=500, detail={"message": "export current document failed", "error": str(e), "traceback": traceback.format_exc()})


@app.post("/api/docx/parse-structure")
async def api_docx_parse_structure(req: ParseStructureRequest):
    try:
        return await run_in_threadpool(_run_parse_structure, req)
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(status_code=500, detail={"message": "parse structure failed", "error": str(e), "traceback": traceback.format_exc()})


@app.post("/api/docx/build-from-structure")
async def api_docx_build_from_structure(req: BuildFromStructureRequest):
    try:
        return await run_in_threadpool(_run_build_from_structure, req)
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(status_code=500, detail={"message": "build from structure failed", "error": str(e), "traceback": traceback.format_exc()})


@app.get("/api/docx/download")
def api_docx_download(path: str):
    abs_path = _abs_path(path)
    if not _exists(abs_path):
        raise _http_error(f"file not found: {abs_path}", status_code=404)
    p = Path(abs_path)
    return FileResponse(str(p), media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document", filename=p.name)


@app.post("/api/docx/command")
async def api_docx_command(req: DocxStdioCommandRequest):
    try:
        return await run_in_threadpool(_run_docx_stdio_command, req.command, req.args, req.request_id)
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(status_code=500, detail={"message": "docx stdio command failed", "error": str(e), "traceback": traceback.format_exc()})


@app.post("/api/docx/replace-text")
async def api_docx_replace_text(req: ReplaceTextRequest):
    try:
        return await run_in_threadpool(_run_replace_text, req)
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(status_code=500, detail={"message": "replace text failed", "error": str(e), "traceback": traceback.format_exc()})


@app.post("/api/docx/add-heading")
async def api_docx_add_heading(req: AddHeadingRequest):
    try:
        return await run_in_threadpool(_run_add_heading, req)
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(status_code=500, detail={"message": "add heading failed", "error": str(e), "traceback": traceback.format_exc()})


@app.post("/api/docx/set-paragraph-text")
async def api_docx_set_paragraph_text(req: ParagraphTextRequest):
    try:
        return await run_in_threadpool(_run_set_paragraph_text, req)
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(status_code=500, detail={"message": "set paragraph text failed", "error": str(e), "traceback": traceback.format_exc()})


@app.post("/api/docx/set-paragraph-style")
async def api_docx_set_paragraph_style(req: ParagraphStyleRequest):
    try:
        return await run_in_threadpool(_run_set_paragraph_style, req)
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(status_code=500, detail={"message": "set paragraph style failed", "error": str(e), "traceback": traceback.format_exc()})


@app.post("/api/docx/set-paragraph-alignment")
async def api_docx_set_paragraph_alignment(req: ParagraphAlignmentRequest):
    try:
        return await run_in_threadpool(_run_set_paragraph_alignment, req)
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(status_code=500, detail={"message": "set paragraph alignment failed", "error": str(e), "traceback": traceback.format_exc()})


@app.post("/api/docx/add-table")
async def api_docx_add_table(req: AddTableRequest):
    try:
        return await run_in_threadpool(_run_add_table, req)
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(status_code=500, detail={"message": "add table failed", "error": str(e), "traceback": traceback.format_exc()})


@app.post("/api/docx/set-table-cell")
async def api_docx_set_table_cell(req: TableCellRequest):
    try:
        return await run_in_threadpool(_run_set_table_cell, req)
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(status_code=500, detail={"message": "set table cell failed", "error": str(e), "traceback": traceback.format_exc()})


@app.post("/api/docx/set-header-text")
async def api_docx_set_header_text(req: HeaderFooterTextRequest):
    try:
        return await run_in_threadpool(_run_set_header_text, req)
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(status_code=500, detail={"message": "set header text failed", "error": str(e), "traceback": traceback.format_exc()})


@app.post("/api/docx/set-footer-text")
async def api_docx_set_footer_text(req: HeaderFooterTextRequest):
    try:
        return await run_in_threadpool(_run_set_footer_text, req)
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(status_code=500, detail={"message": "set footer text failed", "error": str(e), "traceback": traceback.format_exc()})


@app.post("/api/docx/add-picture")
async def api_docx_add_picture(req: AddPictureRequest):
    try:
        return await run_in_threadpool(_run_add_picture, req)
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(status_code=500, detail={"message": "add picture failed", "error": str(e), "traceback": traceback.format_exc()})


@app.post("/api/docx/set-core-property")
async def api_docx_set_core_property(req: CorePropertyRequest):
    try:
        return await run_in_threadpool(_run_set_core_property, req)
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(status_code=500, detail={"message": "set core property failed", "error": str(e), "traceback": traceback.format_exc()})


# ---------------------------------------------------------
# Local run
# ---------------------------------------------------------
if __name__ == "__main__":
    import uvicorn

    cfg_path = CURRENT_DIR / "config.json"
    try:
        cfg_preview = json.dumps(config, ensure_ascii=False)
    except Exception:
        cfg_preview = str(config)

    host = os.getenv(
        "DOCXSTUDIO_API_HOST",
        str(_get_config_value(config, "api_host", "host", "hostIP", default="0.0.0.0")),
    )
    port = int(
        os.getenv(
            "DOCXSTUDIO_API_PORT",
            str(_get_config_value(config, "api_port", "port", "hostPort", default="7028")),
        )
    )

    print(
        "[BOOT] DocxStudio api_server.py",
        f"config={cfg_path if cfg_path.exists() else 'missing'}",
        f"loaded={cfg_preview}",
        f"host={host}",
        f"port={port}",
    )

    uvicorn.run(
        "api_server:app",
        host=host,
        port=port,
        reload=False,
    )
