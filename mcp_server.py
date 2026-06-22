# -*- coding: utf-8 -*-
"""
MCP server for WordStudio FastAPI backend.

Usage:
    python mcp_server.py
    python mcp_server.py --api-base http://10.1.3.127:6420 --transport stdio
    python mcp_server.py --api-base http://10.1.3.127:6420 --transport streamable-http --host 10.1.3.127 --port 6421
"""

from __future__ import annotations

import argparse
import json
import os
from pathlib import Path
from typing import Any, Dict, Optional

import httpx
from mcp.server.fastmcp import FastMCP


CURRENT_DIR = Path(__file__).resolve().parent


def _default_api_base() -> str:
    env_value = os.getenv("WORD_API_BASE")
    if env_value:
        return env_value

    config_path = CURRENT_DIR / "config.json"
    try:
        with open(config_path, "r", encoding="utf-8-sig") as handle:
            config = json.load(handle)
        if isinstance(config, dict):
            host = (
                config.get("api_host")
                or config.get("host")
                or config.get("hostIP")
                or "10.1.3.127"
            )
            port = (
                config.get("api_port")
                or config.get("port")
                or config.get("hostPort")
                or 6420
            )
            return f"http://{host}:{int(port)}"
    except Exception:
        pass
    return "http://10.1.3.127:6420"


DEFAULT_API_BASE = _default_api_base()
DEFAULT_TIMEOUT = float(os.getenv("WORD_API_TIMEOUT", "180"))


mcp = FastMCP(
    "word",
    instructions=(
        "MCP server for Word operations backed by an existing FastAPI Word API. "
        "Use these tools to open, edit, inspect, and export DOCX files."
    ),
)


_API_BASE = DEFAULT_API_BASE.rstrip("/")
_TIMEOUT = DEFAULT_TIMEOUT


def set_runtime_config(api_base: str, timeout: float) -> None:
    global _API_BASE, _TIMEOUT
    _API_BASE = api_base.rstrip("/")
    _TIMEOUT = timeout


async def _request(
    method: str,
    path: str,
    *,
    params: Optional[Dict[str, Any]] = None,
    json_body: Optional[Dict[str, Any]] = None,
    files: Optional[Dict[str, Any]] = None,
) -> Dict[str, Any]:
    url = f"{_API_BASE}{path}"
    async with httpx.AsyncClient(timeout=_TIMEOUT) as client:
        response = await client.request(
            method,
            url,
            params=params,
            json=json_body,
            files=files,
        )

    content_type = response.headers.get("content-type", "").lower()
    if "application/json" in content_type:
        data = response.json()
        if response.is_success:
            return data
        return {
            "ok": False,
            "status_code": response.status_code,
            "url": url,
            "error": data,
        }

    if response.is_success:
        return {
            "ok": True,
            "status_code": response.status_code,
            "url": url,
            "content_type": content_type,
            "size": len(response.content),
            "message": "Non-JSON response",
        }

    return {
        "ok": False,
        "status_code": response.status_code,
        "url": url,
        "content_type": content_type,
        "text": response.text,
    }


async def _post(path: str, payload: Optional[Dict[str, Any]] = None) -> Dict[str, Any]:
    return await _request("POST", path, json_body=payload or {})


@mcp.tool()
async def health() -> Dict[str, Any]:
    """Check whether the Word API server is healthy."""
    return await _request("GET", "/health")


@mcp.tool()
async def root_info() -> Dict[str, Any]:
    """Get basic root info from the Word API server."""
    return await _request("GET", "/")


@mcp.tool()
async def task_start(action: str, payload: Optional[Dict[str, Any]] = None) -> Dict[str, Any]:
    """Start a background task."""
    return await _post("/api/task/start", {"action": action, "payload": payload or {}})


@mcp.tool()
async def task_progress(task_id: Optional[str] = None) -> Dict[str, Any]:
    """Get current background task progress."""
    params: Dict[str, Any] = {}
    if task_id:
        params["task_id"] = task_id
    return await _request("GET", "/api/task/progress", params=params)


@mcp.tool()
async def task_stop(task_id: Optional[str] = None) -> Dict[str, Any]:
    """Stop current background task."""
    return await _post("/api/task/stop", {"task_id": task_id})


@mcp.tool()
async def outputs_clear() -> Dict[str, Any]:
    """Clear generated outputs directory."""
    return await _post("/api/outputs/clear")


@mcp.tool()
async def upload_docx(local_path: str) -> Dict[str, Any]:
    """Upload a document file to server uploads directory."""
    source = Path(local_path).expanduser().resolve()
    if not source.exists() or not source.is_file():
        return {"ok": False, "error": f"file not found: {source}"}

    with open(source, "rb") as handle:
        files = {"file": (source.name, handle, "application/octet-stream")}
        return await _request("POST", "/api/docx/upload", files=files)


@mcp.tool()
async def open_document(path: str, request_id: Optional[str] = None) -> Dict[str, Any]:
    """Open a document by path."""
    return await _post("/api/docx/open", {"path": path, "request_id": request_id})


@mcp.tool()
async def save_document(path: Optional[str] = None, request_id: Optional[str] = None) -> Dict[str, Any]:
    """Save current document. If path is omitted, overwrite current file."""
    return await _post("/api/docx/save", {"path": path, "request_id": request_id})


@mcp.tool()
async def current_summary(request_id: Optional[str] = None) -> Dict[str, Any]:
    """Get current document summary."""
    params: Dict[str, Any] = {}
    if request_id:
        params["request_id"] = request_id
    return await _request("GET", "/api/docx/current/summary", params=params)


@mcp.tool()
async def current_stats(request_id: Optional[str] = None) -> Dict[str, Any]:
    """Get current document stats."""
    params: Dict[str, Any] = {}
    if request_id:
        params["request_id"] = request_id
    return await _request("GET", "/api/docx/current/stats", params=params)


@mcp.tool()
async def current_full_text(joiner: str = "\n", request_id: Optional[str] = None) -> Dict[str, Any]:
    """Get full text of current document."""
    params: Dict[str, Any] = {"joiner": joiner}
    if request_id:
        params["request_id"] = request_id
    return await _request("GET", "/api/docx/current/full-text", params=params)


@mcp.tool()
async def export_current_document(filename: Optional[str] = None, request_id: Optional[str] = None) -> Dict[str, Any]:
    """Export current document under outputs directory."""
    return await _post(
        "/api/docx/export-current",
        {"filename": filename, "request_id": request_id},
    )


@mcp.tool()
async def download_docx(path: str, save_to: Optional[str] = None) -> Dict[str, Any]:
    """Download a docx file by server path. Save locally when save_to is provided."""
    url = f"{_API_BASE}/api/docx/download"
    async with httpx.AsyncClient(timeout=_TIMEOUT) as client:
        response = await client.get(url, params={"path": path})

    if not response.is_success:
        content_type = response.headers.get("content-type", "").lower()
        if "application/json" in content_type:
            return {
                "ok": False,
                "status_code": response.status_code,
                "url": url,
                "error": response.json(),
            }
        return {
            "ok": False,
            "status_code": response.status_code,
            "url": url,
            "text": response.text,
        }

    if save_to:
        target = Path(save_to).expanduser().resolve()
        target.parent.mkdir(parents=True, exist_ok=True)
        target.write_bytes(response.content)
        return {
            "ok": True,
            "status_code": response.status_code,
            "saved_to": str(target),
            "size": len(response.content),
        }

    return {
        "ok": True,
        "status_code": response.status_code,
        "size": len(response.content),
        "content_type": response.headers.get("content-type", ""),
        "message": "Set save_to to persist content on disk.",
    }


@mcp.tool()
async def docx_command(
    command: str,
    args: Optional[Dict[str, Any]] = None,
    request_id: Optional[str] = None,
) -> Dict[str, Any]:
    """Call low-level docx stdio command."""
    return await _post(
        "/api/docx/command",
        {"command": command, "args": args or {}, "request_id": request_id},
    )


@mcp.tool()
async def replace_text(
    old: str,
    new: str = "",
    count: int = -1,
    paragraph_only: bool = False,
    request_id: Optional[str] = None,
) -> Dict[str, Any]:
    """Replace text in current document."""
    return await _post(
        "/api/docx/replace-text",
        {
            "old": old,
            "new": new,
            "count": count,
            "paragraph_only": paragraph_only,
            "request_id": request_id,
        },
    )


@mcp.tool()
async def add_heading(text: str, level: int = 1, request_id: Optional[str] = None) -> Dict[str, Any]:
    """Add heading paragraph."""
    return await _post(
        "/api/docx/add-heading",
        {"text": text, "level": level, "request_id": request_id},
    )


@mcp.tool()
async def set_paragraph_text(index: int, text: str = "", request_id: Optional[str] = None) -> Dict[str, Any]:
    """Set paragraph text by index."""
    return await _post(
        "/api/docx/set-paragraph-text",
        {"index": index, "text": text, "request_id": request_id},
    )


@mcp.tool()
async def set_paragraph_style(index: int, style: str, request_id: Optional[str] = None) -> Dict[str, Any]:
    """Set paragraph style by index."""
    return await _post(
        "/api/docx/set-paragraph-style",
        {"index": index, "style": style, "request_id": request_id},
    )


@mcp.tool()
async def set_paragraph_alignment(
    index: int,
    alignment: Optional[str] = None,
    request_id: Optional[str] = None,
) -> Dict[str, Any]:
    """Set paragraph alignment by index."""
    return await _post(
        "/api/docx/set-paragraph-alignment",
        {"index": index, "alignment": alignment, "request_id": request_id},
    )


@mcp.tool()
async def add_table(
    rows: int,
    cols: int,
    style: Optional[str] = None,
    data: Optional[list[list[Any]]] = None,
    request_id: Optional[str] = None,
) -> Dict[str, Any]:
    """Add table to current document."""
    return await _post(
        "/api/docx/add-table",
        {
            "rows": rows,
            "cols": cols,
            "style": style,
            "data": data,
            "request_id": request_id,
        },
    )


@mcp.tool()
async def set_table_cell(
    table_index: int,
    row_index: int,
    col_index: int,
    text: str = "",
    request_id: Optional[str] = None,
) -> Dict[str, Any]:
    """Set table cell text."""
    return await _post(
        "/api/docx/set-table-cell",
        {
            "table_index": table_index,
            "row_index": row_index,
            "col_index": col_index,
            "text": text,
            "request_id": request_id,
        },
    )


@mcp.tool()
async def set_header_text(
    text: str,
    section_index: int = 0,
    clear_first: bool = True,
    request_id: Optional[str] = None,
) -> Dict[str, Any]:
    """Set header text."""
    return await _post(
        "/api/docx/set-header-text",
        {
            "section_index": section_index,
            "text": text,
            "clear_first": clear_first,
            "request_id": request_id,
        },
    )


@mcp.tool()
async def set_footer_text(
    text: str,
    section_index: int = 0,
    clear_first: bool = True,
    request_id: Optional[str] = None,
) -> Dict[str, Any]:
    """Set footer text."""
    return await _post(
        "/api/docx/set-footer-text",
        {
            "section_index": section_index,
            "text": text,
            "clear_first": clear_first,
            "request_id": request_id,
        },
    )


@mcp.tool()
async def add_picture(
    image_path: str,
    width: Optional[float] = None,
    height: Optional[float] = None,
    unit: str = "cm",
    request_id: Optional[str] = None,
) -> Dict[str, Any]:
    """Add picture into current document."""
    return await _post(
        "/api/docx/add-picture",
        {
            "image_path": image_path,
            "width": width,
            "height": height,
            "unit": unit,
            "request_id": request_id,
        },
    )


@mcp.tool()
async def set_core_property(key: str, value: Any, request_id: Optional[str] = None) -> Dict[str, Any]:
    """Set DOCX core property."""
    return await _post(
        "/api/docx/set-core-property",
        {"key": key, "value": value, "request_id": request_id},
    )


@mcp.tool()
async def xml_health() -> Dict[str, Any]:
    """Check XML router health."""
    return await _request("GET", "/api/docx/xml/health")


@mcp.tool()
async def xml_call(action: str, payload: Optional[Dict[str, Any]] = None) -> Dict[str, Any]:
    """Call XML action endpoint. Example action: set-cell-background."""
    allowed = {
        "set-cell-background",
        "set-cell-vertical-align",
        "set-cell-width",
        "set-row-height",
        "set-table-layout-fixed",
        "set-table-borders",
        "merge-table-cells",
        "set-paragraph-keep-options",
        "set-paragraph-shading",
        "set-paragraph-border",
        "set-run-font-color",
        "set-run-highlight",
        "set-run-char-spacing",
        "set-core-property",
    }
    if action not in allowed:
        return {
            "ok": False,
            "error": f"unsupported xml action: {action}",
            "allowed_actions": sorted(allowed),
        }
    return await _post(f"/api/docx/xml/{action}", payload or {})


@mcp.tool()
async def xml_get_core_properties(request_id: Optional[str] = None) -> Dict[str, Any]:
    """Get DOCX core properties through XML router."""
    params: Dict[str, Any] = {}
    if request_id:
        params["request_id"] = request_id
    return await _request("GET", "/api/docx/xml/get-core-properties", params=params)


def main() -> None:
    parser = argparse.ArgumentParser(description="MCP server for WordStudio FastAPI backend")
    parser.add_argument("--api-base", default=DEFAULT_API_BASE, help="Word API base URL")
    parser.add_argument("--timeout", type=float, default=DEFAULT_TIMEOUT, help="HTTP timeout seconds")
    parser.add_argument(
        "--transport",
        default="stdio",
        choices=["stdio", "streamable-http", "sse"],
        help="MCP transport",
    )
    parser.add_argument("--host", default="10.1.3.127", help="streamable-http / sse host")
    parser.add_argument("--port", type=int, default=6421, help="streamable-http / sse port")
    parser.add_argument("--path", default="/mcp", help="streamable-http / sse path")
    args = parser.parse_args()

    set_runtime_config(args.api_base, args.timeout)

    if args.transport == "stdio":
        mcp.run(transport="stdio")
    elif args.transport == "streamable-http":
        mcp.run(transport="streamable-http", host=args.host, port=args.port, path=args.path)
    else:
        mcp.run(transport="sse", host=args.host, port=args.port, path=args.path)


if __name__ == "__main__":
    main()
