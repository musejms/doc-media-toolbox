#!/usr/bin/env python3
"""Doc & Media Toolbox — MCP server (JSON-RPC 2.0 over stdio).

Minimal, dependency-light MCP implementation: initialize, ping,
tools/list, tools/call. No external MCP SDK required.

Run:  python3 server.py
Deps: python-pptx, openpyxl, Pillow, FFmpeg/ffprobe on PATH.
"""
from __future__ import annotations

import json
import sys
import traceback

from docmedia_tools import (
    image_resize_batch,
    outline_to_pptx,
    table_to_excel,
    video_probe_and_trim,
)

SERVER_NAME = "doc-media-toolbox"
SERVER_VERSION = "1.0.0"
DEFAULT_PROTOCOL = "2024-11-05"

TOOLS = [
    {
        "name": "outline_to_pptx",
        "description": (
            "Turn a structured outline into a polished 16:9 PowerPoint deck. "
            "Generates cover, agenda, section slides with bullets, metric cards, "
            "data tables, speaker notes and a closing slide. Returns the PPTX path."
        ),
        "inputSchema": {
            "type": "object",
            "properties": {
                "outline": {
                    "type": "object",
                    "description": "Deck outline.",
                    "properties": {
                        "title": {"type": "string"},
                        "subtitle": {"type": "string"},
                        "author": {"type": "string"},
                        "date": {"type": "string"},
                        "closing": {"type": "string"},
                        "sections": {
                            "type": "array",
                            "minItems": 1,
                            "items": {
                                "type": "object",
                                "properties": {
                                    "title": {"type": "string"},
                                    "bullets": {
                                        "type": "array",
                                        "items": {
                                            "anyOf": [
                                                {"type": "string"},
                                                {
                                                    "type": "object",
                                                    "properties": {
                                                        "text": {"type": "string"},
                                                        "level": {"type": "integer", "minimum": 0, "maximum": 2},
                                                    },
                                                    "required": ["text"],
                                                },
                                            ]
                                        },
                                    },
                                    "metrics": {
                                        "type": "array",
                                        "items": {
                                            "type": "object",
                                            "properties": {
                                                "label": {"type": "string"},
                                                "value": {"type": "string"},
                                            },
                                            "required": ["label", "value"],
                                        },
                                    },
                                    "table": {
                                        "type": "object",
                                        "properties": {
                                            "headers": {"type": "array", "items": {"type": "string"}},
                                            "rows": {"type": "array", "items": {"type": "array"}},
                                        },
                                        "required": ["headers"],
                                    },
                                    "notes": {"type": "string"},
                                },
                                "required": ["title"],
                            },
                        },
                    },
                    "required": ["title", "sections"],
                },
                "output_path": {"type": "string", "description": "Destination .pptx path."},
            },
            "required": ["outline", "output_path"],
        },
    },
    {
        "name": "table_to_excel",
        "description": (
            "Write JSON table data to a formatted Excel workbook: styled header, "
            "banded rows, auto column widths, frozen panes, filters, print setup. "
            "Accepts {headers, rows}, a list of objects, or a list of rows."
        ),
        "inputSchema": {
            "type": "object",
            "properties": {
                "data": {
                    "description": "{headers: [...], rows: [[...]]} or [{col: value}, ...] or [[header...], [row...]]",
                    "anyOf": [{"type": "object"}, {"type": "array"}],
                },
                "output_path": {"type": "string", "description": "Destination .xlsx path."},
                "sheet_name": {"type": "string", "default": "Sheet1"},
                "title": {"type": "string", "description": "Optional title row above the header."},
            },
            "required": ["data", "output_path"],
        },
    },
    {
        "name": "video_probe_and_trim",
        "description": (
            "Probe a video's metadata (duration, resolution, codecs) and trim a "
            "clip between start/end seconds with FFmpeg. Tries lossless stream "
            "copy first, falls back to re-encode. Returns source/output metadata."
        ),
        "inputSchema": {
            "type": "object",
            "properties": {
                "input_path": {"type": "string"},
                "start_seconds": {"type": "number", "minimum": 0},
                "end_seconds": {"type": "number", "exclusiveMinimum": 0},
                "output_path": {"type": "string", "description": "Destination video path (.mp4/.mov/.mkv/.webm)."},
                "lossless": {"type": "boolean", "default": True},
            },
            "required": ["input_path", "start_seconds", "end_seconds", "output_path"],
        },
    },
    {
        "name": "image_resize_batch",
        "description": (
            "Batch-resize and/or convert images (JPEG/PNG/WEBP/BMP) with EXIF "
            "orientation handling and aspect-ratio preservation. Per-file errors "
            "are reported without failing the batch."
        ),
        "inputSchema": {
            "type": "object",
            "properties": {
                "input_paths": {"type": "array", "items": {"type": "string"}, "minItems": 1},
                "output_dir": {"type": "string"},
                "width": {"type": "integer", "minimum": 1},
                "height": {"type": "integer", "minimum": 1},
                "output_format": {"type": "string", "enum": ["JPEG", "JPG", "PNG", "WEBP", "BMP"]},
                "quality": {"type": "integer", "minimum": 1, "maximum": 100, "default": 90},
                "keep_aspect": {"type": "boolean", "default": True},
            },
            "required": ["input_paths", "output_dir"],
        },
    },
]

HANDLERS = {
    "outline_to_pptx": lambda a: outline_to_pptx(a["outline"], a["output_path"]),
    "table_to_excel": lambda a: table_to_excel(
        a["data"], a["output_path"], a.get("sheet_name", "Sheet1"), a.get("title")),
    "video_probe_and_trim": lambda a: video_probe_and_trim(
        a["input_path"], a["start_seconds"], a["end_seconds"],
        a["output_path"], a.get("lossless", True)),
    "image_resize_batch": lambda a: image_resize_batch(
        a["input_paths"], a["output_dir"], a.get("width"), a.get("height"),
        a.get("output_format"), a.get("quality", 90), a.get("keep_aspect", True)),
}


def _result(req_id, result):
    return {"jsonrpc": "2.0", "id": req_id, "result": result}


def _error(req_id, code, message):
    return {"jsonrpc": "2.0", "id": req_id,
            "error": {"code": code, "message": message}}


def handle(request: dict):
    """Handle one JSON-RPC request. Returns a response dict or None (notification)."""
    method = request.get("method", "")
    req_id = request.get("id")
    params = request.get("params") or {}

    if method.startswith("notifications/"):
        return None
    if method == "initialize":
        return _result(req_id, {
            "protocolVersion": params.get("protocolVersion", DEFAULT_PROTOCOL),
            "capabilities": {"tools": {"listChanged": False}},
            "serverInfo": {"name": SERVER_NAME, "version": SERVER_VERSION},
        })
    if method == "ping":
        return _result(req_id, {})
    if method == "tools/list":
        return _result(req_id, {"tools": TOOLS})
    if method == "tools/call":
        name = params.get("name")
        arguments = params.get("arguments") or {}
        handler = HANDLERS.get(name)
        if handler is None:
            return _error(req_id, -32602, f"unknown tool: {name}")
        try:
            output = handler(arguments)
            return _result(req_id, {
                "content": [{"type": "text",
                             "text": json.dumps(output, ensure_ascii=False, indent=2)}],
                "structuredContent": output,
                "isError": False,
            })
        except Exception as exc:
            traceback.print_exc(file=sys.stderr)
            return _result(req_id, {
                "content": [{"type": "text", "text": f"Error: {exc}"}],
                "isError": True,
            })
    return _error(req_id, -32601, f"method not found: {method}")


def main() -> int:
    for line in sys.stdin:
        line = line.strip()
        if not line:
            continue
        try:
            request = json.loads(line)
        except json.JSONDecodeError as exc:
            print(json.dumps(_error(None, -32700, f"parse error: {exc}")), flush=True)
            continue
        response = handle(request)
        if response is not None:
            print(json.dumps(response, ensure_ascii=False), flush=True)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
