"""MCP argument adapters for the existing, synchronous local Office tasks."""
from __future__ import annotations

import json
import os
import re
import tempfile
from pathlib import Path
from typing import Any

import mathtype_office


HASH_SCHEMA = {"type": "string", "pattern": "^[0-9a-f]{64}$"}
TARGET_SCHEMA = {
    "type": "object",
    "properties": {
        "page_id": {"type": "integer", "minimum": 0},
        "shape_path": {"type": "array", "minItems": 1, "items": {"type": "integer", "minimum": 0}},
        "native_sha256": HASH_SCHEMA,
    },
    "required": ["page_id", "shape_path", "native_sha256"],
    "additionalProperties": False,
}
OFFICE_TASK_TOOLS = [
    {
        "name": "inspect_mathtype_word_numbering",
        "description": "Read a DOCX's existing native MathType numbering rules, chapter/section markers, references, paragraph/number styles and source SHA-256 without editing it. Conflicting rules return needs_confirmation; formula-internal styles are preserved.",
        "inputSchema": {
            "type": "object", "properties": {"document_path": {"type": "string", "description": "Absolute DOCX path."}},
            "required": ["document_path"], "additionalProperties": False,
        },
        "annotations": {"title": "Inspect Word native MathType numbering", "readOnlyHint": True, "destructiveHint": False, "openWorldHint": False},
    },
    {
        "name": "scan_mathtype_visio_equations",
        "description": "Read a VSDX offline, recursively inventory existing OLE equations including grouped shapes, and return native-data status, page_id, shape_path, native_sha256 and source_sha256. Does not start Office or install PowerShell. Scan results are not authorization to repair every equation.",
        "inputSchema": {
            "type": "object", "properties": {"drawing_path": {"type": "string", "description": "Absolute VSDX path."}},
            "required": ["drawing_path"], "additionalProperties": False,
        },
        "annotations": {"title": "Scan Visio native MathType equations offline", "readOnlyHint": True, "destructiveHint": False, "idempotentHint": True, "openWorldHint": False},
    },
    {
        "name": "repair_mathtype_visio_drawing",
        "description": "Synchronously rebuild only explicitly selected existing Visio MathType equations from their native MTEF into a separate VSDX, preserving layout, groups and connections. Copy source_sha256 and each target locator/native_sha256 from a fresh scan. Waits for existing repair and saved-reopen machine checks; actual visual review remains pending. Never repairs the input in place.",
        "inputSchema": {
            "type": "object", "properties": {
                "input_path": {"type": "string", "description": "Absolute source VSDX path."},
                "output_path": {"type": "string", "description": "Absolute, distinct output VSDX path."},
                "source_sha256": HASH_SCHEMA,
                "targets": {"type": "array", "minItems": 1, "items": TARGET_SCHEMA},
                "overwrite": {"type": "boolean", "default": False},
            },
            "required": ["input_path", "output_path", "source_sha256", "targets"], "additionalProperties": False,
        },
        "annotations": {"title": "Repair selected Visio MathType equations", "readOnlyHint": False, "destructiveHint": True, "idempotentHint": False, "openWorldHint": False},
    },
]
TASK_NAMES = frozenset(tool["name"] for tool in OFFICE_TASK_TOOLS)


def _keys(value: Any, required: set[str], optional: set[str] = frozenset()) -> None:
    if not isinstance(value, dict):
        raise ValueError("Expected an object")
    missing = required - value.keys()
    unknown = value.keys() - required - optional
    if missing: raise ValueError("Missing arguments: " + ", ".join(sorted(missing)))
    if unknown: raise ValueError("Unknown arguments: " + ", ".join(sorted(unknown)))


def _path(value: Any, key: str) -> str:
    if not isinstance(value, str) or not value or not Path(value).is_absolute():
        raise ValueError("Pass an absolute path for " + key)
    return value


def _hash(value: Any, key: str) -> None:
    if not isinstance(value, str) or re.fullmatch(r"[0-9a-f]{64}", value) is None:
        raise ValueError(key + " must be a lowercase SHA-256 copied from the scan")


def call_tool(name: str, arguments: dict[str, Any]) -> dict[str, Any]:
    """Keep the CLI's result/error contract; no shell or extra Office runtime."""
    try:
        if name == "inspect_mathtype_word_numbering":
            _keys(arguments, {"document_path"})
            return mathtype_office.call("inspect-word-numbering", _path(arguments["document_path"], "document_path"))
        if name == "scan_mathtype_visio_equations":
            _keys(arguments, {"drawing_path"})
            return mathtype_office.call("scan-visio", _path(arguments["drawing_path"], "drawing_path"))
        if name != "repair_mathtype_visio_drawing":
            raise ValueError("Unknown Office task tool: " + name)
        _keys(arguments, {"input_path", "output_path", "source_sha256", "targets"}, {"overwrite"})
        source = _path(arguments["input_path"], "input_path")
        output = _path(arguments["output_path"], "output_path")
        if os.path.normcase(str(Path(source).resolve())) == os.path.normcase(str(Path(output).resolve())):
            raise ValueError("Repair requires a separate output path")
        _hash(arguments["source_sha256"], "source_sha256")
        targets = arguments["targets"]
        if not isinstance(targets, list) or not targets:
            raise ValueError("targets must be a nonempty explicit selection")
        seen = set()
        for target in targets:
            _keys(target, {"page_id", "shape_path", "native_sha256"})
            if type(target["page_id"]) is not int or target["page_id"] < 0:
                raise ValueError("page_id must be a nonnegative integer")
            path = target["shape_path"]
            if not isinstance(path, list) or not path or any(type(i) is not int or i < 0 for i in path):
                raise ValueError("shape_path must be a nonempty array of nonnegative integer IDs")
            _hash(target["native_sha256"], "native_sha256")
            locator = (target["page_id"], tuple(path))
            if locator in seen: raise ValueError("Duplicate repair target")
            seen.add(locator)
        overwrite = arguments.get("overwrite", False)
        if type(overwrite) is not bool: raise ValueError("overwrite must be boolean")
        with tempfile.TemporaryDirectory(prefix="mathtype-mcp-targets-") as directory:
            manifest = Path(directory) / "targets.json"
            manifest.write_text(json.dumps({"schema_version": 1, "source_sha256": arguments["source_sha256"], "targets": targets}), encoding="utf-8")
            return mathtype_office.call("repair-visio", source, output, str(manifest), overwrite)
    except Exception as exc:  # Match the existing CLI boundary, including malformed Office packages.
        return {"ok": False, "error": str(exc)}
