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
DOCUMENT_PATH = {"type": "string", "description": "Absolute path to a .docx, .pptx, or .vsdx file."}
EQUATION_SELECTION = {"type": "array", "minItems": 1, "items": {
    "type": "object", "properties": {"id": {"type": "string"}, "native_sha256": HASH_SCHEMA,
        "text_sha256": HASH_SCHEMA, "tex": {"type": "string", "description": "TeX for a selected empty marker only."}},
    "required": ["id"], "additionalProperties": False}}
EQUATION_REQUEST = {"input_path": DOCUMENT_PATH, "source_sha256": HASH_SCHEMA, "targets": EQUATION_SELECTION}
WORD_NUMBER_TARGET = {"type": "object", "properties": {"id": {"type": "string"}, "native_sha256": HASH_SCHEMA},
                      "required": ["id", "native_sha256"], "additionalProperties": False}
POSITIVE_INTEGER = {"type": "integer", "minimum": 1}
WORD_REFERENCE = {"type": "object", "properties": {
    "paragraph": POSITIVE_INTEGER, "text": {"type": "string", "minLength": 1},
    "occurrence": POSITIVE_INTEGER, "placement": {"type": "string", "enum": ["replace", "before", "after"]},
    "target": WORD_NUMBER_TARGET}, "required": ["paragraph", "text", "target"], "additionalProperties": False}
WORD_NUMBERING_OPTIONS = {"type": "object", "properties": {
    "number_format": {"type": "string"},
    "boundaries": {"type": "array", "items": {"type": "object", "properties": {
        "before_equation": {"type": "string"}, "chapter": POSITIVE_INTEGER, "section": POSITIVE_INTEGER,
        "equation_start": POSITIVE_INTEGER}, "required": ["before_equation"], "additionalProperties": False}},
    }, "additionalProperties": False}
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
        "name": "scan_mathtype_equations",
        "description": "Read a DOCX, PPTX, or VSDX package offline. List embedded MathType and delimited LaTeX or marker candidates with stable locators, checksums, shape geometry and Word numbering/reference details. Use the source hash and each selected entry's hash for export or replacement.",
        "inputSchema": {"type": "object", "properties": {"input_path": DOCUMENT_PATH},
                        "required": ["input_path"], "additionalProperties": False},
        "annotations": {"title": "Scan Office equations", "readOnlyHint": True, "openWorldHint": False},
    },
    {
        "name": "export_mathtype_equations",
        "description": "Export selected MathType objects from DOCX, PPTX, or VSDX using embedded MTEF. Returns MathML, OMML, or editable text runs with script position and font style. Reports unsuitable items without editing the document.",
        "inputSchema": {"type": "object", "properties": {**EQUATION_REQUEST,
                        "target_format": {"type": "string", "enum": ["mathml", "omml", "formatted_text"]}},
                        "required": [*EQUATION_REQUEST, "target_format"], "additionalProperties": False},
        "annotations": {"title": "Export MathType equation data", "readOnlyHint": True, "openWorldHint": False},
    },
    {
        "name": "replace_mathtype_equations",
        "description": "Replace explicitly confirmed equations at their document anchors or shape frames, into a distinct Office file. Converts LaTeX to MathType in Word, PPT and Visio, and MathType to OMML (Word/PPT) or formatted text. Migrates affected MathType numbering and references in Word. dry_run checks fit and native reopen before publishing any file.",
        "inputSchema": {"type": "object", "properties": {**EQUATION_REQUEST, "output_path": DOCUMENT_PATH,
                        "target_format": {"type": "string", "enum": ["omml", "formatted_text", "mathtype"]},
                        "dry_run": {"type": "boolean", "default": False}, "overwrite": {"type": "boolean", "default": False}},
                        "required": [*EQUATION_REQUEST, "target_format", "output_path"], "additionalProperties": False},
        "annotations": {"title": "Replace selected Office equations", "readOnlyHint": False, "destructiveHint": True, "openWorldHint": False},
    },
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
        "name": "apply_mathtype_word_numbering_and_references",
        "description": "Preview or apply MathType-native right numbers and references for selected existing Word equations. "
                       "Preview shows the proposed numbering and downstream changes without editing. After the user "
                       "confirms, submit the same inputs with mode=apply, the approved plan hash and a new output DOCX.",
        "inputSchema": {"type": "object", "properties": {
            "mode": {"type": "string", "enum": ["preview", "apply"]}, "input_path": DOCUMENT_PATH,
            "source_sha256": HASH_SCHEMA, "template_path": {"type": "string", "description": "Optional local DOCX, DOTX or DOTM numbering template."},
            "numbers": {"type": "array", "items": WORD_NUMBER_TARGET},
            "references": {"type": "array", "items": WORD_REFERENCE}, "word_options": WORD_NUMBERING_OPTIONS,
            "approved_plan_sha256": HASH_SCHEMA, "output_path": DOCUMENT_PATH},
            "required": ["mode", "input_path", "source_sha256"], "additionalProperties": False},
        "annotations": {"title": "Add native numbers and references to existing Word equations",
                        "readOnlyHint": False, "destructiveHint": False, "openWorldHint": False},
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


def _word_numbering(arguments: dict[str, Any]) -> dict[str, Any]:
    from office_equations import ConversionFailure
    from word_existing_numbering import execute

    required = {"mode", "input_path", "source_sha256"}
    optional = {"numbers", "references", "word_options", "template_path"}
    if arguments.get("mode") == "apply":
        required.update(("approved_plan_sha256", "output_path"))
    _keys(arguments, required, optional)
    if arguments["mode"] not in ("preview", "apply"):
        raise ValueError("mode must be preview or apply")
    _path(arguments["input_path"], "input_path")
    _hash(arguments["source_sha256"], "source_sha256")
    if "template_path" in arguments:
        template = Path(_path(arguments["template_path"], "template_path"))
        if template.suffix.lower() not in (".docx", ".dotx", ".dotm"):
            raise ValueError("Choose a local DOCX, DOTX or DOTM template")
    if arguments["mode"] == "apply":
        _path(arguments["output_path"], "output_path")
        _hash(arguments["approved_plan_sha256"], "approved_plan_sha256")

    def target(value):
        _keys(value, {"id", "native_sha256"})
        if not isinstance(value["id"], str) or not value["id"]:
            raise ValueError("Use the existing equation id returned by scan")
        _hash(value["native_sha256"], "native_sha256")

    def positive(value, key):
        if type(value) is not int or value < 1:
            raise ValueError(key + " must be a positive integer")

    numbers = arguments.get("numbers", [])
    references = arguments.get("references", [])
    if not isinstance(numbers, list) or not isinstance(references, list) or not (numbers or references):
        raise ValueError("Select one or more numbers or references")
    for item in numbers:
        target(item)
    if len({item["id"] for item in numbers}) != len(numbers):
        raise ValueError("Duplicate right-number target")
    for ref in references:
        _keys(ref, {"paragraph", "text", "target"}, {"occurrence", "placement"})
        target(ref["target"])
        positive(ref["paragraph"], "paragraph")
        positive(ref.get("occurrence", 1), "occurrence")
        if not isinstance(ref["text"], str) or not ref["text"].strip() or re.search(r"[\x00-\x1f]", ref["text"]):
            raise ValueError("Reference text must be an exact nonempty plain-text span")
        if ref.get("placement", "replace") not in ("replace", "before", "after"):
            raise ValueError("placement must be replace, before or after")
    options = arguments.get("word_options", {})
    _keys(options, set(), {"number_format", "boundaries"})
    boundaries = options.get("boundaries", [])
    if not isinstance(boundaries, list):
        raise ValueError("boundaries must be an array")
    for boundary in boundaries:
        _keys(boundary, {"before_equation"}, {"chapter", "section", "equation_start"})
        if not isinstance(boundary["before_equation"], str) or not ({"chapter", "section"} & boundary.keys()):
            raise ValueError("Each boundary needs a formula id and a chapter or section")
        for name in {"chapter", "section", "equation_start"} & boundary.keys():
            positive(boundary[name], name)
    try:
        return execute(arguments)
    except ConversionFailure as exc:
        return {"ok": False, "status": exc.status, "error": str(exc), "items": exc.items}


def call_equation_tool(name: str, arguments: dict[str, Any]) -> dict[str, Any]:
    from office_equations import ConversionFailure, export, replace, scan

    try:
        if name == "scan_mathtype_equations":
            _keys(arguments, {"input_path"})
            return scan(_path(arguments["input_path"], "input_path"))
        required = {"input_path", "source_sha256", "targets", "target_format"}
        replacing = name == "replace_mathtype_equations"
        if replacing:
            _keys(arguments, required | {"output_path"}, {"overwrite", "dry_run"})
        else:
            _keys(arguments, required)
        source = _path(arguments["input_path"], "input_path")
        source_hash = arguments["source_sha256"]
        _hash(source_hash, "source_sha256")
        targets = arguments["targets"]
        if not isinstance(targets, list) or not targets:
            raise ValueError("targets must be a nonempty explicit selection")
        for item in targets:
            _keys(item, {"id"}, {"native_sha256", "text_sha256", "tex"})
            if not isinstance(item["id"], str) or not item["id"]:
                raise ValueError("Every target needs the id returned by scan")
            hashes = {"native_sha256", "text_sha256"} & item.keys()
            if len(hashes) != 1:
                raise ValueError("Every target needs exactly one native_sha256 or text_sha256")
            field = hashes.pop()
            _hash(item[field], field)
            if "tex" in item and (not isinstance(item["tex"], str) or not item["tex"].strip()):
                raise ValueError("tex must be a nonempty string")
        target_format = arguments["target_format"]
        if not replacing:
            return export(source, source_hash, targets, target_format)
        output = _path(arguments["output_path"], "output_path")
        overwrite, dry_run = arguments.get("overwrite", False), arguments.get("dry_run", False)
        if type(overwrite) is not bool or type(dry_run) is not bool:
            raise ValueError("overwrite and dry_run must be booleans")
        return replace(source, output, source_hash, targets, target_format, overwrite=overwrite, dry_run=dry_run)
    except ConversionFailure as exc:
        return {"ok": False, "status": exc.status, "error": str(exc), "items": exc.items}


def call_tool(name: str, arguments: dict[str, Any]) -> dict[str, Any]:
    """Keep the CLI's result/error contract; no shell or extra Office runtime."""
    try:
        if name in ("scan_mathtype_equations", "export_mathtype_equations", "replace_mathtype_equations"):
            return call_equation_tool(name, arguments)
        if name == "apply_mathtype_word_numbering_and_references":
            return _word_numbering(arguments)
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
