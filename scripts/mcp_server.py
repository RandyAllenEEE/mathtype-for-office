#!/usr/bin/env python3
"""Standard-library MCP server for MathType in Word, PowerPoint and Visio; optional imaging tools."""

from __future__ import annotations

import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import threading
import traceback
import uuid
from pathlib import Path
from typing import Any, BinaryIO

from mcp_office_tasks import OFFICE_TASK_TOOLS, TASK_NAMES, call_tool as call_office_task


from office_runtime import (
    SERVER_NAME,
    SCRIPT_PATH,
    ENSURE_POWERSHELL_PATH,
    SUPPORTED_PROTOCOL_VERSIONS,
    WORD_COMMANDS_KEY,
    WARNING_PREFERENCE_NAMES,
    WARNING_JOURNAL_PATH,
    BRIDGE_MUTEX_NAME,
    RECOVERY_LOCK_WAIT_MILLISECONDS,
    WAIT_OBJECT_0,
    WAIT_ABANDONED,
    JOB_OBJECT_EXTENDED_LIMIT_INFORMATION,
    JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE,
    _BRIDGE_JOB,
    POWERSHELL_INSTALL_WAIT_SECONDS,
    POWERSHELL_INSTALL_TIMEOUT_SECONDS,
    POWERSHELL_VARIABLE,
    PATH_ARGUMENTS,
    _END_OF_INPUT,
    MAX_MESSAGE_BYTES,
    POWERSHELL_INSTALL_FOLDER,
    MANUAL_POWERSHELL_INSTALL,
    _powershell_install,
    _powershell_install_lock,
    _log,
    _usable_powershell,
    _powershell_7_on_path,
    _known_powershell,
    _install_notice,
    _install_failure,
    _accept_installed_powershell,
    _powershell_executable,
    _windows_powershell,
    _run_ensure_powershell,
    _install_powershell,
    _ensure_powershell,
    _default_timeout,
    _restore_warning_preferences,
    _recover_warning_preferences,
    _bind_to_server_lifetime,
    _run_bridge,
    _logged_pids,
    _has_visible_main_window,
    _process_pids,
    _terminate_process_pid,
    _cleanup_bridge_output,
    _invoke_bridge,
    _refuse_during_render_job,
 )


SERVER_VERSION = "1.8.3"

TOOLS: list[dict[str, Any]] = [
    {
        "name": "probe_mathtype_word",
        "description": (
            "Check Windows, Microsoft Word COM, MathType 7, the Word add-in template, "
            "and Equation.DSMT4 registration. This is read-only."
        ),
        "inputSchema": {"type": "object", "properties": {}, "additionalProperties": False},
        "annotations": {
            "title": "Probe MathType and Word",
            "readOnlyHint": True,
            "destructiveHint": False,
            "idempotentHint": True,
            "openWorldHint": False,
        },
    },
    {
        "name": "probe_mathtype_powerpoint",
        "description": (
            "Check PowerPoint COM, MathType 7 desktop, its PowerPoint add-in, and Equation.DSMT4 "
            "registration required for direct editable MathType OLE equations in PPTX."
        ),
        "inputSchema": {"type": "object", "properties": {}, "additionalProperties": False},
        "annotations": {
            "title": "Probe MathType and PowerPoint",
            "readOnlyHint": True,
            "destructiveHint": False,
            "idempotentHint": True,
            "openWorldHint": False,
        },
    },
    {
        "name": "configure_mathtype_word_defaults",
        "description": (
            "Persist the skill default: simple equation numbers (1), (2), ...; no chapter "
            "or section component for new documents; existing template rules are retained unless explicitly overridden; automatic field updates; first-number "
            "warning enabled; reference warning disabled. Updates the matching MathType warning preferences "
            "only when configuration is requested; rendering resolves explicit options and consistent template rules first."
        ),
        "inputSchema": {"type": "object", "properties": {}, "additionalProperties": False},
        "annotations": {
            "title": "Configure MathType for Word Defaults",
            "readOnlyHint": False,
            "destructiveHint": False,
            "idempotentHint": True,
            "openWorldHint": False,
        },
    },
    {
        "name": "render_mathtype_word_document",
        "description": (
            "Replace manifest markers in a DOCX with genuine Equation.DSMT4 MathType OLE equations. "
            "Numbered displays use MathType-native MTPlaceRef/SEQ fields using the document numbering profile. References use "
            "MathType's MTReference placeholder and GOTOBUTTON/REF pipeline, never Word numbered lists. "
            "Manifests larger than batch_size render in fresh Word sessions with checkpoints; a failed or "
            "interrupted job resumes when called again with the same paths. The output is published only "
            "after strict validation against the whole manifest."
        ),
        "inputSchema": {
            "type": "object",
            "properties": {
                "input_path": {"type": "string", "description": "Absolute path to the source DOCX."},
                "output_path": {"type": "string", "description": "Absolute path for the rendered DOCX."},
                "manifest_path": {"type": "string", "description": "Absolute schema v1 manifest; optional word_options sets native number_format, confirmed boundaries and paragraph/number styles."},
                "overwrite": {"type": "boolean", "default": False},
                "batch_size": {
                    "type": "integer",
                    "minimum": 0,
                    "default": 40,
                    "description": (
                        "Operations (every equation, then every reference) per Word session; a reference reaches a "
                        "target numbered in an earlier session through a hidden bookmark. A resumed job keeps the "
                        "batch_size it started with. 0 renders everything in one session."
                    ),
                },
                "resume": {
                    "type": "boolean",
                    "default": True,
                    "description": "Continue a failed or interrupted job for the same input, output and manifest.",
                },
                "background": {
                    "type": "boolean",
                    "default": False,
                    "description": (
                        "Start a detached job and return at once; poll get_mathtype_render_status. "
                        "Use it when equations plus references exceed batch_size: a foreground render runs "
                        "every Word session in one tool call, which can outlast the client's time limit."
                    ),
                },
                "preserve_existing_omml": {
                    "type": "boolean", "default": False,
                    "description": "Compare saved native Word equations with the source in a mixed-format DOCX.",
                },
                "partial_manifest": {
                    "type": "boolean",
                    "default": False,
                    "description": (
                        "The manifest covers only part of the document: markers outside it stay as warnings "
                        "and number/reference counts are lower bounds. Its own markers must still resolve."
                    ),
                },
            },
            "required": ["input_path", "output_path", "manifest_path"],
            "additionalProperties": False,
        },
        "annotations": {
            "title": "Render MathType Word Document",
            "readOnlyHint": False,
            "destructiveHint": True,
            "idempotentHint": False,
            "openWorldHint": False,
        },
    },
    {
        "name": "scan_mathtype_candidates",
        "description": (
            "Open a DOCX read-only and list the paragraphs that hold plain-text mathematics: Greek letters, "
            "operators, Unicode or Word sub/superscripts, TeX-like text, function calls, typed equation references "
            "and Word built-in equations. Writes a JSON candidates file with Word's paragraph numbers, the exact "
            "paragraph text and these signals. Decide each span yourself, then call mark_mathtype_document."
        ),
        "inputSchema": {
            "type": "object",
            "properties": {
                "document_path": {"type": "string", "description": "Absolute path to the DOCX."},
                "candidates_path": {"type": "string", "description": "Absolute path for the new candidates .json."},
                "overwrite": {"type": "boolean", "default": False},
            },
            "required": ["document_path", "candidates_path"],
            "additionalProperties": False,
        },
        "annotations": {
            "title": "Scan Plain-Text Mathematics",
            "readOnlyHint": False,
            "destructiveHint": True,
            "idempotentHint": True,
            "openWorldHint": False,
        },
    },
    {
        "name": "mark_mathtype_document",
        "description": (
            "Replace exact text spans of a DOCX with {{MATH:id}} or {{EQREF:id}} markers and save a new DOCX for "
            "render_mathtype_word_document; the source is opened read-only. marks_path is a JSON file "
            '{"schema_version": 1, "marks": [{"paragraph": n, "text": "exact span", "occurrence": 1, '
            '"marker": "{{MATH:id}}"}]} using paragraph numbers and text from scan_mathtype_candidates. '
            "Every span must be found exactly as given, or nothing is saved."
        ),
        "inputSchema": {
            "type": "object",
            "properties": {
                "document_path": {"type": "string", "description": "Absolute path to the source DOCX."},
                "output_path": {"type": "string", "description": "Absolute path for the marked DOCX."},
                "marks_path": {"type": "string", "description": "Absolute path to the marks JSON."},
                "overwrite": {"type": "boolean", "default": False},
            },
            "required": ["document_path", "output_path", "marks_path"],
            "additionalProperties": False,
        },
        "annotations": {
            "title": "Mark Plain-Text Mathematics",
            "readOnlyHint": False,
            "destructiveHint": True,
            "idempotentHint": False,
            "openWorldHint": False,
        },
    },
    {
        "name": "validate_mathtype_word_document",
        "description": (
            "Open a DOCX read-only and verify genuine Equation.DSMT4 objects, simple or chapter/section-aware MathType-native "
            "number fields, native references and target bookmarks, sequential numbering, resolved "
            "markers, absence of Word built-in OMath equations, and TeX that MathType left untranslated "
            "(red text) or drew as a diamond. render_mathtype_word_document already returns this report "
            "for its output; call this tool to re-check a document changed later."
        ),
        "inputSchema": {
            "type": "object",
            "properties": {
                "document_path": {"type": "string", "description": "Absolute path to the DOCX."},
                "manifest_path": {"type": "string", "description": "Optional absolute path to the render manifest."},
                "omml_baseline_path": {"type": "string", "description": "Absolute original DOCX to compare pre-existing native Word equations in mixed-format validation."},
                "partial_manifest": {
                    "type": "boolean",
                    "default": False,
                    "description": "Treat markers outside the manifest as warnings and counts as lower bounds.",
                },
                "existing_number_fields": {
                    "type": "integer",
                    "minimum": 0,
                    "description": "The render result's existing_number_fields: numbers the input held before it.",
                },
                "existing_references": {
                    "type": "integer",
                    "minimum": 0,
                    "description": "The render result's existing_references: references the input held before it.",
                },
            },
            "required": ["document_path"],
            "additionalProperties": False,
        },
        "annotations": {
            "title": "Validate MathType Word Document",
            "readOnlyHint": True,
            "destructiveHint": False,
            "idempotentHint": True,
            "openWorldHint": False,
        },
    },
    {
        "name": "get_mathtype_render_status",
        "description": (
            "Report a render_mathtype_word_document job by its output path: status (queued, running, completed, "
            "failed, interrupted, none), equations and references done/total, chunks, retries, the last log lines "
            "and the final result. Read-only unless cleanup=true, which deletes a completed, failed or interrupted "
            "job's state, log and checkpoints; a cleaned failed or interrupted job cannot resume, and its next render "
            "starts over."
        ),
        "inputSchema": {
            "type": "object",
            "properties": {
                "output_path": {"type": "string", "description": "The output_path passed to the render call."},
                "cleanup": {"type": "boolean", "default": False},
            },
            "required": ["output_path"],
            "additionalProperties": False,
        },
        "annotations": {
            "title": "MathType Render Job Status",
            "readOnlyHint": False,
            "destructiveHint": True,
            "idempotentHint": True,
            "openWorldHint": False,
        },
    },
    {
        "name": "update_mathtype_word_fields",
        "description": (
            "Update all Word fields in a DOCX so MathType equation numbers and references refresh. "
            "An optional schema v1 manifest supplies word_options for explicit native format and style changes. "
            "Write to a new output path, or pass overwrite=true to update the input in place."
        ),
        "inputSchema": {
            "type": "object",
            "properties": {
                "input_path": {"type": "string"},
                "output_path": {"type": "string"},
                "manifest_path": {"type": "string", "description": "Optional schema v1 manifest with word_options; apply_to=document explicitly restyles existing numbers and display paragraphs."},
                "overwrite": {"type": "boolean", "default": False},
            },
            "required": ["input_path"],
            "additionalProperties": False,
        },
        "annotations": {
            "title": "Update MathType Number and Reference Fields",
            "readOnlyHint": False,
            "destructiveHint": True,
            "idempotentHint": True,
            "openWorldHint": False,
        },
    },
    {
        "name": "render_mathtype_powerpoint_presentation",
        "description": (
            "Silently replace marker-only PPTX text boxes with editable, centered Equation.DSMT4 floating OLE "
            "objects through a qualified direct native backend or explicitly reported Word bridge. PowerPoint has no "
            "MathType-native Word equation numbering/reference mechanism."
        ),
        "inputSchema": {
            "type": "object",
            "properties": {
                "input_path": {"type": "string", "description": "Absolute path to the source PPTX."},
                "output_path": {"type": "string", "description": "Absolute path for the rendered PPTX."},
                "manifest_path": {"type": "string", "description": "Absolute path to a presentation schema v1 manifest."},
                "overwrite": {"type": "boolean", "default": False},
            },
            "required": ["input_path", "output_path", "manifest_path"],
            "additionalProperties": False,
        },
        "annotations": {
            "title": "Render MathType PowerPoint Presentation",
            "readOnlyHint": False,
            "destructiveHint": True,
            "idempotentHint": False,
            "openWorldHint": False,
        },
    },
    {
        "name": "validate_mathtype_powerpoint_presentation",
        "description": (
            "Verify that a PPTX contains the expected named, centered Equation.DSMT4 OLE objects, "
            "that their embedded MathML matches the manifest, and that no markers remain."
        ),
        "inputSchema": {
            "type": "object",
            "properties": {
                "presentation_path": {"type": "string", "description": "Absolute path to the PPTX."},
                "manifest_path": {"type": "string", "description": "Absolute path to the presentation manifest."},
            },
            "required": ["presentation_path", "manifest_path"],
            "additionalProperties": False,
        },
        "annotations": {
            "title": "Validate MathType PowerPoint Presentation",
            "readOnlyHint": True,
            "destructiveHint": False,
            "idempotentHint": True,
            "openWorldHint": False,
        },
    },
    {
        "name": "probe_mathtype_visio",
        "description": "Check desktop Visio and independently qualified direct MathType creation, with explicit Word bridge availability.",
        "inputSchema": {"type": "object", "properties": {}, "additionalProperties": False},
        "annotations": {"readOnlyHint": True, "openWorldHint": False},
    },
    {
        "name": "render_mathtype_visio_drawing",
        "description": (
            "Replace named marker-only shapes with editable embedded MathType equations at their original "
            "positions in a separate VSDX, and verify the saved native equation data before publishing."
        ),
        "inputSchema": {
            "type": "object",
            "properties": {
                "input_path": {"type": "string", "description": "Absolute source VSDX path."},
                "output_path": {"type": "string", "description": "Absolute, distinct output VSDX path."},
                "manifest_path": {"type": "string", "description": "Absolute schema v1 equation manifest path."},
                "overwrite": {"type": "boolean", "default": False},
            },
            "required": ["input_path", "output_path", "manifest_path"],
            "additionalProperties": False,
        },
        "annotations": {"readOnlyHint": False, "destructiveHint": True, "openWorldHint": False},
    },
    {
        "name": "validate_mathtype_visio_drawing",
        "description": "Verify the VSDX contains the manifest's named embedded Equation.DSMT4 objects and matching native TeX.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "drawing_path": {"type": "string", "description": "Absolute VSDX path."},
                "manifest_path": {"type": "string", "description": "Absolute schema v1 equation manifest path."},
            },
            "required": ["drawing_path", "manifest_path"],
            "additionalProperties": False,
        },
        "annotations": {"readOnlyHint": True, "idempotentHint": True, "openWorldHint": False},
    },
]


for _tool in TOOLS:
    if _tool["name"] in {"probe_mathtype_powerpoint", "probe_mathtype_visio", "render_mathtype_powerpoint_presentation", "render_mathtype_visio_drawing"}:
        _tool["inputSchema"]["properties"]["backend"] = {
            "type": "string", "enum": ["auto", "native", "word_bridge"], "default": "auto",
            "description": "Prefer qualified silent direct native OLE creation; report fallback to Word. native refuses unqualified environments."
        }

TOOLS.extend([
    {
        "name": "preview_mathtype_office_document",
        "description": "Export saved DOCX/PPTX/VSDX through its native hidden Office host, prepare page/formula/comparison PNGs, and run local image checks. Does not edit the source. Visual review remains pending until the images are actually inspected and recorded. Requires optional requirements-visual.txt dependencies; never installs them.",
        "inputSchema": {"type": "object", "properties": {
            "document_path": {"type": "string", "description": "Absolute DOCX/PPTX/VSDX path."},
            "review_dir": {"type": "string", "description": "Absolute, new directory for preview evidence."},
            "manifest_path": {"type": "string"}, "render_report_path": {"type": "string", "description": "render_report_path from render, for pre-save comparison."}
        }, "required": ["document_path", "review_dir"], "additionalProperties": False},
        "annotations": {"readOnlyHint": False, "destructiveHint": False, "openWorldHint": False}
    },
    {
        "name": "record_mathtype_visual_review",
        "description": "Record actual inspection of all native-host page and formula previews. Binds the verdict to unchanged document, manifest and image hashes; cannot pass automatic failures or incomplete coverage. Edits only the review report, never the Office document.",
        "inputSchema": {"type": "object", "properties": {
            "report_path": {"type": "string"}, "source_sha256": {"type": "string"},
            "verdict": {"type": "string", "enum": ["passed", "failed"]},
            "reviewed_pages": {"type": "array", "items": {"type": "integer"}},
            "reviewed_equations": {"type": "array", "items": {"type": "string"}},
            "issues": {"type": "array", "items": {"type": "object", "properties": {"id": {"type": "string"}, "message": {"type": "string"}}, "required": ["message"]}}
        }, "required": ["report_path", "source_sha256", "verdict", "reviewed_pages", "reviewed_equations"], "additionalProperties": False},
        "annotations": {"readOnlyHint": False, "destructiveHint": False, "openWorldHint": False}
    }
])


TOOLS.extend(OFFICE_TASK_TOOLS)


def _render_word(arguments: dict[str, Any]) -> dict[str, Any]:
    import mathtype_batch

    paths = (str(arguments["input_path"]), str(arguments["output_path"]), str(arguments["manifest_path"]))
    options = {
        "bridge": _invoke_bridge,
        "batch_size": int(arguments.get("batch_size", mathtype_batch.DEFAULT_BATCH_SIZE)),
        "resume": bool(arguments.get("resume", True)),
        "overwrite": bool(arguments.get("overwrite")),
        "partial_manifest": bool(arguments.get("partial_manifest")),
        "preserve_existing_omml": bool(arguments.get("preserve_existing_omml")),
    }
    try:
        if arguments.get("background"):
            return mathtype_batch.start_background(*paths, **options)
        return mathtype_batch.render(*paths, **options)
    except Exception as exc:  # tool boundary: any request failure becomes a tool result, not a protocol error
        _log(traceback.format_exc())
        return {"ok": False, "action": "render", "error": f"{type(exc).__name__}: {exc}"}


def _render_status(arguments: dict[str, Any]) -> dict[str, Any]:
    import mathtype_batch
    result = mathtype_batch.status(str(arguments["output_path"]), bool(arguments.get("cleanup")))
    if isinstance(result.get("result"), dict):
        from office_visual import attach_render_evidence
        result["result"] = attach_render_evidence(result["result"])
        if not result["result"].get("ok", True):
            result["ok"] = False
            result["error"] = result["result"].get("error", "The completed output no longer has valid evidence.")
    return result


def _preview_office(arguments: dict[str, Any]) -> dict[str, Any]:
    from office_visual import preview
    refusal = _refuse_during_render_job("preview")
    return refusal or preview(bridge=_invoke_bridge, **arguments)


def _record_review(arguments: dict[str, Any]) -> dict[str, Any]:
    from office_visual import record_review
    return record_review(**arguments)


def _call_tool(name: str, arguments: dict[str, Any]) -> dict[str, Any]:
    actions = {
        "probe_mathtype_word": "probe",
        "probe_mathtype_powerpoint": "probe-pptx",
        "probe_mathtype_visio": "probe-visio",
        "render_mathtype_visio_drawing": "render-vsdx",
        "validate_mathtype_visio_drawing": "validate-vsdx",
        "configure_mathtype_word_defaults": "configure-defaults",
        "scan_mathtype_candidates": "scan",
        "mark_mathtype_document": "mark",
        "validate_mathtype_word_document": "validate",
        "update_mathtype_word_fields": "update",
        "render_mathtype_powerpoint_presentation": "render-pptx",
        "validate_mathtype_powerpoint_presentation": "validate-pptx",
    }
    local = {"render_mathtype_word_document": _render_word, "get_mathtype_render_status": _render_status,
             "preview_mathtype_office_document": _preview_office, "record_mathtype_visual_review": _record_review}
    if name in TASK_NAMES:
        local[name] = lambda args: call_office_task(name, args)
    if name not in local and name not in actions:
        raise ValueError(f"Unknown tool: {name}")
    relative = [key for key in PATH_ARGUMENTS if arguments.get(key) and not Path(str(arguments[key])).is_absolute()]
    missing_powershell = None if relative or name in TASK_NAMES or name in ("get_mathtype_render_status", "record_mathtype_visual_review") else _ensure_powershell()
    if relative:
        result = {"ok": False, "error": f"Pass absolute paths (with a drive letter or UNC prefix): {', '.join(relative)}."}
    elif missing_powershell is not None:
        result = missing_powershell
    elif name in local:
        try:
            result = local[name](arguments)
        except (KeyError, TypeError, ValueError, OSError, RuntimeError) as exc:
            _log(traceback.format_exc())
            result = {"ok": False, "error": f"{type(exc).__name__}: {exc}"}
    else:
        result = _refuse_during_render_job(actions[name]) or _invoke_bridge(actions[name], arguments)
    if name.startswith("render_mathtype_"):
        from office_visual import attach_render_evidence
        result = attach_render_evidence(result)
    if name.startswith("probe_mathtype_"):
        from office_visual import dependencies
        result["visual_dependencies"] = dependencies()
    if _powershell_install["notice"]:
        result["notice"] = _powershell_install["notice"]
        _powershell_install["notice"] = None  # told once; the agent relays it to the user
    rendered = json.dumps(result, ensure_ascii=False, indent=2)
    return {
        "content": [{"type": "text", "text": rendered}],
        "structuredContent": result,
        "isError": not bool(result.get("ok")),
    }


def _read_message(stream: BinaryIO) -> Any:
    line = stream.readline()
    if not line:
        return _END_OF_INPUT
    while line in (b"\r\n", b"\n"):
        line = stream.readline()
        if not line:
            return _END_OF_INPUT
    if line.lower().startswith(b"content-length:"):
        length = int(line.split(b":", 1)[1].strip())
        if not 0 <= length <= MAX_MESSAGE_BYTES:  # read(-1) would wait for the end of input
            raise ValueError(f"Content-Length {length} is outside 0..{MAX_MESSAGE_BYTES}")
        while True:
            header = stream.readline()
            if header in (b"\r\n", b"\n", b""):
                break
        payload = stream.read(length)
        return json.loads(payload.decode("utf-8"))
    return json.loads(line.decode("utf-8"))


def _write_message(message: dict[str, Any] | list[dict[str, Any]]) -> None:
    # ASCII escapes keep the wire format independent of the stdout code page (cp950, cp1252, ...).
    data = json.dumps(message, separators=(",", ":"))
    sys.stdout.write(data + "\n")
    sys.stdout.flush()


def _success(request_id: Any, result: Any) -> dict[str, Any]:
    return {"jsonrpc": "2.0", "id": request_id, "result": result}


def _error(request_id: Any, code: int, message: str, data: Any = None) -> dict[str, Any]:
    error: dict[str, Any] = {"code": code, "message": message}
    if data is not None:
        error["data"] = data
    return {"jsonrpc": "2.0", "id": request_id, "error": error}


def _handle(message: dict[str, Any]) -> dict[str, Any] | None:
    method = message.get("method")
    request_id = message.get("id")
    params = message.get("params") or {}
    if method in ("notifications/initialized", "notifications/cancelled"):
        return None
    if method == "initialize":
        requested = params.get("protocolVersion")
        version = requested if requested in SUPPORTED_PROTOCOL_VERSIONS else SUPPORTED_PROTOCOL_VERSIONS[0]
        return _success(
            request_id,
            {
                "protocolVersion": version,
                "capabilities": {"tools": {"listChanged": False}},
                "serverInfo": {"name": SERVER_NAME, "version": SERVER_VERSION},
                "instructions": (
                    "Use the matching Word, PowerPoint, or Visio probe first. Preserve the source, render from a "
                    "schema v1 manifest, then validate; a Word render result already holds the validation of its "
                    "output. Large manifests render in resumable batches; use "
                    "background=true with get_mathtype_render_status when equations plus references exceed "
                    "batch_size. DOCX numbering and references must remain MathType-native fields. PPTX "
                    "equations are editable floating Equation.DSMT4 OLE objects. When a result has a notice, "
                    "tell the user its text."
                ),
            },
        )
    if method == "ping":
        return _success(request_id, {})
    if method == "tools/list":
        return _success(request_id, {"tools": TOOLS})
    if method == "resources/list":
        return _success(request_id, {"resources": []})
    if method == "resources/templates/list":
        return _success(request_id, {"resourceTemplates": []})
    if method == "tools/call":
        name = str(params.get("name", ""))
        if not any(tool["name"] == name for tool in TOOLS):
            return _error(request_id, -32602, f"Unknown tool: {name}")
        return _success(request_id, _call_tool(name, params.get("arguments") or {}))
    if request_id is None:
        return None
    return _error(request_id, -32601, f"Method not found: {method}")


def _dispatch(message: Any) -> dict[str, Any] | None:
    """One JSON-RPC message in, its response out (None for a notification); never raises."""
    if not isinstance(message, dict):
        return _error(None, -32600, "Invalid Request")
    if "id" not in message:  # a notification is never answered, and none the server knows asks it to act
        return None
    try:
        return _handle(message)
    except Exception as exc:  # MCP boundary: convert failures to JSON-RPC errors.
        _log(traceback.format_exc())
        return _error(message.get("id"), -32603, str(exc))


def main() -> int:
    # Windows starts Python with the ANSI code page on pipes; CJK paths in logs must not raise or garble.
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    _log(f"starting {SERVER_VERSION}")
    # Codex starts the server in the plugin's install folder. On Windows a process's working folder cannot be
    # renamed or deleted, so staying there (and passing it on to bridges and background jobs) blocks plugin updates.
    os.chdir(tempfile.gettempdir())  # exists even when a client passes no USERPROFILE
    while True:
        try:
            message = _read_message(sys.stdin.buffer)
        except (ValueError, RecursionError) as exc:  # bad JSON or UTF-8, nesting too deep, bad Content-Length
            _write_message(_error(None, -32700, "Parse error", str(exc)))
            continue
        if message is _END_OF_INPUT:  # a JSON null is an invalid request, not the end of input
            return 0
        if isinstance(message, list) and message:  # JSON-RPC batch: a 2025-03-26 server MUST accept one
            responses = [response for response in map(_dispatch, message) if response is not None]
            if responses:
                _write_message(responses)
            continue
        response = _dispatch(message)  # an empty batch is not an object: -32600
        if response is not None:
            _write_message(response)


if __name__ == "__main__":
    raise SystemExit(main())
