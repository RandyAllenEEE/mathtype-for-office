#!/usr/bin/env python3
"""Shared local Office tasks used directly by the CLI and MCP adapters."""
from __future__ import annotations
import argparse
import json
import sys
from pathlib import Path

import office_runtime as runtime


def call(command: str, input_path: str, output_path: str | None = None,
         manifest_path: str | None = None, overwrite: bool = False) -> dict:
    for value in (input_path, output_path, manifest_path):
        if value and not Path(value).is_absolute(): raise ValueError("Pass absolute paths")
    if command == "scan-visio":
        from visio_repair import scan
        result = scan(input_path)
        if output_path:
            if Path(output_path).exists() and not overwrite: raise FileExistsError(output_path)
            from office_visual import _write_json
            Path(output_path).parent.mkdir(parents=True, exist_ok=True)
            _write_json(Path(output_path), result)
        return result
    refusal = runtime._refuse_during_render_job("repair-vsdx" if command == "repair-visio" else "inspect-word-numbering")
    if refusal: return refusal
    missing = runtime._ensure_powershell()
    if missing: return missing
    if command == "inspect-word-numbering":
        if Path(input_path).suffix.lower() != '.docx': raise ValueError('Expected a DOCX file')
        return runtime._invoke_bridge("inspect-word-numbering", {"input_path": input_path, "manifest_path": manifest_path})
    if command == "repair-visio":
        if not output_path or not manifest_path: raise ValueError("repair-visio requires --output and --manifest")
        from visio_repair import repair
        return repair(input_path, output_path, manifest_path, runtime._invoke_bridge, overwrite)
    raise ValueError("Unknown local command")


def main() -> int:
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("command", choices=("inspect-word-numbering", "scan-visio", "repair-visio"))
    parser.add_argument("--input", required=True)
    parser.add_argument("--output")
    parser.add_argument("--manifest")
    parser.add_argument("--overwrite", action="store_true")
    args = parser.parse_args()
    try:
        result = call(args.command, args.input, args.output, args.manifest, args.overwrite)
    except Exception as exc:  # CLI boundary: malformed packages and manifests also return structured JSON.
        result = {"ok": False, "error": str(exc)}
    print(json.dumps(result, ensure_ascii=True))
    return 0 if result.get("ok") else 2


if __name__ == "__main__":
    raise SystemExit(main())
