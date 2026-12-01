"""Shared scan/export/replace workflow for Office MathType equations."""
from __future__ import annotations

import json
import os
import tempfile
import zipfile
from contextlib import ExitStack
from pathlib import Path
from xml.etree.ElementTree import ParseError

import office_runtime as runtime
from equation_content import formatted_runs, parse_mathml, verified_omml
from equation_hosts import (HOSTS, copy_word_asset, digest, discover, replace_powerpoint, replace_visio,
                            replace_word_latex, replace_word_object, retained_frame, word_parts)
from equation_package import M, W, Package, relationship_attributes
from office_visual import sha256
from word_equation_fields import migrate, migrated_state, number_info, reference_inventory

TARGET_FORMATS = ("mathml", "omml", "formatted_text", "mathtype")


class ConversionFailure(ValueError):
    def __init__(self, message, *, status="failed", items=None):
        super().__init__(message)
        self.status = status
        self.items = items or []


def _source(input_path):
    path = Path(input_path).resolve(strict=True)
    host = HOSTS.get(path.suffix.lower())
    if host is None:
        raise ValueError("Expected a .docx, .pptx, or .vsdx source")
    return path, host


def scan(input_path):
    source, host = _source(input_path)
    source_hash = sha256(source)
    with zipfile.ZipFile(source) as archive:
        candidates = discover(Package(archive), host)
    if sha256(source) != source_hash:
        raise ValueError("The source changed during the scan")
    return {"ok": True, "schema": "mathtype-office-equations/1", "host": host, "source_path": str(source),
            "source_sha256": source_hash, "equations": [item.info for item in candidates]}


def _selection(package, host, targets, *, candidates=None):
    available = {item.info["id"]: item for item in (discover(package, host) if candidates is None else candidates)}
    selected = []
    seen = set()
    for entry in targets:
        identifier = entry["id"]
        if identifier in seen or identifier not in available:
            raise ValueError(f"Duplicate or unknown equation locator: {identifier}")
        item = available[identifier]
        seen.add(identifier)
        kind = item.info["kind"]
        field = "native_sha256" if kind == "mathtype" else "text_sha256"
        if field not in entry or item.info.get(field) is None or entry[field] != item.info[field]:
            raise ValueError(f"Missing or stale source hash for {identifier}")
        if "tex" in entry:
            if kind != "latex" or item.info["tex"] is not None:
                raise ValueError("Provide TeX only when binding an empty MathType marker")
            item.info["tex"] = entry["tex"]
        item.info["id_hash"] = digest(identifier.encode())
        selected.append(item)
    return selected


def _bridge(action, directory, manifest, **paths):
    refusal = runtime._refuse_during_render_job(action)
    if refusal:
        raise ConversionFailure(refusal["error"])
    missing = runtime._ensure_powershell()
    if missing:
        raise ConversionFailure(missing.get("error", "PowerShell is not ready"),
                                status=missing.get("status", "failed"))
    manifest_path = directory / (action + ".json")
    manifest_path.write_text(json.dumps(manifest, ensure_ascii=True), encoding="utf-8")
    result = runtime._invoke_bridge(action, {"manifest_path": str(manifest_path), **paths})
    if not result.get("ok"):
        raise ConversionFailure(result.get("error", f"Failed Office bridge action {action}"),
                                status=result.get("status", "failed"), items=result.get("items"))
    return result


def _translate(items, target_format, directory):
    sources, original_for, requests = {}, {}, []
    for item in items:
        if item.native is None:
            raise ValueError("Only embedded MathType objects can be exported")
        info = item.info
        checksum = info["native_sha256"]
        if checksum not in sources:
            name = directory / (checksum + ".bin")
            name.write_bytes(item.native)
            sources[checksum] = info["id"]
            requests.append({"id": info["id"], "asset": str(name), "native_sha256": checksum})
        original_for[info["id"]] = sources[checksum]
    result = _bridge("translate-mtef", directory, {"target_format": target_format, "items": requests})
    mapped = {entry["id"]: entry for entry in result["items"]}
    translated = {}
    for item in items:
        identifier = item.info["id"]
        values = mapped[original_for[identifier]]
        try:
            if values.get("error"):
                raise ValueError(values["error"])
            mathml = values["mathml"]
            parse_mathml(mathml)
            if target_format == "formatted_text":
                value = {"runs": formatted_runs(mathml)}
            elif target_format == "omml":
                value = {"omml": verified_omml(mathml, values["omml"])}
            else:
                value = {"mathml": mathml}
            translated[identifier] = {"id": identifier, "suitable": True, **value}
        except (ValueError, ParseError) as exc:
            translated[identifier] = {"id": identifier, "suitable": False, "error": str(exc)}
    return translated


def export(input_path, source_sha256, targets, target_format):
    source, host = _source(input_path)
    if target_format not in ("mathml", "omml", "formatted_text"):
        raise ValueError("Export targets are mathml, omml, and formatted_text")
    if sha256(source) != source_sha256:
        raise ValueError("The source changed. Scan it again before exporting.")
    with zipfile.ZipFile(source) as archive, tempfile.TemporaryDirectory(prefix="mathtype-export-") as raw:
        selected = _selection(Package(archive), host, targets)
        result = _translate(selected, target_format, Path(raw))
    if sha256(source) != source_sha256:
        raise ValueError("The source changed during export")
    return {"ok": True, "host": host, "source_sha256": source_sha256, "target_format": target_format,
            "translation_backend": "mathtype_sdk", "items": list(result.values())}


def _asset_donor(source, host, selected, directory, stack):
    equations = []
    for index, item in enumerate(selected):
        tex = item.info.get("tex")
        if not isinstance(tex, str) or not tex.strip() or "\n" in tex or "\r" in tex:
            raise ValueError(f"{item.info['id']}: expected a single-line MathType-compatible TeX expression")
        name = f"asset_{index}"
        equations.append({"id": name, "marker": "{{MATH:" + name + "}}", "tex": tex,
                          "layout": "inline" if host == "word" else "display",
                          "numbered": False, "height_points": None})
    path = directory / ("equation-assets" + source.suffix.lower())
    result = _bridge("create-equation-assets", directory, {"host": host, "equations": equations},
                     output_path=str(path))
    archive = stack.enter_context(zipfile.ZipFile(path))
    donor = Package(archive)
    assets = [item for item in discover(donor, host) if item.native is not None]
    if len(assets) != len(selected):
        raise ValueError("The native host did not save every requested MathType object")
    if host != "word":
        by_name = {item.info["name"]: item for item in assets}
        assets = [by_name["MathType_" + e["id"]] for e in equations]
    # The shared native reader checks donor objects for unsupported TeX even on the compatibility path.
    inspection = _translate(assets, "mathml", directory)
    for original, asset in zip(selected, assets):
        converted = inspection[asset.info["id"]]
        if not converted["suitable"]:
            raise ConversionFailure(f"{original.info['id']}: {converted['error']}")
    return donor, dict(zip((item.info["id"] for item in selected), assets)), result.get("backend_used")


def _word_expectations(package, selected):
    parts = word_parts(package)
    affected = {item.paragraph for item in selected if item.info.get("numbering")}
    places = {}
    references = reference_inventory(parts)
    target_references = {}
    if affected:
        # Checking all MathType numbers also detects drift in the still-embedded formulas.
        for part, document in parts:
            for ordinal, paragraph in enumerate(document.getElementsByTagNameNS(W, "p"), 1):
                info = number_info(paragraph)
                if info and "error" not in info:
                    places[(part, ordinal)] = info["display"]
                    name = (info["bookmark"] or "").lower()
                    if paragraph in affected and name in references:
                        target_references[name] = [ref["display"] for ref in references[name]]
    return places, target_references


def _omml_signatures(package):
    return {part: [node.toxml() for node in doc.getElementsByTagNameNS(M, "oMath")]
            for part, doc in word_parts(package)}


def _check_word_fields(file, expected_numbers, expected_references):
    if not expected_numbers and not expected_references:
        return
    with zipfile.ZipFile(file) as archive:
        numbers, references = migrated_state(word_parts(Package(archive)), expected_numbers, expected_references)
    for location, expected in expected_numbers.items():
        if numbers.get(location) != expected:
            part, ordinal = location
            raise ConversionFailure(f"Refreshed equation number differs at {part} paragraph {ordinal}: "
                                    f"{numbers.get(location)!r}, expected {expected!r}")
    if references != expected_references:
        raise ConversionFailure("Refreshed Word cross-references did not preserve their previous values and targets")


def _preflight(host, selected, target):
    issues = []
    for item in selected:
        info = item.info
        reason = info.get("unsupported_location")
        if target == "mathtype" and info["kind"] != "latex":
            reason = "Expected a LaTeX candidate or bound formula marker"
        if target != "mathtype" and info["kind"] != "mathtype":
            reason = "Expected an embedded MathType object"
        if host == "word" and info.get("numbering", {}).get("error"):
            reason = info["numbering"]["error"]
        if host == "word" and target != "mathtype" and info.get("numbering"):
            total = len(item.paragraph.getElementsByTagNameNS(
                "urn:schemas-microsoft-com:office:office", "OLEObject"))
            if total != 1:
                reason = "More than one object shares the numbered paragraph"
        if host != "word" and not info.get("geometry"):
            reason = "The original shape has no reliable frame"
        if reason:
            issues.append({"id": info["id"], "error": reason})
    if issues:
        raise ConversionFailure("Review the incompatible targets before replacing them",
                                status="needs_confirmation", items=issues)


def _write_selected(package, host, selected, target, translated, donor, assets):
    proof = []
    removed = {}
    if host == "word":
        affected = [item.paragraph for item in selected if item.info.get("numbering")]
        fields = migrate(package, word_parts(package), affected) if affected and target != "mathtype" else None
        if target == "mathtype":
            selected = sorted(selected, key=lambda item: (item.package_part, item.info["paragraph"],
                                                          item.info["text_group"],
                                                          item.word_span[1]), reverse=True)
    else:
        fields = None
    for item in selected:
        info, part = item.info, item.package_part
        identifier = info["id"]
        removed.setdefault(part, set()).update(attr.value for _, attr in relationship_attributes(item.node)
                                               if item.word_span is None)
        value = translated.get(identifier, {})
        asset = assets.get(identifier)
        try:
            if host == "word":
                if target == "mathtype":
                    replace_word_latex(item, copy_word_asset(package, item, donor, asset))
                else:
                    replace_word_object(item, target, value)
                proof.append({"id": identifier})
            else:
                writer = replace_powerpoint if host == "powerpoint" else replace_visio
                replacement, path = writer(package, item, target, value, donor, asset)
                if not retained_frame(item, host, replacement):
                    raise ValueError("The replacement did not preserve the original frame")
                proof.append({"id": identifier, "page_id": info["page_id"], "shape_path": path,
                              "original_shape_path": info["shape_path"],
                              "expected_text": "".join(run["text"] for run in value.get("runs", []))})
        except (ValueError, KeyError) as exc:
            raise ConversionFailure(str(exc), status="needs_confirmation",
                                    items=[{"id": identifier, "error": str(exc)}]) from exc
        package.modified.add(part)
    for part, ids in removed.items():
        if ids:
            package.remove_unused_relations(part, ids)
    return proof, fields


def replace(input_path, output_path, source_sha256, targets, target_format, *, overwrite=False, dry_run=False):
    source, host = _source(input_path)
    output = Path(output_path).resolve()
    if output == source or output.exists() and source.samefile(output):
        raise ValueError("Replacement requires a distinct output path")
    if output.suffix.lower() != source.suffix.lower():
        raise ValueError("The output must use the input's Office format")
    if output.exists() and not overwrite and not dry_run:
        raise FileExistsError(output)
    if target_format not in ("omml", "formatted_text", "mathtype") or host == "visio" and target_format == "omml":
        raise ValueError(f"Unsupported replacement format for {host}: {target_format}")
    if sha256(source) != source_sha256:
        raise ValueError("The source changed. Scan it again before replacing.")
    output.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(prefix=".mathtype-replace-", dir=output.parent) as raw, ExitStack() as stack:
        directory = Path(raw)
        archive = stack.enter_context(zipfile.ZipFile(source))
        package = Package(archive)
        selected = _selection(package, host, targets)
        _preflight(host, selected, target_format)
        expected_numbers, expected_refs = (_word_expectations(package, selected)
                                           if host == "word" and target_format != "mathtype" else ({}, {}))
        existing_math = _omml_signatures(package) if host == "word" else None
        donor, assets, backend, translated = None, {}, "mathtype_sdk", {}
        if target_format == "mathtype":
            donor, assets, backend = _asset_donor(source, host, selected, directory, stack)
        else:
            translated = _translate(selected, target_format, directory)
            incompatible = [item for item in translated.values() if not item["suitable"]]
            if incompatible:
                raise ConversionFailure("Some selected equations cannot use the requested format",
                                        status="needs_confirmation", items=incompatible)
        proof, fields = _write_selected(package, host, selected, target_format, translated, donor, assets)
        if existing_math is not None:
            after = _omml_signatures(package)
            for part, signatures in existing_math.items():
                remaining = iter(after[part])
                if any(not any(value == original for value in remaining) for original in signatures):
                    raise ConversionFailure(f"Existing Word native formulas changed in {part}")
        staged = directory / ("replacement" + source.suffix.lower())
        package.write(staged)
        if fields:
            _check_word_fields(staged, expected_numbers, expected_refs)
        refreshed = directory / "refreshed-fields.docx"
        verification = {"host": host, "target_format": target_format, "items": proof, "source_path": str(source),
                        "main_omml": (len(after.get("word/document.xml", [])) if existing_math is not None else 0),
                        "migrated_fields": bool(fields)}
        if host == "word":
            with zipfile.ZipFile(staged) as saved:
                verification["main_mathtype"] = sum(item.info["kind"] == "mathtype"
                                                     and item.package_part == "word/document.xml"
                                                     for item in discover(Package(saved), host))
        try:
            _bridge("verify-equation-replacement", directory, verification, input_path=str(staged),
                    **({"output_path": str(refreshed)} if fields else {}))
        except ConversionFailure as exc:
            if "exceeds the original frame" in str(exc):
                raise ConversionFailure(str(exc), status="needs_confirmation") from exc
            raise
        if fields:
            _check_word_fields(refreshed, expected_numbers, expected_refs)
        if sha256(source) != source_sha256:
            raise ValueError("The source changed during replacement")
        result = {"ok": True, "host": host, "target_format": target_format, "source_sha256": source_sha256,
                  "backend_used": backend, "items": proof, "numbering": fields, "native_reopen": True,
                  "visual_review": "pending", "dry_run": dry_run}
        if not dry_run:
            if overwrite:
                os.replace(staged, output)
            elif os.name == "nt":
                staged.rename(output)
            else:
                os.link(staged, output)
            result["output_path"] = str(output)
            result["output_sha256"] = sha256(output)
        return result
