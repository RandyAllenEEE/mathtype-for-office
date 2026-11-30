"""Native Office preview evidence and hash-bound visual review. Optional imaging dependencies."""
from __future__ import annotations

import hashlib
import importlib.util
import json
import math
import os
import posixpath
import re
import tempfile
import uuid
import zipfile
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Callable
from xml.etree import ElementTree as ET
from urllib.parse import unquote


SCHEMA = "mathtype-office-visual/1"
RELATIONSHIP_ID = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"


def native_bindings(document: Path) -> dict[str, set[str]]:
    """Resolve formula labels to actual embedded parts, without activating an OLE server.

    AlternateContent may repeat the same OLE relationship; deduplicate the same binding,
    but retain conflicting parts so callers can reject ambiguous formula IDs.
    """
    bindings: dict[str, set[str]] = {}
    local = lambda node: node.tag.rsplit("}", 1)[-1]
    with zipfile.ZipFile(document) as package:
        names = set(package.namelist())
        visio_pages = {}
        if "visio/pages/pages.xml" in names:
            page_rels = {r.get("Id"): posixpath.normpath(posixpath.join("visio/pages", r.get("Target", "")))
                         for r in ET.fromstring(package.read("visio/pages/_rels/pages.xml.rels"))}
            for page in ET.fromstring(package.read("visio/pages/pages.xml")):
                rel = next((e for e in page if local(e) == "Rel"), None)
                if rel is not None:
                    visio_pages[page_rels.get(rel.get(RELATIONSHIP_ID))] = page.get("ID")
        parts = [name for name in names if re.fullmatch(r"(?:word/(?:document|header\d+|footer\d+)|ppt/slides/slide\d+|visio/pages/page\d+)\.xml", name)]
        for part in parts:
            rel_path = posixpath.join(posixpath.dirname(part), "_rels", posixpath.basename(part) + ".rels")
            if rel_path not in names:
                continue
            relationships = {node.get("Id"): posixpath.normpath(posixpath.join(posixpath.dirname(part), unquote(node.get("Target", "")))).lstrip("/")
                             for node in ET.fromstring(package.read(rel_path)) if node.get("TargetMode") != "External"}
            root = ET.fromstring(package.read(part))
            parents = {child: parent for parent in root.iter() for child in parent}
            shapes = {node.get("id"): node for node in root.iter() if local(node) == "shape"}
            for node in root.iter():
                tag, label, relationship = local(node), "", None
                if tag == "OLEObject" and node.get("ProgID") == "Equation.DSMT4":
                    shape = shapes.get(node.get("ShapeID"))
                    label = shape.get("alt", "") if shape is not None else ""
                    relationship = node.get(RELATIONSHIP_ID)
                elif tag == "oleObj" and node.get("progId") == "Equation.DSMT4":
                    frame = parents.get(node)
                    while frame is not None and local(frame) not in ("sp", "graphicFrame"):
                        frame = parents.get(frame)
                    header = next((child for child in frame.iter() if local(child) == "cNvPr"), None) if frame is not None else None
                    label = (header.get("descr") or header.get("name", "")) if header is not None else ""
                    relationship = node.get(RELATIONSHIP_ID)
                elif tag == "ForeignData" and node.get("ForeignType") == "Object":
                    shape = parents.get(node)
                    label = shape.get("NameU", "") if shape is not None else ""
                    relationship = next((child.get(RELATIONSHIP_ID) for child in node if local(child) == "Rel"), None)
                    path, current = [], shape
                    while current is not None:
                        if local(current) == "Shape": path.append(current.get("ID"))
                        current = parents.get(current)
                    entry = relationships.get(relationship)
                    if entry and part in visio_pages:
                        locator = "visio_" + visio_pages[part] + "_" + "_".join(reversed(path))
                        bindings.setdefault(locator, set()).add(entry)
                match = re.fullmatch(r"(?:MathType equation: |MathType_)([A-Za-z0-9_.-]+)", label)
                entry = relationships.get(relationship)
                if match and entry:
                    bindings.setdefault(match[1], set()).add(entry)
    return bindings


def bind_native_evidence(document: Path, equations: list[dict], records: list[dict], strict: bool) -> list[str]:
    bindings, by_entry = native_bindings(document), {record["entry"]: record for record in records}
    errors = []
    for equation in equations:
        entries = bindings.get(equation["id"], set())
        if len(entries) != 1 or next(iter(entries), None) not in by_entry:
            equation["native_binding"] = "missing_or_ambiguous"
            if strict:
                errors.append(equation["id"] + ": cannot associate the formula ID with one saved native equation part.")
            continue
        entry = next(iter(entries))
        record = by_entry[entry]
        equation.update(native_binding="verified", native_entry=entry, native_sha256=record["native_sha256"], native_tex=record.get("tex"))
        expected = equation.get("expected_tex")
        if expected is not None and (record.get("tex") or "").strip() != expected.strip():
            errors.append(equation["id"] + ": the associated saved native TeX differs from the manifest.")
    return errors


def sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as source:
        for chunk in iter(lambda: source.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def dependencies() -> dict[str, Any]:
    missing = [name for name in ("PIL", "numpy", "fitz") if importlib.util.find_spec(name) is None]
    return {"ok": not missing, "missing": missing,
            "install_command": "python -m pip install -r requirements-visual.txt" if missing else None}


def _write_json(path: Path, value: dict) -> None:
    temporary = path.with_name(path.name + "." + uuid.uuid4().hex + ".tmp")
    try:
        temporary.write_text(json.dumps(value, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
        os.replace(temporary, path)
    finally:
        temporary.unlink(missing_ok=True)


def _rgb(path: Path):
    from PIL import Image
    with Image.open(path) as source:
        rgba = source.convert("RGBA")
        image = Image.new("RGBA", rgba.size, "white")
        image.alpha_composite(rgba)
        return image.convert("RGB")


def inspect_image(path: Path, width_points: float, height_points: float) -> dict:
    import numpy as np
    if not all(math.isfinite(v) and v > 0 for v in (width_points, height_points)):
        return {"ok": False, "error": "Invalid physical object dimensions."}
    image = _rgb(path)
    mask = np.min(np.asarray(image), axis=2) < 240
    ys, xs = np.nonzero(mask)
    if not len(xs):
        return {"ok": False, "error": "The equation preview is blank.", "size": list(image.size)}
    bbox = [int(xs.min()), int(ys.min()), int(xs.max() + 1), int(ys.max() + 1)]
    return {"ok": True, "size": list(image.size), "ink_bbox": bbox,
            "ink_width_fraction": (bbox[2] - bbox[0]) / image.width,
            "ink_centroid_fraction": [float(xs.mean()) / image.width, float(ys.mean()) / image.height],
            "touches_edge": bbox[0] == 0 or bbox[1] == 0 or bbox[2] == image.width or bbox[3] == image.height}


def compare_images(reference: Path, actual: Path, destination: Path, reference_dpi: float = 300,
                   actual_dpi: float = 300) -> dict:
    """Preserve physical canvas and whitespace. Never fit to the ink bbox or scale x/y independently."""
    import numpy as np
    from PIL import Image, ImageFilter, ImageDraw
    first, second = _rgb(reference), _rgb(actual)
    if reference_dpi <= 0 or actual_dpi <= 0:
        raise ValueError("Image DPI must be positive.")
    factor = actual_dpi / reference_dpi
    if factor != 1:
        first = first.resize((max(1, round(first.width * factor)), max(1, round(first.height * factor))))
    size = (max(first.width, second.width), max(first.height, second.height))
    if size[0] * size[1] > 50_000_000:
        raise ValueError("Comparison canvas exceeds 50 million pixels.")
    left, right = Image.new("RGB", size, "white"), Image.new("RGB", size, "white")
    left.paste(first, (0, 0)); right.paste(second, (0, 0))
    a, b = np.min(np.asarray(left), axis=2) < 240, np.min(np.asarray(right), axis=2) < 240
    ad = np.asarray(Image.fromarray(a).filter(ImageFilter.MaxFilter(3))) > 0
    bd = np.asarray(Image.fromarray(b).filter(ImageFilter.MaxFilter(3))) > 0
    changed = (a & ~bd) | (b & ~ad)
    ratio = float(changed.sum()) / max(1, int(a.sum() + b.sum()))
    diff = np.full((size[1], size[0], 3), 255, dtype=np.uint8)
    diff[a | b] = (180, 180, 180)
    diff[changed] = (220, 0, 0)
    sheet = Image.new("RGB", (size[0] * 3, size[1] + 24), "white")
    draw = ImageDraw.Draw(sheet)
    for index, (label, panel) in enumerate((("before save", left), ("reopened host", right), ("difference", Image.fromarray(diff)))):
        sheet.paste(panel, (index * size[0], 24)); draw.text((index * size[0] + 4, 4), label, fill="black")
    sheet.save(destination)
    return {"difference_ratio": ratio, "suspected_difference": ratio > 0.03,
            "reference_size": list(first.size), "actual_size": list(second.size), "path": str(destination)}


def _contact_sheet(equations: list[dict], directory: Path) -> str | None:
    if not equations:
        return None
    from PIL import Image, ImageDraw
    # Each row retains its full canvas, scaled uniformly only for this index image.
    cell_width, cell_height, columns = 600, 240, 2
    rows = math.ceil(len(equations) / columns)
    if rows * cell_height > 20000:
        return None  # individual full-resolution images remain available
    sheet = Image.new("RGB", (columns * cell_width, rows * cell_height), "white")
    draw = ImageDraw.Draw(sheet)
    for index, item in enumerate(equations):
        image = _rgb(Path(item["path"]))
        image.thumbnail((cell_width - 16, cell_height - 34))
        x, y = (index % columns) * cell_width, (index // columns) * cell_height
        sheet.paste(image, (x + 8, y + 28)); draw.text((x + 8, y + 5), item["id"], fill="black")
    path = directory / "equations-contact-sheet.png"
    sheet.save(path)
    return str(path)


def attach_render_evidence(result: dict[str, Any]) -> dict[str, Any]:
    path = result.get("output_path")
    if not result.get("ok") or not path:
        return result
    if not Path(path).is_file():
        return {**result, "ok": False, "validation_stale": True, "visual_review": "stale", "error": "The rendered output is no longer available."}
    document = Path(path).resolve()
    digest = sha256(document)
    if result.get("source_sha256") and result["source_sha256"] != digest:
        return {**result, "ok": False, "validation_stale": True, "visual_review": "stale",
                "error": "The output changed after rendering; previous validation and visual evidence are stale."}
    base = Path(os.environ.get("APPDATA") or tempfile.gettempdir()) / "MathTypeForWordAgent" / "inspections" / digest
    base.mkdir(parents=True, exist_ok=True)
    report = base / "render.json"
    data = {"source_path": str(document), "source_sha256": digest,
            "manifest_sha256": result.get("manifest_sha256"),
            "backend_used": result.get("backend_used", "word_toggle_tex"),
            "reference_assets": result.get("reference_assets", []), "validation": result.get("validation")}
    # Preserve complete evidence when status is polled repeatedly.
    if not report.exists() or data["reference_assets"]:
        _write_json(report, data)
    result.update(render_report_path=str(report), source_sha256=digest, visual_review="pending")
    return result


def preview(document_path: str, review_dir: str, bridge: Callable, manifest_path: str | None = None,
            render_report_path: str | None = None) -> dict:
    check = dependencies()
    if not check["ok"]:
        return {"ok": False, "error": "Visual dependencies are unavailable; none were installed.", "dependencies": check}
    document, directory = Path(document_path), Path(review_dir)
    if not document.is_absolute() or not directory.is_absolute():
        raise ValueError("Document and review directory paths must be absolute.")
    document = document.resolve(strict=True)
    if document.suffix.lower() not in (".docx", ".pptx", ".vsdx"):
        raise ValueError("Expected DOCX, PPTX or VSDX.")
    directory.mkdir(parents=True, exist_ok=False)
    digest = sha256(document)
    manifest = json.loads(Path(manifest_path).read_text(encoding="utf-8-sig")) if manifest_path else None
    references, backend = {}, "unknown"
    if render_report_path:
        rendered = json.loads(Path(render_report_path).read_text(encoding="utf-8"))
        if rendered["source_sha256"] != digest:
            raise ValueError("Render evidence is stale: the document hash changed.")
        if manifest_path and rendered.get("manifest_sha256") and sha256(Path(manifest_path)) != rendered["manifest_sha256"]:
            raise ValueError("Render evidence is stale: the manifest hash changed.")
        references = {item["id"]: item for item in rendered.get("reference_assets", [])}
        backend = rendered.get("backend_used", backend)
    export = bridge("preview", {"input_path": str(document), "output_path": str(directory)})
    if not export.get("ok"):
        return {**export, "review_dir": str(directory), "visual_review": "not_reviewed"}
    if export["source_sha256"] != digest or sha256(document) != digest:
        raise ValueError("The document changed during preview.")
    pages = export.get("pages", [])
    drawing_views = pages if document.suffix.lower() == ".vsdx" else []
    if document.suffix.lower() in (".docx", ".vsdx") and export.get("pdf_path"):
        try:
            import pymupdf as fitz
        except ImportError:
            import fitz
        pages = []
        with fitz.open(export["pdf_path"]) as pdf:
            for index, page in enumerate(pdf):
                path = directory / f"pdf-page-{index + 1}.png"
                page.get_pixmap(dpi=180, alpha=False).save(path)
                pages.append({"page": index + 1, "path": str(path), "dpi": 180, "export_kind": "print_page"})
    repair_targets = manifest.get("targets") if manifest else None
    if repair_targets:
        for item in export["equations"]:
            item["id"] = item.get("locator_id", item["id"])
    expected = {item["id"] for item in (repair_targets or manifest.get("equations", []))} if manifest else None
    equations = [item for item in export["equations"] if expected is None or item["id"] in expected]
    errors, warnings = [], list(export.get("warnings", []))
    found = {item["id"] for item in equations}
    missing = sorted((expected or set()) - found)
    if missing:
        errors.append("Missing formula previews: " + ", ".join(missing))
    if len(found) != len(equations):
        errors.append("Duplicate formula IDs in preview evidence.")
    if not pages:
        errors.append("No page previews were exported.")
    for item in equations:
        # Native PNGs may be transparent; make black formula glyphs legible in all preview viewers.
        _rgb(Path(item["path"])).save(item["path"], dpi=(item.get("dpi", 300), item.get("dpi", 300)))
        item["expected_tex"] = next((eq.get("tex") for eq in manifest.get("equations", []) if eq["id"] == item["id"]), None) if manifest else None
        item["image_check"] = inspect_image(Path(item["path"]), item["width_points"], item["height_points"])
        if not item["image_check"]["ok"]:
            errors.append(f"{item['id']}: {item['image_check']['error']}")
        if item.get("embedded") is False:
            errors.append(f"{item['id']}: the formula is not embedded.")
        if item["image_check"].get("touches_edge"):
            warnings.append(f"{item['id']}: ink touches the exported frame; inspect possible clipping.")
        reference = references.get(item["id"])
        if reference and Path(reference["path"]).is_file():
            if reference.get("sha256") and sha256(Path(reference["path"])) != reference["sha256"]:
                raise ValueError("Pre-save reference image changed: " + item["id"])
            comparison = directory / f"comparison-{len([e for e in equations if 'comparison' in e]) + 1}.png"
            item["comparison"] = compare_images(Path(reference["path"]), Path(item["path"]), comparison,
                                                 reference.get("dpi", 300), item.get("dpi", 300))
            if item["comparison"]["suspected_difference"]:
                warnings.append(f"{item['id']}: appearance differs after save/reopen; inspect the comparison.")
        else:
            item["comparison"] = {"status": "not_available", "reason": "No matching pre-save reference image."}
    requested_tex = {item["tex"].strip() for item in manifest.get("equations", [])} if manifest else None
    for record in export.get("native_records", []):
        if record.get("parse_error"):
            warnings.append(record["entry"] + ": unreadable native data outside the successfully matched targets.")
            continue
        if record.get("untranslated") or record.get("replacement_characters"):
            message = f"{record['entry']}: untranslated TeX or replacement symbols in native data."
            (errors if requested_tex is None or record.get("tex", "").strip() in requested_tex else warnings).append(message)
    try:
        errors.extend(bind_native_evidence(document, equations, export.get("native_records", []), strict=bool(render_report_path)))
    except (zipfile.BadZipFile, ET.ParseError) as exc:
        errors.append("Cannot associate saved native equation parts: " + str(exc))
    if repair_targets:
        expected_hashes = {i["id"]: i["native_sha256"] for i in repair_targets}
        for item in equations:
            if item.get("native_sha256") != expected_hashes[item["id"]]:
                errors.append(item["id"] + ": repaired native payload differs from the selected source.")
    report = {"schema": SCHEMA, "created_at": datetime.now(timezone.utc).isoformat(), "ok": not errors,
              "source_path": str(document), "source_sha256": digest, "backend_used": backend,
              "manifest_path": str(Path(manifest_path).resolve()) if manifest_path else None,
              "manifest_sha256": sha256(Path(manifest_path)) if manifest_path else None,
              "environment": {key: export.get(key) for key in ("application", "office_version", "office_build", "mathtype_version")},
              "capture_kind": "native_host_export", "screen_capture_checked": False,
              "scope": "selected_equations" if repair_targets else "manifest_or_document",
              "pages": pages, "drawing_views": drawing_views, "equations": equations, "native_records": export.get("native_records", []),
              "coverage": {"expected_equations": sorted(expected) if expected is not None else sorted(found), "missing_ids": missing},
              "errors": errors, "warnings": warnings, "visual_review": {"status": "pending"},
              "contact_sheet": _contact_sheet(equations, directory)}
    assets = [Path(item["path"]) for item in [*pages, *drawing_views, *equations]]
    if export.get("pdf_path"):
        assets.append(Path(export["pdf_path"]))
    assets += [Path(item["comparison"]["path"]) for item in equations if item.get("comparison", {}).get("path")]
    report["asset_sha256"] = {str(path): sha256(path) for path in assets}
    report_path = directory / "review.json"
    report["report_path"] = str(report_path)
    _write_json(report_path, report)
    return report


def record_review(report_path: str, source_sha256: str, verdict: str, reviewed_pages: list[int],
                  reviewed_equations: list[str], issues: list[dict] | None = None) -> dict:
    path = Path(report_path)
    if not path.is_absolute():
        raise ValueError("Review report path must be absolute.")
    report = json.loads(path.read_text(encoding="utf-8"))
    if report.get("schema") != SCHEMA or verdict not in ("passed", "failed"):
        raise ValueError("Unsupported review schema or verdict.")
    if issues and any(not isinstance(issue, dict) or not isinstance(issue.get("message"), str) or not issue["message"].strip() for issue in issues):
        raise ValueError("Every visual issue requires a specific message.")
    if report["source_sha256"] != source_sha256 or sha256(Path(report["source_path"])) != source_sha256:
        raise ValueError("Visual review is stale: document hash mismatch.")
    if report.get("manifest_path") and sha256(Path(report["manifest_path"])) != report["manifest_sha256"]:
        raise ValueError("Visual review is stale: manifest changed.")
    for asset, digest in report["asset_sha256"].items():
        if sha256(Path(asset)) != digest:
            raise ValueError("Visual review is stale: an image changed.")
    if verdict == "passed":
        if not report["ok"]:
            raise ValueError("Cannot pass a report with automatic check failures.")
        if set(reviewed_pages) != {item["page"] for item in report["pages"]} or set(reviewed_equations) != {item["id"] for item in report["equations"]}:
            raise ValueError("A passing review must cover every exported page and requested equation.")
        if issues:
            raise ValueError("A passing review cannot contain unresolved issues.")
    elif not issues:
        raise ValueError("A failed review requires specific issues.")
    report["visual_review"] = {"status": verdict, "reviewed_at": datetime.now(timezone.utc).isoformat(),
                               "reviewed_pages": reviewed_pages, "reviewed_equations": reviewed_equations,
                               "issues": issues or [], "source_sha256": source_sha256}
    _write_json(path, report)
    return {"ok": True, "report_path": str(path), "visual_review": report["visual_review"]}
