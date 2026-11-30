"""Targeted VSDX repair. Read native data offline; replace only selected OLE relationships."""
from __future__ import annotations

import hashlib
import json
import math
import os
import posixpath
import re
import struct
import uuid
import zipfile
from xml.parsers import expat
from pathlib import Path
from xml.etree import ElementTree as ET

from office_visual import sha256, _write_json, compare_images, preview

V = "{http://schemas.microsoft.com/office/visio/2012/main}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
P = "{http://schemas.openxmlformats.org/package/2006/relationships}"
GEOMETRY = ("Width", "Height", "PinX", "PinY", "LocPinX", "LocPinY", "Angle", "FlipX", "FlipY")


def compound_stream(data: bytes, name: str) -> bytes | None:
    """Read CFB regular/mini streams with bounded chain traversal; no OLE activation."""
    if len(data) < 512 or data[:8] != bytes.fromhex("d0cf11e0a1b11ae1"):
        return None
    size = 1 << struct.unpack_from("<H", data, 30)[0]
    mini = 1 << struct.unpack_from("<H", data, 32)[0]
    if size not in (512, 4096) or mini != 64:
        raise ValueError("Unsupported compound storage sector size")
    def sector(index):
        start = (index + 1) * size
        if index >= 0xFFFFFFFA or start + size > len(data):
            raise ValueError("Invalid compound storage sector")
        return data[start:start + size]
    difat = list(struct.unpack_from("<109I", data, 76))
    next_difat, count = struct.unpack_from("<II", data, 68)
    seen = set()
    for _ in range(count):
        if next_difat in seen or len(seen) > len(data) // size:
            raise ValueError("Cyclic DIFAT")
        seen.add(next_difat)
        values = struct.unpack("<" + "I" * (size // 4), sector(next_difat))
        difat.extend(values[:-1]); next_difat = values[-1]
    fat = []
    for index in difat:
        if index < 0xFFFFFFFA:
            fat.extend(struct.unpack("<" + "I" * (size // 4), sector(index)))
    def chain(first, table, get_sector):
        result, seen = [], set()
        while first < 0xFFFFFFFA:
            if first in seen or first >= len(table):
                raise ValueError("Invalid or cyclic compound storage chain")
            seen.add(first); result.append(get_sector(first)); first = table[first]
        return b"".join(result)
    directory = chain(struct.unpack_from("<I", data, 48)[0], fat, sector)
    root = None; wanted = None
    for offset in range(0, len(directory) - 127, 128):
        entry = directory[offset:offset + 128]
        length = struct.unpack_from("<H", entry, 64)[0]
        label = entry[:max(0, length - 2)].decode("utf-16-le", errors="replace")
        if entry[66] == 5: root = entry
        if entry[66] == 2 and label == name: wanted = entry
    if wanted is None: return None
    length = struct.unpack_from("<Q", wanted, 120)[0]
    if length > len(data): raise ValueError("Compound stream length exceeds storage")
    first = struct.unpack_from("<I", wanted, 116)[0]
    if length >= struct.unpack_from("<I", data, 56)[0]:
        return chain(first, fat, sector)[:length]
    if root is None: raise ValueError("Missing compound root")
    mini_fat_bytes = chain(struct.unpack_from("<I", data, 60)[0], fat, sector)
    mini_fat = struct.unpack("<" + "I" * (len(mini_fat_bytes) // 4), mini_fat_bytes)
    mini_data = chain(struct.unpack_from("<I", root, 116)[0], fat, sector)
    def mini_sector(index):
        if (index + 1) * mini > len(mini_data): raise ValueError("Invalid mini sector")
        return mini_data[index * mini:(index + 1) * mini]
    return chain(first, mini_fat, mini_sector)[:length]


def native_info(data: bytes) -> dict:
    native = compound_stream(data, "Equation Native")
    if native is None: raise ValueError("No Equation Native stream")
    if len(native) < 34: raise ValueError("Truncated Equation Native")
    header, count = struct.unpack_from("<H", native)[0], struct.unpack_from("<I", native, 8)[0]
    if header != 28 or count < 6 or count > len(native) - header or native[header] != 5:
        raise ValueError("Unsupported or malformed MathType MTEF 5 data")
    return {"native_sha256": hashlib.sha256(native[header:header + count]).hexdigest(),
            "native_stream_sha256": hashlib.sha256(native).hexdigest(), "mtef_bytes": count}


def _relationships(package, part):
    name = posixpath.join(posixpath.dirname(part), "_rels", posixpath.basename(part) + ".rels")
    return name, ET.fromstring(package.read(name)) if name in package.namelist() else ET.Element(P + "Relationships")


def _target(part, relationship):
    path = posixpath.normpath(posixpath.join(posixpath.dirname(part), relationship.get("Target", "")))
    if path.startswith("../") or path.startswith("/"):
        raise ValueError("OLE relationship escapes VSDX package")
    return path


def _walk(shapes, ancestors=()):
    if shapes is None: return
    for shape in shapes.findall(V + "Shape"):
        path = (*ancestors, int(shape.get("ID")))
        yield shape, path
        yield from _walk(shape.find(V + "Shapes"), path)


def scan(path: str) -> dict:
    document = Path(path).resolve(strict=True)
    if document.suffix.lower() != ".vsdx": raise ValueError("Expected a VSDX file")
    digest = sha256(document)
    equations = []
    with zipfile.ZipFile(document) as package:
        page_index = ET.fromstring(package.read("visio/pages/pages.xml"))
        _, page_rels = _relationships(package, "visio/pages/pages.xml")
        page_map = {r.get("Id"): r for r in page_rels}
        for page in page_index.findall(V + "Page"):
            rel = page.find(V + "Rel")
            if rel is None: continue
            part = _target("visio/pages/pages.xml", page_map[rel.get(R + "id")])
            _, rels = _relationships(package, part)
            by_id = {r.get("Id"): r for r in rels}
            for shape, shape_path in _walk(ET.fromstring(package.read(part)).find(V + "Shapes")):
                foreign = shape.find(V + "ForeignData")
                if foreign is None or foreign.get("ForeignType") != "Object": continue
                link = foreign.find(V + "Rel")
                relationship = by_id.get(link.get(R + "id")) if link is not None else None
                item = {"id": f"visio_{page.get('ID')}_" + "_".join(map(str, shape_path)),
                        "page_id": int(page.get("ID")), "page_name": page.get("NameU", page.get("Name")),
                        "shape_path": list(shape_path), "name": shape.get("NameU", shape.get("Name")),
                        "page_part": part, "relationship_id": link.get(R + "id") if link is not None else None,
                        "geometry": {c.get("N"): {k: c.get(k) for k in ("V", "F") if c.get(k) is not None}
                                     for c in shape.findall(V + "Cell") if c.get("N") in GEOMETRY},
                        "native_data_valid": False}
                try:
                    if relationship is None or relationship.get("TargetMode") == "External": raise ValueError("Missing or linked OLE relationship")
                    if int(foreign.get("ObjectType", "0")) & 0x100: raise ValueError("Linked OLE is unsupported")
                    entry = _target(part, relationship)
                    data = package.read(entry)
                    item.update(native_info(data), native_data_valid=True, native_entry=entry)
                except (ValueError, KeyError, struct.error) as exc:
                    item["error"] = str(exc)
                equations.append(item)
    if sha256(document) != digest: raise ValueError("Drawing changed during scan; retry after saving")
    return {"ok": True, "schema": "mathtype-visio-scan/1", "source_path": str(document),
            "source_sha256": digest, "equations": equations,
            "selection_policy": "Only explicitly selected targets are repaired; scan results are not an automatic repair list."}


def replace_parts(source: Path, output: Path, targets: list[dict], rebuilt: dict[str, bytes], presentations: dict[str, bytes] | None = None) -> dict:
    """Always copy selected OLE parts: another shape can share a part or its relationship."""
    replacements, modified, added = {}, {}, []
    with zipfile.ZipFile(source) as package:
        for item in targets:
            part = item["page_part"]
            if part not in modified:
                relpath, relationships = _relationships(package, part)
                modified[part] = ({}, relpath, relationships)
            rewrites, relpath, relationships = modified[part]
            old = next(r for r in relationships if r.get("Id") == item["relationship_id"])
            token = uuid.uuid4().hex
            entry = f"visio/embeddings/mathtype-repair-{token}.bin"
            rid = "rIdMathTypeRepair" + token
            ET.SubElement(relationships, P + "Relationship", {"Id": rid, "Type": old.get("Type"),
                          "Target": posixpath.relpath(entry, posixpath.dirname(part))})
            rewrites[tuple(item["shape_path"])] = (item["relationship_id"], rid)
            replacements[entry] = rebuilt[item["id"]]; added.append(entry)
            if presentations is not None:
                image = f"visio/media/mathtype-repair-{token}.emf"
                replacements[image] = presentations[item["id"]]
                image_rels = ET.Element(P + "Relationships")
                ET.SubElement(image_rels, P + "Relationship", {"Id": "rId1", "Type": "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image",
                              "Target": posixpath.relpath(image, posixpath.dirname(entry))})
                replacements[posixpath.dirname(entry) + "/_rels/" + posixpath.basename(entry) + ".rels"] = ET.tostring(image_rels, encoding="utf-8", xml_declaration=True)
        for part, (rewrites, relpath, relationships) in modified.items():
            replacements[part] = rewrite_foreign_relationships(package.read(part), rewrites)
            replacements[relpath] = ET.tostring(relationships, encoding="utf-8", xml_declaration=True)
        # The package may use per-part content types rather than a bin default.
        types = ET.fromstring(package.read("[Content_Types].xml"))
        ns = "{http://schemas.openxmlformats.org/package/2006/content-types}"
        types_changed = False
        if not any(e.tag == ns + "Default" and e.get("Extension") == "bin" for e in types):
            for entry in added:
                ET.SubElement(types, ns + "Override", {"PartName": "/" + entry,
                              "ContentType": "application/vnd.openxmlformats-officedocument.oleObject"})
            types_changed = True
        if presentations is not None and not any(e.tag == ns + "Default" and e.get("Extension") == "emf" for e in types):
            ET.SubElement(types, ns + "Default", {"Extension": "emf", "ContentType": "image/x-emf"})
            types_changed = True
        if types_changed: replacements["[Content_Types].xml"] = ET.tostring(types, encoding="utf-8", xml_declaration=True)
        with zipfile.ZipFile(output, "w", compression=zipfile.ZIP_DEFLATED) as result:
            for info in package.infolist(): result.writestr(info, replacements.pop(info.filename, package.read(info.filename)))
            for name, data in replacements.items(): result.writestr(name, data)
    return {"changed_page_parts": sorted(modified), "new_embedded_parts": added}


def rewrite_foreign_relationships(data: bytes, changes: dict) -> bytes:
    """Patch selected Rel IDs only; retain namespaces, MC prefixes and all other page bytes."""
    parser = expat.ParserCreate(namespace_separator="}")
    shapes, elements, edits = [], [], []
    def start(name, attributes):
        local = name.rsplit("}", 1)[-1]
        if local == "Shape": shapes.append(int(attributes["ID"]))
        if local == "Rel" and elements and elements[-1] == "ForeignData" and tuple(shapes) in changes:
            old, new = changes[tuple(shapes)]
            offset = parser.CurrentByteIndex
            end = data.index(b">", offset) + 1
            tag = data[offset:end]
            pattern = rb"((?:[\w.-]+:)?id\s*=\s*)([\"'])" + re.escape(old.encode()) + rb"\2"
            changed, count = re.subn(pattern, lambda m: m[1] + m[2] + new.encode() + m[2], tag)
            if count != 1: raise ValueError("Cannot identify the selected foreign relationship attribute")
            edits.append((offset, end, changed))
        elements.append(local)
    def end(name):
        if name.rsplit("}", 1)[-1] == "Shape": shapes.pop()
        elements.pop()
    parser.StartElementHandler, parser.EndElementHandler = start, end
    parser.Parse(data, True)
    if len(edits) != len(changes): raise ValueError("Not every selected shape has exactly one OLE relationship")
    for begin, end, replacement in reversed(edits): data = data[:begin] + replacement + data[end:]
    return data


def repair(input_path: str, output_path: str, manifest_path: str, bridge, overwrite=False) -> dict:
    source, output, manifest_file = Path(input_path).resolve(strict=True), Path(output_path), Path(manifest_path).resolve(strict=True)
    if output.resolve() == source: raise ValueError("Repair requires a distinct output path")
    if output.suffix.lower() != ".vsdx": raise ValueError("Repair output must be VSDX")
    if output.exists() and not overwrite: raise FileExistsError(str(output))
    manifest = json.loads(manifest_file.read_text(encoding="utf-8-sig"))
    if manifest.get("schema_version") != 1 or not isinstance(manifest.get("targets"), list) or not manifest["targets"]:
        raise ValueError("Repair manifest requires schema_version 1 and a nonempty targets list")
    inventory = scan(str(source))
    if manifest.get("source_sha256") != inventory["source_sha256"]: raise ValueError("Source changed; scan again before repair")
    by_locator = {(i["page_id"], tuple(i["shape_path"])): i for i in inventory["equations"]}
    targets, seen = [], set()
    for wanted in manifest["targets"]:
        locator = (wanted["page_id"], tuple(wanted["shape_path"]))
        if locator in seen: raise ValueError("Duplicate repair target")
        seen.add(locator)
        item = by_locator.get(locator)
        if item is None or not item["native_data_valid"]: raise ValueError("Target has no recoverable MTEF: " + str(locator))
        if wanted.get("native_sha256") != item["native_sha256"]: raise ValueError("Native target data changed; scan again")
        targets.append(item)
    work = output.parent / ("." + output.stem + ".repair-" + uuid.uuid4().hex)
    work.mkdir(parents=True)
    stage = work / "repaired.vsdx"
    try:
        request = []
        with zipfile.ZipFile(source) as package:
            for item in targets:
                native_file = work / (item["id"] + ".bin"); native_file.write_bytes(package.read(item["native_entry"]))
                request.append({**item, "native_file": str(native_file), "output_file": str(work / (item["id"] + "-new.bin")),
                                "drawing_path": str(work / (item["id"] + "-fresh.vsdx")),
                                "reference_path": str(work / (item["id"] + "-reference.png"))})
        request_path = work / "rebuild.json"; _write_json(request_path, {"equations": request})
        generated = bridge("rebuild-vsdx", {"manifest_path": str(request_path)})
        if not generated.get("ok"): return {**generated, "diagnostics_dir": str(work)}
        rebuilt = {}
        for item in request:
            data = Path(item["output_file"]).read_bytes()
            if native_info(data)["native_sha256"] != item["native_sha256"]: raise ValueError("Rebuilding changed native formula content: " + item["id"])
            rebuilt[item["id"]] = data
        presentations = {}
        for item in request:
            drawing = Path(item["drawing_path"])
            record = next(i for i in scan(str(drawing))["equations"] if i["name"] == item["id"])
            with zipfile.ZipFile(drawing) as generated_package:
                _, image_rels = _relationships(generated_package, record["native_entry"])
                image = next(r for r in image_rels if r.get("Type", "").endswith("/image"))
                presentations[item["id"]] = generated_package.read(_target(record["native_entry"], image))
        package_changes = replace_parts(source, stage, targets, rebuilt, presentations)
        staged = scan(str(stage)); actual = {i["id"]: i for i in staged["equations"]}
        for original in inventory["equations"]:
            item = actual.get(original["id"])
            if item is None or item["geometry"] != original["geometry"]: raise ValueError("Shape identity or geometry changed: " + original["id"])
            if item.get("native_sha256") != original.get("native_sha256"): raise ValueError("Native equation data changed: " + original["id"])
        # Verify non-target XML semantically, including groups, connectors and every ShapeSheet formula.
        verify_preserved_shapes(source, stage, targets)
        evidence_manifest = work / "targets.json"
        _write_json(evidence_manifest, {"schema_version": 1, "targets": targets})
        before = preview(str(source), str(work / "before"), bridge, manifest_path=str(evidence_manifest))
        reference_assets = generated["reference_assets"]
        references = {i["id"]: i for i in reference_assets}
        for item in before.get("equations", []):
            item["comparison_to_regenerated"] = compare_images(Path(references[item["id"]]["path"]), Path(item["path"]), work / (item["id"] + "-before-comparison.png"))
            asset = Path(item["comparison_to_regenerated"]["path"])
            before["asset_sha256"][str(asset)] = sha256(asset)
        _write_json(Path(before["report_path"]), before)
        render_report = work / "render.json"
        _write_json(render_report, {"source_sha256": sha256(stage), "manifest_sha256": sha256(evidence_manifest),
                                   "backend_used": "native_mtef_rebuild", "reference_assets": reference_assets})
        after = preview(str(stage), str(work / "after"), bridge, manifest_path=str(evidence_manifest), render_report_path=str(render_report))
        if not after["ok"]: return {"ok": False, "error": "Reopened output failed validation", "preview": after, "diagnostics_dir": str(work)}
        for item in after["equations"]:
            if item.get("comparison", {}).get("suspected_difference"):
                return {"ok": False, "error": "Reopened equation differs from freshly regenerated reference: " + item["id"], "diagnostics_dir": str(work)}
        if sha256(source) != inventory["source_sha256"]: raise ValueError("Input changed while repairing")
        if output.exists() and not overwrite: raise FileExistsError(str(output))
        os.replace(stage, output)
        # Rebind review evidence to the published file, preserving its exact bytes and image hashes.
        after["source_path"] = str(output.resolve()); after["scope"] = "selected_equations"
        after["before_report_path"] = before.get("report_path")
        _write_json(Path(after["report_path"]), after)
        result = {"ok": True, "output_path": str(output.resolve()), "source_sha256": sha256(output),
                  "input_sha256": inventory["source_sha256"], "backend_used": "native_mtef_rebuild",
                  "targets": [i["id"] for i in targets], "validation": {"ok": True, "geometry_preserved": True, "native_data_preserved": True},
                  "preview": after, "visual_review": "pending", "diagnostics_dir": str(work), **package_changes}
        _write_json(work / "repair-report.json", result)
        return result
    except Exception as exc:
        _write_json(work / "failure.json", {"ok": False, "error": str(exc)})
        return {"ok": False, "error": str(exc), "diagnostics_dir": str(work)}


def verify_preserved_shapes(source: Path, output: Path, targets: list[dict]) -> None:
    allowed = {(t["page_part"], tuple(t["shape_path"])) for t in targets}
    def normalized(package, part):
        root = ET.fromstring(package.read(part))
        for shape, path in _walk(root.find(V + "Shapes")):
            if (part, path) in allowed:
                shape.find(V + "ForeignData/" + V + "Rel").set(R + "id", "REPAIRED")
        return ET.tostring(root)
    with zipfile.ZipFile(source) as a, zipfile.ZipFile(output) as b:
        changed_pages = {t["page_part"] for t in targets}
        for name in a.namelist():
            if name in changed_pages:
                if normalized(a, name) != normalized(b, name): raise ValueError("Unexpected page or shape changes: " + name)
            elif name.endswith(".xml") and name != "[Content_Types].xml" and a.read(name) != b.read(name):
                raise ValueError("An unrelated XML part changed: " + name)
