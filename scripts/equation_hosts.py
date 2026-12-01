"""Host-specific discovery and layouts for the shared equation tools."""
from __future__ import annotations

import hashlib
import math
import re
import struct
from dataclasses import dataclass
from xml.dom import minidom

from equation_content import latex_spans, standalone_tex
from equation_package import (A, A14, M, MC, OLE, PPT, R, V, VML, W, XML, element, elements,
                              ensure_prefix, first, relationship_attributes, text)
from equation_storage import native_equation
from visio_repair import GEOMETRY
from word_equation_fields import fields, number_info, reference_inventory

HOSTS = {".docx": "word", ".pptx": "powerpoint", ".vsdx": "visio"}
WORD_PARTS = re.compile(r"word/(?:document|header\d+|footer\d+|footnotes|endnotes)\.xml")


@dataclass
class Candidate:
    info: dict
    node: object
    paragraph: object = None
    word_span: tuple | None = None
    package_part: str | None = None
    native: bytes | None = None


def digest(value):
    return hashlib.sha256(value).hexdigest()


def word_parts(package):
    return [(part, package.document(part)) for part in sorted(package.names) if WORD_PARTS.fullmatch(part)]


def _native(package, item, records):
    try:
        relations = {(n.getAttributeNS(R, "id"), linked) for n, linked in records}
        if len(relations) != 1:
            raise ValueError("Ambiguous embedded relationship")
        rid, linked = relations.pop()
        if linked:
            raise ValueError("Linked MathType objects are not eligible")
        asset = package.target(item.package_part, rid)
        data = package.archive.read(asset)
        mtef, _ = native_equation(data)
        item.native = data
        item.info.update(native_sha256=digest(mtef), native_entry=asset, native_data_valid=True)
    except (ValueError, KeyError, struct.error) as exc:
        item.info.update(native_data_valid=False, error=str(exc))
    return item


def _word_text_runs(paragraph):
    current = []
    runs = elements(paragraph)
    in_field = {index for entry in fields(paragraph)
                for index in range(entry.begin, entry.end + 1 if entry.end >= 0 else len(runs))}
    for index, run in enumerate(runs):
        # Field runs/tab breaks partition contiguous eligible spans.
        if index not in in_field and run.namespaceURI == W and run.localName == "r":
            contents = [n for n in elements(run) if not (n.namespaceURI == W and n.localName == "rPr")]
            if contents and all(n.namespaceURI == W and n.localName == "t" for n in contents):
                current.append((run, "".join(map(text, contents))))
                continue
        if current:
            yield current
            current = []
    if current:
        yield current


def _word_candidates(package):
    parts = word_parts(package)
    references = reference_inventory(parts)
    for part, doc in parts:
        for ordinal, paragraph in enumerate(doc.getElementsByTagNameNS(W, "p"), 1):
            if paragraph.parentNode.localName in ("ins", "del", "moveFrom", "moveTo"):
                continue
            base = {"part": part, "paragraph": ordinal}
            content = "".join(value for series in _word_text_runs(paragraph) for _, value in series).strip()
            number = number_info(paragraph)
            if number:
                base["numbering"] = dict(number)
                base["numbering"]["references"] = references.get(str(number.get("bookmark")).lower(), [])
            index = 0
            for run in elements(paragraph, W, "r"):
                for anchor in elements(run):
                    records = [n for n in anchor.getElementsByTagNameNS(OLE, "OLEObject")
                               if n.getAttribute("ProgID") == "Equation.DSMT4"]
                    if not records:
                        continue
                    index += 1
                    item = Candidate({**base, "id": f"word:{part}:{ordinal}:ole:{index}",
                                      "kind": "mathtype", "layout": "inline" if content else "display"},
                                     anchor, paragraph, package_part=part)
                    if anchor.localName not in ("object", "AlternateContent"):
                        item.info["unsupported_location"] = "The embedded object is not an inline equation run"
                    yield _native(package, item, [(node, node.getAttribute("Type") != "Embed") for node in records])
            for series_index, series in enumerate(_word_text_runs(paragraph), 1):
                content = "".join(value for _, value in series)
                for start, end, tex, display in latex_spans(content):
                    exact = content[start:end]
                    layout = "display" if display and content.strip() == exact and not number else "inline"
                    yield Candidate({**base, "id": f"word:{part}:{ordinal}:tex:{series_index}:{start}",
                                     "kind": "latex", "layout": layout, "text": exact, "tex": tex,
                                     "text_sha256": digest(exact.encode()), "text_group": series_index},
                                    paragraph, paragraph, (series, start, end), part)


def _ppt_shapes(container, ancestors=()):
    for shape in elements(container, PPT):
        if shape.localName not in ("sp", "pic", "graphicFrame", "grpSp", "cxnSp"):
            continue
        nonvisual = next((n for n in elements(shape, PPT) if n.localName.startswith("nv")), None)
        identity = first(nonvisual, PPT, "cNvPr") if nonvisual else None
        if identity is None:
            continue
        path = (*ancestors, int(identity.getAttribute("id")))
        if shape.localName == "grpSp":
            yield from _ppt_shapes(shape, path)
        else:
            yield shape, path, identity


def _ppt_xfrm(shape):
    if shape.localName == "graphicFrame":
        return first(shape, PPT, "xfrm")
    properties = first(shape, PPT, "grpSpPr" if shape.localName == "grpSp" else "spPr")
    return first(properties, A, "xfrm") if properties is not None else None


def _ppt_geometry(shape):
    transform = _ppt_xfrm(shape)
    off = first(transform, A, "off") if transform is not None else None
    extent = first(transform, A, "ext") if transform is not None else None
    if off is None or extent is None:
        return None
    try:
        return {**{k: int(off.getAttribute(k)) for k in ("x", "y")},
                **{k: int(extent.getAttribute(k)) for k in ("cx", "cy")},
                "rot": int(transform.getAttribute("rot") or "0"),
                "flipH": transform.getAttribute("flipH") in ("1", "true"),
                "flipV": transform.getAttribute("flipV") in ("1", "true")}
    except ValueError:
        return None


def _ppt_candidates(package):
    main = "ppt/presentation.xml"
    root = package.document(main)
    for page in root.getElementsByTagNameNS(PPT, "sldId"):
        page_id = int(page.getAttribute("id"))
        part = package.target(main, page.getAttributeNS(R, "id"))
        doc = package.document(part)
        tree = doc.getElementsByTagNameNS(PPT, "spTree")[0]
        for shape, path, identity in _ppt_shapes(tree):
            item = {"id": f"ppt:{page_id}:" + ":".join(map(str, path)), "part": part, "page_id": page_id,
                    "shape_path": list(path), "name": identity.getAttribute("name"), "geometry": _ppt_geometry(shape)}
            records = [n for n in shape.getElementsByTagNameNS(PPT, "oleObj")
                       if n.getAttribute("progId") == "Equation.DSMT4"]
            if records:
                item["kind"] = "mathtype"
                yield _native(package, Candidate(item, shape, package_part=part),
                              [(node, not elements(node, PPT, "embed")) for node in records])
            elif shape.localName == "sp":
                body = first(shape, PPT, "txBody")
                if body is not None:
                    paragraphs = elements(body, A, "p")
                    value = "\n".join("".join(map(text, p.getElementsByTagNameNS(A, "t"))) for p in paragraphs)
                    yield from _shape_latex(item, shape, part, value)


def _visio_shapes(container, ancestors=()):
    if container is not None:
        for node in elements(container, V, "Shape"):
            path = (*ancestors, int(node.getAttribute("ID")))
            yield node, path
            yield from _visio_shapes(first(node, V, "Shapes"), path)


def _visio_geometry(shape):
    return {node.getAttribute("N"): {key: node.getAttribute(key) for key in ("V", "F")
                                     if node.hasAttribute(key)}
            for node in elements(shape, V, "Cell") if node.getAttribute("N") in GEOMETRY}


def _visio_candidates(package):
    pages_part = "visio/pages/pages.xml"
    for page in package.document(pages_part).getElementsByTagNameNS(V, "Page"):
        link = first(page, V, "Rel")
        if link is None:
            continue
        part = package.target(pages_part, link.getAttributeNS(R, "id"))
        document = package.document(part)
        page_id = int(page.getAttribute("ID"))
        for node, path in _visio_shapes(first(document.documentElement, V, "Shapes")):
            item = {"id": f"visio:{page_id}:" + ":".join(map(str, path)), "part": part, "page_id": page_id,
                    "shape_path": list(path), "name": node.getAttribute("NameU") or node.getAttribute("Name"),
                    "geometry": _visio_geometry(node)}
            foreign = first(node, V, "ForeignData")
            if foreign is not None and foreign.getAttribute("ForeignType") == "Object":
                relation = first(foreign, V, "Rel")
                if relation is not None:
                    item["kind"] = "mathtype"
                    linked = bool(int(foreign.getAttribute("ObjectType") or "0") & 0x100)
                    candidate = _native(package, Candidate(item, node, package_part=part), [(relation, linked)])
                    # Object-type bits identify OLE; the native stream identifies a MathType equation.
                    if candidate.native is not None or "Equation Native stream" not in item.get("error", ""):
                        yield candidate
            elif node.getAttribute("Type") not in ("Group", "Guide", "Foreign"):
                body = first(node, V, "Text")
                if body is not None:
                    yield from _shape_latex(item, node, part, text(body))


def _shape_latex(info, node, part, value):
    trimmed = value.strip()
    spans = list(latex_spans(trimmed))
    if len(spans) == 1 and spans[0][:2] == (0, len(trimmed)):
        yield Candidate({**info, "kind": "latex", "text": value, "tex": spans[0][2],
                         "text_sha256": digest(value.encode())}, node, package_part=part)
    elif not spans and standalone_tex(trimmed):
        yield Candidate({**info, "kind": "latex", "text": value, "tex": trimmed,
                         "text_sha256": digest(value.encode())}, node, package_part=part)


def discover(package, host):
    handlers = {"word": _word_candidates, "powerpoint": _ppt_candidates, "visio": _visio_candidates}
    candidates = list(handlers[host](package))
    if len({item.info["id"] for item in candidates}) != len(candidates):
        raise ValueError("Duplicate host equation locators")
    return candidates


def copy_word_asset(package, item, donor, original):
    document = item.node.ownerDocument
    anchor = document.importNode(original.node, True)
    for namespace in (W, R, VML, OLE):
        ensure_prefix(document, namespace)
    if anchor.hasAttributeNS("http://schemas.microsoft.com/office/word/2010/wordml", "anchorId"):
        anchor.removeAttributeNS("http://schemas.microsoft.com/office/word/2010/wordml", "anchorId")
    shape_id = "_x0000_i" + str(int(item.info["id_hash"][:8], 16))
    for shape in anchor.getElementsByTagNameNS(VML, "shape"):
        shape.setAttribute("id", shape_id)
    for ole in anchor.getElementsByTagNameNS(OLE, "OLEObject"):
        ole.setAttribute("ShapeID", shape_id)
        ole.setAttribute("ObjectID", "_" + str(int(item.info["id_hash"][8:16], 16)))
    package.copy_resources(donor, original.package_part, item.package_part, anchor)
    return anchor


def _run_with(run, content=None):
    result = run.cloneNode(False)
    props = first(run, W, "rPr")
    if props is not None:
        result.appendChild(props.cloneNode(True))
    if content is not None:
        result.appendChild(content)
    return result


def _set_word_run_text(run, value):
    for node in elements(run, W, "t"):
        run.removeChild(node)
    if value:
        run.appendChild(element(run.ownerDocument, W, "t", {(XML, "space"): "preserve"}, value))


def replace_word_latex(item, anchor):
    series, begin, end = item.word_span
    start_run = final_run = None
    offset = 0
    middle = []
    for run, original_value in series:
        boundary = offset + len(original_value)
        if begin < boundary and start_run is None:
            start_run, start_offset = run, begin - offset
        if offset < end <= boundary:
            final_run, end_offset = run, end - offset
            break
        if start_run is not None and start_run is not run:
            middle.append(run)
        offset = boundary
    if start_run is None or final_run is None:
        raise ValueError("The selected LaTeX range no longer maps to its original runs")
    paragraph = item.paragraph
    prefix = "".join(map(text, elements(start_run, W, "t")))[:start_offset]
    suffix = "".join(map(text, elements(final_run, W, "t")))[end_offset:]
    new_run = _run_with(start_run, anchor)
    paragraph.insertBefore(new_run, start_run.nextSibling)
    if start_run is final_run:
        if suffix:
            suffix_run = _run_with(start_run)
            _set_word_run_text(suffix_run, suffix)
            paragraph.insertBefore(suffix_run, new_run.nextSibling)
    else:
        _set_word_run_text(final_run, suffix)
        for run in middle:
            paragraph.removeChild(run)
    _set_word_run_text(start_run, prefix)
    return new_run


def native_math(document, value, full=False):
    dom = minidom.parseString(value)
    root = dom.documentElement
    equations = [root] if root.localName == "oMath" else elements(root, M, "oMath")
    if len(equations) != 1:
        raise ValueError("Expected a single editable native equation")
    ensure_prefix(document, M)
    return document.importNode(root if full else equations[0], True)


def _word_formatted(document, original_run, runs):
    for item in runs:
        run = _run_with(original_run)
        props = first(run, W, "rPr")
        if props is None:
            props = run.appendChild(element(document, W, "rPr"))
        styles = {"b": "1" if item["bold"] else "0", "i": "1" if item["italic"] else "0",
                  "bCs": "1" if item["bold"] else "0", "iCs": "1" if item["italic"] else "0",
                  "vertAlign": item["script"]}
        order = "rStyle rFonts b bCs i iCs caps smallCaps strike dstrike outline shadow emboss imprint noProof snapToGrid vanish webHidden color spacing w kern position sz szCs highlight u effect bdr shd fitText vertAlign rtl cs em lang eastAsianLayout specVanish oMath rPrChange".split()
        for name, value in styles.items():
            for old in elements(props, W, name):
                props.removeChild(old)
            following = next((n for n in elements(props, W) if n.localName in order
                              and order.index(n.localName) > order.index(name)), None)
            props.insertBefore(element(document, W, name, {(W, "val"): value}), following)
        _set_word_run_text(run, item["text"])
        yield run


def replace_word_object(item, target, result):
    anchor = item.node
    run = anchor.parentNode
    paragraph = item.paragraph
    document = paragraph.ownerDocument
    if item.info.get("unsupported_location") or run.parentNode is not paragraph:
        raise ValueError("The original object has no supported Word run anchor")
    anchor_index = list(run.childNodes).index(anchor)
    suffix = _run_with(run)
    for child in list(run.childNodes)[anchor_index + 1:]:
        suffix.appendChild(child)
    run.removeChild(anchor)
    if target == "omml":
        standalone = item.info["layout"] == "display" and not item.info.get("numbering")
        replacement = [native_math(document, result["omml"], full=standalone)]
    else:
        replacement = list(_word_formatted(document, run, result["runs"]))
    following = run.nextSibling
    for node in replacement:
        paragraph.insertBefore(node, following)
    if any(n.localName != "rPr" for n in elements(suffix)):
        paragraph.insertBefore(suffix, following)
    if not any(n.localName != "rPr" for n in elements(run)):
        paragraph.removeChild(run)
    return replacement




def _ppt_identity(shape):
    nv = next(n for n in elements(shape, PPT) if n.localName.startswith("nv"))
    return first(nv, PPT, "cNvPr"), first(nv, PPT, "nvPr")


def _copy_ppt_identity(new, old):
    for target, source in zip(_ppt_identity(new), _ppt_identity(old)):
        if target is not None and source is not None:
            target.parentNode.replaceChild(source.cloneNode(True), target)


def _ppt_transform(document, ns, geometry):
    attrs = {}
    if geometry.get("rot"):
        attrs["rot"] = geometry["rot"]
    if geometry.get("flipH"):
        attrs["flipH"] = "1"
    if geometry.get("flipV"):
        attrs["flipV"] = "1"
    transform = element(document, ns, "xfrm", attrs)
    transform.appendChild(element(document, A, "off", {k: geometry[k] for k in ("x", "y")}))
    transform.appendChild(element(document, A, "ext", {k: geometry[k] for k in ("cx", "cy")}))
    return transform


def _ppt_nonvisual(document, parent, wrapper, property_name):
    info = parent.appendChild(element(document, PPT, wrapper))
    info.appendChild(element(document, PPT, "cNvPr", {"id": 0, "name": ""}))
    info.appendChild(element(document, PPT, property_name, {"txBox": 1} if property_name == "cNvSpPr" else {}))
    info.appendChild(element(document, PPT, "nvPr"))


def _ppt_max_shape_id(document):
    return max(int(n.getAttribute("id")) for n in document.getElementsByTagNameNS(PPT, "cNvPr"))


def _ppt_transparent_frame(document, old, geometry):
    shape = element(document, PPT, "sp")
    _ppt_nonvisual(document, shape, "nvSpPr", "cNvSpPr")
    _copy_ppt_identity(shape, old)
    props = shape.appendChild(element(document, PPT, "spPr"))
    props.appendChild(_ppt_transform(document, A, geometry))
    rect = props.appendChild(element(document, A, "prstGeom", {"prst": "rect"}))
    rect.appendChild(element(document, A, "avLst"))
    props.appendChild(element(document, A, "noFill"))
    line = props.appendChild(element(document, A, "ln"))
    line.appendChild(element(document, A, "noFill"))
    return shape


def _move_ppt_animation_targets(document, old_id, new_id):
    for name in ("bldP", "bldDgm", "bldOleChart", "bldGraphic"):
        if any(node.getAttribute("spid") == old_id for node in document.getElementsByTagNameNS(PPT, name)):
            raise ValueError("The original shape uses a structured animation build that cannot target an OLE equation")
    for node in document.getElementsByTagNameNS(PPT, "spTgt"):
        if node.getAttribute("spid") != old_id:
            continue
        if elements(node):
            raise ValueError("A text- or subshape-specific animation cannot target an OLE equation")
        node.setAttribute("spid", str(new_id))


def _ppt_replace_latex(package, item, donor, asset, geom):
    document = item.node.ownerDocument
    original_extent = _ppt_geometry(asset.node)
    if original_extent is None or any(original_extent[key] > geom[key] for key in ("cx", "cy")):
        raise ValueError("The native MathType object exceeds the original PowerPoint frame")
    obj = document.importNode(asset.node, True)
    # The original ID and frame remain available to links and connectors. A sibling OLE
    # is centered on that frame at its native proportions. Nested groups are flattened
    # by PowerPoint on open and cannot serve as stable frame anchors.
    frame = _ppt_transparent_frame(document, item.node, geom)
    inner_path = _ppt_max_shape_id(document) + 1
    identity, _ = _ppt_identity(obj)
    identity.setAttribute("id", str(inner_path))
    identity.setAttribute("name", (_ppt_identity(item.node)[0].getAttribute("name") or "Equation") + " MathType")
    inner = {**geom, "x": geom["x"] + (geom["cx"] - original_extent["cx"]) // 2,
             "y": geom["y"] + (geom["cy"] - original_extent["cy"]) // 2,
             **{k: original_extent[k] for k in ("cx", "cy")}}
    original = _ppt_xfrm(obj)
    obj.replaceChild(_ppt_transform(document, PPT, inner), original)
    for picture in obj.getElementsByTagNameNS(PPT, "pic"):
        pic_props = first(picture, PPT, "spPr")
        transform = first(pic_props, A, "xfrm") if pic_props is not None else None
        if transform is not None:
            pic_props.replaceChild(_ppt_transform(document, A, inner), transform)
    package.copy_resources(donor, asset.package_part, item.package_part, obj)
    _move_ppt_animation_targets(document, str(item.info["shape_path"][-1]), inner_path)
    item.node.parentNode.insertBefore(obj, item.node.nextSibling)
    return frame, [*item.info["shape_path"][:-1], inner_path]


def replace_powerpoint(package, item, target, result, donor=None, asset=None):
    old = item.node
    document = old.ownerDocument
    geometry = _ppt_geometry(old)
    if geometry is None or min(geometry["cx"], geometry["cy"]) <= 0:
        raise ValueError("The PowerPoint shape does not have a reliable explicit frame")
    for namespace in (PPT, A, R, MC):
        ensure_prefix(document, namespace)
    if target == "mathtype":
        shape, shape_path = _ppt_replace_latex(package, item, donor, asset, geometry)
    else:
        shape_path = item.info["shape_path"]
        shape = element(document, PPT, "sp")
        _ppt_nonvisual(document, shape, "nvSpPr", "cNvSpPr")
        _copy_ppt_identity(shape, old)
        props = shape.appendChild(element(document, PPT, "spPr"))
        props.appendChild(_ppt_transform(document, A, geometry))
        rect = props.appendChild(element(document, A, "prstGeom", {"prst": "rect"}))
        rect.appendChild(element(document, A, "avLst"))
        props.appendChild(element(document, A, "noFill"))
        body = shape.appendChild(element(document, PPT, "txBody"))
        body_props = body.appendChild(element(document, A, "bodyPr", {
            "wrap": "none", "anchor": "ctr", "lIns": 0, "rIns": 0, "tIns": 0, "bIns": 0}))
        body_props.appendChild(element(document, A, "noAutofit"))
        body.appendChild(element(document, A, "lstStyle"))
        paragraph = body.appendChild(element(document, A, "p"))
        paragraph.appendChild(element(document, A, "pPr", {"algn": "ctr"}))
        if target == "omml":
            ensure_prefix(document, A14)
            alternate = paragraph.appendChild(element(document, MC, "AlternateContent"))
            choice = alternate.appendChild(element(document, MC, "Choice", {"Requires": "a14"}))
            math_node = choice.appendChild(element(document, A14, "m"))
            math_node.appendChild(native_math(document, result["omml"]))
        else:
            for run in result["runs"]:
                container = paragraph.appendChild(element(document, A, "r"))
                container.appendChild(element(document, A, "rPr", {
                    "sz": 1200, "b": int(run["bold"]), "i": int(run["italic"]),
                    "baseline": {"baseline": 0, "superscript": 30000, "subscript": -25000}[run["script"]]}))
                container.appendChild(element(document, A, "t", value=run["text"]))
        paragraph.appendChild(element(document, A, "endParaRPr", {"sz": 1200}))
    old.parentNode.replaceChild(shape, old)
    return shape, shape_path


def _visio_cells(shape):
    return {n.getAttribute("N"): n for n in elements(shape, V, "Cell")}


def _visio_cell(shape, name, value, formula=None):
    document = shape.ownerDocument
    cell = _visio_cells(shape).get(name)
    if cell is None:
        later = next((n for n in elements(shape) if n.localName in ("Section", "Text", "ForeignData", "Shapes")), None)
        cell = shape.insertBefore(element(document, V, "Cell", {"N": name}), later)
    cell.setAttribute("V", str(value))
    if formula:
        cell.setAttribute("F", formula)
    elif cell.hasAttribute("F"):
        cell.removeAttribute("F")
    if cell.hasAttribute("E"):
        cell.removeAttribute("E")


def _visio_text(shape, runs, width, height):
    document = shape.ownerDocument
    sections = first(shape, V, "Shapes")
    for item in elements(shape, V):
        if item.localName == "Text" or item.localName == "Section" and item.getAttribute("N") == "Character":
            shape.removeChild(item)
    char_section = shape.insertBefore(element(document, V, "Section", {"N": "Character"}), sections)
    content = shape.insertBefore(element(document, V, "Text"), sections)
    for index, run in enumerate(runs):
        row = char_section.appendChild(element(document, V, "Row", {"IX": index}))
        styles = {"Style": int(run["bold"]) + 2 * int(run["italic"]),
                  "Pos": {"baseline": 0, "superscript": 1, "subscript": 2}[run["script"]],
                  "Size": 12 / 72}
        for name, value in styles.items():
            row.appendChild(element(document, V, "Cell", {"N": name, "V": value}))
        content.appendChild(element(document, V, "cp", {"IX": index}))
        content.appendChild(document.createTextNode(run["text"]))
    for name, value, formula in (
            ("TxtPinX", width / 2, "Width*0.5"), ("TxtPinY", height / 2, "Height*0.5"),
            ("TxtWidth", width, "Width"), ("TxtHeight", height, "Height"),
            ("TxtLocPinX", width / 2, "TxtWidth*0.5"), ("TxtLocPinY", height / 2, "TxtHeight*0.5"),
            ("TxtAngle", 0, None), ("VerticalAlign", 1, None),
            ("TopMargin", 0, None), ("BottomMargin", 0, None), ("LeftMargin", 0, None), ("RightMargin", 0, None)):
        _visio_cell(shape, name, value, formula)
    for section in elements(shape, V, "Section"):
        if section.getAttribute("N") == "Geometry":
            for cell in elements(section, V, "Cell"):
                if cell.getAttribute("N") in ("NoFill", "NoLine"):
                    cell.setAttribute("V", "1")
                    if cell.hasAttribute("F"):
                        cell.removeAttribute("F")


def replace_visio(package, item, target, result, donor=None, asset=None):
    shape = item.node
    document = shape.ownerDocument
    geometry = _visio_geometry(shape)
    try:
        width, height = (float(geometry[key]["V"]) for key in ("Width", "Height"))
    except (ValueError, KeyError) as exc:
        raise ValueError("The Visio shape does not have an explicit frame") from exc
    if min(width, height) <= 0 or not all(math.isfinite(x) for x in (width, height)):
        raise ValueError("The Visio shape has an invalid frame")
    if shape.hasAttribute("Master") or shape.hasAttribute("MasterShape") or first(shape, V, "Shapes") is not None:
        raise ValueError("Changing the type of a master-derived or non-leaf Visio shape is unsupported")
    foreign = first(shape, V, "ForeignData")
    if target == "mathtype":
        ensure_prefix(document, R)
        natural = _visio_geometry(asset.node)
        obj_width, obj_height = (float(natural[key]["V"]) for key in ("Width", "Height"))
        if obj_width > width or obj_height > height:
            raise ValueError("The native MathType object exceeds the original Visio frame")
        foreign = document.importNode(first(asset.node, V, "ForeignData"), True)
        package.copy_resources(donor, asset.package_part, item.package_part, foreign)
        for child in elements(shape, V, "Text"):
            shape.removeChild(child)
        shape.setAttribute("Type", "Foreign")
        shape.appendChild(foreign)
        for name, value, formula in (
                ("ImgWidth", obj_width, None), ("ImgHeight", obj_height, None),
                ("ImgOffsetX", (width - obj_width) / 2, "(Width-ImgWidth)*0.5"),
                ("ImgOffsetY", (height - obj_height) / 2, "(Height-ImgHeight)*0.5")):
            _visio_cell(shape, name, value, formula)
    else:
        shape.removeChild(foreign)
        shape.setAttribute("Type", "Shape")
        _visio_text(shape, result["runs"], width, height)
    return shape, item.info["shape_path"]


def retained_frame(item, host, replacement):
    if host == "powerpoint":
        return _ppt_geometry(replacement) == item.info["geometry"]
    return _visio_geometry(replacement) == item.info["geometry"]
