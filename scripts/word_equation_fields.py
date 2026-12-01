"""Inventory and migrate MathType's Word field wrappers without recreating counters."""
from __future__ import annotations

import re
from dataclasses import dataclass, field

from equation_package import W, XML, element, elements, text

NUMBER = re.compile(r"^\s*MACROBUTTON\s+MTPlaceRef\b", re.I)
BOUNDARY = re.compile(r"^\s*MACROBUTTON\s+MTEditEquationSection2\b", re.I)
REFERENCE = re.compile(r"^\s*GOTOBUTTON\s+(ZEqnNum\d+)\b", re.I)
SEQ = re.compile(r"^\s*SEQ\s+(?:MTEqn|MTChap|MTSec)\b", re.I)
REF = re.compile(r"^\s*REF\s+(ZEqnNum\d+)\b", re.I)


@dataclass(eq=False)
class Field:
    paragraph: object
    begin: int
    end: int = -1
    separator: int | None = None
    code_nodes: list = field(default_factory=list)
    children: list = field(default_factory=list)

    @property
    def code(self):
        return "".join(text(n) for n in self.code_nodes)


def fields(paragraph):
    """Recognize nested OOXML fields, preserving the individual source runs."""
    roots, stack = [], []
    for index, node in enumerate(elements(paragraph)):
        if node.namespaceURI != W or node.localName != "r":
            continue
        for item in elements(node, W):
            if item.localName == "fldChar":
                kind = item.getAttributeNS(W, "fldCharType")
                if kind == "begin":
                    entry = Field(paragraph, index)
                    (stack[-1].children if stack else roots).append(entry)
                    stack.append(entry)
                elif kind == "separate" and stack:
                    stack[-1].separator = index
                elif kind == "end" and stack:
                    stack.pop().end = index
            if item.localName == "instrText" and stack and stack[-1].separator is None:
                stack[-1].code_nodes.append(item)
    return roots


def bookmarks(nodes):
    return [node.getAttributeNS(W, "name") for node in nodes
            if node.namespaceURI == W and node.localName == "bookmarkStart"
            and re.fullmatch(r"ZEqnNum\d+", node.getAttributeNS(W, "name"), re.I)]


def displayed(entry):
    if entry.end < 0:
        raise ValueError("An equation field is incomplete")
    nodes = elements(entry.paragraph)
    if entry.separator is not None:
        return "".join(text(n) for run in nodes[entry.separator + 1:entry.end]
                       for n in elements(run, W) if n.localName in ("instrText", "t"))
    pieces = []
    for child in entry.children:
        if child.end < 0 or not SEQ.match(child.code):
            continue
        if child.separator is not None:
            pieces.append((child.begin, displayed(child)))
    nested = {i for child in entry.children for i in range(child.begin, child.end + 1)}
    for i in range(entry.begin + 1, entry.end):
        if i in nested:
            continue
        if nodes[i].localName == "fldSimple" and SEQ.match(nodes[i].getAttributeNS(W, "instr")):
            cached = "".join(text(n) for n in nodes[i].getElementsByTagNameNS(W, "*")
                             if n.localName in ("instrText", "t"))
            pieces.append((i, cached))
            continue
        raw = "".join(text(n) for n in elements(nodes[i], W) if n.localName in ("instrText", "t"))
        if raw and not NUMBER.match(raw) and not BOUNDARY.match(raw):
            pieces.append((i, raw))
    return "".join(value for _, value in sorted(pieces)).strip()


def number_info(paragraph):
    entries = [entry for entry in fields(paragraph) if NUMBER.match(entry.code)]
    if not entries:
        return None
    if len(entries) != 1 or entries[0].end < 0:
        return {"error": "Multiple or incomplete MathType number fields in one paragraph"}
    entry = entries[0]
    names = bookmarks(elements(paragraph)[entry.begin:entry.end + 1])
    if len(names) > 1:
        return {"error": "More than one equation bookmark in the number field"}
    return {"bookmark": next(iter(names), None), "display": displayed(entry)}


def _instruction_to_text(container):
    for item in list(elements(container, W, "instrText")):
        container.replaceChild(element(container.ownerDocument, W, "t",
                                       {(XML, "space"): "preserve"}, text(item)), item)


def _clean_run(paragraph, run):
    if run.namespaceURI == W and run.localName == "r" and not [
            x for x in elements(run) if x.localName != "rPr"]:
        paragraph.removeChild(run)


def _unwrap(entry, boundary=False):
    """Remove an outer macro wrapper while promoting its real SEQ fields."""
    paragraph = entry.paragraph
    nodes = elements(paragraph)
    selected = nodes[entry.begin:entry.end + 1]
    if entry.separator is not None or entry.end < 0 or not entry.children:
        raise ValueError("Unsupported MathType number or chapter field layout")
    if any(child.end < 0 or child.children or not SEQ.match(child.code) for child in entry.children):
        raise ValueError("The MathType wrapper contains unsupported nested fields")
    if not boundary and not any(re.search(r"\bMTEqn\b.*\\h\b", child.code, re.I) for child in entry.children):
        raise ValueError("The MathType number lacks its sequence increment")
    inside = {i for child in entry.children for i in range(child.begin, child.end + 1)}
    for index, node in enumerate(selected, entry.begin):
        if index in inside:
            child_result = any(child.separator is not None and child.separator < index < child.end
                               for child in entry.children)
            if child_result:
                _instruction_to_text(node)
            elif not elements(node, W, "fldChar") and not elements(node, W, "instrText"):
                raise ValueError("Unsupported number field run")
            continue
        if node.namespaceURI != W or node.localName != "r":
            continue
        for item in elements(node, W):
            if item.localName == "fldChar" or item in entry.code_nodes and (
                    boundary or NUMBER.match(text(item)) or not text(item).strip()):
                node.removeChild(item)
        _instruction_to_text(node)
        _clean_run(paragraph, node)


def _migrate_ref(entry):
    if entry.end < 0 or entry.separator is not None or len(entry.children) != 1:
        raise ValueError("Unsupported MathType reference field layout")
    inner = entry.children[0]
    outer_target = REFERENCE.match(entry.code).group(1)
    actual = REF.match(inner.code)
    if not actual or actual.group(1).lower() != outer_target.lower() or inner.end < 0 or inner.separator is None:
        raise ValueError("MathType reference does not resolve to its expected bookmark")
    paragraph = entry.paragraph
    nodes = elements(paragraph)
    selected = nodes[entry.begin:entry.end + 1]
    for index, run in enumerate(selected, entry.begin):
        if run.namespaceURI != W or run.localName != "r":
            continue
        if inner.begin <= index <= inner.end:
            if inner.separator < index < inner.end:
                _instruction_to_text(run)
            continue
        for item in elements(run, W):
            if item.localName == "fldChar" or item in entry.code_nodes:
                run.removeChild(item)
        _clean_run(paragraph, run)
    if not re.search(r"\\h\b", inner.code, re.I):
        command_node = inner.code_nodes[0]
        command_node.appendChild(paragraph.ownerDocument.createTextNode(" \\h "))


def reference_inventory(word_parts):
    result = {}
    for part, doc in word_parts:
        for ordinal, paragraph in enumerate(doc.getElementsByTagNameNS(W, "p"), 1):
            for entry in fields(paragraph):
                match = REFERENCE.match(entry.code)
                if match:
                    result.setdefault(match.group(1).lower(), []).append({
                        "part": part, "paragraph": ordinal,
                        "display": displayed(entry.children[0]) if entry.children else None})
    return result


def migrate(package, word_parts, paragraphs):
    selected = set(paragraphs)
    targets, all_numbers = set(), 0
    for _, doc in word_parts:
        for paragraph in doc.getElementsByTagNameNS(W, "p"):
            items = [entry for entry in fields(paragraph) if NUMBER.match(entry.code)]
            all_numbers += len(items)
            if paragraph in selected:
                info = number_info(paragraph)
                if info and "error" in info:
                    raise ValueError(info["error"])
                if info and info["bookmark"]:
                    targets.add(info["bookmark"].lower())
    migrated_numbers = migrated_refs = migrated_boundaries = 0
    full = bool(selected) and all_numbers == sum(bool(number_info(p)) for p in selected)
    for part, doc in word_parts:
        for paragraph in doc.getElementsByTagNameNS(W, "p"):
            for entry in reversed(fields(paragraph)):
                if NUMBER.match(entry.code) and paragraph in selected:
                    _unwrap(entry)
                    migrated_numbers += 1
                elif full and all_numbers and BOUNDARY.match(entry.code):
                    _unwrap(entry, boundary=True)
                    migrated_boundaries += 1
                elif (match := REFERENCE.match(entry.code)) and match.group(1).lower() in targets:
                    _migrate_ref(entry)
                    migrated_refs += 1
                else:
                    continue
                package.modified.add(part)
    return {"numbers": migrated_numbers, "references": migrated_refs, "boundaries": migrated_boundaries,
            "bookmarks": sorted(targets)}




def migrated_state(word_parts, number_places, reference_targets):
    numbers, references = {}, {}
    for part, doc in word_parts:
        for pos, paragraph in enumerate(doc.getElementsByTagNameNS(W, "p"), 1):
            place = (part, pos)
            entries = fields(paragraph)
            if place in number_places:
                old = number_info(paragraph)
                if old:
                    numbers[place] = old["display"]
                else:
                    nodes = elements(paragraph)
                    increment = next((entry for entry in entries if re.match(r"\s*SEQ\s+MTEqn\b", entry.code, re.I)
                                      and re.search(r"\\h\b", entry.code, re.I)), None)
                    if increment is None or increment.end < 0:
                        raise ValueError(f"Missing Word sequence at {part} paragraph {pos}")
                    counters = [entry for entry in entries if entry.begin > increment.end and SEQ.match(entry.code)]
                    if not counters or any(entry.separator is None for entry in counters):
                        raise ValueError(f"Missing visible Word number at {part} paragraph {pos}")
                    covered = {i for entry in counters for i in range(entry.begin, entry.end + 1)}
                    pieces = [(entry.begin, displayed(entry)) for entry in counters]
                    pieces.extend((i, "".join(map(text, elements(nodes[i], W, "t"))))
                                  for i in range(increment.end + 1, len(nodes)) if i not in covered)
                    numbers[place] = "".join(value for _, value in sorted(pieces)).strip()
            for entry in entries:
                match = REF.match(entry.code)
                if not match or match.group(1).lower() not in reference_targets:
                    continue
                if not re.search(r"\\h\b", entry.code, re.I):
                    raise ValueError("A migrated reference lost its bookmark hyperlink")
                references.setdefault(match.group(1).lower(), []).append(displayed(entry))
    return numbers, references
