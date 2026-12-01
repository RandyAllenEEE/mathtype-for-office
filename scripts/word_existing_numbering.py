"""Plan and apply native numbering to selected, already embedded Word equations."""
from __future__ import annotations

from collections import Counter
from contextlib import contextmanager
from hashlib import sha256 as hash_bytes
from io import BytesIO
import json
import os
from pathlib import Path
import re
import tempfile
import uuid
import zipfile

from equation_hosts import Candidate, _run_with, _set_word_run_text, _word_text_runs, discover, replace_word_latex, word_parts
from equation_package import M, W, XML, Package, element, elements, ensure_prefix, text
from office_equations import ConversionFailure, _bridge, _omml_signatures, _selection, _source, sha256
from word_equation_fields import NUMBER, REF, REFERENCE, bookmarks, displayed, fields


MAIN = "word/document.xml"
NATIVE_SEQUENCE = re.compile(r"^\s*SEQ\s+MT(Eqn|Chap|Sec)\b", re.I)
SEQUENCE_KEYS = {"eqn": "E", "chap": "C", "sec": "S"}
TOKEN = re.compile(r"#([CSE])([1IiAa])")
RESET = re.compile(r"\\r(?:\s+(\d+))?(?=\s|$)", re.I)
CURRENT = re.compile(r"\\c\b", re.I)


def _problem(message, **location):
    raise ConversionFailure(message, status="needs_confirmation", items=[location] if location else None)


def _format(value, style):
    if style == "1" or value == 0:
        return str(value)
    if style.upper() == "A":
        prefix, suffix = divmod(value - 1, 26)
        result = chr(65 + suffix) * (prefix + 1)  # Word SEQ ALPHABETIC uses AA, BB, ...
    else:
        pieces = []
        for count, symbol in ((1000, "M"), (900, "CM"), (500, "D"), (400, "CD"), (100, "C"), (90, "XC"),
                              (50, "L"), (40, "XL"), (10, "X"), (9, "IX"), (5, "V"), (4, "IV"), (1, "I")):
            repetitions, value = divmod(value, count)
            pieces.append(symbol * repetitions)
        result = "".join(pieces)
    return result.lower() if style.islower() else result


def _number_text(pattern, counters):
    return TOKEN.sub(lambda m: _format(counters[m[1]], m[2]), pattern)


def _sequence(code):
    match = NATIVE_SEQUENCE.match(code)
    if match:
        return SEQUENCE_KEYS[match[1].lower()]


def _sequence_token(code):
    key = _sequence(code)
    if not key or not CURRENT.search(code):
        return ""
    style = re.search(r"\\\*\s+(ROMAN|ALPHABETIC)\b", code, re.I)
    suffix = "1"
    if style:
        suffix = "I" if style[1].lower() == "roman" else "A"
        if style[1].islower():
            suffix = suffix.lower()
    return "#" + key + suffix


def _number_field(entry):
    runs = elements(entry.paragraph)
    nested = {child.begin: child for child in entry.children}
    covered = {i for child in entry.children for i in range(child.begin, child.end + 1)}
    stop = entry.separator if entry.separator is not None else entry.end
    pattern = []
    for index in range(entry.begin + 1, stop):
        run = runs[index]
        if index in covered:
            child = nested.get(index)
            if child and (token := _sequence_token(child.code)):
                pattern.append(token)
        elif run.localName == "fldSimple":
            token = _sequence_token(run.getAttributeNS(W, "instr"))
            if not token:
                _problem("Unsupported nested field in a MathType number")
            pattern.append(token)
        else:
            pattern.extend(text(n) for n in elements(run, W, "instrText"))
    native_format = re.sub(r"\\\*\s+MERGEFORMAT\b", "", NUMBER.sub("", "".join(pattern)), flags=re.I).strip()
    names = bookmarks(runs[entry.begin:entry.end + 1])
    if len(names) > 1:
        _problem("More than one equation bookmark in one native number")
    cached = re.sub(r"\\\*\s+MERGEFORMAT\b", "", displayed(entry), flags=re.I).strip()
    return {"format": native_format, "display": cached, "bookmark": next(iter(names), None)}


def _all_paragraphs(package):
    return list(package.document(MAIN).getElementsByTagNameNS(W, "p"))


def _native_state(package):
    numbers, events, refs = {}, {}, []
    for part, document in word_parts(package):
        for index, paragraph in enumerate(document.getElementsByTagNameNS(W, "p"), 1):
            for entry in fields(paragraph):
                if NUMBER.match(entry.code):
                    if entry.end < 0 or (part, index) in numbers:
                        _problem("Multiple or incomplete native numbers in one paragraph", part=part, paragraph=index)
                    numbers[part, index] = _number_field(entry)
                match = REFERENCE.match(entry.code)
                if match:
                    linked = [child for child in entry.children if REF.match(child.code)]
                    if len(linked) != 1 or REF.match(linked[0].code)[1].lower() != match[1].lower():
                        _problem("Native reference field has inconsistent destinations", part=part, paragraph=index)
                    refs.append({"part": part, "paragraph": index, "bookmark": match[1].lower(),
                                 "display": displayed(linked[0])})
                if part == MAIN:
                    for item in (entry, *entry.children):
                        if _sequence(item.code) and not CURRENT.search(item.code):
                            events.setdefault(index, []).append((item.begin, item.code))
            if part == MAIN:
                for offset, node in enumerate(elements(paragraph)):
                    if node.localName == "fldSimple":
                        code = node.getAttributeNS(W, "instr")
                        if _sequence(code) and not CURRENT.search(code):
                            events.setdefault(index, []).append((offset, code))
    return numbers, events, refs


def _stored_format(package):
    if "docProps/custom.xml" in package.names:
        for prop in elements(package.document("docProps/custom.xml").documentElement):
            if prop.getAttribute("name").lower() == "mtequationnumber2":
                return "".join(map(text, elements(prop))).strip()
    return None


def _valid_format(value):
    return (isinstance(value, str) and 0 < len(value) <= 100 and
            len(re.findall(r"#E[1IiAa]", value)) == 1 and
            not re.search(r"[#{}\x00-\x1f]", TOKEN.sub("", value)))


def _options(request, package, template, numbers, added):
    options = request.get("word_options", {})
    pattern = options.get("number_format", "auto")
    boundaries = options.get("boundaries", [])
    if not added:
        if options:
            raise ValueError("Numbering options require at least one new right number")
        return None, []
    existing = {number["format"] for number in numbers.values()}
    stored = _stored_format(package)
    inherited = existing or ({stored} if stored else set())
    if not inherited and template:
        inherited = {number["format"] for number in _native_state(template)[0].values()}
        if found := _stored_format(template):
            inherited.add(found)
    elif stored:
        inherited.add(stored)
    if pattern == "auto":
        if len(inherited) != 1 or not _valid_format(next(iter(inherited))):
            _problem("Confirm the native format, start and reset rules before adding numbers",
                     candidate_formats=sorted(inherited), examples=["(#E1)", "(#C1-#E1)", "(#S1.#E1)", "(#C1.#S1.#E1)"])
        pattern = next(iter(inherited))
    if not _valid_format(pattern):
        raise ValueError("Invalid native MathType number_format")
    seen = set()
    for boundary in boundaries:
        anchor = boundary.get("before_equation")
        if anchor not in added or anchor in seen:
            raise ValueError("Every boundary needs a distinct selected formula in before_equation")
        seen.add(anchor)
    return pattern, boundaries


def _reference_ranges(request, paragraphs):
    result = []
    for ref in request.get("references", []):
        ordinal, needle = ref["paragraph"], ref["text"]
        if ordinal > len(paragraphs):
            raise ValueError(f"Unknown reference paragraph {ordinal}")
        paragraph = paragraphs[ordinal - 1]
        if paragraph.parentNode.localName not in ("body", "tc"):
            _problem("The reference location is in an unsupported Word container", paragraph=ordinal)
        matches = []
        for group, series in enumerate(_word_text_runs(paragraph)):
            content = "".join(value for _, value in series)
            matches.extend((group, series, m.start(), m.end(), content)
                           for m in re.finditer(re.escape(needle), content))
        occurrence = ref.get("occurrence")
        if (occurrence is None and len(matches) != 1) or not matches or (occurrence or 1) > len(matches):
            _problem("Confirm the exact occurrence of the reference text", paragraph=ordinal, text=needle,
                     occurrences=len(matches))
        group, series, start, end, context = matches[(occurrence or 1) - 1]
        placement = ref.get("placement", "replace")
        if placement == "before":
            end = start
        elif placement == "after":
            start = end
        if any(row["paragraph"] == ordinal and row["group"] == group
               and max(row["start"], start) <= min(row["end"], end)
               for row, _ in result):
            _problem("The selected references overlap or touch the same insertion point", paragraph=ordinal)
        row = {"paragraph": ordinal, "group": group, "start": start, "end": end, "target": ref["target"]["id"],
               "context": context[max(0, start - 55):end + 55], "placement": placement}
        result.append((row, Candidate(row, paragraph, paragraph, (series, start, end), MAIN)))
    return result


def _prepare(request, package, template):
    paragraphs = _all_paragraphs(package)
    candidates = discover(package, "word")
    selections = {selection["id"]: selection for selection in request.get("numbers", [])}
    for ref in request.get("references", []):
        target = ref["target"]
        if target["id"] in selections and selections[target["id"]] != target:
            raise ValueError("Conflicting checksums for the same target")
        selections[target["id"]] = target
    chosen = {item.info["id"]: item for item in _selection(package, "word", list(selections.values()),
                                                           candidates=candidates)}
    additions = {item["id"] for item in request.get("numbers", [])}
    existing, events, existing_refs = _native_state(package)
    counts = Counter((c.package_part, c.info.get("paragraph")) for c in candidates if c.info["kind"] == "mathtype")
    by_paragraph = {}
    for identifier, item in chosen.items():
        info = item.info
        key = item.package_part, info["paragraph"]
        if (info["kind"] != "mathtype" or item.package_part != MAIN or counts[key] != 1
                or info.get("unsupported_location") or item.paragraph.parentNode.localName != "body"
                or item.paragraph.getElementsByTagNameNS(M, "oMath")):
            _problem("Select a single existing MathType object in a main-body paragraph", id=identifier)
        if identifier in additions and (key in existing or info["layout"] != "display"
                or item.paragraph.getElementsByTagNameNS(W, "drawing")
                or item.paragraph.getElementsByTagNameNS(W, "br")
                or item.paragraph.getElementsByTagNameNS(W, "fldSimple")
                or fields(item.paragraph)):
            _problem("Only an unnumbered standalone formula is eligible for a new right number", id=identifier)
        if identifier not in additions and key not in existing:
            _problem("The reference target has no native MathType number", id=identifier)
        by_paragraph[info["paragraph"]] = identifier

    pattern, boundaries = _options(request, package, template, existing, additions)
    boundary_by_id = {entry["before_equation"]: entry for entry in boundaries}
    counters = {"C": 1, "S": 1, "E": 0}
    initialized = set()
    predicted, new_numbers, impacts, impact_by_bookmark = [], [], [], {}
    for ordinal in range(1, len(paragraphs) + 1):
        current = existing.get((MAIN, ordinal))
        identifier = by_paragraph.get(ordinal)
        for _, code in sorted(events.get(ordinal, [])):
            key = _sequence(code)
            reset = RESET.search(code)
            if reset:
                initialized.add(key)
                counters[key] = int(reset[1] or 0)
            else:
                counters[key] += 1
        if identifier in additions:
            if boundary := boundary_by_id.get(identifier):
                if "chapter" in boundary:
                    counters["C"] = boundary["chapter"]
                    counters["S"] = boundary.get("section", 1)
                    initialized.update(("C", "S"))
                else:
                    counters["S"] = boundary["section"]
                    initialized.add("S")
                counters["E"] = boundary.get("equation_start", 1) - 1
            for key, _ in TOKEN.findall(pattern):
                if key in "CS" and key not in initialized:
                    _problem("Confirm the MathType chapter/section boundaries before adding this number",
                             id=identifier, paragraph=ordinal, format=pattern)
            counters["E"] += 1
            new = {"id": identifier, "paragraph": ordinal, "display": _number_text(pattern, counters)}
            new_numbers.append(new)
            predicted.append({**new, "bookmark": None, "format": pattern})
        if current:
            if additions and not _valid_format(current["format"]):
                _problem("Cannot predict an existing native number's format safely", paragraph=ordinal)
            after = _number_text(current["format"], counters) if additions else current["display"]
            predicted.append({"id": identifier, "paragraph": ordinal, "bookmark": current["bookmark"],
                              "format": current["format"], "display": after})
            if after != current["display"]:
                bookmark = (current["bookmark"] or "").lower()
                impacts.append({"paragraph": ordinal, "before": current["display"], "after": after,
                                "bookmark": current["bookmark"]})
                if bookmark:
                    impact_by_bookmark[bookmark] = after
    refs = _reference_ranges(request, paragraphs)
    target_values = {row["id"]: row["display"] for row in predicted if row["id"]}
    for row, _ in refs:
        row["display"] = target_values[row["target"]]
    report = {"number_format": pattern, "boundaries": boundaries, "numbers": new_numbers,
              "references": [row for row, _ in refs], "affected_existing_numbers": impacts,
              "affected_existing_references": [
                  {"part": row["part"], "paragraph": row["paragraph"], "bookmark": row["bookmark"],
                   "before": row["display"], "after": impact_by_bookmark[row["bookmark"]]}
                  for row in existing_refs if row["bookmark"] in impact_by_bookmark]}
    return report, chosen, refs, predicted, existing, existing_refs


def _stage(package, chosen, refs, path):
    doc = package.document(MAIN)
    ensure_prefix(doc, W)
    key = uuid.uuid4().hex[:12]
    used_ids = [int(mark.getAttributeNS(W, "id")) for mark in doc.getElementsByTagNameNS(W, "bookmarkStart")]
    first_id = max(used_ids, default=-1) + 1
    anchors = {}
    for index, (identifier, item) in enumerate(chosen.items()):
        name = f"_MTExisting{key}{index}"
        mark_id = str(first_id + index)
        run = item.node.parentNode
        item.paragraph.insertBefore(element(doc, W, "bookmarkStart", {(W, "id"): mark_id, (W, "name"): name}), run)
        item.paragraph.insertBefore(element(doc, W, "bookmarkEnd", {(W, "id"): mark_id}), run.nextSibling)
        anchors[identifier] = name
    markers = []
    for index, (row, _) in enumerate(refs):
        markers.append({"marker": f"{{{{EQREF:{key}{index}}}}}", "target": row["target"]})
    order = sorted(range(len(refs)), key=lambda i: (refs[i][0]["paragraph"], refs[i][0]["group"], refs[i][0]["start"]),
                   reverse=True)
    for index in order:
        row, item = refs[index]
        marker = element(doc, W, "t", {(XML, "space"): "preserve"}, markers[index]["marker"])
        if row["start"] < row["end"]:
            replace_word_latex(item, marker)
        else:
            offset = row["start"]
            for run, original in item.word_span[0]:
                if offset <= len(original):
                    actual = "".join(text(n) for n in elements(run, W, "t"))
                    marker_run = _run_with(run, marker)
                    suffix = _run_with(run)
                    _set_word_run_text(suffix, actual[offset:])
                    _set_word_run_text(run, actual[:offset])
                    item.paragraph.insertBefore(marker_run, run.nextSibling)
                    item.paragraph.insertBefore(suffix, marker_run.nextSibling)
                    break
                offset -= len(original)
    package.modified.add(MAIN)
    package.write(path)
    return anchors, markers


def _bodies(package):
    return [(c.package_part, c.info.get("native_sha256"), c.info.get("native_data_valid"))
            for c in discover(package, "word") if c.info["kind"] == "mathtype"]


def _verify(saved, report, predicted, existing, existing_refs, original_bodies, original_omml):
    actual, _, refs = _native_state(saved)
    after_main = [row for (part, _), row in actual.items() if part == MAIN]
    if len(after_main) != len(predicted):
        raise ValueError("Saved main-body native number count differs from the approved plan")
    by_id = {}
    old_values = {row["bookmark"].lower(): row["after"]
                  for row in report["affected_existing_numbers"] if row["bookmark"]}
    for expected, observed in zip(predicted, after_main):
        if (observed["display"], observed["format"]) != (expected["display"], expected["format"]) or (
                expected["bookmark"] and observed["bookmark"] != expected["bookmark"]):
            raise ValueError(f"Saved native number differs at source paragraph {expected['paragraph']}: "
                             f"expected {expected['display']!r} in {expected['format']!r}, "
                             f"found {observed['display']!r} in {observed['format']!r}")
        if expected["id"]:
            by_id[expected["id"]] = observed
    if {k: v for k, v in existing.items() if k[0] != MAIN} != {k: v for k, v in actual.items() if k[0] != MAIN}:
        raise ValueError("Number fields outside the main body unexpectedly changed")
    expected_refs = Counter()
    for row in existing_refs:
        bookmark = row["bookmark"]
        expected_refs[bookmark, old_values.get(bookmark, row["display"])] += 1
    for approved in report["references"]:
        target = by_id[approved["target"]]
        if not target["bookmark"]:
            raise ValueError(f"Saved reference target has no native bookmark: {approved['target']}")
        expected_refs[target["bookmark"].lower(), target["display"]] += 1
    actual_refs = Counter((row["bookmark"], row["display"]) for row in refs)
    if actual_refs != expected_refs:
        missing = list((expected_refs - actual_refs).elements())
        unexpected = list((actual_refs - expected_refs).elements())
        raise ValueError(f"Saved native references differ from the approved plan. Missing {missing!r}; "
                         f"unexpected {unexpected!r}.")
    if _bodies(saved) != original_bodies or _omml_signatures(saved) != original_omml:
        raise ValueError("A saved formula body changed")


def execute(request):
    source, host = _source(request["input_path"])
    if host != "word" or sha256(source) != request["source_sha256"]:
        raise ValueError("Pass the DOCX and its current source SHA-256 from a fresh scan")
    template_path = Path(request["template_path"]) if request.get("template_path") else None
    template_bytes = template_path.read_bytes() if template_path else None
    with zipfile.ZipFile(source) as archive, _template_archive(template_bytes) as template:
        package = Package(archive)
        report, chosen, refs, predicted, existing, existing_refs = _prepare(request, package, template)
        identity = {k: v for k, v in request.items() if k not in ("mode", "output_path", "approved_plan_sha256")}
        identity["template_sha256"] = hash_bytes(template_bytes).hexdigest() if template_bytes else None
        digest = hash_bytes(json.dumps([identity, report], sort_keys=True).encode()).hexdigest()
        if sha256(source) != request["source_sha256"]:
            raise ValueError("The source changed during the preview")
        if request["mode"] == "preview":
            return {"ok": True, "status": "ready", "plan_sha256": digest, **report}
        if request["approved_plan_sha256"] != digest:
            raise ValueError("The approved plan no longer matches the source, template or requested edits. Preview again.")
        output = Path(request["output_path"]).resolve()
        if output.suffix.lower() != ".docx" or output == source or output.exists():
            raise ValueError("Choose a new, distinct DOCX output path")
        original_bodies, original_omml = _bodies(package), _omml_signatures(package)
        output.parent.mkdir(parents=True, exist_ok=True)
        with tempfile.TemporaryDirectory(prefix=".mathtype-numbering-", dir=output.parent) as temp:
            directory = Path(temp)
            working, staged = directory / "working.docx", directory / "saved.docx"
            anchors, markers = _stage(package, chosen, refs, working)
            result = _bridge("apply-existing-word-numbering", directory, {
                "anchors": anchors, "numbers": [row["id"] for row in report["numbers"]], "references": markers,
                "refresh_bookmarks": sorted({row["bookmark"] for row in report["affected_existing_references"]}),
                "word_options": {"number_format": report["number_format"] or "auto", "boundaries": report["boundaries"]},
            }, input_path=str(working), output_path=str(staged))
            with zipfile.ZipFile(staged) as written:
                _verify(Package(written), report, predicted, existing, existing_refs, original_bodies, original_omml)
            if sha256(source) != request["source_sha256"]:
                raise ValueError("The source changed during the write")
            if os.name == "nt":
                staged.rename(output)
            else:
                os.link(staged, output)
    return {"ok": True, "status": "completed", "output_path": str(output), "output_sha256": sha256(output),
            "native_reopen": result["native_reopen"], "formula_bodies_checked": result["formula_bodies_checked"],
            "visual_review": "pending", **report}


@contextmanager
def _template_archive(data):
    if data is None:
        yield None
    else:
        with zipfile.ZipFile(BytesIO(data)) as archive:
            yield Package(archive)
