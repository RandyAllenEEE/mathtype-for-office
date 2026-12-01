"""Shared equation content validation and character-format conversion."""
from __future__ import annotations

import re
import unicodedata
from xml.etree import ElementTree as ET

MATHML = "http://www.w3.org/1998/Math/MathML"
OMML = "http://schemas.openxmlformats.org/officeDocument/2006/math"
VARIANTS = {"normal": (False, False), "italic": (True, False),
            "bold": (False, True), "bold-italic": (True, True)}
LATEX = re.compile(
    r"(?<!\\)(?:\$\$(?P<block>[^$\r\n]+?)\$\$|\\\[(?P<bracket>.+?)\\\]|"
    r"\\\((?P<paren>.+?)\\\)|(?<!\$)\$(?!\$)(?P<inline>(?:\\\$|[^$\r\n])+?)\$(?!\$))"
)
MARKER = re.compile(r"\{\{MATH:[A-Za-z0-9_.-]+\}\}")
RAW_TEX = re.compile(r"^(?:\\[A-Za-z]+|[A-Za-z][A-Za-z0-9]*\s*[_^](?:\{|[A-Za-z0-9]))")
STYLE_ELEMENTS = {"math", "mrow", "mstyle", "mphantom", "mpadded", "semantics",
                  "mi", "mn", "mo", "mtext", "mspace", "msub", "msup", "mfenced"}


def latex_spans(value):
    for match in LATEX.finditer(value):
        tex = match[match.lastgroup].strip()
        if tex:
            yield match.start(), match.end(), tex, match.lastgroup in ("block", "bracket")
    for match in MARKER.finditer(value):
        yield match.start(), match.end(), None, False


def standalone_tex(value):
    return (bool(RAW_TEX.match(value)) and len(value.splitlines()) == 1
            and value.count("{") == value.count("}") and not value.endswith("\\"))


def parse_mathml(value):
    if not isinstance(value, str) or re.search(r"<!\s*(?:DOCTYPE|ENTITY)", value, re.I):
        raise ValueError("Expected a standalone Presentation MathML document")
    root = ET.fromstring(value)
    if root.tag != f"{{{MATHML}}}math":
        raise ValueError("MathType translator did not emit a MathML root")
    if "\ufffd" in "".join(root.itertext()):
        raise ValueError("MathType translation contains an unmapped character")
    return root


def formatted_runs(mathml):
    """Return normal Unicode characters with explicit style and script position."""
    runs = []
    def add(value, script, variant):
        if not value:
            return
        if any(unicodedata.category(char) in ("Cc", "Cs") for char in value):
            raise ValueError("A control character is not representable as formula text")
        italic, bold = VARIANTS[variant]
        run = {"text": value, "script": script, "italic": italic, "bold": bold}
        if runs and all(runs[-1][key] == run[key] for key in ("script", "italic", "bold")):
            runs[-1]["text"] += value
        else:
            runs.append(run)

    def walk(node, script="baseline", inherited=None):
        if not node.tag.startswith("{" + MATHML + "}"):
            raise ValueError("Unexpected namespace in Presentation MathML")
        tag = node.tag.rsplit("}", 1)[-1]
        if tag not in STYLE_ELEMENTS or tag in ("mphantom", "mpadded"):
            raise ValueError(f"{tag} cannot be represented faithfully as formatted text")
        variant = node.get("mathvariant", inherited)
        if variant and variant not in VARIANTS:
            raise ValueError(f"Unsupported text mathvariant {variant}")
        children = list(node)
        if tag in ("mi", "mn", "mo", "mtext"):
            if children:
                raise ValueError("Unsupported compound MathML token")
            value = node.text or ""
            if tag == "mo":
                value = value.replace("\u2061", "").replace("\u2062", "").replace("\u2063", "")
            default = "italic" if tag == "mi" and len(value) == 1 else "normal"
            add(value, script, variant or default)
        elif tag == "mspace":
            width = node.get("width", "")
            if width.startswith("-") or node.get("linebreak") in ("newline", "indentingnewline"):
                raise ValueError("Negative space or line break cannot be preserved in formatted text")
            if width and not re.fullmatch(r"0+(?:\.0+)?(?:em|ex|pt|px|mu|%)?", width):
                add(" ", script, "normal")
        elif tag in ("msub", "msup"):
            if script != "baseline" or len(children) != 2 or any(
                    child.tag.rsplit("}", 1)[-1] in ("msub", "msup") for child in children[0].iter()):
                raise ValueError("Nested or simultaneous scripts require an equation object")
            walk(children[0], script, variant)
            walk(children[1], "subscript" if tag == "msub" else "superscript", variant)
        elif tag == "mfenced":
            add(node.get("open", "("), script, "normal")
            separators = "".join(node.get("separators", ",").split())
            for index, child in enumerate(children):
                if index and separators:
                    add(separators[min(index - 1, len(separators) - 1)], script, "normal")
                walk(child, script, variant)
            add(node.get("close", ")"), script, "normal")
        elif tag == "semantics":
            if not children:
                raise ValueError("MathML semantics has no presentation content")
            walk(children[0], script, variant)
        else:
            for child in children:
                walk(child, script, variant)

    walk(parse_mathml(mathml))
    if not runs or not "".join(r["text"] for r in runs).strip():
        raise ValueError("No editable characters were produced")
    return runs


def verified_omml(mathml, omml):
    """Catch missing structures and accidental blank Office transforms."""
    source = parse_mathml(mathml)
    output = ET.fromstring(omml)
    if output.tag not in {f"{{{OMML}}}oMath", f"{{{OMML}}}oMathPara"}:
        raise ValueError("Office stylesheet did not produce an equation")
    if not any(node.text for node in output.iter(f"{{{OMML}}}t")):
        raise ValueError("Office stylesheet produced an empty equation")
    structures = {"mfrac": "f", "msqrt": "rad", "mroot": "rad", "msub": "sSub",
                  "msup": "sSup", "msubsup": "sSubSup", "mtable": "m"}
    counts = {}
    for node in source.iter():
        name = node.tag.rsplit("}", 1)[-1]
        if name in ("mmultiscripts", "maction", "mlabeledtr", "mstack", "mlongdiv"):
            raise ValueError(f"OMML conversion has no verified mapping for {name}")
        if name in structures:
            result_name = structures[name]
            counts[result_name] = counts.get(result_name, 0) + 1
    for name, count in counts.items():
        alternatives = {"sSub": ("sSub", "limLow", "nary"),
                        "sSup": ("sSup", "limUpp", "nary"), "sSubSup": ("sSubSup", "nary")}
        actual = sum(len(list(output.iter(f"{{{OMML}}}{tag}"))) for tag in alternatives.get(name, (name,)))
        if actual < count:
            raise ValueError(f"Office stylesheet did not preserve all {name} structures")
    return omml
