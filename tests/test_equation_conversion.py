"""Regression coverage for selected, package-preserving equation conversion."""
import json
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path
from unittest.mock import patch

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))

from equation_content import formatted_runs, verified_omml
from equation_hosts import discover, replace_word_latex
from equation_package import A, M, OLE, PPT, R, REL, W, Package, element, elements
from mcp_office_tasks import call_tool
from office_equations import scan
from test_office_tasks import drawing, equation_storage

TYPE_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
MML = "http://www.w3.org/1998/Math/MathML"
MATH = f'<math xmlns="{MML}"><msub><mi>i</mi><mi mathvariant="normal">g</mi></msub></math>'
NATIVE = f'<m:oMath xmlns:m="{M}"><m:r><m:t>x</m:t></m:r></m:oMath>'


def word_source(path, body, extra=None):
    doc = f'<w:document xmlns:w="{W}" xmlns:m="{M}" xmlns:o="{OLE}" xmlns:r="{R}"><w:body>{body}</w:body></w:document>'
    with zipfile.ZipFile(path, "w") as package:
        package.writestr("word/document.xml", doc)
        package.writestr("[Content_Types].xml", f'<Types xmlns="{TYPE_NS}"/>')
        if extra is not None:
            package.writestr("word/embeddings/ole.bin", extra)
            package.writestr("word/_rels/document.xml.rels",
                             f'<Relationships xmlns="{REL}"><Relationship Id="rId1" Type="{R}/oleObject" '
                             'Target="embeddings/ole.bin"/></Relationships>')


def word_ole(rid="rId1"):
    return f'<w:r><w:object><o:OLEObject ProgID="Equation.DSMT4" Type="Embed" r:id="{rid}"/></w:object></w:r>'


class EquationConversionTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.work = Path(self.temp.name)

    def test_formatted_runs_keep_position_and_explicit_upright_style(self):
        self.assertEqual(formatted_runs(MATH), [
            {"text": "i", "script": "baseline", "italic": True, "bold": False},
            {"text": "g", "script": "subscript", "italic": False, "bold": False},
        ])
        for structural in ("mfrac", "msubsup", "mtable"):
            with self.assertRaisesRegex(ValueError, structural):
                formatted_runs(f'<math xmlns="{MML}"><{structural}/></math>')
        with self.assertRaisesRegex(ValueError, "sSub"):
            verified_omml(MATH, NATIVE)

    def test_scan_uses_document_locators_and_ignores_word_field_results(self):
        source = self.work / "source.docx"
        field = ('<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> REF label </w:instrText></w:r>'
                 '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>$a$</w:t></w:r>'
                 '<w:r><w:fldChar w:fldCharType="end"/></w:r>')
        word_source(source, '<w:p><w:r><w:t>Start $x</w:t></w:r><w:r><w:t>$ and $y$.</w:t></w:r>'
                    + field + '</w:p>')
        with zipfile.ZipFile(source) as archive:
            package = Package(archive)
            targets = discover(package, "word")
            self.assertEqual([item.info["tex"] for item in targets], ["x", "y"])
            for item in reversed(targets):
                anchor = element(item.node.ownerDocument, W, "object")
                replace_word_latex(item, anchor)
            body = package.document("word/document.xml").documentElement
            self.assertEqual(len(body.getElementsByTagNameNS(W, "object")), 2)
            self.assertEqual("".join(node.firstChild.nodeValue for node in body.getElementsByTagNameNS(W, "t")),
                             "Start  and .$a$")

    def test_grouped_visio_and_duplicate_word_native_hashes_resolve_independent_targets(self):
        source = self.work / "source.vsdx"
        drawing(source, equation_storage())
        inventory = scan(source)
        self.assertGreaterEqual(len(inventory["equations"]), 2)
        self.assertEqual(len({item["id"] for item in inventory["equations"]}), len(inventory["equations"]))
        self.assertTrue(any(len(item["shape_path"]) > 1 for item in inventory["equations"]))
        word = self.work / "duplicate.docx"
        word_source(word, "<w:p>" + word_ole() * 2 + "</w:p>", equation_storage())
        report = scan(word)
        self.assertEqual(len({x["native_sha256"] for x in report["equations"]}), 1)
        self.assertEqual(len({x["id"] for x in report["equations"]}), 2)

    def test_selected_replacement_retains_existing_omml_and_shared_asset(self):
        source, output = self.work / "source.docx", self.work / "out.docx"
        word_source(source, "<w:p>" + NATIVE + "</w:p><w:p>" + word_ole() + "</w:p><w:p>"
                    + word_ole() + "</w:p>", equation_storage())
        inventory = scan(source)
        choice = inventory["equations"][0]
        request = {"input_path": str(source), "output_path": str(output),
                   "source_sha256": inventory["source_sha256"],
                   "targets": [{k: choice[k] for k in ("id", "native_sha256")}], "target_format": "formatted_text"}

        def bridge(action, directory, manifest, **paths):
            if action == "translate-mtef":
                return {"items": [{"id": choice["id"], "mathml": MATH}]}
            self.assertEqual(action, "verify-equation-replacement")
            return {"ok": True}

        before = source.read_bytes()
        with patch("office_equations._bridge", side_effect=bridge):
            self.assertTrue(call_tool("replace_mathtype_equations", {**request, "dry_run": True})["ok"])
            self.assertFalse(output.exists())
            result = call_tool("replace_mathtype_equations", request)
        self.assertTrue(result["ok"], result)
        self.assertEqual(source.read_bytes(), before)
        with zipfile.ZipFile(output) as package:
            self.assertIn("word/embeddings/ole.bin", package.namelist())
            document = Package(package).document("word/document.xml")
            self.assertEqual(len(document.getElementsByTagNameNS(M, "oMath")), 1)
            self.assertEqual(len(document.getElementsByTagNameNS(OLE, "OLEObject")), 1)
            runs = document.getElementsByTagNameNS(W, "vertAlign")
            self.assertEqual([node.getAttributeNS(W, "val") for node in runs], ["baseline", "subscript"])
        chosen = {**request, "source_sha256": "0" * 64, "overwrite": True}
        self.assertFalse(call_tool("replace_mathtype_equations", chosen)["ok"])

    def test_complex_formula_does_not_publish_partial_batch(self):
        source, output = self.work / "source.docx", self.work / "out.docx"
        word_source(source, "<w:p>" + word_ole() + "</w:p><w:p>" + word_ole() + "</w:p>",
                    equation_storage())
        inventory = scan(source)
        targets = [{key: item[key] for key in ("id", "native_sha256")} for item in inventory["equations"]]
        math = f'<math xmlns="{MML}"><mfrac><mi>a</mi><mi>b</mi></mfrac></math>'
        with patch("office_equations._bridge", return_value={"items":[{"id": targets[0]["id"], "mathml": math}]}):
            result = call_tool("replace_mathtype_equations", {
                "input_path": str(source), "output_path": str(output), "source_sha256": inventory["source_sha256"],
                "targets": targets, "target_format": "formatted_text"})
        self.assertEqual(result["status"], "needs_confirmation", result)
        self.assertEqual([item["id"] for item in result["items"]], [item["id"] for item in targets])
        self.assertFalse(output.exists())


if __name__ == "__main__":
    unittest.main()
