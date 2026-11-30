from __future__ import annotations
import json
import shutil
import subprocess
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path
from unittest import mock

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))
import office_visual


class MathMLStructureTests(unittest.TestCase):
    @unittest.skipUnless(shutil.which("pwsh.exe") or shutil.which("pwsh"), "PowerShell is unavailable")
    def test_native_payload_hash_excludes_only_ole_wrapper(self):
        bridge = str(ROOT / "scripts/mathtype-word.ps1").replace("'", "''")
        fixture = str(ROOT / "tests/fixtures/mtef-translation.docx").replace("'", "''")
        script = f". '{bridge}' -Action probe -LoadOnly\n$fixture='{fixture}'\n" + r'''
$zip=[IO.Compression.ZipFile]::OpenRead($fixture)
try {
 $entry=@($zip.Entries|Where-Object {$_.FullName -match '^word/embeddings/.*\.bin$'})[0]
 $stream=$entry.Open();$buffer=[IO.MemoryStream]::new()
 try {$stream.CopyTo($buffer);$file=$buffer.ToArray()} finally {$stream.Dispose();$buffer.Dispose()}
} finally {$zip.Dispose()}
$extract=[MathTypeOleData].GetMethod('ReadCompoundStream',[Reflection.BindingFlags]'NonPublic,Static')
$native=[byte[]]$extract.Invoke($null,@($file,'Equation Native'))
$first=[MathTypeOleData]::InspectEquationNative($native)
$native[16]=$native[16] -bxor 1
$wrapper=[MathTypeOleData]::InspectEquationNative($native)
$native[31]=$native[31] -bxor 1
$payload=[MathTypeOleData]::InspectEquationNative($native)
$native[8]=0;$native[9]=0;$bad=$false
try {$null=[MathTypeOleData]::InspectEquationNative($native)} catch {$bad=$true}
@{wrapper=($first.NativeSha256 -eq $wrapper.NativeSha256)
 full_stream=($first.NativeStreamSha256 -ne $wrapper.NativeStreamSha256)
 content=($wrapper.NativeSha256 -ne $payload.NativeSha256);length_rejected=$bad}|ConvertTo-Json -Compress
'''
        completed = subprocess.run([shutil.which("pwsh.exe") or shutil.which("pwsh"), "-NoProfile", "-Command", script],
                                   capture_output=True, check=True, timeout=30)
        self.assertTrue(all(json.loads(completed.stdout).values()))

    @unittest.skipUnless(shutil.which("pwsh.exe") or shutil.which("pwsh"), "PowerShell is unavailable")
    def test_unqualified_native_is_reported_and_never_forced_silently(self):
        source = str(ROOT / "scripts/mathtype-native.ps1").replace("'", "''")
        script = f". '{source}'\n" + r'''
function Get-MathTypeNativeCapability { param($Application) return @{qualified=($Application -eq 'powerpoint');reason='not qualified'} }
function Write-Log {param($Level,$Message)}
$Backend='auto';$null=Select-MathTypeBackend 'powerpoint';$native=$script:BackendUsed
$null=Select-MathTypeBackend 'visio';$fallback=$script:BackendUsed;$reason=$script:BackendFallbackReason
$Backend='native';$refused=$false;try {$null=Select-MathTypeBackend 'visio'} catch {$refused=$true}
@{native=$native;fallback=$fallback;reason=$reason;refused=$refused}|ConvertTo-Json -Compress
'''
        completed = subprocess.run([shutil.which("pwsh.exe") or shutil.which("pwsh"), "-NoProfile", "-Command", script],
                                   capture_output=True, check=True, timeout=30)
        result = json.loads(completed.stdout)
        self.assertEqual(result, {"native": "native", "fallback": "word_bridge", "reason": "not qualified", "refused": True})

    @unittest.skipUnless(shutil.which("pwsh.exe") or shutil.which("pwsh"), "PowerShell is unavailable")
    def test_same_characters_different_templates_are_not_equal(self):
        source = str(ROOT / "scripts/MathTypeMathML.cs").replace("'", "''")
        script = f"Add-Type -Path '{source}'\n" + r'''
$fraction='<math><mfrac><mi>x</mi><mi>y</mi></mfrac></math>'
$power='<math><msup><mi>x</mi><mi>y</mi></msup></math>'
$sub='<math><msub><mi>x</mi><mi>y</mi></msub></math>'
$wrapped='<math xmlns="http://www.w3.org/1998/Math/MathML"><mstyle><mrow><mfrac><mrow><mi>x</mi></mrow><mi>y</mi></mfrac></mrow></mstyle></math>'
@{
 different=([MathTypeMathML]::Signature($fraction) -ne [MathTypeMathML]::Signature($power))
 scripts=([MathTypeMathML]::Signature($sub) -ne [MathTypeMathML]::Signature($power))
 wrapper=([MathTypeMathML]::Signature($fraction) -eq [MathTypeMathML]::Signature($wrapped))
 fences=([MathTypeMathML]::Signature('<math><mfenced><mi>x</mi></mfenced></math>') -eq [MathTypeMathML]::Signature('<math><mrow><mo>(</mo><mi>x</mi><mo>)</mo></mrow></math>'))
 token_split=([MathTypeMathML]::Signature('<math><mi>RMSE</mi></math>') -eq [MathTypeMathML]::Signature('<math><mi>R</mi><mi>M</mi><mi>S</mi><mi>E</mi></math>'))
 inferred_row=([MathTypeMathML]::Signature('<math><mtable><mtr><mtd><mi>a</mi><mo>+</mo><mi>b</mi></mtd></mtr></mtable></math>') -eq [MathTypeMathML]::Signature('<math><mtable><mtr><mtd><mrow><mi>a</mi><mo>+</mo><mi>b</mi></mrow></mtd></mtr></mtable></math>'))
} | ConvertTo-Json -Compress
'''
        completed = subprocess.run([shutil.which("pwsh.exe") or shutil.which("pwsh"), "-NoProfile", "-Command", script],
                                   capture_output=True, check=True, timeout=30)
        self.assertTrue(all(json.loads(completed.stdout).values()))


@unittest.skipUnless(office_visual.dependencies()["ok"], "Optional visual dependencies are unavailable")
class VisualEvidenceTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.directory = Path(self.temp.name)

    def image(self, name="formula.png"):
        from PIL import Image, ImageDraw, ImageFont
        image = Image.new("RGB", (360, 90), "white")
        draw = ImageDraw.Draw(image)
        font = ImageFont.load_default(size=30)
        draw.text((20, 18), "abcdef + 123", fill="black", font=font)
        path = self.directory / name
        image.save(path)
        return path

    def test_blank_and_invalid_physical_dimensions_fail(self):
        from PIL import Image
        path = self.directory / "blank.png"
        Image.new("RGB", (120, 40), "white").save(path)
        self.assertFalse(office_visual.inspect_image(path, 40, 20)["ok"])
        self.assertFalse(office_visual.inspect_image(path, float("nan"), 20)["ok"])

    def test_left_squeezed_formula_is_not_hidden_by_normalization(self):
        from PIL import Image
        reference = self.image()
        with Image.open(reference) as original:
            squeezed = original.resize((72, 90))
            canvas = Image.new("RGB", original.size, "white")
            canvas.paste(squeezed, (0, 0))
        actual = self.directory / "squeezed.png"
        canvas.save(actual)
        comparison = office_visual.compare_images(reference, actual, self.directory / "comparison.png")
        self.assertTrue(comparison["suspected_difference"])
        self.assertEqual(comparison["actual_size"], comparison["reference_size"])
        unchanged = office_visual.compare_images(reference, reference, self.directory / "same.png")
        self.assertFalse(unchanged["suspected_difference"])

    def test_clipping_and_displacement_are_reported(self):
        from PIL import Image
        reference = self.image()
        with Image.open(reference) as original:
            clipped = Image.new("RGB", original.size, "white")
            clipped.paste(original.crop((0, 0, 100, original.height)), (0, 0))
            shifted = Image.new("RGB", original.size, "white")
            shifted.paste(original, (70, 0))
        for name, image in (("clipped", clipped), ("shifted", shifted)):
            path = self.directory / (name + ".png")
            image.save(path)
            self.assertTrue(office_visual.compare_images(reference, path, self.directory / (name + "-diff.png"))["suspected_difference"])

    def prepare(self, missing=False):
        from PIL import Image
        document = self.directory / "test.pptx"
        with zipfile.ZipFile(document, "w") as package:
            package.writestr("[Content_Types].xml", "<Types/>")
        manifest = self.directory / "manifest.json"
        manifest.write_text(json.dumps({"equations": [{"id": "x", "tex": "x"}] + ([{"id": "y", "tex": "y"}] if missing else [])}))
        image = self.image()
        def fake_export(action, arguments):
            output = Path(arguments["output_path"])
            formula, page = output / "x.png", output / "page.png"
            shutil.copyfile(image, formula); shutil.copyfile(image, page)
            return {"ok": True, "source_sha256": office_visual.sha256(document), "application": "powerpoint",
                    "pages": [{"page": 1, "path": str(page)}],
                    "equations": [{"id": "x", "path": str(formula), "width_points": 86.4, "height_points": 21.6, "embedded": True}]}
        return office_visual.preview(str(document), str(self.directory / "review"), fake_export, str(manifest))

    def test_native_parts_are_bound_by_relationships_even_when_tex_is_identical(self):
        relation = office_visual.RELATIONSHIP_ID[1:].split("}")[0]
        for application, part in (("word", "word/document.xml"), ("ppt", "ppt/slides/slide1.xml"), ("visio", "visio/pages/page1.xml")):
            if application == "word":
                body = ''.join(f'<shape id="s{i}" alt="MathType equation: {name}"/><OLEObject ProgID="Equation.DSMT4" ShapeID="s{i}" r:id="r{i}"/>'
                               for i, name in enumerate(("first", "second"), 1))
            elif application == "ppt":
                # Two AlternateContent branches can refer to the very same saved equation.
                body = ''.join(f'<graphicFrame><cNvPr name="MathType_{name}"/><oleObj progId="Equation.DSMT4" r:id="r{i}"/><oleObj progId="Equation.DSMT4" r:id="r{i}"/></graphicFrame>'
                               for i, name in enumerate(("first", "second"), 1))
            else:
                body = ''.join(f'<Shape NameU="MathType_{name}"><ForeignData ForeignType="Object"><Rel r:id="r{i}"/></ForeignData></Shape>'
                               for i, name in enumerate(("first", "second"), 1))
            part_path = Path(part)
            rel_path = part_path.parent / "_rels" / (part_path.name + ".rels")
            target = "embeddings/" if application == "word" else "../embeddings/"
            relationships = '<Relationships>' + ''.join(f'<Relationship Id="r{i}" Target="{target}e{i}.bin"/>' for i in (1, 2)) + '</Relationships>'
            document = self.directory / (application + ".zip")
            with zipfile.ZipFile(document, "w") as package:
                package.writestr(part, f'<root xmlns:r="{relation}">{body}</root>')
                package.writestr(rel_path.as_posix(), relationships)
            records = [{"entry": f"{application}/embeddings/e{i}.bin", "tex": "x", "native_sha256": f"different-payload-{i}"} for i in (1, 2)]
            equations = [{"id": name, "expected_tex": "x"} for name in ("first", "second")]
            self.assertEqual(office_visual.bind_native_evidence(document, equations, records, True), [])
            self.assertEqual([item["native_sha256"] for item in equations], ["different-payload-1", "different-payload-2"])
            equations[0]["expected_tex"] = "y"
            self.assertIn("first", office_visual.bind_native_evidence(document, equations, records, True)[0])
            with zipfile.ZipFile(document, "w") as package:
                package.writestr(part, f'<root xmlns:r="{relation}">{body.replace("second", "first")}</root>')
                package.writestr(rel_path.as_posix(), relationships)
            self.assertTrue(office_visual.bind_native_evidence(document, equations, records, True))

    def test_previews_remain_pending_and_incomplete_review_cannot_pass(self):
        result = self.prepare()
        self.assertEqual(result["visual_review"]["status"], "pending")
        with self.assertRaisesRegex(ValueError, "every exported page"):
            office_visual.record_review(result["report_path"], result["source_sha256"], "passed", [], ["x"])
        recorded = office_visual.record_review(result["report_path"], result["source_sha256"], "passed", [1], ["x"])
        self.assertEqual(recorded["visual_review"]["status"], "passed")

    def test_modified_document_and_image_invalidate_review(self):
        result = self.prepare()
        Path(result["equations"][0]["path"]).write_bytes(b"changed image")
        with self.assertRaisesRegex(ValueError, "image changed"):
            office_visual.record_review(result["report_path"], result["source_sha256"], "passed", [1], ["x"])
        Path(result["source_path"]).write_bytes(b"new document")
        with self.assertRaisesRegex(ValueError, "document hash"):
            office_visual.record_review(result["report_path"], result["source_sha256"], "passed", [1], ["x"])

    def test_completed_render_status_cannot_rebind_old_validation_to_a_changed_file(self):
        document = self.directory / "output.docx"
        document.write_bytes(b"rendered")
        result = {"ok": True, "output_path": str(document), "source_sha256": office_visual.sha256(document)}
        document.write_bytes(b"user changed content")
        evidence = office_visual.attach_render_evidence(result)
        self.assertFalse(evidence["ok"])
        self.assertEqual(evidence["visual_review"], "stale")
        import mcp_server
        with mock.patch("mathtype_batch.status", return_value={"ok": True, "status": "completed", "result": result}):
            status = mcp_server._render_status({"output_path": str(document)})
        self.assertFalse(status["ok"])
        self.assertTrue(status["result"]["validation_stale"])

    def test_missing_requested_formula_fails_coverage(self):
        result = self.prepare(missing=True)
        self.assertEqual(result["coverage"]["missing_ids"], ["y"])
        with self.assertRaisesRegex(ValueError, "automatic check failures"):
            office_visual.record_review(result["report_path"], result["source_sha256"], "passed", [1], ["x"])


if __name__ == "__main__":
    unittest.main()
