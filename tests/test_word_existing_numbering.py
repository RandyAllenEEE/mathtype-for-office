"""Offline approval, counter replay and publication checks for existing Word equations."""
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from test_equation_conversion import equation_storage, word_ole, word_source
from mcp_office_tasks import call_tool
from office_equations import scan


TOOL = "apply_mathtype_word_numbering_and_references"


def instruction(code):
    return f'<w:r><w:instrText xml:space="preserve">{code}</w:instrText></w:r>'


def native_field(code, content=""):
    return ('<w:r><w:fldChar w:fldCharType="begin"/></w:r>' + instruction(code) + content
            + '<w:r><w:fldChar w:fldCharType="end"/></w:r>')


def number(value, bookmark):
    sequence = native_field(r" SEQ MTEqn \h ")
    label = (f'<w:bookmarkStart w:id="{bookmark}" w:name="ZEqnNum{bookmark}"/>'
             + instruction("(")
             + fr'<w:fldSimple w:instr=" SEQ MTEqn \c \* Arabic ">{instruction(value)}</w:fldSimple>'
             + instruction(")") + f'<w:bookmarkEnd w:id="{bookmark}"/>')
    return native_field(r" MACROBUTTON MTPlaceRef \* MERGEFORMAT ", sequence + label)


def reference(value, bookmark):
    nested = (r'<w:r><w:fldChar w:fldCharType="separate"/></w:r>' + instruction(value))
    return native_field(f" GOTOBUTTON ZEqnNum{bookmark} ", native_field(f" REF ZEqnNum{bookmark} ", nested))


def paragraph(content):
    return "<w:p>" + content + "</w:p>"


class ExistingWordNumberingTests(unittest.TestCase):
    def setUp(self):
        work = tempfile.TemporaryDirectory()
        self.addCleanup(work.cleanup)
        self.source = Path(work.name) / "source.docx"
        self.out = Path(work.name) / "out.docx"

    def source_request(self, paragraphs):
        word_source(self.source, "".join(map(paragraph, paragraphs)), equation_storage())
        inventory = scan(self.source)
        choices = [{key: row[key] for key in ("id", "native_sha256")} for row in inventory["equations"]]
        return {"mode": "preview", "input_path": str(self.source), "source_sha256": inventory["source_sha256"]}, choices

    def test_no_template_requires_choice_and_preview_reports_impacted_numbers_and_references(self):
        request, [target] = self.source_request([word_ole()])
        with patch("word_existing_numbering._bridge", side_effect=AssertionError("Preview started Word")):
            missing = call_tool(TOOL, dict(request, numbers=[target]))
        self.assertEqual(missing["status"], "needs_confirmation", missing)
        self.assertNotIn("plan_sha256", missing)

        request, choices = self.source_request([
            word_ole() + number("1", 10), word_ole(), word_ole() + number("2", 20),
            reference("(2)", 20)])
        before = self.source.read_bytes()
        result = call_tool(TOOL, dict(request, numbers=[choices[1]]))
        self.assertTrue(result["ok"], result)
        self.assertEqual(result["numbers"][0]["display"], "(2)")
        self.assertEqual(result["affected_existing_numbers"], [
            {"paragraph": 3, "before": "(2)", "after": "(3)", "bookmark": "ZEqnNum20"}])
        self.assertEqual(result["affected_existing_references"], [
            {"part": "word/document.xml", "paragraph": 4, "before": "(2)", "after": "(3)",
             "bookmark": "zeqnnum20"}])
        self.assertEqual(self.source.read_bytes(), before)

    def test_reference_uses_object_identity_when_section_resets_repeat_the_display(self):
        reset = native_field(" MACROBUTTON MTEditEquationSection2 Section 2 ", native_field(r" SEQ MTEqn \r 0 \h "))
        request, choices = self.source_request([
            '<w:r><w:t>Compare (1) and (1).</w:t></w:r>', word_ole() + number("1", 10),
            reset, word_ole() + number("1", 20)])
        reference_position = {"paragraph": 1, "text": "(1)", "target": choices[1]}
        ambiguous = call_tool(TOOL, dict(request, references=[reference_position]))
        self.assertEqual(ambiguous["status"], "needs_confirmation", ambiguous)
        args = dict(request, references=[dict(reference_position, occurrence=2)])
        result = call_tool(TOOL, args)
        self.assertTrue(result["ok"], result)
        self.assertEqual(result["references"][0]["target"], choices[1]["id"])
        self.assertEqual(result["references"][0]["display"], "(1)")
        different = dict(args, references=[dict(reference_position, occurrence=1)], mode="apply",
                         approved_plan_sha256=result["plan_sha256"], output_path=str(self.out))
        with patch("word_existing_numbering._bridge", side_effect=AssertionError("Unapproved edit reached Word")):
            refused = call_tool(TOOL, different)
        self.assertIn("approved plan", refused["error"])
        self.assertFalse(self.out.exists())

    def test_conflicting_formats_and_missing_chapter_anchor_request_input(self):
        request, choices = self.source_request([
            word_ole() + number("1", 10), word_ole() + number("2", 20).replace(
                instruction("("), instruction("[")), word_ole()])
        conflict = call_tool(TOOL, dict(request, numbers=[choices[-1]]))
        self.assertEqual(conflict["status"], "needs_confirmation", conflict)
        missing = call_tool(TOOL, dict(request, numbers=[choices[-1]],
                                      word_options={"number_format": "(#C1.#E1)"}))
        self.assertEqual(missing["status"], "needs_confirmation", missing)
        self.assertIn("boundaries", missing["error"])

    def test_saved_wrong_target_never_publishes(self):
        request, choices = self.source_request([
            '<w:r><w:t>See (pending).</w:t></w:r>', word_ole() + number("1", 10), word_ole() + number("2", 20)])
        args = dict(request, references=[{"paragraph": 1, "text": "(pending)", "target": choices[1]}])
        result = call_tool(TOOL, args)
        self.assertTrue(result["ok"], result)

        def wrong_destination(_action, _directory, _manifest, **paths):
            paragraphs = [reference("(1)", 10), word_ole() + number("1", 10), word_ole() + number("2", 20)]
            word_source(Path(paths["output_path"]), "".join(map(paragraph, paragraphs)), equation_storage())
            return {"ok": True, "native_reopen": True, "formula_bodies_checked": 1}

        with patch("word_existing_numbering._bridge", side_effect=wrong_destination):
            refused = call_tool(TOOL, dict(args, mode="apply", approved_plan_sha256=result["plan_sha256"],
                                          output_path=str(self.out)))
        self.assertIn("Saved native references differ", refused["error"])
        self.assertFalse(self.out.exists())
