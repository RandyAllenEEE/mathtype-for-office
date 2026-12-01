## Word equation creation and replacement

1. Preserve the input DOCX and choose an explicit output path.
2. Call `probe_mathtype_word` once per task, not before every render. Stop on a failed prerequisite; report the exact failed check.
3. Inventory the requested equations and the passages referring to them. For a full manuscript, cover every candidate. For a targeted edit, limit the manifest to the requested equations and references. When markers are missing, use `scan_mathtype_candidates` to obtain exact paragraph text and math signals, then `mark_mathtype_document` on a working copy. Give every occurrence its own marker. A reference marker covers the number, such as `(1)`, leaving “式” or “Eq.” in the prose. A display marker occupies its own paragraph. Split mixed prose and math in the working copy only when the requested layout permits it.
4. Create a schema v1 JSON manifest. Read [workflow-and-schema.md](workflow-and-schema.md) for the exact contract and examples.
5. Use [academic-equation-style.md](academic-equation-style.md) for symbol roles, placement and typography. Apply its prose and definition patterns when authoring or revising prose is in scope. For a conversion, preserve the author's symbols, wording and established physical units.
6. Call `render_mathtype_word_document`. Do not edit the same DOCX concurrently in Word. Manifests whose equations plus references exceed `batch_size` (default 40) render in fresh Word sessions with checkpoints; a foreground render runs all of them in one tool call, which can outlast the client's time limit (Codex: 1200 s with the plugin), so for such manifests pass `background: true` and poll `get_mathtype_render_status` while its status is `queued` or `running`, and stop on any other status. On `interrupted`, call render again with the same paths (and `background: true` again) to resume from the last checkpoint. On `failed`, read `error` first: a bad marker, TeX, or validation result needs a corrected manifest or document, which starts the job over.
7. Read the render result's `validation` (for a background job, `result.validation` from `get_mathtype_render_status` once it is `completed`). The bridge validates the saved file against the whole manifest before it publishes the output, so a successful render already carries the `ok: true` report; do not call `validate_mathtype_word_document` again for it. Require `ok: true` for the manifest rendered. When the user intentionally leaves other Word markers for a later pass, `partial_manifest: true` permits those unrelated placeholders. Its own targets must resolve. Report the portion actually validated. Call the validate tool only to re-check a document changed later, with the same manifest and the render's `existing_number_fields` and `existing_references`.
8. Validation reads every saved equation and rejects untranslated TeX or unmapped symbols. Complete the [visual verification workflow](visual-verification.md) on the final output, including all output pages and the requested formula crops. A render's `ok: true` means structural validation, not completed visual review.
9. Report the output path, counts, native fields, automatic checks and recorded visual verdict separately. A batched Word job needs one preview after its final chunk, not a preview for every checkpoint.


## Numbering and reference policy

Read [numbering-and-references.md](numbering-and-references.md) for template inspection, confirmed chapter boundaries, the optional `word_options`, native commands and saved-field checks. Existing chapter/section numbering is supported. Number/paragraph styling is distinct from formula-internal fonts and sizes; this version preserves internal styling.


## Editing existing documents

- Use markers for deterministic edits. If the document has no markers, create a working copy and insert unique markers at the intended ranges before rendering.
- Rendering converts only the marked ranges: existing MathType objects stay byte-identical, and validation expects the document's existing numbers and references plus the manifest's (`existing_number_fields` and `existing_references` in the render result).
- Never use broad find/replace on TeX fragments or equation text.
- After moving or deleting numbered equations, update fields into a working copy and validate again. Compare each affected reference’s displayed number with its target `ZEqnNum…` bookmark in the saved file, especially when the reference precedes its target. If a valid target has a stale displayed number, run `update_mathtype_word_fields` once more into another working copy and recheck. If it still disagrees, report the exact reference and target before delivery.
- Do not unlink, flatten, or convert the MathType fields or OLE objects.
- Do not overwrite a locked file. Ask the user to close it or select another output path.


## Advanced ribbon operations

The screenshot-level workflow also includes symbol palettes, equation browsing, preferences, whole-document formatting, conversion, export, MathPage, and help. Read [advanced-ribbon-operations.md](advanced-ribbon-operations.md) before using any of them. The MCP surface intentionally automates only the deterministic subset; interactive or whole-document commands require explicit scope, a preserved source, and visual review.

<!-- Complete 1.7.0 SKILL.md sections retained from a2b3e1e; relative links adapted. -->

## Line-height-preserving inline text

Use this workflow to assess or replace inline formulas that raise the surrounding body line. It applies to MathType objects, Word equations and other inline formula representations. Use the source or template designated by the user and edit a separate copy.

1. **Establish the line-height baseline.** Locate each candidate in its sentence and check for associated fields, bookmarks and references. Record the effective paragraph line-spacing rule and value, including inherited style settings. Use unaffected body lines of the same style for comparison. Report any discrepancy between the source and the intended settings before changing paragraph formatting.
2. **Check whether text can preserve the notation.** Read the equation structure, such as MathML translated from native MathType MTEF. Consider variables, numbers, short linear expressions, single-level subscripts or superscripts, and accents that the body font can attach to a single base. Keep the equation representation when ordinary text would lose grouping, accent scope or essential vertical structure, as may occur with stacked fractions, matrices or nested scripts. For automated MathType replacement, use the [formatted text preflight](equation-conversion.md) and select suitable items. For a manual Word edit, verify that the proposed text representation preserves the notation and falls within the confirmed scope.
3. **Replace only confirmed inline ranges.** Write ordinary Unicode characters at the original position and use Word character formatting for italic, upright, bold, superscript or subscript. Keep a combining mark with its base in one run. For example, `I` followed by U+0307 gives `İ` when the chosen font positions the mark correctly. Preserve the sentence, related fields and effective paragraph line-spacing rule and value. Resolve excess height through the inline representation. Match the surrounding font and spacing conventions, removing stray spaces introduced by replacement. Report differences in symbol styling between body text and display equations during review. Confirm the author's intent before changing existing notation, symbol roles or deliberately chosen styling.
4. **Reopen the copy in Word and check both settings and appearance.** Verify the effective rule and value against the baseline. For example, a paragraph set to 1.5 lines should still use the 1.5-line rule. Compare the rendered affected line with unaffected lines of the same style. If the difference is hard to see, compare the distances between body-text baselines in a Word PDF export. Check the attachment and legibility of marks and scripts, nearby spacing and any affected fields. Try another faithful text representation if a check fails. If none passes, keep the original formula and report its location and the failed check.
