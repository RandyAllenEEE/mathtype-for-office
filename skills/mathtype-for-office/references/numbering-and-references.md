# Native right numbering and references

## Inspect and choose rules

For an existing template or chapter-aware task, use the installed skill wrapper:

```powershell
& $skillDirectory\scripts\invoke-office-task.ps1 inspect-word-numbering --input $inputDocx
```

The equivalent full-plugin command is `python scripts/mathtype_office.py inspect-word-numbering --input ...`. This local command adds no MCP tool. Resolve the actual installed skill path rather than a repository or versioned cache path.

The read-only result includes the source hash, stored MathType format, actual native field formats, break fields, reference targets, display style and heading candidates. `needs_confirmation` means these rules conflict or existing formats are mixed/unrecognized. Explain the concrete conflict and confirm the intended rule before creating new numbers.

Precedence: explicit task settings → consistently recognized template rules → `(1), (2), ...` for a new document. Chapter fields are valid and are retained. If boundaries are needed, confirm the title/start, starting chapter or section, reset value and relevant appendix rules. Word section breaks are not automatically MathType numbering breaks.

## Schema v1 extension

Existing equation/reference entries remain valid. Optional `word_options`:

```json
{
  "number_format": "(#C1.#E1)",
  "boundaries": [
    {"before_equation": "balance", "chapter": 2, "section": 1, "equation_start": 1},
    {"before_equation": "controller", "chapter": 3}
  ],
  "display_style": {"space_before_points": 6, "space_after_points": 6},
  "number_font": {"name": "Times New Roman", "size_points": 12},
  "apply_to": "new"
}
```

Defaults: `number_format: "auto"`, no boundaries/style overrides, `apply_to: "new"`. Native tokens: `#E` equation, `#C` chapter, `#S` section, followed by `1` Arabic, `I/i` Roman or `A/a` alphabetic. Examples: `(#E1)`, `(#C1.#E1)`, `(#S1.#E1)`, `(#C1.#S1.#E1)`, `(#C1-#E1)`. Enclosures and separators are literal text. These tokens follow [WIRIS's native numbering format](https://docs.wiris.com/using-mathtype-other-applications-and-websites/mathtype-7-with-microsoft-office-2016-or-later); `R/r` are not native format suffixes.

Each boundary identifies the first numbered display in its interval using a unique `before_equation` ID. It needs `chapter` or `section`; `equation_start` defaults to 1. Values are positive integers. Chapter-only breaks begin section 1; section-only breaks retain the preceding chapter. Confirm the interval with the user before encoding its first-equation anchor. Stable boundary bookmarks prevent duplicates across checkpoints and retries.

`display_style` supports `space_before_points`, `space_after_points`, `line_spacing_points` (at least), `center_tab_points`, `right_tab_points`. Preserve native center/right tabs unless the requested layout needs explicit values. Native table-cell tabs follow cell width; inspect columns and narrow cells visually. `number_font` supports `name`, `size_points`, `bold`, `italic`.

`apply_to: "document"` explicitly reformats existing native number fields and display paragraphs too, retaining target bookmark names. Default local conversion affects newly created equations only. To restyle existing numbers/paragraphs without new equations, use an empty `equations` array and explicit `word_options` with `update_mathtype_word_fields` and its optional `manifest_path`.

Version 1.7.0 supports numbering and paragraph/number styles. Formula-internal fonts and sizes retain their existing settings; batch internal restyling and preference-file overrides are outside this version. Word paragraph/number fonts do not change the font inside the OLE formula.

## Native execution path

1. Generate `Equation.DSMT4` using `MTCommand_TeXToggle` and its native `MTDisplayEquation` paragraph.
2. Insert confirmed chapter/section breaks using `MTCommand_InsertNextChapter` / `MTCommand_InsertNextSection`; set explicit reset values inside the native break fields.
3. Set document-level `MTEquationNumber2` consistently, then call `MTCommand_InsertEqnNum`. Keep requested chapter/section components.
4. Apply paragraph/number styling within scope.
5. Create references with `MTCommand_InsertEqnRef`, its `MTReference` bookmark, and the target number's `MTPlaceRef` action.
6. Update fields, save, reopen and check saved nested fields, cached results and visual output.

The full right-numbered ribbon command opens the editor. Background automation combines its silent constituent commands, without changing installed MathType templates or user-wide defaults.

## Field anatomy and checks

Native numbers retain `MACROBUTTON MTPlaceRef`, hidden increment `SEQ MTEqn` and current-value fields. Chapter/section formats include `MTChap`/`MTSec`; native break fields reset or advance their counters. References retain `GOTOBUTTON` and nested `REF` pointing to `ZEqnNum...` bookmarks.

The outer macrobutton's `Field.Result` may be empty while its number is visible. Read nested complex fields and `fldSimple` fields and their saved cached values. Replay increments/resets and compare complete reference numbers with their targets, including forward references. A missing bookmark fails validation instead of redirecting the reference.

The 1.6.0 workflow could display `(n)` but store a section-aware format. Inspect it, confirm the rule, then set the native document format explicitly. Do not unlink fields or replace them with typed numbers, Word lists/captions or `SEQ Equation`.

Batches carry normalized `word_options`; changed input/manifest hashes invalidate stale checkpoints. The final file gets one full preview and actual image review. Recheck after moving/deleting equations and refresh fields into a working copy when needed.

The full plugin's `examples/word-chapter-manifest.json` is a runnable three-equation example with a forward reference, two chapter anchors and references across batches. Its input paragraphs are `Forward reference {{EQREF:fwd}}.`, `Chapter two`, `{{MATH:a}}`, `{{MATH:b}}`, `Chapter three`, `{{MATH:c}}`, and `References {{EQREF:a}} and {{EQREF:c}}.`. Render with `batch_size: 2` after confirming those chapter boundaries. For a consistent existing template, omit the format or set `number_format: "auto"` and omit unneeded boundaries.

## 1.8.0 MCP inspection (CLI retained)

The earlier local-only wording describes 1.7.0. Prefer `inspect_mathtype_word_numbering(document_path)` in the 1.8.0 full plugin. It calls the same `inspect-word-numbering` shared entry directly and returns the original JSON, including hashes, native fields, styles and `needs_confirmation`. The CLI command and installed wrapper remain compatible.

For template numbering, inspect before preparing the schema v1 manifest, resolve conflicts with the user, and reuse consistent existing rules. For confirmed chapter numbering, retain the `word_options` example and native creation/update/reference workflow above. Across batches, use the same configuration, stable boundary anchors and existing checkpoint/resume path; this MCP migration adds no numbering or recovery algorithm.
