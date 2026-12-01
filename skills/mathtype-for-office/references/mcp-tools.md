## MCP tools

Use the bundled local MCP server when available:

- `probe_mathtype_word`: read-only prerequisite check.
- `configure_mathtype_word_defaults`: persist the packaged default profile and MathType warning preferences. Invoke only when the user asks to configure defaults or during an explicitly requested installation.
- `scan_mathtype_candidates`: read-only scan of a draft for plain-text mathematics; writes a candidates JSON.
- `mark_mathtype_document`: replace exact text spans with markers in a new DOCX; all marks apply or nothing is saved.
- `render_mathtype_word_document`: marker-driven conversion and reference placement; batched, resumable, and optionally in the background.
- `get_mathtype_render_status`: progress, log tail, and final result of a render job, keyed by its output path.
- `validate_mathtype_word_document`: read-only structural validation.
- `update_mathtype_word_fields`: update number/reference fields after moving, adding, or deleting equations.
- `probe_mathtype_powerpoint`: verify the desktop PowerPoint and MathType 7 integration.
- `render_mathtype_powerpoint_presentation`: replace marker-only text boxes with centered, editable MathType OLE objects.
- `validate_mathtype_powerpoint_presentation`: verify expected named OLE objects, centering, and resolved markers.
- `probe_mathtype_visio`: check Visio and MathType prerequisites.
- `render_mathtype_visio_drawing`: render a separate editable VSDX.
- `validate_mathtype_visio_drawing`: verify saved embedded equations.
- `preview_mathtype_office_document`: reopen DOCX/PPTX/VSDX in its native hidden host and export page/formula/comparison images; automatic checks leave visual review pending.
- `record_mathtype_visual_review`: record actual image inspection with document, manifest and image hashes and complete page/formula coverage.

If MCP is unavailable, run the same bridge and job runner directly from the plugin root. Render through the job runner, which batches, checkpoints, and resumes exactly like `render_mathtype_word_document`; run the same `render` command again to resume:

```powershell
# Resolve these variables from the user's attached or repository files; never reuse a sample path literally.
pwsh.exe -NoLogo -NoProfile -NonInteractive -ExecutionPolicy Bypass -File scripts\mathtype-word.ps1 -Action probe
pwsh.exe -NoLogo -NoProfile -NonInteractive -ExecutionPolicy Bypass -File scripts\mathtype-word.ps1 -Action scan -InputPath $draftDocx -OutputPath $candidatesJson
pwsh.exe -NoLogo -NoProfile -NonInteractive -ExecutionPolicy Bypass -File scripts\mathtype-word.ps1 -Action mark -InputPath $draftDocx -OutputPath $inputDocx -MarksPath $marksJson
python scripts\mathtype_batch.py render --input $inputDocx --output $outputDocx --manifest $manifestJson --batch-size 40
python scripts\mathtype_batch.py status --output $outputDocx
pwsh.exe -NoLogo -NoProfile -NonInteractive -ExecutionPolicy Bypass -File scripts\mathtype-word.ps1 -Action validate -InputPath $outputDocx -ManifestPath $manifestJson
```

Without Python, `-Action render` on the bridge renders in one Word session; use it only for manifests of at most 40 equations plus references. Every command prints one ASCII JSON line.


## 1.8.0: three additional shared-task tools (19 total)

The original sixteen tools above retain their schemas and behavior. The following adapters call `mathtype_office.call` directly, sharing the CLI implementation and Office execution guards; they do not launch the CLI through a shell.

| Tool | Arguments | Result and boundary |
|---|---|---|
| `inspect_mathtype_word_numbering` | `document_path` (absolute DOCX) | Read-only native format, breaks, references, paragraph/number styles and source SHA-256; preserve `needs_confirmation` conflicts. |
| `scan_mathtype_visio_equations` | `drawing_path` (absolute VSDX) | Offline recursive scan with native-data status, hashes and complete grouped `shape_path`; no PowerShell check/install and no Office startup. |
| `repair_mathtype_visio_drawing` | `input_path`, distinct `output_path`, `source_sha256`, nonempty `targets`, optional boolean `overwrite` (default false) | Existing synchronous selected repair and saved-reopen checks. Actual visual review remains pending. Existing output is replaced only with explicit `overwrite: true`. |

Each target contains exactly `page_id` (nonnegative integer), `shape_path` (nonempty integer ID array), and `native_sha256`. Hashes are lowercase 64-character SHA-256 copied from the fresh scan. Use only user-selected/confirmed targets. Source edits require a new scan. Unknown keys, malformed locators/hashes, duplicates and identical input/output paths are refused. Stale source/native data and unsupported OLE are rejected by the existing shared repair before Office rebuild or output publication.

Tool responses retain the existing JSON in both text and `structuredContent`; failures set `ok: false` and MCP `isError: true`. Inspection and scan declare read-only behavior. Repair declares writes, possible output replacement and non-idempotence. The existing mutex, timeout, process ownership, file-lock, diagnostic and review policies remain in force. No new background job, polling or recovery protocol is introduced.

For full target selection, implementation, failure states and acceptance, read [Visio repair](visio-repair.md); for numbering resolution and `word_options`, read [native numbering](numbering-and-references.md). The [local commands](local-commands.md) and all original CLI parameters/file manifests remain supported. The earlier local-only descriptions identify the 1.7.0 transport surface.

## 共用公式转换

- `scan_mathtype_equations` 扫描 DOCX、PPTX、VSDX 的 MathType、LaTeX 与标记对象。
- `export_mathtype_equations` 按对象哈希从 MTEF 导出 MathML、OMML 或字符样式数据。
- `replace_mathtype_equations` 写回已确认的对象，支持独立输出和原位预检。详见[原生公式转换与原位替换](equation-conversion.md)。

## Word numbering and references for existing formulas

Use `apply_mathtype_word_numbering_and_references` with `mode: "preview"`, an absolute `input_path`, and `source_sha256` from `scan_mathtype_equations`.

- `numbers` contains selected `{id, native_sha256}` objects. Supply an optional absolute `template_path` and `word_options` with `number_format` and `boundaries` to set confirmed native rules. Each boundary has a `before_equation` ID from `numbers`, a `chapter` or `section`, and an optional `equation_start`.
- `references` contains `{paragraph, text, target}` records, where `paragraph` is the 1-based main document paragraph ordinal, `text` is exact plain text, and `target` is `{id, native_sha256}`. Use `occurrence` to identify one of several matches. `placement` is `replace` by default, or `before` or `after` to insert next to the named text. Include any desired adjacent space in the existing text anchor. Only one of `numbers` or `references` is needed.
- Review `numbers`, `references`, `affected_existing_numbers` and `affected_existing_references` with the user. An ambiguous selection or unresolved numbering profile returns `needs_confirmation`. After explicit approval, repeat the same arguments with `mode: "apply"`, copy `plan_sha256` to `approved_plan_sha256`, and give a new absolute `output_path`. The published copy includes a saved-reopen and formula-body check, with `visual_review` pending.

Follow the [existing-formula numbering workflow](numbering-and-references.md#add-numbers-or-references-to-existing-formulas) to resolve template, section and appendix rules and verify the saved reference jumps.
