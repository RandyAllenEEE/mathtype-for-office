---
name: mathtype-for-office
description: 在 Word DOCX、PowerPoint PPTX 和 Visio VSDX 中创建、替换或核验可编辑的 MathType 7 原生公式，定点修复 Visio 已有错乱公式，处理 Word 原生右编号、段落样式和动态交叉引用。适用于指定 MathType、Equation.DSMT4 或需要修复既有 MathType 域的任务。
license: MIT
metadata:
  author: Jia-Ming Zhou (Felimet)
  version: 1.7.0
---

# MathType for Office

用本机 `mathtype-for-office` MCP 生成桌面 MathType 7 可编辑的公式对象。输出放入本次工作副本。上游与更新依据见 [MathType for Word 仓库](https://github.com/felimet/mathtype-for-word) 和 [上游 Skill](https://github.com/felimet/mathtype-for-word/blob/v1.4.3/skills/mathtype-for-word/SKILL.md)。

## 按实际任务选入口

Word 任务先用 `probe_mathtype_word`，PPT 任务先用 `probe_mathtype_powerpoint`，Visio 任务先用 `probe_mathtype_visio`，同一任务复用已通过的探测结果。本地探测优先读取 Windows 为 `Equation.DSMT4` 注册的 MathType 可执行文件。若未就绪，查看返回的实际路径、加载的模板与对应应用的就绪项。

| 任务 | 处理方式 |
|---|---|
| 在 Word 里把某个公式改成可编辑对象 | 先用 `probe_mathtype_word`。已有唯一标记时直接准备清单。普通文本先 `scan_mathtype_candidates` 定位，再 `mark_mathtype_document` 在副本标记目标文字。只处理用户指定的式子及其指定引用。 |
| 核对原有公式、修复移动公式后失效的编号 | 只核验时用 `validate_mathtype_word_document`。刷新域时给 `update_mathtype_word_fields` 明确的副本输出路径，再逐条核对正文显示号与目标书签，尤其是引用位于公式之前的情况。 |
| 将论文中的公式放入组会 PPT | 先核原页的式号、上下标和字体含义，例如区分正序上标与加号。准备内容等价的 TeX 与 Presentation MathML，调用 `probe_mathtype_powerpoint` 后按下方 PPT 流程操作。桥接程序按**整页宽度**居中。必须保持双栏栏内位置的版面，应在编辑前说明这个限制。 |
| 修复 Visio 中已错乱的公式 | 先读 [Visio 定点修复](references/visio-repair.md)，用本地命令扫描并定位用户指定的对象，再修复、预览和实际审图。保留位置、尺寸、分组与连接关系。 |
| 编排 Word 原生右编号及样式 | 先读 [编号与引用](references/numbering-and-references.md)，检查模板规则；有歧义时确认章节边界，再准备 `word_options`。 |
| 按原稿编号引用来源 | 论文原式号用于溯源，新增的 Word 动态编号由当前文档决定。优先沿用模板中一致的原生编号规则，歧义时确认；新文档默认 `(1)`、`(2)`。 |

局部公式替换保留周围文字、母版和图表。新撰写或明确要求润色时，再用学术排版指南完善公式引出语、定义和单位。定页模板还要复核编号宏插入的空段、分页和右侧式号位置。

## Non-negotiable invariants

- Word equations are `Equation.DSMT4` inline OLE objects created by MathType Toggle TeX.
- Numbered displays use MathType `MACROBUTTON MTPlaceRef` and `SEQ MTEqn` fields.
- References use `MTCommand_InsertEqnRef`, its `MTReference` placeholder, and the target number's `MTPlaceRef` action. A resolved reference is a `GOTOBUTTON` containing a nested `REF` to a `ZEqnNum...` bookmark.
- Resolve numbering from explicit task settings, then consistent native template rules; new documents default to `(1)`, `(2)`, `(3)`. Confirm ambiguous chapter boundaries.
- Scope styles to newly created equations by default. Use `word_options.apply_to: "document"` only for an explicit document-wide numbering/paragraph request. Formula-internal styling is preserved.
- Never substitute Word numbered lists, captions, `SEQ Equation`, OMath, Unicode-only text, images, or manually typed numbers. Use those only as an explicitly accepted, clearly labeled fallback when MathType is unavailable.
- PowerPoint equations are centered, floating `Equation.DSMT4` OLE objects. PowerPoint has no MathType-native equivalent of Word's equation-number/reference fields, so do not imitate them with typed numbers or links.
- Keep newly inserted equations at their native MathType size. Use `height_points` only in PowerPoint manifests when the user requests a specific size.
- Keep each symbol's mathematical role and font style consistent across display equations, inline math, prose, captions, and definitions.
- Keep Word, PowerPoint, and MathType automation silent: leave application windows hidden, suppress modal alerts, do not steal focus, and do not automate visible UI with mouse, keyboard, `AppActivate`, or `SendKeys`. If a step cannot run silently, stop and report the limitation.

## Terminal selection

- Detect the active terminal and available executables before invoking the bridge.
- Use PowerShell 7 directly when the active host is `pwsh.exe` 7 or later.
- From Bash on Windows, including Git Bash, or from CMD, invoke the same Windows `pwsh.exe` bridge commands. From WSL Bash, invoke Windows `pwsh.exe`; Linux `pwsh` cannot automate Windows Office COM.
- Never run the bridge inside Windows PowerShell 5.1. If 5.1 is active, switch to Git Bash or CMD and invoke Windows `pwsh.exe` there.
- When `pwsh.exe` is missing, the MCP server installs PowerShell 7.6.6 (LTS) for the current user on the first tool call that needs it (official GitHub ZIP into `%USERPROFILE%\.mathtype-for-word\PowerShell\<version>`, pinned SHA-256 and Microsoft signature checked, no administrator rights, PATH unchanged). While it installs, the call fails with `powershell.status: installing`; tell the user and call the tool again a minute later. The call after it finishes fails with `powershell.status: installed` and a `notice`; relay the notice and call the tool again. Without MCP, run `powershell.exe -NoLogo -NoProfile -NonInteractive -ExecutionPolicy Bypass -File scripts/ensure-pwsh.ps1` from any terminal, with a shell timeout of several minutes (it downloads about 106 MB); it prints one JSON line whose `path` replaces `pwsh.exe` in the commands below, and `installed: true` means it installed PowerShell 7 now. `python scripts\mathtype_batch.py render` installs it the same way and returns the `notice`.
- Whenever PowerShell 7 is installed this way (a tool result's `notice`, or `installed: true`), tell the user which version was installed, the folder, and the source, in the user's language.
- If the installation fails (`powershell.status: failed`, or `ok: false`), stop and ask the user to install PowerShell 7, for example with the MSI installer `winget install --id Microsoft.PowerShell --source winget --installer-type wix` (administrator rights), or using <https://learn.microsoft.com/zh-tw/powershell/scripting/install/microsoft-update-faq?view=powershell-7.6>. Do not silently downgrade the workflow.
- Read [installation-matrix.md](references/installation-matrix.md) for cross-shell commands and agent-specific installation paths.

## Working copies and outputs

- Resolve input, output, candidate list and manifest paths to absolute paths. Use the project's working copy and any user-specified output name. For an unspecified document name, a descriptive `-mathtype` suffix identifies the result.
- Keep temporary manifests, reports and bridge checkpoints in the work area. When a joint EndNote and MathType workflow is explicitly requested and both tools are available, continue on one shared working copy, then validate the final copy for both operations.

## Word equation creation and replacement

1. Preserve the input DOCX and choose an explicit output path.
2. Call `probe_mathtype_word` once per task, not before every render. Stop on a failed prerequisite; report the exact failed check.
3. Inventory the requested equations and the passages referring to them. For a full manuscript, cover every candidate. For a targeted edit, limit the manifest to the requested equations and references. When markers are missing, use `scan_mathtype_candidates` to obtain exact paragraph text and math signals, then `mark_mathtype_document` on a working copy. Give every occurrence its own marker. A reference marker covers the number, such as `(1)`, leaving “式” or “Eq.” in the prose. A display marker occupies its own paragraph. Split mixed prose and math in the working copy only when the requested layout permits it.
4. Create a schema v1 JSON manifest. Read [workflow-and-schema.md](references/workflow-and-schema.md) for the exact contract and examples.
5. Use [academic-equation-style.md](references/academic-equation-style.md) for symbol roles, placement and typography. Apply its prose and definition patterns when authoring or revising prose is in scope. For a conversion, preserve the author's symbols, wording and established physical units.
6. Call `render_mathtype_word_document`. Do not edit the same DOCX concurrently in Word. Manifests whose equations plus references exceed `batch_size` (default 40) render in fresh Word sessions with checkpoints; a foreground render runs all of them in one tool call, which can outlast the client's time limit (Codex: 1200 s with the plugin), so for such manifests pass `background: true` and poll `get_mathtype_render_status` while its status is `queued` or `running`, and stop on any other status. On `interrupted`, call render again with the same paths (and `background: true` again) to resume from the last checkpoint. On `failed`, read `error` first: a bad marker, TeX, or validation result needs a corrected manifest or document, which starts the job over.
7. Read the render result's `validation` (for a background job, `result.validation` from `get_mathtype_render_status` once it is `completed`). The bridge validates the saved file against the whole manifest before it publishes the output, so a successful render already carries the `ok: true` report; do not call `validate_mathtype_word_document` again for it. Require `ok: true` for the manifest rendered. When the user intentionally leaves other Word markers for a later pass, `partial_manifest: true` permits those unrelated placeholders. Its own targets must resolve. Report the portion actually validated. Call the validate tool only to re-check a document changed later, with the same manifest and the render's `existing_number_fields` and `existing_references`.
8. Validation reads every saved equation and rejects untranslated TeX or unmapped symbols. Complete the [visual verification workflow](references/visual-verification.md) on the final output, including all output pages and the requested formula crops. A render's `ok: true` means structural validation, not completed visual review.
9. Report the output path, counts, native fields, automatic checks and recorded visual verdict separately. A batched Word job needs one preview after its final chunk, not a preview for every checkpoint.

## PowerPoint equation creation and replacement

1. Preserve the input PPTX and choose a distinct output path.
2. Call `probe_mathtype_powerpoint` once per task. Stop and report the exact failed check when `powerpoint_ready` is false.
3. Put each `{{MATH:id}}` marker alone in a top-level, ungrouped text box. The result is a floating OLE object centered on the slide. Check for overlap with figures and columns in the supplied template.
4. Create a presentation schema v1 manifest, apply [academic-equation-style.md](references/academic-equation-style.md), and read [powerpoint-workflow.md](references/powerpoint-workflow.md).
5. Call `render_mathtype_powerpoint_presentation` with `backend: "auto"`. A qualified native backend creates and fills each object directly in PowerPoint. Read `backend_used` and `backend_fallback_reason`; `word_bridge` uses hidden Word and explicit non-linked OLE paste. `backend: "native"` refuses unqualified environments. Structural validation must pass.
6. Complete [visual verification](references/visual-verification.md): inspect every output slide and every requested formula crop, then record the hash-bound verdict.
7. Report that the result contains editable floating MathType OLE objects and that Word-style dynamic numbering/references are unavailable in PPTX.

## Visio drawing workflow

Use [Visio workflow](references/visio-workflow.md) for marker placement, the JSON manifest and verification of the saved VSDX. Use a separate output drawing. Keep existing diagram text and connectors in place.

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

## Manifest decisions

- Use stable ASCII IDs such as `energy_balance` or `eq_motion_x`.
- Use collision-resistant visible markers such as `{{MATH:eq_motion_x}}` and `{{EQREF:eq_motion_x}}`.
- Each marker must occur exactly once. Never reuse a marker.
- Map `inline` to `layout: "inline", numbered: false`.
- Map `display` to `layout: "display", numbered: false`.
- Map `display_numbered` to `layout: "display", numbered: true`.
- Map each `reference` occurrence to its own unique `references[].marker`; multiple markers may target the same numbered equation.
- For authored equations, promote a display to `display_numbered` when a passage in scope needs a dynamic reference to it. Preserve any explicit numbering scope.
- Only display equations may set `numbered: true`. Never create a reference to an unnumbered equation.
- Every reference target must exist and be numbered.
- Keep TeX on one line. Prefer MathType-compatible TeX primitives, and avoid the commands MathType does not translate ([troubleshooting.md](references/troubleshooting.md#tex-that-toggle-tex-does-not-translate)), such as `\bm`, `\widetilde`, `\lvert`, `\iff`, `\Longrightarrow`, `\lceil`, and `aligned`. Put an accent inside a bold command (`\boldsymbol{\tilde{M}}`, `\mathbf{\hat{x}}`), not around it: Word's PDF export drops an accent drawn around a bold symbol. Do not depend on document preambles, user macros, packages, `\label`, or `\ref`.
- Escape backslashes correctly in JSON. For example, TeX `\frac{a}{b}` is JSON string `"\\frac{a}{b}"`.
- `numbered` defaults to `false` and `references` may be omitted. A paragraph with exact line spacing, or a table row with an exact height, lower than a new equation switches to an at-least value of the same size; set `exact_line_spacing: "keep"` only when the user requires exact spacing, and report the clipped-equation warning.

## Numbering and reference policy

Read [numbering-and-references.md](references/numbering-and-references.md) for template inspection, confirmed chapter boundaries, the optional `word_options`, native commands and saved-field checks. Existing chapter/section numbering is supported. Number/paragraph styling is distinct from formula-internal fonts and sizes; this version preserves internal styling.

## Local tasks supplied with the skill

Use `scripts/invoke-office-task.ps1` from this skill's actual installation for `inspect-word-numbering`, `scan-visio` and `repair-visio`. The wrapper finds the packaged Python/PowerShell runtime relative to the installed skill; it does not require a source checkout. Read the matching reference for inputs and JSON results. These tasks share execution protection with MCP and add no MCP tools. Keep the existing render/update/validate/preview/review MCP workflow for those operations.

## Editing existing documents

- Use markers for deterministic edits. If the document has no markers, create a working copy and insert unique markers at the intended ranges before rendering.
- Rendering converts only the marked ranges: existing MathType objects stay byte-identical, and validation expects the document's existing numbers and references plus the manifest's (`existing_number_fields` and `existing_references` in the render result).
- Never use broad find/replace on TeX fragments or equation text.
- After moving or deleting numbered equations, update fields into a working copy and validate again. Compare each affected reference’s displayed number with its target `ZEqnNum…` bookmark in the saved file, especially when the reference precedes its target. If a valid target has a stale displayed number, run `update_mathtype_word_fields` once more into another working copy and recheck. If it still disagrees, report the exact reference and target before delivery.
- Do not unlink, flatten, or convert the MathType fields or OLE objects.
- Do not overwrite a locked file. Ask the user to close it or select another output path.

## Advanced ribbon operations

The screenshot-level workflow also includes symbol palettes, equation browsing, preferences, whole-document formatting, conversion, export, MathPage, and help. Read [advanced-ribbon-operations.md](references/advanced-ribbon-operations.md) before using any of them. The MCP surface intentionally automates only the deterministic subset; interactive or whole-document commands require explicit scope, a preserved source, and visual review.

## PowerPoint boundary

- Use desktop **MathType for Windows**, not the Microsoft 365 task-pane add-in.
- Treat every PowerPoint equation as a floating object; there is no inline OLE placement.
- Keep Word, PowerPoint, and MathType hidden. Qualified native PPTX rendering uses neither Word nor the clipboard. An explicitly reported `word_bridge` fallback uses hidden Word conversion and transfers only the native OLE object, replacing clipboard contents.
- Do not launch Word yourself for a PPTX job. The bridge owns any conversion session needed by its selected backend; the pre-job Word process baseline must remain intact.
- Ask the user to save and close a presentation they have open before rendering or validating it; the bridge refuses a presentation that is already open in PowerPoint.
- Do not promise MathType-native PowerPoint equation numbering or cross-references. Keep those features in Word, or ask the user to accept a clearly labeled static slide annotation.
- Do not rasterize equations. A valid PPTX output retains `Equation.DSMT4` and opens in desktop MathType when edited.

## Validation gates

Treat any of these as a failed deliverable:

- Missing `Equation.DSMT4` objects.
- Any Word built-in `OMath` object when the requested equations must all be MathType.
- A numbered equation without its native `MACROBUTTON MTPlaceRef` and hidden/current `SEQ MTEqn` fields or the requested format.
- Chapter/section fields or cached values that disagree with the selected native rules.
- A reference without `GOTOBUTTON`, nested `REF`, or a live `ZEqnNum...` bookmark.
- An unresolved equation or reference marker in the requested scope, or unresolved markers elsewhere in a final full-manuscript validation.
- Equation counters that disagree with native increments, confirmed starts or reset points, or reference displays that disagree with target bookmarks.
- `Error! Reference source not found.`
- A manifest equation whose MathType object holds untranslated TeX (red text) or an unmapped symbol (a diamond).

## Failure handling

- If probe fails, use [troubleshooting.md](references/troubleshooting.md); do not silently fall back.
- If Toggle TeX does not create exactly one `Equation.DSMT4` object, preserve the input, stop, and report the equation ID and TeX.
- If MathType fails to create or resolve `MTReference`, preserve the failed output only for diagnosis and do not present it as complete.
- If the MCP watchdog reports a timeout, record `bridge_office_pids`, `isolated_office_processes_terminated`, `new_office_pids_left_running`, and the cleanup result, verify the warning preferences were restored (`%APPDATA%\MathTypeForWordAgent\warning-preferences.json` absent means the user's values are back; present means the next render, render-pptx, or configure-defaults call restores them when it takes the bridge lock), then retry only the smallest fixture once before escalating. For `render_mathtype_word_document`, these keys are in the `timeouts` list of the render result, successful or failed, or of `get_mathtype_render_status`; other tools report them at the top level. The watchdog terminates only Office processes the bridge logged as its own; it never terminates other new Word or PowerPoint windows.
- A bridge killed before it finishes (with its MCP server, or by ending a background job's process, the `pid` in its status) skips its own cleanup. The next render, render-pptx, or configure-defaults call ends the hidden Word or PowerPoint that the killed run launched (unless it now shows a document window or a slide show) and restores the warning preferences when it takes the bridge lock.
- If validation names untranslated TeX or a diamond, replace that command using [troubleshooting.md](references/troubleshooting.md#tex-that-toggle-tex-does-not-translate) and render again from the preserved input. When no supported form exists, split the expression or ask for a MathType-authored source equation.
- Word COM is single-user desktop automation. Do not run two render jobs concurrently in the same Windows profile. The job runner refuses a second Word render job, and the MCP tools `render_mathtype_powerpoint_presentation` and `configure_mathtype_word_defaults` are refused while a Word render job is active. A direct `mathtype-word.ps1 -Action render-pptx` or `-Action configure-defaults` call is not checked: do not start one while `python scripts\mathtype_batch.py status --output <docx>` reports `queued` or `running`.

## Reference routing

- Manifest design and end-to-end examples: [workflow-and-schema.md](references/workflow-and-schema.md)
- Native right numbering, template checks, chapter rules and paragraph/number styles: [numbering-and-references.md](references/numbering-and-references.md)
- Academic placement, consistent symbol typography, definitions, units, and TeX/MathML guidance: [academic-equation-style.md](references/academic-equation-style.md)
- Terminal selection plus Claude Code, Claude Desktop, Codex, and ChatGPT Desktop setup: [installation-matrix.md](references/installation-matrix.md)
- Errors, recovery, and fallback boundary: [troubleshooting.md](references/troubleshooting.md)
- MathType ribbon capability matrix and guarded interactive commands: [advanced-ribbon-operations.md](references/advanced-ribbon-operations.md)
- PowerPoint manifest, floating-object workflow, and validation: [powerpoint-workflow.md](references/powerpoint-workflow.md)
- Every final Office deliverable, automatic image checks and actual review recording: [visual-verification.md](references/visual-verification.md)

- Existing Visio scrambled-equation repair, selection and native cache rebuilding: [visio-repair.md](references/visio-repair.md)
