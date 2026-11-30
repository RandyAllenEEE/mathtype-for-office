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


## Working copies and outputs

- Resolve input, output, candidate list and manifest paths to absolute paths. Use the project's working copy and any user-specified output name. For an unspecified document name, a descriptive `-mathtype` suffix identifies the result.
- Keep temporary manifests, reports and bridge checkpoints in the work area. When a joint EndNote and MathType workflow is explicitly requested and both tools are available, continue on one shared working copy, then validate the final copy for both operations.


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
- Keep TeX on one line. Prefer MathType-compatible TeX primitives, and avoid the commands MathType does not translate ([troubleshooting.md](troubleshooting.md#tex-that-toggle-tex-does-not-translate)), such as `\bm`, `\widetilde`, `\lvert`, `\iff`, `\Longrightarrow`, `\lceil`, and `aligned`. Put an accent inside a bold command (`\boldsymbol{\tilde{M}}`, `\mathbf{\hat{x}}`), not around it: Word's PDF export drops an accent drawn around a bold symbol. Do not depend on document preambles, user macros, packages, `\label`, or `\ref`.
- Escape backslashes correctly in JSON. For example, TeX `\frac{a}{b}` is JSON string `"\\frac{a}{b}"`.
- `numbered` defaults to `false` and `references` may be omitted. A paragraph with exact line spacing, or a table row with an exact height, lower than a new equation switches to an at-least value of the same size; set `exact_line_spacing: "keep"` only when the user requires exact spacing, and report the clipped-equation warning.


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

- If probe fails, use [troubleshooting.md](troubleshooting.md); do not silently fall back.
- If Toggle TeX does not create exactly one `Equation.DSMT4` object, preserve the input, stop, and report the equation ID and TeX.
- If MathType fails to create or resolve `MTReference`, preserve the failed output only for diagnosis and do not present it as complete.
- If the MCP watchdog reports a timeout, record `bridge_office_pids`, `isolated_office_processes_terminated`, `new_office_pids_left_running`, and the cleanup result, verify the warning preferences were restored (`%APPDATA%\MathTypeForWordAgent\warning-preferences.json` absent means the user's values are back; present means the next render, render-pptx, or configure-defaults call restores them when it takes the bridge lock), then retry only the smallest fixture once before escalating. For `render_mathtype_word_document`, these keys are in the `timeouts` list of the render result, successful or failed, or of `get_mathtype_render_status`; other tools report them at the top level. The watchdog terminates only Office processes the bridge logged as its own; it never terminates other new Word or PowerPoint windows.
- A bridge killed before it finishes (with its MCP server, or by ending a background job's process, the `pid` in its status) skips its own cleanup. The next render, render-pptx, or configure-defaults call ends the hidden Word or PowerPoint that the killed run launched (unless it now shows a document window or a slide show) and restores the warning preferences when it takes the bridge lock.
- If validation names untranslated TeX or a diamond, replace that command using [troubleshooting.md](troubleshooting.md#tex-that-toggle-tex-does-not-translate) and render again from the preserved input. When no supported form exists, split the expression or ask for a MathType-authored source equation.
- Word COM is single-user desktop automation. Do not run two render jobs concurrently in the same Windows profile. The job runner refuses a second Word render job, and the MCP tools `render_mathtype_powerpoint_presentation` and `configure_mathtype_word_defaults` are refused while a Word render job is active. A direct `mathtype-word.ps1 -Action render-pptx` or `-Action configure-defaults` call is not checked: do not start one while `python scripts\mathtype_batch.py status --output <docx>` reports `queued` or `running`.

<!-- Complete 1.7.0 SKILL.md sections retained from a2b3e1e; relative links adapted. -->

## Shared output coordination

The following applicable upstream rules are restored in 1.8.1, using the current skill name. They supplement the working-copy rules above.

- Resolve relative paths against the user's current working directory and pass every path to the tools as an absolute path; the tools refuse relative ones. Do not default to the plugin repository or create a tool-named output subdirectory.
- Obey an explicit user-supplied input, output, or directory. Never reinterpret an explicit path, and never treat an input path as permission to overwrite it.
- Operate as a complete standalone skill. Do not assume, require, install, or prompt for `endnote-for-word` merely to complete MathType work.
- Prefix retained non-document artifacts with this skill name, for example `mathtype-for-office-manifest.json` or `mathtype-for-office-validation.json`.
- Give every newly generated DOCX or PPTX a descriptive suffix before its extension. Use `-mathtype` when this skill runs alone. Use `-mathtype-endnote`, for example `<source-stem>-mathtype-endnote.docx`, only when `endnote-for-word` is available and the task requires both skills.
- Verify that `endnote-for-word` is available before planning a joint workflow. If it is unavailable, complete only the MathType scope, keep the standalone suffix, report the unperformed EndNote scope, and never claim combined completion.
- When `endnote-for-word` is available and required, plan one shared final DOCX. Do not create separate MathType and EndNote document trees or keep one document per skill. Preserve the original source, let the first skill publish the shared working copy, let the second skill continue on that same copy with explicit overwrite authorization, then validate the final shared document with both skills.
- Keep bridge-owned temporary sibling files temporary. Do not present them as outputs, and remove retained intermediates after the shared document passes both validations.

Existing task authorization applies; do not ask again for an overwrite that the user already authorized. Explicit user names take precedence over the example suffixes. Keep runtime-owned checkpoint and diagnostic filenames intact. Cleanup applies only to disposable bridge-owned scratch files after both validations and the required final visual review: preserve source files, published outputs, review images/reports, requested retained artifacts and checkpoints still needed for recovery.
