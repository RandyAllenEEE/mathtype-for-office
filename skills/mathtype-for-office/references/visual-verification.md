# Native Office visual verification

Use this workflow after the final render or a later document change. It preserves editable MathType objects; preview images are inspection artifacts, not replacements in the document.

1. Read the render's structural `validation`, `backend_used`, `backend_fallback_reason`, `source_sha256` and `render_report_path`. Word uses Toggle TeX. PowerPoint and Visio prefer qualified direct native OLE creation; the reported compatibility backend uses Word. An unqualified environment is not evidence of a tested native backend.
2. Call `preview_mathtype_office_document` with absolute `document_path`, a new `review_dir` in the working area, the rendered `manifest_path`, and its `render_report_path` when available. The tool reopens the saved file read-only in its own native host. Optional Pillow, NumPy and PyMuPDF dependencies must be present; missing dependencies are reported with an install command and are never installed silently.
3. Require automatic `ok: true` and complete formula coverage. Inspect every exported page and requested formula crop with the image viewing tool. The contact sheet is an index; inspect complex or flagged formulas at full resolution. Read comparison images for suspected changes. Check mathematical content against `expected_tex`, scripts, fractions, roots, accents, font roles, clipping, spacing and diagram/page overlap.
4. Call `record_mathtype_visual_review` with `report_path`, `source_sha256`, `verdict`, all `reviewed_pages` and all `reviewed_equations`. A passing verdict requires actual inspection of all these images and no unresolved issues. For failure, provide specific equation/page issues. If any document, manifest or image changes, prepare fresh evidence before recording a new verdict.
5. Report structural validation, image-check results and recorded visual verdict separately. Exporting or comparing images leaves `visual_review.status: pending`; it is not permission to claim the formula was visually reviewed. Do not present an automatically failed or visually failed result as a finished deliverable.

## Evidence

- Word: native PDF exported after reopening, page PNGs at 180 DPI and Range metafile formula crops at 300 DPI.
- PowerPoint: reopened slide PNGs at 180 DPI and individual OLE shape PNGs at 300 DPI.
- Visio: PDF print pages at 180 DPI and formula EMFs at 300 DPI. Drawing-wide EMF views are retained as `drawing_views` because Visio's EMF export can crop page whitespace; inspect them as well when content extends beyond the printed page. If PDF export is unavailable, the reported drawing views are the fallback and are not evidence of paper-boundary coverage.
- References: images exported immediately after insertion, before saving. Comparisons retain physical canvas size and whitespace and scale uniformly by DPI. A missing reference is explicitly `not_available`, not a comparison pass.
- Physical scale: PowerPoint shape-export scale arguments are points at a 96-DPI baseline, whereas slide-export arguments are pixels. EMF conversion uses the `.01 mm` physical frame, retaining blank borders. Never fit each image to its ink or resize its axes independently.
- Native hashes: `native_sha256` covers every MTEF payload byte. `native_stream_sha256` also covers the 28-byte OLE wrapper, whose reserved fields can change on save. A payload change is a failure even if the stored TeX annotation still matches.
- Formula identity: package relationships bind the formula label to its actual saved OLE part and MTEF hash. A render-backed preview fails on a missing/ambiguous association or a native TeX mismatch, including formulas that share identical TeX.
- Grouped Visio identity uses `visio_<page ID>_<ancestor ShapeID>_..._<ShapeID>`. Page IDs are not page indexes. The repair report scopes acceptance to explicitly selected formula IDs; other existing exceptions are listed separately.
- MathML structural equivalences are limited to `math`/`mrow`/`mstyle` wrappers, presentation `semantics` with annotations removed, identifier token segmentation, whitespace/`mspace`, inferred rows and explicit `mfenced` expansion. Fraction/script/root/matrix templates and argument boundaries remain distinct. Font/style appearance still requires image inspection.
- The report binds formula IDs, file/manifest/image SHA-256 hashes, host versions, selected backend and actual export coverage. It is a native-host export, not a desktop screen capture. Screen-only rendering problems remain outside this check.

## Development-only compatibility tests

Run cross-application copying and cold-start qualification on disposable test files during development or release verification. Ordinary renders do not copy the user's Visio formulas into temporary Word/PowerPoint documents. Qualified environments are listed in `config/native-backends.json`; changing Office/MathType versions requires fresh qualification. Avoid assuming arbitrary later in-place Visio edits are safe: WIRIS documents a Visio OLE defect, and this plugin cannot repair Microsoft's implementation.

## Selected Visio repair

`repair-visio` already prepares `before/review.json`, fresh-reference images and `after/review.json` under its reported diagnostics directory. Inspect the original faulty display, the freshly regenerated reference, and the reopened result, plus the page and drawing view. The original is evidence of the fault, not an expected image. A selected-target failure prevents output publication.

Record the verdict against `preview.report_path` (the after report), its output-file hash and selected IDs with the existing review tool. Do not repeat preview just to obtain an equivalent report. Preserve the diagnostics until review completes. Missing TeX annotations do not prevent native-hash repair verification; confirm content from the native data and images instead of inventing TeX.
