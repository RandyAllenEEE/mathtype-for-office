# Repair selected existing Visio equations

Use this workflow for user-identified scrambled, blank, compressed or clipped existing MathType objects. New insertion uses the marker/render workflow. A scan inventories objects; it does not authorize repairing every listed formula.

## Installed entrypoints

```powershell
& $skillDirectory\scripts\invoke-office-task.ps1 scan-visio --input $inputVsdx --output $scanJson
& $skillDirectory\scripts\invoke-office-task.ps1 repair-visio --input $inputVsdx --output $outputVsdx --manifest $repairJson
```

Resolve this skill's actual installation directory. The wrapper locates the full plugin relative to itself; `MATHTYPE_WORD_PLUGIN_ROOT` is an optional override. Equivalent full-plugin commands use `python scripts/mathtype_office.py`. These are local commands, not new MCP tools. The existing preview and review-recording MCP tools remain available.

## Select targets

1. Probe Visio once and preserve the source VSDX. Scan the saved file; package/native-data reading requires no Office startup or old-object activation and includes nested group paths.
2. Match the user's requested formula to its `page_id` and complete `shape_path`. Use a native-host preview and actual page/crop inspection if needed. Ask if the locator remains ambiguous. Machine warnings alone do not authorize repair.
3. Copy only selected locators and hashes into the manifest:

```json
{
  "schema_version": 1,
  "source_sha256": "64-character source hash from scan",
  "targets": [
    {"page_id": 0, "shape_path": [100, 101, 1], "native_sha256": "64-character target payload hash"}
  ]
}
```

Use actual scan values, not these example hashes/IDs. After an edit, rescan. Targets must be nonempty, unique and contain readable MTEF 5. Existing formulas need no TeX annotation. Output must be distinct from input.

The full plugin includes a runnable manifest helper: `python examples/create-visio-repair-manifest.py --scan <absolute scan.json> --output <new repair.json> --ids visio_0_100_101_1`. Replace the ID with the one confirmed for the task. Multiple explicitly selected IDs are accepted; unknown IDs, duplicates and unreadable payloads fail.

## Repair implementation

`repair-visio` reads selected MTEF → creates a fresh `Equation.DSMT4` in isolated hidden Visio → writes `MTSetEqnFromLangBytes` language 3 → commits with `MTCloseOleObject` → saves a fresh VSDX to obtain its OLE and related EMF cache → copies those resources into the output package and changes only selected foreign-object relationships.

ShapeIDs, grouping, connections, geometry values and ShapeSheet formulas remain intact. New OLE/image relationships isolate targets even when source resources are shared. Page XML changes only at selected relationship attributes. Old objects are not activated; Word and clipboard transfer are not used. Visio generation qualification and `mtef_repair_qualified` are checked separately for the exact host/MathType build and library hash.

The OLE-internal presentation and the external EMF cache are separate. Both are regenerated; a shape export is a reference image, not a substitute for the embedded cache.

A conflicting frame aspect ratio returns `needs_confirmation`. Confirm desired size/a healthy reference, correct the working copy if authorized, and rescan. Do not hide the conflict with independent horizontal/vertical scaling. Missing native data requires an authoritative equation source; OCR is not an automatic fallback.

## Acceptance

- Require unchanged native payload hashes, shape paths, geometry values/formulas and unrelated shapes/resources before publishing.
- Inspect `ok`, diagnostics, `preview`, `backend_used` and `diagnostics_dir`. A selected-target failure produces diagnostics rather than an accepted partial output.
- Review original display, regenerated reference and reopened result at consistent physical size. The original faulty display is not the expected reference.
- Automatic checks leave `visual_review: pending`. Read exported pages, selected crops and comparisons, then record the hash-bound verdict with `record_mathtype_visual_review`.
- A passing repair verdict covers selected formulas. Report unrelated existing issues separately without expanding the repair list.

Keep diagnostics through review; the output VSDX itself is independent. Native-host exports are not screen captures. Development fixtures inject display faults; without a real failure file, state that real-sample coverage is pending. Passing these tests does not establish that arbitrary future Visio edits cannot trigger the host's own defect.

## 1.8.0 MCP entrypoints (CLI retained)

The local-only wording above describes 1.7.0. With the 1.8.0 full plugin, prefer `scan_mathtype_visio_equations(drawing_path)` and `repair_mathtype_visio_drawing(input_path, output_path, source_sha256, targets, overwrite=false)`. `targets` is the unchanged manifest target array shown above; the adapter privately creates the schema v1 manifest and directly calls the same shared implementation. No source checkout, Word transfer or shell-launched CLI is involved.

For the grouped example, scan the actual file and select the confirmed formula with `shape_path: [100,101,1]` and its actual `page_id`. Copy its `native_sha256` and the scan's `source_sha256`, then pass the target array and a separate absolute output path. Do not use placeholder/example hashes. Wait for the repair call to finish, inspect the unchanged result contract, then read its original/reference/reopened images and record actual review. Scanning alone skips the host probe and stays entirely offline; repair still uses the existing Visio probe and safety checks. The CLI examples remain runnable fallback paths.
