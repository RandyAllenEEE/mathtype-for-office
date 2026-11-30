# Office task qualification, 1.7.0

Date: 2026-11-30. Environment: Windows x64, MathType 7.8.2.441,
Word/PowerPoint/Visio 2024 build 16.0.20527.20150, PowerShell 7.
The MTEF repair qualification is independent of TeX creation qualification.
Other host/MathType builds are unqualified.

## Selected Visio repair

The development fixtures retain valid MTEF 5 and remove the TeX annotation. They
inject actual display damage into both OLE's presentation stream and its related
VSDX EMF cache: blank, horizontal compression to the left, or horizontal cropping.
The equations are inside two rotated nested groups, with a second unselected
equation and a connector bound to the outer group.

| Check | Result |
|---|---|
| Rebuild by fresh native Visio OLE + `MTSetEqnFromLangBytes` | Passed; no Word, clipboard transfer or old-object activation |
| Selected payloads / ShapeIDs / geometry values and formulas | Unchanged |
| Non-target page structure, groups, connectors and original resources | Preserved |
| Shared native resource and relationship isolation | Passed offline package regression; private OLE and EMF relationships |
| Blank / left / cropped before images | Faults confirmed by actual image inspection |
| Reopened equation versus regenerated reference | Difference ratio 0 for all three |
| Three additional save/close/fresh-Visio/reopen rounds per fault | Passed; payloads and geometry stable; final preview comparisons passed |
| Stale source/native hashes, empty/duplicate targets | Refused before native execution |

The left-damaged crop's ink occupied about 11.3% of its frame width; the repaired
crop occupied about 79.8%, matching its new reference. The crop-damaged fixture
also differed strongly from the reference, even though its padded export did not
touch the outer image edge. Edge detection alone is insufficient.

Do not substitute `Shape.Export` EMF for the embedded cache: it includes export
padding. The implementation obtains the actual image relationship from a freshly
saved native VSDX, and replaces both native OLE and that cached EMF.

## Native Word numbering

| Check | Result |
|---|---|
| Two chapter anchors across three batches, with a forward/cross-chapter reference | `(2.1)`, `(2.2)`, `(3.1)`; references `(3.1)`, `(2.1)`, `(3.1)` |
| Subsequent raw native MathType insertion | Continues as `(3.2)` without Codex field normalization |
| Move an equation, detect stale saved caches, update | Detected; reference to moved target refreshed to `(2.2)` |
| Explicit section/start and appendix letters/Roman numerals | `(BB.2.V)`, `(BB.2.VI)`, `(BB.3.VIII)`; forward/cross-batch references match |
| Existing 1.6 document format/cache conflict | Inspection requests confirmation; explicit reformat/update passes |
| Native paragraph spacing, right number font, narrow table | Machine checks and actual exported-page/formula review passed |
| PowerPoint native generation smoke regression | Passed, `backend_used: native` |

Native format suffixes are `1`, `A/a`, `I/i`, as documented by
[WIRIS](https://docs.wiris.com/using-mathtype-other-applications-and-websites/mathtype-7-with-microsoft-office-2016-or-later).
Saved Word fields may spell uppercase switches `Alphabetic` and `Roman`.
Word alphabetic counters repeat letters after Z (chapter 28 becomes BB).
Validation uses actual saved nested fields, rather than an empty outer
macrobutton result or an assumed Arabic sequence beginning at one.

This release preserves formula-internal styling, as requested. Only numbering,
number fonts and paragraph formatting are in the restyling scope. All six native
payload hashes were unchanged after explicit reformatting of the existing document.

## Reproduction and evidence

Use a disposable absolute work directory. `create-office-task-fixtures.ps1`
creates the seed VSDX and the marker-based Word input. Render the Word input with
`examples/word-chapter-manifest.json`, batch size 2. Build each damaged VSDX with
`build_repair_fixtures.py --seed ... --output ... --mode blank|left|crop`; run the
local `repair-visio` command with the emitted manifest, retaining its JSON result.
`run_live_office_tasks.py --work ... --word <chapter output> --repair-results
<blank JSON> <left JSON> <crop JSON>` runs cold saves, raw native insertion,
move/update, table and PPT checks. `run_live_numbering_profiles.py --work ...
--input <marker Word input>` runs the appendix/section/start profile.

This run's local artifacts are in
`mathtype-for-word-workspace/release-1.7/`: `blank-v3-result.json`,
`left-result.json`, `crop-result.json`, `final-regression-v2/live-results.json`,
and `numbering-profiles-v3/results.json`. Repair reports point to their diagnostic
directories and hash-bound `after/review.json`. Image-review verdicts are recorded
separately after Codex actually reads pages and equation images.

The full plugin was extracted into a separate directory and its skill wrapper ran
scan, explicit manifest preparation and repair from a different working directory.
The packaged repair passed machine checks and actual page/reference/crop review.
The packaged MCP handshake returned version 1.7.0 and the existing 16 tools.
Normal automated regression ran 129 tests (123 passed, 6 skipped); a separately
enabled live MCP prerequisite test passed for Word, PowerPoint and Visio.

## Limits

- No real user-supplied scrambled document was available. Synthetic cache damage
  does not prove Visio's underlying compatibility defect is fixed.
- Native host exports were checked; desktop screenshots and arbitrary future
  double-click editing were not qualified.
- Shared-resource isolation is covered by package tests, not a separate live
  shared-OLE fixture. Background pages, damaged object frames, unsupported/native
  data loss and other Office/MathType versions require task-specific diagnosis.
- User-session safety/timeout/checkpoint tests use controlled processes and
  fixtures. They do not assert every third-party Office add-in combination works.
- Push and installation are later release steps; this qualification does not
  claim the current conversation's installed MCP was replaced.
