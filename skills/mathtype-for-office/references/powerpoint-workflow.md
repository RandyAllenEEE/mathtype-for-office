# PowerPoint workflow

## Supported result

Create editable `Equation.DSMT4` OLE equations in `.pptx` without showing an editor. `backend: "auto"` selects a qualified native backend that creates the object in PowerPoint and writes TeX through the MathType API, without Word or clipboard transfer. An unqualified environment reports its `word_bridge` fallback; that backend uses hidden Word Toggle TeX and explicit non-linked OLE paste. `backend: "native"` refuses fallback. Formula validation preserves MathML template structure, including fractions and scripts.

MathType's Word-only `MTPlaceRef`, `SEQ MTEqn`, `MTReference`, and `GOTOBUTTON/REF` workflow does not exist in PowerPoint. Do not emulate it with typed equation numbers or fake hyperlinks.

This is silent COM/OLE automation. Only the compatibility backend uses the clipboard. After structural validation, complete [visual verification](visual-verification.md) on every output slide and requested formula crop; record the verdict against the unchanged document and image hashes.

PowerPoint runs as a single instance, so the bridge attaches to the user's PowerPoint when it is already open. It refuses a presentation the user already has open, closes only its own presentation, and leaves PowerPoint running; it quits only an instance it launched itself that holds no other presentation.

## Presentation manifest schema v1

```json
{
  "schema_version": 1,
  "equations": [
    {
      "id": "energy_relation",
      "marker": "{{MATH:energy_relation}}",
      "tex": "E=m c^2",
      "mathml": "<math xmlns=\"http://www.w3.org/1998/Math/MathML\"><mrow><mi>E</mi><mo>=</mo><mi>m</mi><msup><mi>c</mi><mn>2</mn></msup></mrow></math>"
    }
  ]
}
```

Rules:

- Use unique stable ASCII IDs.
- Supply one-line MathType-compatible `tex` for silent creation and one complete Presentation MathML `<math>` element for independent validation. Verify that both encode the same operators, scripts, fractions, radicals, accents, and identifiers.
- Put each marker alone in one top-level text box. Grouped markers and markers embedded in prose are rejected.
- Omit `height_points` or set it to `null` to keep the native size of the MathType object. Set it between 12 and 200 only when a specific height is requested.
- Keep descriptive prose in separate text boxes above and below the marker.

## Direct bridge commands

```powershell
# Resolve these variables from the user's attached or repository files; never reuse a sample path literally.
pwsh.exe -NoProfile -ExecutionPolicy Bypass -File scripts\mathtype-word.ps1 `
  -Action probe-pptx

pwsh.exe -NoProfile -ExecutionPolicy Bypass -File scripts\mathtype-word.ps1 `
  -Action render-pptx `
  -InputPath $inputPptx `
  -OutputPath $outputPptx `
  -ManifestPath $manifestJson

pwsh.exe -NoProfile -ExecutionPolicy Bypass -File scripts\mathtype-word.ps1 `
  -Action validate-pptx `
  -InputPath $outputPptx `
  -ManifestPath $manifestJson
```

## Validation gate

Require all of the following before claiming completion:

- One named `Equation.DSMT4` OLE object for every manifest equation.
- Object name `MathType_<id>` and alternative text identifying the equation.
- Horizontal centering within one point.
- No unresolved `{{MATH:...}}` marker.
- Full-size rendered slide inspection with no clipping, overlap, or illegible equation sizing.
- No Word, PowerPoint, or MathType process created by the render action remains after completion.

## PowerPoint equation creation and replacement

1. Preserve the input PPTX and choose a distinct output path.
2. Call `probe_mathtype_powerpoint` once per task. Stop and report the exact failed check when `powerpoint_ready` is false.
3. Put each `{{MATH:id}}` marker alone in a top-level, ungrouped text box. The result is a floating OLE object centered on the slide. Check for overlap with figures and columns in the supplied template.
4. Create a presentation schema v1 manifest, apply [academic-equation-style.md](academic-equation-style.md), and read [powerpoint-workflow.md](powerpoint-workflow.md).
5. Call `render_mathtype_powerpoint_presentation` with `backend: "auto"`. A qualified native backend creates and fills each object directly in PowerPoint. Read `backend_used` and `backend_fallback_reason`; `word_bridge` uses hidden Word and explicit non-linked OLE paste. `backend: "native"` refuses unqualified environments. Structural validation must pass.
6. Complete [visual verification](visual-verification.md): inspect every output slide and every requested formula crop, then record the hash-bound verdict.
7. Report that the result contains editable floating MathType OLE objects and that Word-style dynamic numbering/references are unavailable in PPTX.


## PowerPoint boundary

- Use desktop **MathType for Windows**, not the Microsoft 365 task-pane add-in.
- Treat every PowerPoint equation as a floating object; there is no inline OLE placement.
- Keep Word, PowerPoint, and MathType hidden. Qualified native PPTX rendering uses neither Word nor the clipboard. An explicitly reported `word_bridge` fallback uses hidden Word conversion and transfers only the native OLE object, replacing clipboard contents.
- Do not launch Word yourself for a PPTX job. The bridge owns any conversion session needed by its selected backend; the pre-job Word process baseline must remain intact.
- Ask the user to save and close a presentation they have open before rendering or validating it; the bridge refuses a presentation that is already open in PowerPoint.
- Do not promise MathType-native PowerPoint equation numbering or cross-references. Keep those features in Word, or ask the user to accept a clearly labeled static slide annotation.
- Do not rasterize equations. A valid PPTX output retains `Equation.DSMT4` and opens in desktop MathType when edited.

## 1.8.0 transport compatibility note

The backend selection wording above describes the existing engine and bridge CLI. The compatible `render_mathtype_powerpoint_presentation` MCP schema does not expose a `backend` argument: omit it and the existing engine uses `auto`. To explicitly force `native` or `word_bridge`, use the retained installed `scripts/invoke-bridge.ps1` wrapper with `-Action render-pptx` and `-Backend native` or `-Backend word_bridge`, the same absolute paths, and the existing safety/active-job rules. Do not send a schema-external `backend` field to MCP. This clarification changes no backend or rendering behavior.
