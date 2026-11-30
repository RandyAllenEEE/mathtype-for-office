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
