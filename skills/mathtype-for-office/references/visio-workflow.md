# Visio equations

Use Windows desktop Visio and MathType 7. `backend: "auto"` prefers qualified direct creation with `InsertObject` and the MathType API, without Word or clipboard transfer. An unqualified environment reports `backend_used: "word_bridge"` and its fallback reason. `backend: "native"` requires qualification and refuses fallback.

1. Call the Visio probe. Keep the original VSDX and choose a distinct output path.
2. On the working input, put each marker, for example `{{MATH:gain}}`, by itself in a standalone two-dimensional text shape on a foreground page at the desired formula center. Use one unique marker per formula. Keep markers out of groups and off shapes attached to connectors.
3. Prepare a schema v1 manifest with `equations`. Each entry needs an ASCII `id`, a `marker` of the form `{{MATH:<id>}}`, and one-line `tex`. Visio keeps the native dimensions of the MathType object.
4. Call `render_mathtype_visio_drawing` with absolute paths and the chosen backend. The bridge verifies embedded MathType OLE, saved native data, translation errors, dimensions and marker positions. Direct creation obtains the natural extent from a fresh OLE interface after MathType commits the equation; Visio's empty-object extent is not the equation's final size.
5. Complete [visual verification](visual-verification.md), inspecting every output foreground page and requested formula crop and recording the hash-bound verdict. Visio equations are floating shapes; Word's native numbering/reference fields remain a Word feature.

The native data check and the image check answer different questions. Correct TeX does not establish correct display. The [WIRIS Visio notice](https://docs.wiris.com/en_US/editing-formatting-equations/equations-are-scrambled-in-microsoft-visio) also applies to later user operations; use newly generated objects for replacements and retain native dimensions.

## Existing damaged equations

For an existing scrambled/blank equation, use [the targeted repair workflow](visio-repair.md). It uses local skill commands and preserves existing shape identity and layout. Marker insertion is not the repair path.

## Visio drawing workflow

Use [Visio workflow](visio-workflow.md) for marker placement, the JSON manifest and verification of the saved VSDX. Use a separate output drawing. Keep existing diagram text and connectors in place.

## 1.8.0 transport compatibility note

The backend selection wording above describes the existing engine and bridge CLI. The compatible `render_mathtype_visio_drawing` MCP schema omits a `backend` parameter; omit it when calling MCP and retain the default `auto`. Explicit backend selection is available through the installed `scripts/invoke-bridge.ps1` wrapper with `-Action render-vsdx -Backend native` or `-Backend word_bridge`, retaining the existing safety/active-job rules. Selected existing-object repair instead uses `repair_mathtype_visio_drawing` and its existing native MTEF rebuild; it has no backend-selection argument. Original local commands remain available alongside the new MCP adapters.
