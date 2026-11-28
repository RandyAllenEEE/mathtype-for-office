# Visio equations

Use the Windows desktop Visio and MathType 7. The bridge converts TeX in hidden Word, then uses Visio's OLE paste to embed the native equation. This transfer briefly uses the Windows clipboard.

1. Call the Visio probe. Keep the original VSDX and choose a distinct output path.
2. On the working input, put each marker, for example `{{MATH:gain}}`, by itself in a standalone two-dimensional text shape on a foreground page at the desired formula center. Use one unique marker per formula. Keep markers out of groups and off shapes attached to connectors.
3. Prepare a schema v1 manifest with `equations`. Each entry needs an ASCII `id`, a `marker` of the form `{{MATH:<id>}}`, and one-line `tex`. Visio keeps the native dimensions of the pasted MathType object.
4. Call `render_mathtype_visio_drawing` with absolute input, output and manifest paths. The bridge reopens the temporary drawing to verify embedded MathType OLE, matching native TeX, translation errors and the original marker position before publishing it. Use `validate_mathtype_visio_drawing` for a later check.
5. Check object size and overlap in the final diagram when layout is part of the request. Visio equations are floating shapes. Word's numbering and cross-reference fields remain a Word feature.
