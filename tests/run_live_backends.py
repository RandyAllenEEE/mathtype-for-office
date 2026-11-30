"""Public native/compatibility render, saved validation and preview smoke tests."""
from __future__ import annotations
import argparse
import json
import shutil
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))
import mcp_server
import office_visual


def run(directory: Path) -> dict:
    directory.mkdir(parents=True, exist_ok=False)
    equations = [json.loads((ROOT / "evals/fixtures/en-powerpoint-manifest.json").read_text())["equations"][0],
                 {"id": "nested_fraction", "marker": "{{MATH:nested_fraction}}", "tex": r"\frac{a}{\frac{b}{c+d}}",
                  "mathml": "<math><mfrac><mi>a</mi><mfrac><mi>b</mi><mrow><mi>c</mi><mo>+</mo><mi>d</mi></mrow></mfrac></mfrac></math>"}]
    results = []
    for app, extension in (("powerpoint", ".pptx"), ("visio", ".vsdx")):
        manifest = directory / (app + "-manifest.json")
        manifest.write_text(json.dumps({"schema_version": 1, "equations": [
            {k: v for k, v in eq.items() if k != "height_points" or app == "powerpoint"} for eq in equations]}))
        source = directory / (app + "-input" + extension)
        command = [shutil.which("pwsh.exe") or "pwsh", "-NoLogo", "-NoProfile", "-NonInteractive", "-File",
                   str(ROOT / "tests/create-presentation-fixture.ps1"), "-Application", app,
                   "-ManifestPath", str(manifest), "-OutputPath", str(source)]
        fixture = subprocess.run(command, capture_output=True, timeout=45)
        (directory / (app + "-fixture.log")).write_bytes(fixture.stdout + b"\n" + fixture.stderr)
        fixture.check_returncode()
        probe = mcp_server._invoke_bridge("probe-pptx" if app == "powerpoint" else "probe-visio", {})
        assert probe["ok"] and probe["backend_used"] == "native" and not probe["word_required"], probe
        for backend in ("auto", "word_bridge"):
            output = directory / (app + "-" + backend + extension)
            rendered = mcp_server._invoke_bridge("render-pptx" if app == "powerpoint" else "render-vsdx",
                {"input_path": str(source), "output_path": str(output), "manifest_path": str(manifest), "backend": backend})
            assert rendered["ok"], rendered
            assert rendered["backend_used"] == ("native" if backend == "auto" else backend), rendered
            office_visual.attach_render_evidence(rendered)
            review = office_visual.preview(str(output), str(directory / (app + "-" + backend + "-review")),
                mcp_server._invoke_bridge, str(manifest), rendered["render_report_path"])
            assert review["ok"], review
            results.append({"application": app, "requested_backend": backend, "render": rendered,
                            "report_path": review["report_path"], "warnings": review["warnings"]})
    report = {"ok": True, "cases": results, "visual_review": "pending"}
    (directory / "backends.json").write_text(json.dumps(report, indent=2) + "\n")
    return report


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--work-dir", type=Path, required=True)
    args = parser.parse_args()
    result = run(args.work_dir.resolve())
    print(json.dumps({"ok": result["ok"], "cases": len(result["cases"]), "visual_review": "pending"}))
