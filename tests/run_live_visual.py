"""Local native creation + three independent host reopen/export cycles. Never runs on ordinary renders."""
from __future__ import annotations
import argparse
import json
import shutil
import subprocess
import sys
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))
import mcp_server
import office_visual


def run(application: str, directory: Path) -> dict:
    directory.mkdir(parents=True, exist_ok=False)
    command = [shutil.which("pwsh.exe") or "pwsh", "-NoLogo", "-NoProfile", "-NonInteractive", "-File",
               str(ROOT / "tests/run-live-native-qualification.ps1"), "-Application", application,
               "-WorkDirectory", str(directory)]
    word_before = mcp_server._process_pids("WINWORD.EXE")
    generation = subprocess.run(command, capture_output=True, timeout=90, check=False)
    (directory / "generation.log").write_bytes(generation.stdout + b"\n" + generation.stderr)
    if generation.returncode:
        raise RuntimeError(generation.stderr.decode("utf-8", "replace"))
    rendered = json.loads((directory / "generation.json").read_text(encoding="utf-8-sig"))
    office_visual.attach_render_evidence(rendered)
    summaries = []
    expected_hashes = None
    expected_pixels = None
    for cycle in range(1, 4):
        if application == "powerpoint":
            deadline = time.monotonic() + 15
            while mcp_server._process_pids("POWERPNT.EXE"):
                if time.monotonic() >= deadline:
                    raise RuntimeError("Cold reopen requires all existing PowerPoint sessions to remain closed; no session was modified.")
                time.sleep(0.2)  # Quit returns before the previous owned host finishes exiting.
        review = office_visual.preview(rendered["output_path"], str(directory / f"reopen-{cycle}"),
                                      mcp_server._invoke_bridge, str(ROOT / "tests/fixtures/visual-manifest.json"),
                                      rendered["render_report_path"])
        if not review.get("ok"):
            raise RuntimeError(json.dumps(review, ensure_ascii=True))
        hashes = {item["entry"]: item["native_sha256"] for item in review["native_records"]}
        if expected_hashes is not None and hashes != expected_hashes:
            raise AssertionError("Native formula data changed across cold reopen cycles.")
        expected_hashes = hashes
        pixels = {Path(path).name: digest for path, digest in review["asset_sha256"].items() if Path(path).suffix == ".png"}
        if expected_pixels is not None and pixels != expected_pixels:
            raise AssertionError("Rendered pixels changed across cold reopen cycles.")
        expected_pixels = pixels
        if rendered.get("source_native_hashes") and set(rendered["source_native_hashes"].values()) != set(hashes.values()):
            raise AssertionError("Visio changed source formula data when saving.")
        summaries.append({"cycle": cycle, "report_path": review["report_path"], "native_hashes": hashes,
                          "warnings": review["warnings"], "equations": len(review["equations"]), "pages": len(review["pages"])})
    if mcp_server._process_pids("WINWORD.EXE") != word_before:
        raise AssertionError("Native generation/review changed the Word process baseline.")
    result = {"ok": True, "application": application, "source": rendered["output_path"],
              "capability": rendered["native_capability"], "word_used": False, "clipboard_used": False,
              "cycles": summaries, "png_identical_three_cycles": True, "visual_review": "pending", "native_qualified": False}
    (directory / "qualification.json").write_text(json.dumps(result, indent=2) + "\n", encoding="utf-8")
    return result


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--application", required=True, choices=("powerpoint", "visio"))
    parser.add_argument("--work-dir", required=True, type=Path)
    args = parser.parse_args()
    result = run(args.application, args.work_dir.resolve())
    print(json.dumps({"ok": result["ok"], "application": result["application"], "source": result["source"],
                      "cycles": len(result["cycles"]), "last_review": result["cycles"][-1]["report_path"],
                      "visual_review": result["visual_review"]}, ensure_ascii=True))
