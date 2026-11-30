"""Development/release-only clipboard interoperability test; never called by normal renders."""
from __future__ import annotations
import argparse
import json
import shutil
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))
import office_visual


def run(word: Path, powerpoint: Path, visio: Path, directory: Path) -> dict:
    directory.mkdir(parents=True, exist_ok=False)
    command = [shutil.which("pwsh.exe") or "pwsh", "-NoLogo", "-NoProfile", "-NonInteractive", "-File",
               str(ROOT / "tests/run-live-interop.ps1"), "-WordPath", str(word), "-PowerPointPath", str(powerpoint),
               "-VisioPath", str(visio), "-WorkDirectory", str(directory)]
    completed = subprocess.run(command, capture_output=True, check=False, timeout=240)
    (directory / "interop.log").write_bytes(completed.stdout + b"\n" + completed.stderr)
    report = json.loads((directory / "interop.json").read_text(encoding="utf-8-sig"))
    for case in report["cases"]:
        if not case["ok"]:
            continue
        for image in ("source_image", "target_image", "reopened_image"):
            office_visual._rgb(Path(case[image])).save(case[image])
        case["copy_comparison"] = office_visual.compare_images(
            Path(case["source_image"]), Path(case["target_image"]), directory / (case["id"] + "-copy-diff.png"))
        case["reopen_comparison"] = office_visual.compare_images(
            Path(case["target_image"]), Path(case["reopened_image"]), directory / (case["id"] + "-reopen-diff.png"))
        case["visual_review"] = "pending"
        case["asset_sha256"] = {case[key]: office_visual.sha256(Path(case[key]))
                                for key in ("source_image", "target_image", "reopened_image")}
    report["ok"] = completed.returncode == 0 and all(case["ok"] for case in report["cases"])
    (directory / "interop.json").write_text(json.dumps(report, indent=2) + "\n", encoding="utf-8")
    return report


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--word", required=True, type=Path)
    parser.add_argument("--powerpoint", required=True, type=Path)
    parser.add_argument("--visio", required=True, type=Path)
    parser.add_argument("--work-dir", required=True, type=Path)
    args = parser.parse_args()
    result = run(*(value.resolve() for value in (args.word, args.powerpoint, args.visio, args.work_dir)))
    print(json.dumps({"ok": result["ok"], "cases": len(result["cases"]), "visual_review": "pending"}))
    sys.exit(0 if result["ok"] else 1)
