#!/usr/bin/env python3
"""Stage 1a -- workspace, contract and environment inspection.

Reads ``/input/case.json``, ``/input/task.md`` and lists every input file,
then records the environment (tools, fonts, Python libraries). The result is
the single source of truth the rest of the pipeline and the Agent consume:

    <work_dir>/workspace_report.json

The Agent must run this first and must NOT assume file contents from labels:
every later stage reads the actual files this report points to.
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path
from typing import Any, Dict, List

sys.path.insert(0, str(Path(__file__).resolve().parent))
import common as C  # noqa: E402


def _scan_input(input_dir: Path) -> Dict[str, Any]:
    files: List[Dict[str, Any]] = []
    if not input_dir.exists():
        return {"exists": False, "files": files}
    for p in sorted(input_dir.rglob("*")):
        if p.is_file():
            try:
                size = p.stat().st_size
            except OSError:
                size = None
            files.append({
                "rel_path": str(p.relative_to(input_dir)),
                "abs_path": str(p),
                "size_bytes": size,
                "suffix": p.suffix.lower(),
            })
    return {"exists": True, "files": files}


def _read_case(input_dir: Path) -> Dict[str, Any]:
    case_path = input_dir / "case.json"
    if not case_path.exists():
        return {"present": False}
    try:
        case = C.load_json(case_path, {})
    except Exception as e:
        return {"present": True, "parse_error": str(e)}
    if not isinstance(case, dict):
        return {"present": True, "parse_error": "case.json is not a JSON object"}

    def find_constraints(obj: Any) -> Dict[str, Any]:
        """Recursively look for common constraint keys."""
        out: Dict[str, Any] = {}
        keys = {"slide_count", "target_slides", "pages", "audience", "time_minutes",
                "duration", "language", "template", "starting_deck", "source",
                "output_contract", "title", "case_id"}
        if isinstance(obj, dict):
            for k, v in obj.items():
                if k in keys:
                    out[k] = v
                else:
                    out.update(find_constraints(v))
        elif isinstance(obj, list):
            for item in obj:
                out.update(find_constraints(item))
        return out

    return {
        "present": True,
        "case_id": case.get("case_id") or case.get("id"),
        "output_contract": case.get("output_contract", case.get("expected_outputs")),
        "constraints": find_constraints(case),
        "top_level_keys": sorted(case.keys()),
        "raw": case,
    }


def _read_task(input_dir: Path) -> Dict[str, Any]:
    task_path = input_dir / "task.md"
    if not task_path.exists():
        return {"present": False}
    text = task_path.read_text(encoding="utf-8", errors="replace")
    return {"present": True, "path": str(task_path), "chars": len(text),
            "text": text}


def build_report(args: argparse.Namespace) -> Dict[str, Any]:
    input_dir, work_dir, output_dir = C.resolve_dirs(args)
    report = {
        "input_dir": str(input_dir),
        "work_dir": str(work_dir),
        "output_dir": str(output_dir),
        "input": _scan_input(input_dir),
        "case": _read_case(input_dir),
        "task": _read_task(input_dir),
        "environment": {
            "tools": C.detect_tools(),
            "libraries": C.detect_libs(),
            "fonts": C.detect_fonts(),
            "python": sys.version.split()[0],
        },
    }
    C.save_json(work_dir / "workspace_report.json", report)
    return report


def _summarize(report: Dict[str, Any]) -> str:
    lines: List[str] = []
    env = report["environment"]
    lines.append("input files: %d" % len(report["input"].get("files", [])))
    for f in report["input"].get("files", []):
        lines.append("  - %s (%s bytes)" % (f["rel_path"], f["size_bytes"]))
    case = report["case"]
    lines.append("case.json: %s" % ("present" if case.get("present") else "absent"))
    if case.get("present"):
        lines.append("  case_id: %s" % case.get("case_id"))
        lines.append("  output_contract: %s" % json.dumps(case.get("output_contract"), ensure_ascii=False)[:500])
        lines.append("  constraints: %s" % json.dumps(case.get("constraints"), ensure_ascii=False)[:500])
    task = report["task"]
    lines.append("task.md: %s (%s chars)" % ("present" if task.get("present") else "absent", task.get("chars", 0)))
    lines.append("tools: " + ", ".join("%s=%s" % (k, bool(v)) for k, v in env["tools"].items()))
    lines.append("libraries: " + ", ".join("%s=%s" % (k, v) for k, v in env["libraries"].items()))
    fonts = env["fonts"]
    for key in ("cjk_sans", "cjk_serif", "latin_sans", "latin_serif"):
        lines.append("fonts.%s: %s" % (key, ", ".join(fonts.get(key, [])[:6]) or "(none)"))
    return "\n".join(lines)


def main() -> int:
    ap = argparse.ArgumentParser(description="Inspect Harbor input workspace and environment")
    ap.add_argument("--input-dir", help="input directory (default /input)")
    ap.add_argument("--work-dir", help="work directory (default /app/work)")
    ap.add_argument("--output-dir", help="output directory (default /app/output)")
    ap.add_argument("--quiet", action="store_true", help="suppress summary")
    args = ap.parse_args()
    report = build_report(args)
    if not args.quiet:
        print(_summarize(report))
    C.log("wrote %s" % (C.resolve_dirs(args)[1] / "workspace_report.json"))
    return 0


if __name__ == "__main__":
    sys.exit(main())
