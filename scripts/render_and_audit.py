#!/usr/bin/env python3
"""Stage 5 -- real export + multi-dimensional audit + structured result.

Renders the editable ``.pptx`` to PDF (LibreOffice) and per-page PNGs, then
re-opens the file to audit what was actually written:

  1. master/layout inheritance (blank-layout abuse, placeholder utilization),
  2. geometry & overflow (out-of-bounds, overlap, text overflow estimate,
     font-size floor),
  3. image aspect-ratio integrity (< 1% distortion target),
  4. export consistency (PDF pages == slides == PNG count; blank pages),
  5. evidence & contract (every slide has evidence; output_contract covered).

Outputs:
  <output_dir>/presentation.pdf
  <output_dir>/previews/page-*.png
  <work_dir>/audit_report.json
  <output_dir>/result.json   (case_id, status, sources, uncertainty,
                              change_records, artifacts, audit summary)
"""

from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional

sys.path.insert(0, str(Path(__file__).resolve().parent))
import common as C  # noqa: E402

MIN_BODY_PT = 14.0
MIN_CAPTION_PT = 10.0
BOUNDS_TOL_PT = 2.0
ASPECT_TOL = 0.01  # 1%


def render(args: argparse.Namespace, pptx_path: Path, output_dir: Path) -> Dict[str, Any]:
    out: Dict[str, Any] = {"pdf": None, "pngs": [], "warnings": []}
    soffice = C.find_tool("soffice", "libreoffice")
    if not soffice:
        out["warnings"].append("soffice unavailable; PDF export skipped")
        return out
    rc, stdout, stderr = C.run_cmd([soffice, "--headless", "--convert-to", "pdf",
                                    "--outdir", str(output_dir), str(pptx_path)], timeout=300)
    pdf = output_dir / "presentation.pdf"
    if pdf.exists():
        out["pdf"] = str(pdf)
    for line in (stderr or "").splitlines():
        if re.search(r"font|substitut|missing|warn", line, re.I):
            out["warnings"].append(line.strip()[:200])
    if rc != 0:
        out["warnings"].append("soffice exit=%d" % rc)

    if out["pdf"]:
        pdftoppm = C.find_tool("pdftoppm")
        previews = output_dir / "previews"
        previews.mkdir(parents=True, exist_ok=True)
        if pdftoppm:
            rc2, _, err2 = C.run_cmd([pdftoppm, "-png", "-r", "120", str(pdf),
                                      str(previews / "page")], timeout=300)
            out["pngs"] = sorted(str(p) for p in previews.glob("page-*.png"))
            if rc2 != 0:
                out["warnings"].append("pdftoppm exit=%d: %s" % (rc2, err2.strip()[:200]))
        else:
            out["warnings"].append("pdftoppm unavailable; PNG previews skipped")
    return out


def _is_placeholder(shape) -> bool:
    return C.find_descendant(shape._element, ("nvSpPr", "nvPr", "ph")) is not None


def _shape_text(shape) -> str:
    try:
        return shape.text_frame.text if shape.has_text_frame else ""
    except Exception:
        return ""


def _shape_min_font(shape) -> Optional[float]:
    if not getattr(shape, "has_text_frame", False):
        return None
    mn = None
    try:
        for p in shape.text_frame.paragraphs:
            for r in p.runs:
                if r.font.size is not None:
                    v = r.font.size.pt
                    mn = v if mn is None else min(mn, v)
    except Exception:
        pass
    return mn


def _image_native_ratio(shape) -> Optional[float]:
    try:
        if not str(getattr(shape, "shape_type", "")).startswith("PICTURE"):
            return None
        img = shape.image
        size = getattr(img, "size", None)
        if size and size[0] and size[1]:
            return size[0] / size[1]
        # fallback: parse blob with PIL
        from io import BytesIO
        from PIL import Image
        im = Image.open(BytesIO(img.blob))
        return im.width / im.height
    except Exception:
        return None


def _audit_geometry(slide, index: int, slide_w_pt: float, slide_h_pt: float) -> List[Dict[str, Any]]:
    issues = []
    shapes = list(slide.shapes)
    text_boxes = []
    for sh in shapes:
        left = C.emu_to_pt(sh.left)
        top = C.emu_to_pt(sh.top)
        right = left + C.emu_to_pt(sh.width)
        bottom = top + C.emu_to_pt(sh.height)
        if right > slide_w_pt + BOUNDS_TOL_PT or bottom > slide_h_pt + BOUNDS_TOL_PT \
           or left < -BOUNDS_TOL_PT or top < -BOUNDS_TOL_PT:
            issues.append({"check": "out_of_bounds", "level": "fail",
                           "detail": "shape '%s' exceeds slide (r=%.1f b=%.1f)" % (sh.name, right, bottom),
                           "fix_hint": "shrink/move shape into the slide bounds"})
        if getattr(sh, "has_text_frame", False) and _shape_text(sh):
            text_boxes.append(sh)
            mn = _shape_min_font(sh)
            if mn is not None and mn < MIN_CAPTION_PT:
                issues.append({"check": "font_too_small", "level": "fail",
                               "detail": "shape '%s' font %.1fpt < %.0fpt floor" % (sh.name, mn, MIN_CAPTION_PT),
                               "fix_hint": "shorten text; do NOT shrink below the floor"})
            # text overflow estimate
            est = C.estimate_text_fit(_shape_text(sh), C.emu_to_pt(sh.width), C.emu_to_pt(sh.height),
                                      mn or MIN_BODY_PT)
            if not est["fits"]:
                issues.append({"check": "text_overflow", "level": "warn",
                               "detail": "shape '%s' needs %.0fpt > %.0fpt box (%.1fpt over)" %
                                         (sh.name, est["required_h_pt"], C.emu_to_pt(sh.height), est["overflow_pt"]),
                               "fix_hint": "trim text or split page"})
        ratio = _image_native_ratio(sh)
        if ratio is not None:
            drawn = C.emu_to_pt(sh.width) / C.emu_to_pt(sh.height) if C.emu_to_pt(sh.height) > 0 else 0
            err = abs(drawn - ratio) / ratio
            if err > ASPECT_TOL:
                issues.append({"check": "image_distortion", "level": "fail",
                               "detail": "picture '%s' aspect error %.2f%% (>1%%)" % (sh.name, err * 100),
                               "fix_hint": "re-place with aspect-ratio lock (contain)"})

    # overlap among text-bearing shapes
    for i in range(len(text_boxes)):
        for j in range(i + 1, len(text_boxes)):
            a, b = text_boxes[i], text_boxes[j]
            ax0, ay0 = C.emu_to_pt(a.left), C.emu_to_pt(a.top)
            ax1, ay1 = ax0 + C.emu_to_pt(a.width), ay0 + C.emu_to_pt(a.height)
            bx0, by0 = C.emu_to_pt(b.left), C.emu_to_pt(b.top)
            bx1, by1 = bx0 + C.emu_to_pt(b.width), by0 + C.emu_to_pt(b.height)
            ix = max(0, min(ax1, bx1) - max(ax0, bx0))
            iy = max(0, min(ay1, by1) - max(ay0, by0))
            if ix > 0 and iy > 0:
                inter = ix * iy
                area_a = C.emu_to_pt(a.width) * C.emu_to_pt(a.height)
                area_b = C.emu_to_pt(b.width) * C.emu_to_pt(b.height)
                small = min(area_a, area_b) or 1
                if inter / small > 0.4:
                    issues.append({"check": "overlap", "level": "warn",
                                   "detail": "'%s' overlaps '%s' %.0f%%" % (a.name, b.name, 100 * inter / small),
                                   "fix_hint": "reposition text boxes"})
    return issues


def _blank_page(png_path: str) -> bool:
    try:
        from PIL import Image
        import numpy as np
        im = Image.open(png_path).convert("L")
        arr = np.asarray(im, dtype=np.float32)
        return float(arr.std()) < 3.0 and float(arr.mean()) > 245.0
    except Exception:
        return False


def audit(args: argparse.Namespace, render_result: Dict[str, Any]) -> Dict[str, Any]:
    from pptx import Presentation

    _, work_dir, output_dir = C.resolve_dirs(args)
    pptx_path = output_dir / "presentation.pptx"
    plan = C.load_json(work_dir / "deck_plan.json", {})
    report = C.load_json(work_dir / "workspace_report.json", {})
    contract = C.load_json(work_dir / "template_contract.json", {})

    checks: Dict[str, List[Dict[str, Any]]] = {
        "master_inheritance": [], "geometry": [], "image": [], "export": [],
        "evidence_contract": [], "fonts": [],
    }
    if not pptx_path.exists():
        return {"error": "presentation.pptx missing", "checks": checks, "summary": {}}

    prs = Presentation(str(pptx_path))
    slide_w_pt = C.emu_to_pt(prs.slide_width)
    slide_h_pt = C.emu_to_pt(prs.slide_height)
    n = len(prs.slides._sldIdLst)

    blank_layout_used = 0
    placeholder_shapes = 0
    total_shapes = 0
    for i, slide in enumerate(prs.slides):
        layout_name = slide.slide_layout.name
        if re.search(r"blank|空", layout_name, re.I):
            blank_layout_used += 1
            checks["master_inheritance"].append({"slide": i + 1, "level": "warn",
                                                 "detail": "blank layout used on slide %d" % (i + 1),
                                                 "fix_hint": "prefer a titled layout for real inheritance"})
        for sh in slide.shapes:
            total_shapes += 1
            if _is_placeholder(sh):
                placeholder_shapes += 1
        checks["geometry"].extend(_audit_geometry(slide, i, slide_w_pt, slide_h_pt))

    inherit_rate = (1.0 - blank_layout_used / n) if n else 0.0
    ph_util = (placeholder_shapes / total_shapes) if total_shapes else 0.0
    checks["master_inheritance"].append({
        "level": "pass" if blank_layout_used == 0 else "warn",
        "detail": "layout inheritance %.0f%% (blank slides %d/%d); placeholder share %.0f%%" %
                  (100 * inherit_rate, blank_layout_used, n, 100 * ph_util),
    })

    # export consistency
    pdf = render_result.get("pdf")
    pngs = render_result.get("pngs", [])
    if pdf:
        if len(pngs) == n:
            checks["export"].append({"level": "pass", "detail": "PDF pages == slides == PNGs == %d" % n})
        else:
            checks["export"].append({"level": "fail",
                                     "detail": "page mismatch: slides=%d png=%d" % (n, len(pngs)),
                                     "fix_hint": "re-export and check for missing pages"})
        blanks = [p for p in pngs if _blank_page(p)]
        if blanks:
            checks["export"].append({"level": "warn", "detail": "possible blank pages: %d" % len(blanks)})
    else:
        checks["export"].append({"level": "fail", "detail": "no PDF produced"})
    for w in render_result.get("warnings", []):
        checks["export"].append({"level": "warn", "detail": "render warning: %s" % w})

    # evidence & contract (structural pages are exempt from paper evidence)
    exempt = {"cover", "section_header", "agenda"}
    for s in plan.get("slides", []):
        ev = s.get("evidence_refs") or []
        if s.get("slide_type") not in exempt and not ev:
            checks["evidence_contract"].append({"slide": s.get("slide_index"), "level": "fail",
                                                "detail": "slide %d has no evidence_refs" % s.get("slide_index")})
        if not (s.get("claim") or "").strip():
            checks["evidence_contract"].append({"slide": s.get("slide_index"), "level": "fail",
                                                "detail": "slide %d has empty claim" % s.get("slide_index")})
        for f in s.get("figures") or []:
            if not f.get("image_path"):
                checks["evidence_contract"].append({"slide": s.get("slide_index"), "level": "warn",
                                                    "detail": "figure %s lacks image_path" % f.get("id")})

    # fonts: recorded substitution
    fm = C.load_json(work_dir / "change_records.json", []) if (work_dir / "change_records.json").exists() else []
    font_changes = [c for c in fm if c.get("scope") == "fonts"]
    if font_changes:
        checks["fonts"].append({"level": "pass" if font_changes else "warn",
                                "detail": "%d font substitution record(s)" % len(font_changes)})

    summary = {}
    for k, items in checks.items():
        summary[k] = {
            "pass": sum(1 for x in items if x.get("level") == "pass"),
            "warn": sum(1 for x in items if x.get("level") == "warn"),
            "fail": sum(1 for x in items if x.get("level") == "fail"),
        }
    total_fail = sum(v["fail"] for v in summary.values())

    audit_report = {
        "pptx": str(pptx_path),
        "slide_count": n,
        "checks": checks,
        "summary": summary,
        "total_fail": total_fail,
        "verdict": "pass" if total_fail == 0 else "needs_repair",
    }
    C.save_json(work_dir / "audit_report.json", audit_report)
    return audit_report


def build_result(args: argparse.Namespace, render_result: Dict[str, Any], audit_report: Dict[str, Any]) -> Dict[str, Any]:
    import shutil
    _, work_dir, output_dir = C.resolve_dirs(args)
    plan = C.load_json(work_dir / "deck_plan.json", {})
    report = C.load_json(work_dir / "workspace_report.json", {})
    source = C.load_json(work_dir / "source_index.json", {})
    case = report.get("case", {})
    case_id = case.get("case_id") or plan.get("case_id") or "case"
    output_contract = case.get("output_contract")

    # make /app/output self-contained: copy the reproducibility evidence in
    for name in ("source_index.json", "template_contract.json", "audit_report.json", "change_records.json", "workspace_report.json"):
        src = work_dir / name
        if src.exists():
            shutil.copyfile(src, output_dir / name)

    # collect uncertainty from evidence refs
    uncertainty: List[str] = []
    for s in plan.get("slides", []):
        for ev in (s.get("evidence_refs") or []):
            if ev.get("uncertainty"):
                uncertainty.append("slide %s: %s" % (s.get("slide_index"), ev["uncertainty"]))
    if not uncertainty:
        uncertainty = ["no explicit uncertainty recorded; verify claims against source_text.txt before finalizing"]

    sources = [{"file": f.get("path"), "kind": f.get("kind"),
                "pages": f.get("pages"), "engine": f.get("engine")}
               for f in source.get("source_files", [])]

    change_records = C.load_json(work_dir / "change_records.json", []) if (work_dir / "change_records.json").exists() else []

    previews = render_result.get("pngs", [])
    artifacts = {
        "pptx": str(output_dir / "presentation.pptx"),
        "pdf": render_result.get("pdf"),
        "previews": previews,
        "deck_plan": str(output_dir / "deck_plan.json"),
        "source_index": str(output_dir / "source_index.json"),
        "template_contract": str(output_dir / "template_contract.json"),
        "audit_report": str(output_dir / "audit_report.json"),
    }

    status = "success" if (render_result.get("pdf") and audit_report.get("total_fail", 1) == 0) else "partial"

    result = {
        "case_id": str(case_id),
        "status": status,
        "output_contract": output_contract,
        "sources": sources,
        "uncertainty": uncertainty,
        "change_records": change_records,
        "artifacts": artifacts,
        "audit_summary": audit_report.get("summary", {}),
        "audit_verdict": audit_report.get("verdict"),
    }
    C.save_json(output_dir / "result.json", result)
    return result


def _summarize(audit_report: Dict[str, Any], result: Dict[str, Any]) -> str:
    if "error" in audit_report:
        return "AUDIT ERROR: " + audit_report["error"]
    lines = ["audit verdict: %s (fails=%d)" % (audit_report.get("verdict"), audit_report.get("total_fail", 0)),
             "result status: %s (case %s)" % (result.get("status"), result.get("case_id"))]
    for k, v in audit_report.get("summary", {}).items():
        lines.append("  %-20s pass=%d warn=%d fail=%d" % (k, v["pass"], v["warn"], v["fail"]))
    for k, items in audit_report.get("checks", {}).items():
        for it in items:
            if it.get("level") in ("fail", "warn"):
                lines.append("  [%s] %s: %s" % (it["level"].upper(), k, it.get("detail", "")[:100]))
    return "\n".join(lines)


def main() -> int:
    ap = argparse.ArgumentParser(description="Export deck to PDF/PNG and run the audit")
    ap.add_argument("--input-dir", help="input directory (default /input)")
    ap.add_argument("--work-dir", help="work directory (default /app/work)")
    ap.add_argument("--output-dir", help="output directory (default /app/output)")
    ap.add_argument("--skip-render", action="store_true", help="audit existing files without re-rendering")
    ap.add_argument("--quiet", action="store_true")
    args = ap.parse_args()
    _, work_dir, output_dir = C.resolve_dirs(args)
    pptx_path = output_dir / "presentation.pptx"

    render_result = {"pdf": None, "pngs": [], "warnings": []}
    if not args.skip_render:
        render_result = render(args, pptx_path, output_dir)
    else:
        pdf = output_dir / "presentation.pdf"
        if pdf.exists():
            render_result["pdf"] = str(pdf)
            render_result["pngs"] = sorted(str(p) for p in (output_dir / "previews").glob("page-*.png")) if (output_dir / "previews").exists() else []

    audit_report = audit(args, render_result)
    result = build_result(args, render_result, audit_report)
    if not args.quiet:
        print(_summarize(audit_report, result))
    return 0


if __name__ == "__main__":
    sys.exit(main())
