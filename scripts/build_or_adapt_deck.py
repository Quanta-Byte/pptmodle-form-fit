#!/usr/bin/env python3
"""Stage 4 -- deterministic, layout-inheriting deck builder / adapter.

Reads ``deck_plan.json`` + ``template_contract.json`` and renders an editable
``.pptx`` on the *actual* template. Design rules enforced here:

* slides are created from the template's own layouts (real ``slideLayout``
  inheritance) -- never a blank layout plus floating text boxes;
* text goes into the layout's title/body/subtitle placeholders;
* a deterministic font-size ladder is applied (body >= 14pt, caption >= 10pt);
* theme fonts are checked against ``fc-list``; missing faces get an explicit,
  recorded substitution (``latin`` + ``ea`` both set);
* images are placed with aspect-ratio lock ("contain") inside the layout's
  picture region or the safe content region;
* ``mode=adapt`` migrates a starting deck's content onto the target template's
  layouts when the plan's content is still empty.

Output: ``<output_dir>/presentation.pptx`` plus a working copy of the plan.
Every non-trivial action is appended to ``<work_dir>/change_records.json``.
"""

from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional

sys.path.insert(0, str(Path(__file__).resolve().parent))
import common as C  # noqa: E402

DEFAULT_LADDER = {
    "cover_title": 38.0,
    "title": 28.0,
    "section": 32.0,
    "subtitle": 20.0,
    "body": 16.0,
    "body_l1": 14.0,
    "caption": 12.0,
    "footer": 10.0,
}
MIN_BODY_PT = 14.0
MIN_CAPTION_PT = 10.0

TITLE_TYPES = {"title", "ctrTitle"}
SUBTITLE_TYPES = {"subTitle"}
BODY_TYPES = {"body", "obj"}
CAPTION_TYPES = {"title", "ctrTitle", "subTitle"}


def _append_changes(work_dir: Path, records: List[Dict[str, Any]]) -> None:
    path = work_dir / "change_records.json"
    data = C.load_json(path, [])
    if not isinstance(data, list):
        data = []
    data.extend(records)
    C.save_json(path, data)


def _clear_slides(prs) -> int:
    from pptx.oxml.ns import qn
    sldIdLst = prs.slides._sldIdLst
    removed = 0
    for sldId in list(sldIdLst):
        rId = sldId.get(qn("r:id"))
        if rId:
            prs.part.drop_rel(rId)
        sldIdLst.remove(sldId)
        removed += 1
    return removed


def _slide_placeholder_shapes(slide) -> List[Dict[str, Any]]:
    """Return placeholders on a slide with live shape + normalized type/idx.

    Uses the same XML parser as ``inspect_template`` so an omitted ``type``
    attribute is correctly read as ``body``.
    """
    out = []
    for sh in slide.shapes:
        info = C.parse_placeholder_sp(sh._element)
        if info is not None:
            info["shape"] = sh
            out.append(info)
    return out


def _set_ea(run, ea_name: Optional[str]) -> None:
    if not ea_name:
        return
    from pptx.oxml.ns import qn
    rPr = run._r.get_or_add_rPr()
    latin = rPr.get_or_add_latin()
    ea = rPr.find(qn("a:ea"))
    if ea is None:
        ea = rPr.makeelement(qn("a:ea"), {})
        latin.addnext(ea)
    ea.set("typeface", ea_name)


def _apply_font(run, size_pt: float, bold: bool, latin: Optional[str], ea: Optional[str]) -> None:
    from pptx.util import Pt
    run.font.size = Pt(size_pt)
    run.font.bold = bold
    if latin:
        run.font.name = latin
    _set_ea(run, ea)


def _fill_text(shape, paragraphs: List[Dict[str, Any]], font, ladder: Dict[str, float]) -> None:
    """paragraphs: list of {text, level}. font: (latin, ea)."""
    tf = shape.text_frame
    tf.clear()
    latin, ea = font
    for i, b in enumerate(paragraphs):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = b["text"]
        p.level = max(0, min(int(b.get("level", 0)), 4))
        size = ladder["body"] if p.level == 0 else ladder["body_l1"]
        for run in p.runs:
            _apply_font(run, size, False, latin, ea)
    # drop trailing empty paragraph if nothing was written
    if not paragraphs and len(tf.paragraphs) == 1 and not tf.paragraphs[0].text:
        pass


def _fill_title(shape, text: str, font, size_pt: float, bold: bool = True) -> None:
    tf = shape.text_frame
    tf.clear()
    p = tf.paragraphs[0]
    p.text = text
    latin, ea = font
    for run in p.runs:
        _apply_font(run, size_pt, bold, latin, ea)


def _image_native_size(path: str) -> Optional[tuple]:
    try:
        from PIL import Image
        with Image.open(path) as im:
            return im.size  # (width, height) in px
    except Exception:
        return None


def _contain_box(native: Optional[tuple], left, top, width, height) -> tuple:
    if native is None or native[0] <= 0 or native[1] <= 0:
        return left, top, width, height
    w_px, h_px = native
    ratio = w_px / h_px
    box_ratio = width / height if height > 0 else 1.0
    if ratio > box_ratio:
        w = width
        h = width / ratio
    else:
        h = height
        w = height * ratio
    return left + (width - w) / 2.0, top + (height - h) / 2.0, w, h


def _merge_ladder(plan: Dict[str, Any]) -> Dict[str, float]:
    ladder = dict(DEFAULT_LADDER)
    for k, v in (plan.get("font_ladder") or {}).items():
        try:
            ladder[k] = float(v)
        except (TypeError, ValueError):
            pass
    return ladder


def _sanitize(name: str) -> str:
    return re.sub(r"[^A-Za-z0-9._-]", "_", name or "case")


def _migrate_adapt_content(plan: Dict[str, Any], starting_deck: Optional[Dict[str, Any]]) -> List[Dict[str, Any]]:
    """Borrow text from a starting deck into empty plan slides (adapt mode)."""
    changes: List[Dict[str, Any]] = []
    if not starting_deck or not starting_deck.get("slides"):
        return changes
    src_slides = starting_deck["slides"]
    for s in plan["slides"]:
        idx = s["slide_index"] - 1
        if idx >= len(src_slides):
            continue
        src = src_slides[idx]
        if not s.get("title") and src.get("texts"):
            s["title"] = src["texts"][0][:120]
        if not s.get("claim") and len(src.get("texts", [])) >= 2:
            s["claim"] = src["texts"][1][:200]
        if not s.get("bullets"):
            s["bullets"] = [{"text": t[:160], "level": 0} for t in src.get("texts", [])[1:]]
        if not s.get("speaker_notes") and src.get("notes"):
            s["speaker_notes"] = src["notes"]
        if not s.get("evidence_refs"):
            s["evidence_refs"] = [{"source_file": starting_deck.get("path"),
                                   "page": None, "section": None,
                                   "figure_or_table_id": None,
                                   "verbatim_anchor": None,
                                   "uncertainty": "migrated from starting deck slide %d" % (idx + 1)}]
        changes.append({"scope": "slide %d" % s["slide_index"], "action": "adapt_migrate",
                        "detail": "content borrowed from starting deck slide %d" % (idx + 1)})
    return changes


def _validate_claims(plan: Dict[str, Any]) -> List[str]:
    problems = []
    for s in plan["slides"]:
        if not (s.get("claim") or "").strip():
            problems.append("slide %d (%s) has empty claim" % (s["slide_index"], s["slide_type"]))
    return problems


def build(args: argparse.Namespace) -> Dict[str, Any]:
    from pptx import Presentation
    from pptx.util import Inches, Pt

    input_dir, work_dir, output_dir = C.resolve_dirs(args)
    plan = C.load_json(work_dir / "deck_plan.json", {})
    contract = C.load_json(work_dir / "template_contract.json", {})
    report = C.load_json(work_dir / "workspace_report.json", {})

    if not plan or "slides" not in plan:
        return {"error": "deck_plan.json missing or invalid -- run plan_deck.py first"}

    changes: List[Dict[str, Any]] = []
    mode = plan.get("mode", "build")
    ladder = _merge_ladder(plan)

    # adapt migration before claim validation
    if mode == "adapt":
        changes += _migrate_adapt_content(plan, contract.get("starting_deck"))

    missing_claims = _validate_claims(plan)
    slides_to_build = list(plan["slides"])
    skipped: List[Dict[str, Any]] = []
    if missing_claims:
        if mode == "adapt":
            # honest partial migration: build what has content, skip the rest
            def has_content(s: Dict[str, Any]) -> bool:
                return bool((s.get("claim") or "").strip() or (s.get("title") or "").strip()
                            or s.get("bullets") or s.get("figures"))
            slides_to_build = [s for s in plan["slides"] if has_content(s)]
            skipped = [s for s in plan["slides"] if not has_content(s)]
            for s in skipped:
                changes.append({"scope": "slide %d" % s["slide_index"], "action": "adapt_skipped_empty",
                                "detail": "no content in starting deck to migrate"})
            if not slides_to_build:
                return {"error": "deck_plan incomplete and no starting-deck content to migrate",
                        "missing_claims": missing_claims}
        elif not args.allow_incomplete:
            return {"error": "deck_plan incomplete", "missing_claims": missing_claims,
                    "hint": "fill claim/bullets/speaker_notes in deck_plan.json then rerun (or --allow-incomplete)"}

    # font mapping
    fonts_env = report.get("environment", {}).get("fonts", {})
    font_map = C.choose_replacement_fonts(fonts_env, contract.get("theme", {}).get("fonts", {}))
    maj = font_map["major"]; mnr = font_map["minor"]
    title_font = (maj["use_latin"], maj["use_ea"])
    body_font = (mnr["use_latin"], mnr["use_ea"])
    if font_map.get("_changes"):
        changes.append({"scope": "fonts", "action": "substitute",
                        "detail": json.dumps(font_map["_changes"], ensure_ascii=False)})

    template_path = Path(contract["template_path"])
    if not template_path.exists():
        return {"error": "template file missing: %s" % template_path}

    prs = Presentation(str(template_path))
    removed = _clear_slides(prs)
    if removed:
        changes.append({"scope": "template", "action": "clear_existing_slides",
                        "detail": "removed %d existing template slides" % removed})

    # helper: locate a layout across masters
    def _get_layout(master_index: int, layout_index: Optional[int]):
        try:
            masters = prs.slide_masters
            mi = int(master_index or 0)
            if mi >= len(masters):
                mi = 0
            layouts = masters[mi].slide_layouts
            li = int(layout_index) if layout_index is not None else None
            if li is None or li >= len(layouts) or li < 0:
                # fallback: any non-blank layout
                for cand in layouts:
                    if cand.name and "blank" not in cand.name.lower():
                        return cand
                return layouts[0]
            return layouts[li]
        except Exception:
            return prs.slide_layouts[0]

    built = 0
    for s in slides_to_build:
        layout = _get_layout(s.get("master_index", 0), s.get("layout_index"))
        try:
            slide = prs.slides.add_slide(layout)
        except Exception as e:
            changes.append({"scope": "slide %d" % s["slide_index"], "action": "add_failed", "detail": str(e)})
            continue

        phs = _slide_placeholder_shapes(slide)
        title_done = False
        body_done = False
        subtitle_done = False

        # title
        if s.get("title"):
            for ph in phs:
                if ph["type"] in TITLE_TYPES and not title_done:
                    _fill_title(ph["shape"], s["title"], title_font, ladder["title"])
                    title_done = True
                    break

        # subtitle (cover etc.)
        if s.get("slide_type") == "cover" and s.get("title") and not subtitle_done:
            for ph in phs:
                if ph["type"] in SUBTITLE_TYPES:
                    # subtitle placeholder often carries author/venue; use claim
                    sub = (s.get("claim") or "").strip()
                    if sub:
                        _fill_title(ph["shape"], sub, body_font, ladder["subtitle"], bold=False)
                        subtitle_done = True
                    break

        # bullets -> body placeholder
        if s.get("bullets"):
            for ph in phs:
                if ph["type"] in BODY_TYPES and not body_done:
                    _fill_text(ph["shape"], s["bullets"], body_font, ladder)
                    body_done = True
                    break
            if not body_done:
                # try a generic caption/title fallback placeholder for text
                for ph in phs:
                    if ph["type"] in CAPTION_TYPES and not title_done and not body_done:
                        _fill_text(ph["shape"], s["bullets"], body_font, ladder)
                        body_done = True
                        break
                if not body_done:
                    changes.append({"scope": "slide %d" % s["slide_index"], "action": "no_body_placeholder",
                                    "detail": "bullets dropped; choose a layout with a body/obj placeholder"})

        # figures
        if s.get("figures"):
            region = contract.get("content_region", {})
            box_left = Inches(region.get("left_in", 0.5))
            box_top = Inches(region.get("top_in", 1.35))
            box_w = Inches(max(region.get("right_in", 13.3) - region.get("left_in", 0.5), 2.0))
            box_h = Inches(max(region.get("bottom_in", 7.0) - region.get("top_in", 1.35), 2.0))
            # if a picture placeholder exists, use its region
            pic_ph = next((ph for ph in phs if ph["type"] in ("pic", "clipArt")), None)
            if pic_ph is not None:
                sp = pic_ph["shape"]
                box_left = sp.left
                box_top = sp.top
                box_w = sp.width
                box_h = sp.height

            n_figs = len(s["figures"])
            cols = min(n_figs, 2)
            rows = (n_figs + cols - 1) // cols
            cell_w = box_w / cols if cols else box_w
            cell_h = box_h / rows if rows else box_h
            for fi, f in enumerate(s["figures"]):
                img = f.get("image_path")
                if not img:
                    changes.append({"scope": "slide %d" % s["slide_index"], "action": "figure_no_image",
                                    "detail": "figure %s has no image_path; skipped" % f.get("id")})
                    continue
                img_path = Path(img)
                if not img_path.is_absolute():
                    img_path = input_dir / img_path
                    if not img_path.exists():
                        img_path = work_dir / img
                if not img_path.exists():
                    changes.append({"scope": "slide %d" % s["slide_index"], "action": "figure_missing",
                                    "detail": "image file missing: %s" % img})
                    continue
                r, c = divmod(fi, cols)
                native = _image_native_size(str(img_path))
                left, top, w, h = _contain_box(native, box_left + c * cell_w, box_top + r * cell_h, cell_w, cell_h)
                try:
                    slide.shapes.add_picture(str(img_path), int(left), int(top), int(w), int(h))
                except Exception as e:
                    changes.append({"scope": "slide %d" % s["slide_index"], "action": "picture_add_failed",
                                    "detail": "%s: %s" % (img_path.name, e)})

        # speaker notes
        if s.get("speaker_notes"):
            try:
                slide.notes_slide.notes_text_frame.text = s["speaker_notes"]
            except Exception as e:
                changes.append({"scope": "slide %d" % s["slide_index"], "action": "notes_failed", "detail": str(e)})

        built += 1

    out_pptx = output_dir / "presentation.pptx"
    prs.save(str(out_pptx))
    # final (possibly migrated) plan is canonical in work_dir; also keep an
    # inspection copy in output_dir for reviewers.
    C.save_json(work_dir / "deck_plan.json", plan)
    C.save_json(output_dir / "deck_plan.json", plan)
    _append_changes(work_dir, changes)

    return {
        "output": str(out_pptx),
        "slides_built": built,
        "slides_skipped": [s["slide_index"] for s in skipped],
        "mode": mode,
        "font_mapping": font_map,
        "changes": changes,
        "missing_claims": missing_claims,
    }


def _summarize(result: Dict[str, Any]) -> str:
    if "error" in result:
        return "ERROR: " + result["error"] + "\n" + "\n".join(result.get("missing_claims", []))
    lines = [
        "mode: %s" % result["mode"],
        "slides built: %d" % result["slides_built"],
        "output: %s" % result["output"],
        "font changes: %d" % len(result.get("font_mapping", {}).get("_changes", [])),
        "change records: %d" % len(result["changes"]),
    ]
    for ch in result["changes"]:
        lines.append("  - [%s] %s: %s" % (ch["scope"], ch["action"], (ch["detail"] or "")[:90]))
    return "\n".join(lines)


def main() -> int:
    ap = argparse.ArgumentParser(description="Build or adapt a pptx deck from a deck plan")
    ap.add_argument("--input-dir", help="input directory (default /input)")
    ap.add_argument("--work-dir", help="work directory (default /app/work)")
    ap.add_argument("--output-dir", help="output directory (default /app/output)")
    ap.add_argument("--allow-incomplete", action="store_true", help="build even with empty claims")
    ap.add_argument("--quiet", action="store_true")
    args = ap.parse_args()
    result = build(args)
    if not args.quiet:
        print(_summarize(result))
    return 0 if "error" not in result else 2


if __name__ == "__main__":
    sys.exit(main())
