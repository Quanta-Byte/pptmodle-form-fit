#!/usr/bin/env python3
"""Stage 2 -- OOXML-level template / master / layout analysis.

Parses the target ``.pptx`` template down to its masters, layouts and
placeholders, plus the theme color palette and major/minor fonts. This is the
evidence that later proves *real* inheritance (``slideLayout`` relationships,
placeholder reuse) rather than a blank layout + floating text boxes.

Output:
  <work_dir>/template_contract.json

If a starting deck is supplied (a second ``.pptx`` in the input or named in
``case.json``), it is analyzed structurally so the builder can migrate its
content onto the target template's layouts.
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


def _sp_tree_shapes(element):
    sp_tree = C.find_descendant(element, ("cSld", "spTree"))
    if sp_tree is None:
        return []
    out = []
    for child in sp_tree:
        if C.etree is not None and C.etree.QName(child).localname == "sp":
            out.append(child)
    return out


def _classify_layout(name: str, placeholders: List[Dict[str, Any]]) -> List[str]:
    n = (name or "").lower()
    types = {p.get("type") or "" for p in placeholders}
    has_title = bool({"title", "ctrTitle"} & types)
    tags: List[str] = []

    if re.search(r"blank|空", n) or (not placeholders and "blank" in n):
        tags.append("blank")
    if re.search(r"section|节标题|章节", n):
        tags.append("section_header")
    if re.search(r"comparison|对比", n):
        tags.append("two_content")
    elif re.search(r"two content|two\b|两栏", n):
        tags.append("two_content")
    if re.search(r"picture|image|图片|图", n) or "pic" in types:
        tags.append("picture")
    if re.search(r"content|内容", n) and "two_content" not in tags:
        tags.append("title_and_content")
    if re.search(r"caption|副标题", n):
        tags.append("subtitle")
    if re.search(r"title slide|title only|title\b", n) and has_title and \
       not ({"title_and_content", "two_content", "picture", "section_header"} & set(tags)):
        tags.append("title_only")
    if "subTitle" in types:
        tags.append("subtitle")
    if not tags:
        tags.append("title_and_content" if has_title else "generic")
    return tags


def _analyze_layout(layout) -> Dict[str, Any]:
    shapes = _sp_tree_shapes(layout.element)
    phs = [p for p in (C.parse_placeholder_sp(s) for s in shapes) if p]
    return {
        "index": None,  # filled by caller
        "name": layout.name,
        "tags": _classify_layout(layout.name, phs),
        "placeholders": phs,
        "shape_count": len(shapes),
    }


def _analyze_master(master, master_index: int) -> Dict[str, Any]:
    master_phs = [p for p in (C.parse_placeholder_sp(s) for s in _sp_tree_shapes(master.element)) if p]
    layouts = []
    for li, layout in enumerate(master.slide_layouts):
        d = _analyze_layout(layout)
        d["index"] = li
        layouts.append(d)
    return {
        "index": master_index,
        "name": "Master %d" % master_index,
        "placeholders": master_phs,
        "layouts": layouts,
    }


def _content_region(masters: List[Dict[str, Any]], slide_w: float, slide_h: float) -> Dict[str, float]:
    """Robust 'typical body region' from body/pic placeholders.

    Uses min/max for horizontal extents and the median for top/bottom so
    outlier layouts (vertical text, caption slots) do not distort the box.
    """
    tops, bottoms, lefts, rights = [], [], [], []
    for m in masters:
        for lay in m["layouts"]:
            for ph in lay["placeholders"]:
                t = (ph.get("type") or "").lower()
                if t not in ("body", "obj", "pic", "chart", "tbl"):
                    continue
                if None in (ph.get("left_in"), ph.get("top_in"), ph.get("width_in"), ph.get("height_in")):
                    continue
                tops.append(ph["top_in"])
                bottoms.append(ph["top_in"] + ph["height_in"])
                lefts.append(ph["left_in"])
                rights.append(ph["left_in"] + ph["width_in"])

    def median(xs: List[float]) -> float:
        xs = sorted(xs)
        n = len(xs)
        return xs[n // 2] if n % 2 else (xs[n // 2 - 1] + xs[n // 2]) / 2.0

    if tops:
        return {
            "left_in": round(min(lefts), 3),
            "top_in": round(median(tops), 3),
            "right_in": round(max(rights), 3),
            "bottom_in": round(median(bottoms), 3),
        }
    return {"left_in": 0.5, "top_in": 1.7, "right_in": round(slide_w - 0.5, 3),
            "bottom_in": round(slide_h - 0.5, 3)}


def _dump_slide_content(slide, index: int) -> Dict[str, Any]:
    """Best-effort content extraction from a starting-deck slide."""
    texts: List[str] = []
    pictures = 0
    for shape in slide.shapes:
        if shape.shape_type is not None and str(getattr(shape, "shape_type", "")).startswith("PICTURE"):
            pictures += 1
        if getattr(shape, "has_text_frame", False):
            t = shape.text_frame.text.strip()
            if t:
                texts.append(t)
    try:
        notes = slide.notes_slide.notes_text_frame.text if slide.has_notes_slide else ""
    except Exception:
        notes = ""
    return {
        "slide_index": index + 1,
        "layout_name": slide.slide_layout.name,
        "texts": texts,
        "pictures": pictures,
        "notes": notes,
    }


def _analyze_starting_deck(path: Path) -> Optional[Dict[str, Any]]:
    try:
        from pptx import Presentation
    except Exception:
        return {"error": "python-pptx unavailable"}
    try:
        prs = Presentation(str(path))
    except Exception as e:
        return {"error": "cannot open: %s" % e}
    slides = [_dump_slide_content(s, i) for i, s in enumerate(prs.slides)]
    return {
        "path": str(path),
        "slide_count": len(slides),
        "slides": slides,
        "size_in": {"width": C.emu_to_in(prs.slide_width), "height": C.emu_to_in(prs.slide_height)},
    }


def find_template(input_dir: Path, case: Dict[str, Any]) -> Optional[Path]:
    """Locate the target template pptx: explicit constraint first, else scan."""
    cand = None
    cons = case.get("constraints", {}) or {}
    for key in ("template", "template_path", "target_template"):
        v = cons.get(key)
        if v:
            cand = Path(v)
            if not cand.is_absolute():
                cand = input_dir / cand
            if cand.exists():
                return cand
    # scan input for pptx files; prefer names containing 'template'/'母版'
    if input_dir.exists():
        pptx_files = [p for p in input_dir.rglob("*.pptx")]
        for p in pptx_files:
            if re.search(r"template|母版|master", p.stem, re.I):
                return p
        if pptx_files:
            return pptx_files[0]
    return cand


def build_contract(args: argparse.Namespace) -> Dict[str, Any]:
    from pptx import Presentation

    input_dir, work_dir, _ = C.resolve_dirs(args)
    report = C.load_json(work_dir / "workspace_report.json", {})
    case = report.get("case", {})
    template_path = args.template
    if not template_path:
        template_path = find_template(input_dir, case)
    if not template_path or not Path(template_path).exists():
        return {"error": "no template .pptx found", "template_path": str(template_path)}

    template_path = Path(template_path)
    prs = Presentation(str(template_path))
    slide_w = C.emu_to_in(prs.slide_width)
    slide_h = C.emu_to_in(prs.slide_height)

    masters = [_analyze_master(m, mi) for mi, m in enumerate(prs.slide_masters)]
    theme = C.parse_theme(prs)
    content_region = _content_region(masters, slide_w, slide_h)

    existing_slides = []
    for i, s in enumerate(prs.slides):
        existing_slides.append({"slide_index": i + 1, "layout_name": s.slide_layout.name})

    # starting deck
    starting_deck = None
    sd_hint = (case.get("constraints", {}) or {}).get("starting_deck")
    if sd_hint:
        sd_path = Path(sd_hint)
        if not sd_path.is_absolute():
            sd_path = input_dir / sd_path
        if sd_path.exists() and sd_path != template_path:
            starting_deck = _analyze_starting_deck(sd_path)
    else:
        # scan for another pptx distinct from the template
        if input_dir.exists():
            for p in input_dir.rglob("*.pptx"):
                if p.resolve() != template_path.resolve():
                    starting_deck = _analyze_starting_deck(p)
                    break

    contract = {
        "template_path": str(template_path),
        "slide_size": {
            "width_in": round(slide_w, 3),
            "height_in": round(slide_h, 3),
            "width_pt": round(slide_w * 72.0, 1),
            "height_pt": round(slide_h * 72.0, 1),
        },
        "safe_area": {
            "left_in": 0.5, "top_in": 1.35,
            "right_in": round(slide_w - 0.5, 3), "bottom_in": round(slide_h - 0.45, 3),
        },
        "content_region": content_region,
        "theme": theme,
        "masters": masters,
        "existing_slides": existing_slides,
        "starting_deck": starting_deck,
    }
    C.save_json(work_dir / "template_contract.json", contract)
    return contract


def _summarize(contract: Dict[str, Any]) -> str:
    if "error" in contract:
        return "ERROR: " + contract["error"]
    lines = [
        "template: %s" % contract["template_path"],
        "slide size: %.3f x %.3f in" % (contract["slide_size"]["width_in"], contract["slide_size"]["height_in"]),
        "theme fonts: major latin=%s ea=%s | minor latin=%s ea=%s" % (
            contract["theme"]["fonts"].get("major", {}).get("latin"),
            contract["theme"]["fonts"].get("major", {}).get("ea"),
            contract["theme"]["fonts"].get("minor", {}).get("latin"),
            contract["theme"]["fonts"].get("minor", {}).get("ea"),
        ),
        "masters: %d" % len(contract["masters"]),
    ]
    for m in contract["masters"]:
        lines.append("  %s: %d layouts, %d master placeholders" % (m["name"], len(m["layouts"]), len(m["placeholders"])))
        for lay in m["layouts"]:
            lines.append("    [%d] %-28s tags=%s ph=%d" % (lay["index"], lay["name"], ",".join(lay["tags"]), len(lay["placeholders"])))
    sd = contract.get("starting_deck")
    lines.append("starting deck: %s" % (sd["path"] + " (%d slides)" % sd["slide_count"] if sd else "none"))
    lines.append("existing slides in template: %d" % len(contract["existing_slides"]))
    return "\n".join(lines)


def main() -> int:
    ap = argparse.ArgumentParser(description="Analyze a pptx template's masters/layouts/theme")
    ap.add_argument("--input-dir", help="input directory (default /input)")
    ap.add_argument("--work-dir", help="work directory (default /app/work)")
    ap.add_argument("--output-dir", help="output directory (default /app/output)")
    ap.add_argument("--template", help="explicit template pptx path (auto-detected otherwise)")
    ap.add_argument("--quiet", action="store_true")
    args = ap.parse_args()
    contract = build_contract(args)
    if not args.quiet:
        print(_summarize(contract))
    return 0 if "error" not in contract else 2


if __name__ == "__main__":
    sys.exit(main())
