#!/usr/bin/env python3
"""Stage 3 -- deterministic deck-plan scaffolding.

Produces a *draft* ``<work_dir>/deck_plan.json`` that the Agent then completes
with page claims, bullets and speaker notes. Everything structural is decided
deterministically here so the Agent spends its (few, budgeted) turns on the
intellectual work instead of re-deriving layouts:

* slide-type sequence (cover -> motivation -> problem -> methods -> experiments
  -> results -> analysis -> limitations -> conclusion -> references),
* target layout selection from the *actual* template layouts,
* figure/table slotting onto result/analysis slides,
* auto-fill of evidence references from extracted sections and captions.

``claim``/``bullets``/``speaker_notes`` are left empty: the builder refuses to
build a slide whose claim is empty, so the Agent's completion step is explicit
and auditable.
"""

from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional

sys.path.insert(0, str(Path(__file__).resolve().parent))
import common as C  # noqa: E402

SLIDE_TYPE_ORDER = [
    "cover", "background", "problem", "methods", "experiments",
    "results", "analysis", "limitations", "conclusion", "references",
]

SLIDE_TYPE_LABELS = {
    "cover": "封面", "background": "背景与动机", "problem": "研究问题",
    "methods": "方法", "experiments": "实验设置", "results": "主要结果",
    "analysis": "分析与讨论", "limitations": "局限", "conclusion": "结论",
    "references": "参考文献", "section_header": "章节页",
}

LAYOUT_PREFERENCE = {
    "cover": ["title_only", "title_and_content", "generic"],
    "background": ["title_and_content", "generic"],
    "problem": ["title_and_content", "generic"],
    "methods": ["title_and_content", "generic"],
    "experiments": ["title_and_content", "generic"],
    "results": ["title_and_content", "two_content", "picture", "generic"],
    "analysis": ["two_content", "title_and_content", "picture", "generic"],
    "limitations": ["title_and_content", "generic"],
    "conclusion": ["section_header", "title_and_content", "generic"],
    "references": ["title_and_content", "generic"],
    "section_header": ["section_header", "title_only", "generic"],
    "agenda": ["title_and_content", "generic"],
}

SECTION_KEYWORDS = {
    "background": ["introduction", "background", "related", "motivation", "引言", "背景", "绪论", "相关"],
    "problem": ["problem", "research question", "objective", "gap", "问题", "目标", "研究问题"],
    "methods": ["method", "approach", "framework", "材料与方法", "方法", "实验方法"],
    "experiments": ["experiment", "setup", "dataset", "实验", "实验设置", "数据"],
    "results": ["result", "结果"],
    "analysis": ["discussion", "analysis", "ablation", "分析", "讨论", "消融"],
    "limitations": ["limitation", "局限", "不足"],
    "conclusion": ["conclusion", "summary", "结论", "总结"],
    "references": ["reference", "参考文献"],
}


def _all_layouts(contract: Dict[str, Any]) -> List[Dict[str, Any]]:
    out = []
    for m in contract.get("masters", []):
        for lay in m.get("layouts", []):
            out.append({"master_index": m.get("index", 0), **lay})
    return out


def _pick_layout(layouts: List[Dict[str, Any]], slide_type: str) -> Optional[Dict[str, Any]]:
    prefs = LAYOUT_PREFERENCE.get(slide_type, ["generic"])
    for tag in prefs:
        for lay in layouts:
            if tag in lay.get("tags", []):
                return lay
    # fallback: first non-blank layout
    for lay in layouts:
        if "blank" not in lay.get("tags", []):
            return lay
    return layouts[0] if layouts else None


def _match_sections(sections: List[Dict[str, Any]], slide_type: str) -> List[Dict[str, Any]]:
    kws = SECTION_KEYWORDS.get(slide_type, [])
    hits = []
    for s in sections:
        h = (s.get("heading") or "").lower()
        if any(k in h for k in kws):
            hits.append(s)
    return hits


def _fig_number(fig_id: str) -> Optional[int]:
    m = re.search(r"(\d+)", fig_id or "")
    return int(m.group(1)) if m else None


def _bind_figure_image(fig: Dict[str, Any], image_files: List[Dict[str, Any]]) -> Optional[str]:
    n = _fig_number(fig.get("id"))
    if n is None:
        return None
    kind = fig.get("kind", "figure")
    prefer = ("fig", "figure") if kind == "figure" else ("table", "tab", "tbl")
    # kind-aware match first: fig2.png only binds "Figure 2", not "Table 2"
    for imf in image_files:
        stem = Path(imf["rel_path"]).stem.lower()
        m = re.search(r"(\d+)", stem)
        if m and int(m.group(1)) == n and any(k in stem for k in prefer):
            return imf["path"]
    # figures may fall back to a bare-number match; tables never do
    if kind == "figure":
        for imf in image_files:
            stem = Path(imf["rel_path"]).stem.lower()
            m = re.search(r"(\d+)", stem)
            if m and int(m.group(1)) == n:
                return imf["path"]
    return None


def _figure_kind(fig: Dict[str, Any]) -> str:
    return fig.get("kind", "figure")


def build_plan(args: argparse.Namespace) -> Dict[str, Any]:
    _, work_dir, _ = C.resolve_dirs(args)
    report = C.load_json(work_dir / "workspace_report.json", {})
    contract = C.load_json(work_dir / "template_contract.json", {})
    source = C.load_json(work_dir / "source_index.json", {})

    case = report.get("case", {})
    case_id = case.get("case_id") or (args.case_id if getattr(args, "case_id", None) else "case")
    constraints = case.get("constraints", {}) or {}

    target = args.slides or constraints.get("slide_count") or constraints.get("target_slides") or constraints.get("pages")
    try:
        target = int(target) if target is not None else None
    except (TypeError, ValueError):
        target = None

    layouts = _all_layouts(contract)
    sections = source.get("sections", [])
    figures = source.get("figures", [])
    image_files = source.get("image_files", [])
    starting_deck = contract.get("starting_deck")

    # ---- decide sequence ----
    if args.mode:
        mode = args.mode
    else:
        mode = "adapt" if starting_deck else "build"

    if target and target >= 3:
        seq = _sequence_for_target(target, figures)
    else:
        seq = list(SLIDE_TYPE_ORDER)

    # figure slotting: results -> analysis (round-robin)
    fig_assign: Dict[str, List[Dict[str, Any]]] = {}
    results_idxs = [i for i, st in enumerate(seq) if st == "results"]
    analysis_idxs = [i for i, st in enumerate(seq) if st == "analysis"]
    slots = results_idxs + analysis_idxs
    if slots:
        for k, fig in enumerate(figures):
            target_idx = slots[k % len(slots)]
            fig_assign.setdefault(seq[target_idx], [])
            fig_assign[seq[target_idx]].append(fig)

    # ---- build slides ----
    slides: List[Dict[str, Any]] = []
    used_layout_counts: Dict[int, int] = {}
    for i, st in enumerate(seq):
        lay = _pick_layout(layouts, st)
        sec_hits = _match_sections(sections, st)
        figures_here = fig_assign.get(st, [])

        figure_entries = []
        for fig in figures_here:
            figure_entries.append({
                "id": fig.get("id"),
                "kind": _figure_kind(fig),
                "source": fig.get("source"),
                "page": fig.get("page"),
                "image_path": _bind_figure_image(fig, image_files) or fig.get("image_file"),
                "caption": fig.get("caption"),
                "strategy": "contain",
            })

        evidence = []
        for s in sec_hits[:2]:
            evidence.append({
                "source_file": s.get("source"),
                "page": s.get("page"),
                "section": s.get("heading"),
                "figure_or_table_id": None,
                "verbatim_anchor": None,
                "uncertainty": None,
            })
        for f in figures_here[:2]:
            evidence.append({
                "source_file": f.get("source"),
                "page": f.get("page"),
                "section": None,
                "figure_or_table_id": f.get("id"),
                "verbatim_anchor": None,
                "uncertainty": None,
            })

        title = ""
        if st == "cover":
            title = constraints.get("title") or (sections[0]["heading"] if sections else "")
        elif sec_hits:
            title = sec_hits[0]["heading"]

        layout_index = lay.get("index") if lay else None
        if layout_index is not None:
            used_layout_counts[layout_index] = used_layout_counts.get(layout_index, 0) + 1

        slides.append({
            "slide_index": i + 1,
            "slide_type": st,
            "title": title,
            "layout_index": layout_index,
            "layout_name": lay.get("name") if lay else None,
            "master_index": lay.get("master_index", 0) if lay else 0,
            "claim": "",
            "bullets": [],
            "figures": figure_entries,
            "speaker_notes": "",
            "evidence_refs": evidence,
        })

    plan = {
        "case_id": str(case_id),
        "title": constraints.get("title") or "",
        "audience": constraints.get("audience"),
        "time_minutes": constraints.get("time_minutes") or constraints.get("duration"),
        "language": constraints.get("language"),
        "target_slide_count": target,
        "mode": mode,
        "slides": slides,
    }

    # validate against schema before writing
    schema_path = C.SKILL_ROOT / "schemas" / "deck_plan.schema.json"
    schema = C.load_json(schema_path)
    errors = []
    try:
        import jsonschema
        validator = jsonschema.Draft7Validator(schema)
        errors = [e.message for e in validator.iter_errors(plan)]
    except Exception as e:
        errors = ["schema validation unavailable: %s" % e]

    C.save_json(work_dir / "deck_plan.json", plan)
    return {"plan": plan, "schema_errors": errors, "mode": mode}


def _sequence_for_target(target: int, figures: List[Dict[str, Any]]) -> List[str]:
    """Expand/compress the canonical order toward a target page count."""
    base = list(SLIDE_TYPE_ORDER)  # 10
    if target <= 0:
        return base
    if target >= len(base):
        seq = list(base)
        # add extra results/analysis pages for figures
        extra_fig_pages = max(len(figures) - 1, target - len(base))
        for _ in range(extra_fig_pages):
            seq.insert(seq.index("results") + 1 if "results" in seq else 4, "results")
        return seq[:target]
    # compress: drop optional pages while keeping cover & conclusion
    optional = ["analysis", "limitations", "background", "experiments"]
    seq = list(base)
    for st in optional:
        if len(seq) > target and st in seq:
            seq.remove(st)
    return seq[:target]


def _summarize(result: Dict[str, Any]) -> str:
    plan = result["plan"]
    lines = ["mode: %s, slides: %d" % (result["mode"], len(plan["slides"]))]
    for s in plan["slides"]:
        fig_ids = ",".join(f.get("id") or "" for f in s["figures"])
        ev = len(s["evidence_refs"])
        lines.append("  %2d %-12s layout=%-24s figs=[%s] ev=%d claim=%s" %
                     (s["slide_index"], s["slide_type"], (s["layout_name"] or "?"), fig_ids, ev,
                      "YES" if s["claim"] else "TODO"))
    if result["schema_errors"]:
        lines.append("schema errors: " + "; ".join(result["schema_errors"]))
    return "\n".join(lines)


def main() -> int:
    ap = argparse.ArgumentParser(description="Scaffold a deterministic deck plan (draft)")
    ap.add_argument("--input-dir", help="input directory (default /input)")
    ap.add_argument("--work-dir", help="work directory (default /app/work)")
    ap.add_argument("--output-dir", help="output directory (default /app/output)")
    ap.add_argument("--slides", type=int, help="target slide count override")
    ap.add_argument("--mode", choices=["build", "adapt"], help="build=new deck; adapt=migrate starting deck")
    ap.add_argument("--case-id", help="case id override")
    ap.add_argument("--quiet", action="store_true")
    args = ap.parse_args()
    result = build_plan(args)
    if not args.quiet:
        print(_summarize(result))
    return 0


if __name__ == "__main__":
    sys.exit(main())
