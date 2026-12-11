#!/usr/bin/env python3
"""Stage 1b -- real extraction of source material into a searchable index.

Extracts, without guessing:
  * per-page text (PyMuPDF when installed, otherwise ``pdftotext``),
  * section headings and their page anchors (English + Chinese patterns),
  * figure/table captions (``Figure 1``, ``Fig. 2``, ``Table 3``, ``图1``,
    ``表2`` ...) with the page they occur on,
  * companion image files already present in the input (so ``Figure N`` can
    be bound to an actual PNG later, when the case ships figures separately).

Writes two artifacts:
  <work_dir>/source_text.txt    -- full text with ``===== PAGE n =====`` markers
  <work_dir>/source_index.json  -- structured index (files, sections, figures)

If PyMuPDF is present, embedded raster images are also exported to
``<work_dir>/assets/figures/`` and the index records their bounding boxes so
the Agent can crop them without distortion. When PyMuPDF is absent this step
degrades to caption extraction only and the index says so honestly.
"""

from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional

sys.path.insert(0, str(Path(__file__).resolve().parent))
import common as C  # noqa: E402

HEADING_EN = re.compile(
    r"^\s*(\d+(?:\.\d+)*[\.\)]?\s+)?(Abstract|Introduction|Background|Related\s+Work|"
    r"Methodology|Materials?\s+and\s+Methods|Method|Experimental|Experiment|Results?"
    r"|Discussion|Conclusion|References|Acknowledgments?|Appendix)\b",
    re.I,
)
HEADING_ZH = re.compile(
    r"^\s*(\d+(?:[\.．]\d+)*[\.．、]?\s*)?(摘要|引言|绪论|背景|相关工作|方法|材料与方法|"
    r"实验|结果|讨论|结论|参考文献|致谢|附录|总结)\b"
)
HEADING_NUMBERED = re.compile(r"^\s*(\d+(?:[\.．]\d+)*)[\.．、\s]\s*(\S.{0,60})$")
FIGURE_CAPTION = re.compile(
    r"^\s*(Fig(?:ure)?\.?\s*\d+[A-Za-z]?|Table\.?\s*\d+[A-Za-z]?|图\s*\d+|表\s*\d+|"
    r"圖\s*\d+)\b[\.:：\s-]*(.*)$",
    re.I,
)
IMAGE_SUFFIXES = {".png", ".jpg", ".jpeg", ".tif", ".tiff", ".gif", ".bmp", ".svg", ".emf", ".wmf"}
NON_SOURCE_STEMS = {"task", "case", "readme", "template", "starting", "submission", "github_url"}


def _is_heading(line: str) -> Optional[str]:
    s = line.strip()
    if not s or len(s) > 90:
        return None
    if HEADING_EN.match(s) or HEADING_ZH.match(s):
        return s
    m = HEADING_NUMBERED.match(s)
    if m:
        # numbered headings are short and not a full sentence ending in '.'
        body = m.group(2)
        if len(body) <= 70 and not body.endswith(".") and not body.endswith("。"):
            return s
    return None


def _extract_pdf(pdf_path: Path, use_fitz: bool, assets_dir: Path) -> Dict[str, Any]:
    pages: List[Dict[str, Any]] = []
    embedded_images: List[Dict[str, Any]] = []

    if use_fitz:
        import fitz  # type: ignore

        doc = fitz.open(str(pdf_path))
        try:
            for i, page in enumerate(doc):
                text = page.get_text("text")
                pages.append({"page_no": i + 1, "text": text, "char_count": len(text)})
                for j, img in enumerate(page.get_images(full=True)):
                    xref = img[0]
                    try:
                        rects = page.get_image_rects(xref)
                        pix = fitz.Pixmap(doc, xref)
                        if pix.n - pix.alpha > 3:  # CMYK -> RGB
                            pix = fitz.Pixmap(fitz.csRGB, pix)
                        out = assets_dir / ("p%02d_img%02d.png" % (i + 1, j))
                        if pix.width > 0 and pix.height > 0:
                            pix.save(str(out))
                            embedded_images.append({
                                "page": i + 1,
                                "path": str(out.relative_to(assets_dir.parent)),
                                "width_px": pix.width,
                                "height_px": pix.height,
                                "bbox": [round(r.x0, 1) for r in rects][:4] if rects else None,
                            })
                        pix = None
                    except Exception:
                        continue
        finally:
            doc.close()
    else:
        rc, out, err = C.run_cmd(["pdftotext", "-layout", str(pdf_path), "-"], timeout=180)
        if rc != 0:
            return {"error": "pdftotext failed: %s" % err.strip()[:200]}
        chunks = out.split("\f")
        for i, chunk in enumerate(chunks):
            if chunk.strip():
                pages.append({"page_no": i + 1, "text": chunk, "char_count": len(chunk)})

    return {"pages": pages, "embedded_images": embedded_images, "engine": "fitz" if use_fitz else "pdftotext"}


def _extract_docx(docx_path: Path) -> Dict[str, Any]:
    try:
        import docx  # type: ignore
    except Exception:
        return {"error": "python-docx unavailable"}
    d = docx.Document(str(docx_path))
    paras = [p.text for p in d.paragraphs if p.text.strip()]
    # approximate "pages" by paragraphs (no real pagination without rendering)
    pages = [{"page_no": 1, "text": "\n".join(paras), "char_count": sum(len(p) for p in paras)}]
    return {"pages": pages, "embedded_images": [], "engine": "python-docx"}


def build_source_index(input_dir: Path, work_dir: Path) -> Dict[str, Any]:
    assets_dir = work_dir / "assets" / "figures"
    assets_dir.mkdir(parents=True, exist_ok=True)
    use_fitz = C.detect_libs()["pymupdf"]

    source_files: List[Dict[str, Any]] = []
    sections: List[Dict[str, Any]] = []
    figures: List[Dict[str, Any]] = []
    image_files: List[Dict[str, Any]] = []
    all_pages: List[Dict[str, Any]] = []
    full_text_lines: List[str] = []

    for p in sorted(input_dir.rglob("*")) if input_dir.exists() else []:
        if not p.is_file():
            continue
        if p.stem.lower() in NON_SOURCE_STEMS:
            continue
        suf = p.suffix.lower()
        if suf == ".pdf":
            C.log("extracting PDF: %s" % p)
            result = _extract_pdf(p, use_fitz, assets_dir)
            if "error" in result:
                source_files.append({"path": str(p), "kind": "pdf", "error": result["error"]})
                continue
            pages = result["pages"]
            source_files.append({
                "path": str(p), "rel_path": str(p.relative_to(input_dir)), "kind": "pdf",
                "pages": len(pages), "engine": result["engine"],
                "embedded_images": len(result.get("embedded_images", [])),
            })
            for img in result.get("embedded_images", []):
                figures.append({"page": img["page"], "image_file": img["path"], "bbox": img.get("bbox"),
                                "source": str(p)})
            for pg in pages:
                all_pages.append(pg)
                full_text_lines.append("===== PAGE %d =====\n%s" % (pg["page_no"], pg["text"]))
                for line in pg["text"].splitlines():
                    h = _is_heading(line)
                    if h:
                        sections.append({"heading": h, "page": pg["page_no"], "source": str(p)})
                    m = FIGURE_CAPTION.match(line)
                    if m:
                        figures.append({
                            "id": m.group(1).strip(), "caption": m.group(2).strip(),
                            "kind": "table" if re.match(r"Table|表", m.group(1), re.I) else "figure",
                            "page": pg["page_no"], "source": str(p),
                        })
        elif suf == ".docx":
            result = _extract_docx(p)
            if "error" in result:
                source_files.append({"path": str(p), "kind": "docx", "error": result["error"]})
                continue
            source_files.append({"path": str(p), "rel_path": str(p.relative_to(input_dir)), "kind": "docx", "engine": result["engine"]})
            for pg in result["pages"]:
                all_pages.append(pg)
                full_text_lines.append("===== DOCX =====\n%s" % pg["text"])
                for line in pg["text"].splitlines():
                    h = _is_heading(line)
                    if h:
                        sections.append({"heading": h, "page": 1, "source": str(p)})
                    m = FIGURE_CAPTION.match(line)
                    if m:
                        figures.append({"id": m.group(1).strip(), "caption": m.group(2).strip(),
                                        "kind": "table" if re.match(r"Table|表", m.group(1), re.I) else "figure",
                                        "page": 1, "source": str(p)})
        elif suf in {".txt", ".md", ".text"}:
            text = p.read_text(encoding="utf-8", errors="replace")
            source_files.append({"path": str(p), "rel_path": str(p.relative_to(input_dir)), "kind": "text", "chars": len(text)})
            all_pages.append({"page_no": 1, "text": text, "char_count": len(text)})
            full_text_lines.append("===== %s =====\n%s" % (p.name, text))
            for line in text.splitlines():
                h = _is_heading(line)
                if h:
                    sections.append({"heading": h, "page": 1, "source": str(p)})
                m = FIGURE_CAPTION.match(line)
                if m:
                    figures.append({"id": m.group(1).strip(), "caption": m.group(2).strip(),
                                    "kind": "table" if re.match(r"Table|表", m.group(1), re.I) else "figure",
                                    "page": 1, "source": str(p)})
        elif suf in IMAGE_SUFFIXES:
            image_files.append({"path": str(p), "rel_path": str(p.relative_to(input_dir)), "suffix": suf})

    # Deduplicate sections while keeping first occurrence.
    seen_sec, uniq_sections = set(), []
    for s in sections:
        key = (s["heading"].strip().lower(), s["page"], Path(s["source"]).name)
        if key not in seen_sec:
            seen_sec.add(key)
            uniq_sections.append(s)

    # Deduplicate figure captions (a caption may match across pages only once).
    seen_fig, uniq_figs = set(), []
    for f in figures:
        key = (f.get("id"), f.get("page"), Path(f.get("source", "")).name)
        if key not in seen_fig:
            seen_fig.add(key)
            uniq_figs.append(f)

    index = {
        "source_files": source_files,
        "sections": uniq_sections,
        "figures": uniq_figs,
        "image_files": image_files,
        "page_count": len(all_pages),
        "total_chars": sum(p.get("char_count", 0) for p in all_pages),
        "extraction_engine": "fitz" if use_fitz else "pdftotext",
        "note": ("Embedded-image extraction active (PyMuPDF)."
                 if use_fitz else
                 "PyMuPDF unavailable: caption/page extraction only; use case-provided figure images or pdftoppm page renders."),
    }
    C.save_json(work_dir / "source_index.json", index)
    (work_dir / "source_text.txt").write_text("\n\n".join(full_text_lines), encoding="utf-8")
    return index


def _summarize(index: Dict[str, Any]) -> str:
    lines = [
        "source files: %d" % len(index["source_files"]),
        "pages/chunks: %d, total chars: %d" % (index["page_count"], index["total_chars"]),
        "sections: %d" % len(index["sections"]),
        "figures/tables: %d" % len(index["figures"]),
        "companion image files: %d" % len(index["image_files"]),
        "engine: %s" % index["extraction_engine"],
    ]
    for f in index["figures"][:20]:
        lines.append("  [%s] %s: %s (p.%s)" % (f.get("kind"), f.get("id"), (f.get("caption") or "")[:60], f.get("page")))
    return "\n".join(lines)


def main() -> int:
    ap = argparse.ArgumentParser(description="Extract source material into a searchable index")
    ap.add_argument("--input-dir", help="input directory (default /input)")
    ap.add_argument("--work-dir", help="work directory (default /app/work)")
    ap.add_argument("--output-dir", help="output directory (default /app/output)")
    ap.add_argument("--quiet", action="store_true")
    args = ap.parse_args()
    input_dir, work_dir, _ = C.resolve_dirs(args)
    index = build_source_index(input_dir, work_dir)
    if not args.quiet:
        print(_summarize(index))
    C.log("wrote %s and %s" % (work_dir / "source_index.json", work_dir / "source_text.txt"))
    return 0


if __name__ == "__main__":
    sys.exit(main())
