"""Shared utilities for the ``academic-ppt-template-fit`` skill pipeline.

All pipeline scripts import this module from the same ``scripts/`` directory.
It centralizes the parts that must behave identically across stages:

* portable path resolution (container ``/app`` layout vs. local trees),
* JSON load/save with atomic writes,
* subprocess execution with timeout,
* system-tool / Python-library / font detection (``fc-list``),
* EMU <-> points/inches conversions,
* OOXML parsing helpers (theme colors & fonts, placeholder geometry),
* deterministic text-fit estimation (CJK / Latin aware) used by both the
  builder and the auditor.

Design rule: nothing here hardcodes a personal path, a font, or a credential.
Missing tools and libraries degrade gracefully to an honest ``unavailable``.
"""

from __future__ import annotations

import json
import os
import re
import shutil
import subprocess
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional

try:
    from lxml import etree  # type: ignore
except Exception:  # pragma: no cover
    etree = None

# Skill root == parent of scripts/ (i.e. the SKILL.md directory).
SKILL_ROOT = Path(__file__).resolve().parent.parent

EMU_PER_INCH = 914400
EMU_PER_PT = 12700.0
PT_PER_INCH = 72.0
INCH_PER_EMU = 1.0 / EMU_PER_INCH
PT_PER_EMU = 1.0 / EMU_PER_PT


# --------------------------------------------------------------------------- #
# Logging
# --------------------------------------------------------------------------- #
def log(msg: str) -> None:
    print("[%s] %s" % (Path(sys.argv[0]).name, msg), file=sys.stderr, flush=True)


# --------------------------------------------------------------------------- #
# JSON
# --------------------------------------------------------------------------- #
def load_json(path: Path, default: Any = None) -> Any:
    path = Path(path)
    if not path.exists():
        return default
    with open(path, "r", encoding="utf-8") as f:
        return json.load(f)


def save_json(path: Path, obj: Any) -> Path:
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_name(path.name + ".tmp")
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(obj, f, ensure_ascii=False, indent=2)
        f.write("\n")
    os.replace(tmp, path)
    return path


# --------------------------------------------------------------------------- #
# Paths
# --------------------------------------------------------------------------- #
def _pick(value: Optional[str], env: str, default: str) -> Path:
    if value:
        return Path(value).expanduser()
    if os.environ.get(env):
        return Path(os.environ[env]).expanduser()
    return Path(default)


def resolve_dirs(args: Any = None) -> tuple:
    """Return ``(input_dir, work_dir, output_dir)`` as Path objects.

    Precedence: CLI flag > environment variable > platform default.
    Platform defaults follow the Harbor runtime contract (``/input``,
    ``/app/work``, ``/app/output``); a local tree overrides them via flags.
    ``work_dir`` and ``output_dir`` are created if absent.
    """
    a = args if args is not None else {}
    get = (lambda k: getattr(a, k, None)) if not isinstance(a, dict) else (lambda k: a.get(k))
    input_dir = _pick(get("input_dir"), "SKILL_INPUT_DIR", "/input")
    work_dir = _pick(get("work_dir"), "SKILL_WORK_DIR", "/app/work")
    output_dir = _pick(get("output_dir"), "SKILL_OUTPUT_DIR", "/app/output")
    work_dir.mkdir(parents=True, exist_ok=True)
    output_dir.mkdir(parents=True, exist_ok=True)
    return input_dir, work_dir, output_dir


# --------------------------------------------------------------------------- #
# Subprocess
# --------------------------------------------------------------------------- #
def run_cmd(cmd: List[str], timeout: int = 240, cwd: Optional[Path] = None) -> tuple:
    """Run a command; return ``(returncode, stdout, stderr)``.

    Never raises on missing binary or timeout; callers decide how to degrade.
    """
    try:
        p = subprocess.run(cmd, capture_output=True, text=True, timeout=timeout, cwd=str(cwd) if cwd else None)
        return p.returncode, p.stdout or "", p.stderr or ""
    except FileNotFoundError:
        return 127, "", "command not found: %s" % cmd[0]
    except subprocess.TimeoutExpired:
        return 124, "", "timeout after %ds: %s" % (timeout, cmd[0])


def find_tool(*names: str) -> Optional[str]:
    for n in names:
        p = shutil.which(n)
        if p:
            return p
    return None


# --------------------------------------------------------------------------- #
# Environment detection
# --------------------------------------------------------------------------- #
def detect_libs() -> Dict[str, bool]:
    result: Dict[str, bool] = {}
    for label, mod in [
        ("python-pptx", "pptx"),
        ("pymupdf", "fitz"),
        ("pdfplumber", "pdfplumber"),
        ("Pillow", "PIL"),
        ("lxml", "lxml"),
        ("matplotlib", "matplotlib"),
        ("python-docx", "docx"),
    ]:
        try:
            __import__(mod)
            result[label] = True
        except Exception:
            result[label] = False
    return result


def _family_lists(families: List[str]) -> Dict[str, List[str]]:
    def pick(pattern: str) -> List[str]:
        rx = re.compile(pattern, re.I)
        return [f for f in families if rx.search(f)]

    return {
        "cjk_sans": pick(r"Noto Sans CJK|Droid Sans Fallback|Source Han Sans|WenQuanYi|YaHei|PingFang|SimHei|Noto Sans SC|Heiti"),
        "cjk_serif": pick(r"Noto Serif CJK|Source Han Serif|SimSun|Ming|Song|Kaiti|KaiMing|FangSong|AR PL|UMing|Sungti"),
        "latin_sans": pick(r"^(Arial|Liberation Sans|DejaVu Sans|Noto Sans|Roboto|Open Sans|Helvetica)"),
        "latin_serif": pick(r"^(Times|Liberation Serif|DejaVu Serif|Noto Serif|Cambria|Georgia)"),
    }


def detect_fonts() -> Dict[str, Any]:
    """Enumerate installed fonts via ``fc-list`` (degrading to empty lists)."""
    fc = find_tool("fc-list")
    families: List[str] = []
    files: Dict[str, List[str]] = {}
    if fc:
        rc, out, _ = run_cmd([fc, "--format", "%{family}\t%{file}\n"], timeout=60)
        if rc == 0:
            seen = set()
            for line in out.splitlines():
                if "\t" not in line:
                    continue
                fam, fpath = line.split("\t", 1)
                fam = fam.strip()
                fpath = fpath.strip()
                if not fam:
                    continue
                if fam not in seen:
                    seen.add(fam)
                    families.append(fam)
                files.setdefault(fam, [])
                if fpath not in files[fam]:
                    files[fam].append(fpath)
    families.sort()
    info = _family_lists(families)
    info["families"] = families
    info["files"] = files
    return info


def detect_tools() -> Dict[str, Optional[str]]:
    return {
        "soffice": find_tool("soffice", "libreoffice"),
        "pdftotext": find_tool("pdftotext"),
        "pdftoppm": find_tool("pdftoppm"),
        "fc-list": find_tool("fc-list"),
        "gs": find_tool("gs"),
    }


# --------------------------------------------------------------------------- #
# Units
# --------------------------------------------------------------------------- #
def emu_to_in(emu) -> float:
    return float(emu) * INCH_PER_EMU


def emu_to_pt(emu) -> float:
    return float(emu) * PT_PER_EMU


def pt_to_emu(pt) -> int:
    return int(round(float(pt) * EMU_PER_PT))


def in_to_emu(inches) -> int:
    return int(round(float(inches) * EMU_PER_INCH))


# --------------------------------------------------------------------------- #
# OOXML parsing helpers
# --------------------------------------------------------------------------- #
def qn(tag: str) -> str:
    from pptx.oxml.ns import qn as _qn
    return _qn(tag)


def find_child(parent, localname: str):
    if parent is None:
        return None
    for c in parent:
        if etree.QName(c).localname == localname:
            return c
    return None


def find_descendant(parent, path: tuple):
    cur = parent
    for ln in path:
        cur = find_child(cur, ln)
        if cur is None:
            return None
    return cur


def _emu_or_none(v: Optional[str]) -> Optional[float]:
    return round(int(v) / EMU_PER_INCH, 4) if v is not None else None


def parse_placeholder_sp(sp) -> Optional[Dict[str, Any]]:
    """Parse one ``<p:sp>`` element; return placeholder info or None.

    Raw-XML parsing is used deliberately: python-pptx exposes different
    placeholder APIs for master/layout/slide objects, while the XML is
    identical and stable.
    """
    ph = find_descendant(sp, ("nvSpPr", "nvPr", "ph"))
    if ph is None:
        return None
    cNvPr = find_descendant(sp, ("nvSpPr", "cNvPr"))
    xfrm = find_descendant(sp, ("spPr", "xfrm"))
    off = find_child(xfrm, "off") if xfrm is not None else None
    ext = find_child(xfrm, "ext") if xfrm is not None else None
    ptype = ph.get("type")
    # OOXML: an omitted ``type`` on a placeholder means ``body``.
    if ptype is None:
        ptype = "body" if ph.get("idx") is not None else ""
    return {
        "type": ptype,
        "idx": ph.get("idx"),
        "name": (cNvPr.get("name") if cNvPr is not None else None) or "",
        "left_in": _emu_or_none(off.get("x")) if off is not None else None,
        "top_in": _emu_or_none(off.get("y")) if off is not None else None,
        "width_in": _emu_or_none(ext.get("cx")) if ext is not None else None,
        "height_in": _emu_or_none(ext.get("cy")) if ext is not None else None,
    }


def _clr_val(color_el) -> Optional[str]:
    srgb = find_child(color_el, "srgbClr")
    if srgb is not None:
        return srgb.get("val")
    sysc = find_child(color_el, "sysClr")
    if sysc is not None:
        return sysc.get("lastClr") or sysc.get("val")
    return None


def parse_theme(prs) -> Dict[str, Any]:
    """Read the first master's theme: color scheme + major/minor fonts.

    Falls back to ``{'colors': {}, 'fonts': {}}`` on any error so callers can
    continue and record the failure honestly.
    """
    try:
        from pptx.opc.constants import RELATIONSHIP_TYPE as RT

        master = prs.slide_masters[0]
        tp = master.part.part_related_by(RT.THEME)
        root = etree.fromstring(tp.blob)
        te = find_child(root, "themeElements")
        cs = find_child(te, "clrScheme") if te is not None else None
        fs = find_child(te, "fontScheme") if te is not None else None

        colors: Dict[str, Optional[str]] = {}
        if cs is not None:
            for c in cs:
                tag = etree.QName(c).localname
                colors[tag] = _clr_val(c)

        fonts: Dict[str, Dict[str, Optional[str]]] = {"major": {}, "minor": {}}
        if fs is not None:
            for key in ("major", "minor"):
                f = find_child(fs, key + "Font")
                if f is not None:
                    la = find_child(f, "latin")
                    ea = find_child(f, "ea")
                    cs2 = find_child(f, "cs")
                    fonts[key] = {
                        "latin": la.get("typeface") if la is not None else None,
                        "ea": ea.get("typeface") if ea is not None else None,
                        "cs": cs2.get("typeface") if cs2 is not None else None,
                    }
        return {
            "name": (cs.get("name") if cs is not None else None),
            "colors": colors,
            "fonts": fonts,
        }
    except Exception as e:  # pragma: no cover - defensive
        return {"name": None, "colors": {}, "fonts": {}, "error": str(e)}


# --------------------------------------------------------------------------- #
# Font mapping
# --------------------------------------------------------------------------- #
def choose_replacement_fonts(font_env: Dict[str, Any], theme_fonts: Dict[str, Any]) -> Dict[str, Any]:
    """Map theme fonts onto installed fonts, recording the substitution.

    Preference order for a missing CJK face: sans -> Noto Sans CJK SC ->
    Droid Sans Fallback -> any cjk_sans; serif -> Noto Serif CJK SC -> any
    cjk_serif. Latin similarly falls back to Liberation/DejaVu/Arial.
    """
    cjk_sans = font_env.get("cjk_sans", []) or []
    cjk_serif = font_env.get("cjk_serif", []) or []
    latin_sans = font_env.get("latin_sans", []) or []
    latin_serif = font_env.get("latin_serif", []) or []

    def first(seq: List[str], *preferred: str) -> Optional[str]:
        for p in preferred:
            for f in seq:
                if f.lower() == p.lower():
                    return f
            for f in seq:
                if p.lower() in f.lower():
                    return f
        return seq[0] if seq else None

    def is_installed(name: Optional[str]) -> bool:
        return bool(name) and any(f.lower() == name.lower() for f in font_env.get("families", []))

    def map_latin(name: Optional[str], want_serif: bool) -> Optional[str]:
        if is_installed(name):
            return name
        return first(latin_serif if want_serif else latin_sans,
                     "Noto Serif" if want_serif else "Noto Sans",
                     "Liberation Serif" if want_serif else "Liberation Sans",
                     "DejaVu Serif" if want_serif else "DejaVu Sans",
                     "Arial")

    def map_ea(name: Optional[str], want_serif: bool) -> Optional[str]:
        if is_installed(name):
            return name
        return first(cjk_serif if want_serif else cjk_sans,
                     "Noto Serif CJK SC" if want_serif else "Noto Sans CJK SC",
                     "Noto Serif CJK" if want_serif else "Noto Sans CJK",
                     "Droid Sans Fallback")

    mj = theme_fonts.get("major", {}) or {}
    mn = theme_fonts.get("minor", {}) or {}
    major_serif = bool(mj.get("latin") and re.search(r"serif|times|cambria|georgia|song|ming|kai", (mj.get("latin") or "") + (mj.get("ea") or ""), re.I))
    minor_serif = bool(mn.get("latin") and re.search(r"serif|times|cambria|georgia|song|ming|kai", (mn.get("latin") or "") + (mn.get("ea") or ""), re.I))

    mapping = {
        "major": {
            "theme_latin": mj.get("latin"),
            "theme_ea": mj.get("ea"),
            "use_latin": map_latin(mj.get("latin"), major_serif),
            "use_ea": map_ea(mj.get("ea"), major_serif),
        },
        "minor": {
            "theme_latin": mn.get("latin"),
            "theme_ea": mn.get("ea"),
            "use_latin": map_latin(mn.get("latin"), minor_serif),
            "use_ea": map_ea(mn.get("ea"), minor_serif),
        },
    }
    mapping["_changes"] = [
        {"scope": s, "role": r, "theme": theme, "substitute": use}
        for s in ("major", "minor")
        for r, theme, use in (
            ("latin", mapping[s]["theme_latin"], mapping[s]["use_latin"]),
            ("ea", mapping[s]["theme_ea"], mapping[s]["use_ea"]),
        )
        if theme and use and theme.lower() != use.lower()
    ]
    return mapping


# --------------------------------------------------------------------------- #
# Text-fit estimation (CJK / Latin aware)
# --------------------------------------------------------------------------- #
def _char_width_factor(ch: str) -> float:
    o = ord(ch)
    if ch.isspace():
        return 0.32
    if o < 0x80:
        return 0.52
    if (0x2E80 <= o <= 0x9FFF) or (0xF900 <= o <= 0xFAFF) or (0x3000 <= o <= 0x303F) or (0xFF00 <= o <= 0xFFEF):
        return 1.0
    return 0.52


def estimate_text_fit(text: str, box_w_pt: float, box_h_pt: float, font_pt: float,
                      line_spacing: float = 1.22, insets_pt=(7.2, 7.2, 7.2, 7.2)) -> Dict[str, Any]:
    """Estimate wrapped line count and required height for CJK/Latin text.

    Deterministic greedy word-wrap using per-character width factors. Not a
    font-metric truth, but a reproducible overflow heuristic shared by the
    builder and auditor.
    """
    if not text:
        return {"lines": 0, "required_h_pt": 0.0, "fits": True, "overflow_pt": 0.0}
    avail_w = max(float(box_w_pt) - insets_pt[0] - insets_pt[2], 1.0)
    line_h = float(font_pt) * line_spacing
    lines = 0
    for para in text.split("\n"):
        if para.strip() == "":
            lines += 1
            continue
        cur = 0.0
        ln = 1
        for ch in para:
            w = float(font_pt) * _char_width_factor(ch)
            if cur + w > avail_w and cur > 0.0:
                ln += 1
                cur = w
            else:
                cur += w
        lines += ln
    required = lines * line_h + insets_pt[1] + insets_pt[3]
    fits = required <= float(box_h_pt) + 0.5
    return {"lines": lines, "required_h_pt": round(required, 1), "fits": fits,
            "overflow_pt": round(required - float(box_h_pt), 1)}


# --------------------------------------------------------------------------- #
# Placeholder type name mapping (OOXML ST_PlaceholderType tokens)
# --------------------------------------------------------------------------- #
PH_TYPES = {
    "title": "TITLE",
    "body": "BODY",
    "ctrTitle": "CENTER_TITLE",
    "subTitle": "SUBTITLE",
    "dt": "DATE",
    "ftr": "FOOTER",
    "hdr": "HEADER",
    "sldNum": "SLIDE_NUMBER",
    "pic": "PICTURE",
    "clipArt": "CLIP_ART",
    "dgm": "DIAGRAM",
    "chart": "CHART",
    "tbl": "TABLE",
    "obj": "OBJECT",
    "media": "MEDIA",
    "orgChart": "ORG_CHART",
}


def ph_type_name(oo_type: Optional[str]) -> str:
    return PH_TYPES.get(oo_type or "", (oo_type or "UNKNOWN").upper())
