#!/usr/bin/env python3
"""Submission compliance scanner.

Checks the submission directory against the Harbor hard limits and safety
rules, then exits non-zero if anything fails:

  * zero binary files (extension blocklist + NUL-byte content probe),
  * <= 50 UTF-8 text files, each <= 500 KB, total <= 2 MB,
  * no symbolic links,
  * ``SKILL.md`` has valid YAML frontmatter (name + description),
  * every ``.py`` compiles and ``--help`` exits 0,
  * no credentials / API keys / session paths.

Usage:  python3 check_submission_compliance.py [SUBMISSION_DIR]
"""

from __future__ import annotations

import argparse
import re
import subprocess
import sys
from pathlib import Path
from typing import Any, Dict, List, Tuple

BINARY_EXT = {
    ".pptx", ".pptm", ".potx", ".pdf", ".docx", ".docm", ".dotx", ".xlsx", ".xlsm",
    ".png", ".jpg", ".jpeg", ".gif", ".tif", ".tiff", ".bmp", ".webp", ".ico",
    ".zip", ".gz", ".tgz", ".tar", ".7z", ".rar", ".pyc", ".pyo", ".so", ".dll",
    ".exe", ".bin", ".woff", ".woff2", ".ttf", ".otf", ".mp4", ".mp3", ".wav",
}
SECRET_RE = re.compile(
    r"(github_pat_[A-Za-z0-9_\-]+|ghp_[A-Za-z0-9]{20,}|gho_[A-Za-z0-9]{20,}|"
    r"sk-[A-Za-z0-9]{20,}|asp_[a-f0-9]{32,}|AKIA[0-9A-Z]{16}|"
    r"Bearer\s+[A-Za-z0-9_\-\.]{20,}|-----BEGIN [A-Z ]*PRIVATE KEY-----)",
    re.I,
)
SESSION_PATH_RE = re.compile(r"/(bohr-workspace|run/csi|Users/[A-Za-z]|home/[A-Za-z]+)/|C:\\Users\\")


def _scan_files(root: Path) -> Tuple[List[Path], List[str]]:
    files: List[Path] = []
    errors: List[str] = []
    for p in sorted(root.rglob("*")):
        if "__pycache__" in p.parts or ".git" in p.parts or ".DS_Store" in p.parts:
            continue
        if p.is_symlink():
            errors.append("symlink found: %s" % p.relative_to(root))
            continue
        if p.is_file():
            files.append(p)
    return files, errors


def _is_binary(path: Path) -> bool:
    if path.suffix.lower() in BINARY_EXT:
        return True
    try:
        data = path.read_bytes()
    except OSError:
        return True
    if b"\x00" in data:
        return True
    # decode the whole file (a truncated multi-byte char at an arbitrary
    # 1-KB boundary must not be mistaken for a binary file)
    try:
        data.decode("utf-8")
        return False
    except UnicodeDecodeError:
        return True


def _check_frontmatter(root: Path) -> List[str]:
    errors: List[str] = []
    skill = root / "SKILL.md"
    if not skill.exists():
        return ["SKILL.md missing"]
    text = skill.read_text(encoding="utf-8", errors="replace")
    if not text.startswith("---"):
        return ["SKILL.md has no YAML frontmatter (must start with ---)"]
    try:
        import yaml
        end = text.find("\n---", 3)
        if end < 0:
            return ["SKILL.md frontmatter not closed"]
        fm = yaml.safe_load(text[3:end])
        if not isinstance(fm, dict):
            return ["SKILL.md frontmatter is not a mapping"]
        for key in ("name", "description"):
            if not fm.get(key):
                errors.append("SKILL.md frontmatter missing non-empty '%s'" % key)
    except Exception as e:
        errors.append("SKILL.md frontmatter parse failed: %s" % e)
    return errors


def _check_scripts(root: Path) -> List[str]:
    import os
    errors: List[str] = []
    env = dict(os.environ, PYTHONDONTWRITEBYTECODE="1")
    for py in sorted((root / "scripts").glob("*.py")):
        try:
            compile(py.read_text(encoding="utf-8"), str(py), "exec")
        except (SyntaxError, UnicodeDecodeError) as e:
            errors.append("%s fails to compile: %s" % (py.name, e))
            continue
        try:
            p = subprocess.run([sys.executable, str(py), "--help"], capture_output=True,
                               text=True, timeout=60, env=env)
            if p.returncode != 0:
                errors.append("%s --help exits %d: %s" % (py.name, p.returncode, p.stderr.strip()[:200]))
        except subprocess.TimeoutExpired:
            errors.append("%s --help timed out" % py.name)
    return errors


def _check_content(root: Path, files: List[Path]) -> List[str]:
    errors: List[str] = []
    for f in files:
        try:
            text = f.read_text(encoding="utf-8", errors="replace")
        except OSError:
            continue
        for m in SECRET_RE.finditer(text):
            errors.append("%s: credential-like value (%s...)" % (f.relative_to(root), m.group(0)[:24]))
        for m in SESSION_PATH_RE.finditer(text):
            errors.append("%s: hardcoded/session path %s" % (f.relative_to(root), m.group(0)))
    return errors


def main() -> int:
    ap = argparse.ArgumentParser(description="Check submission directory compliance")
    ap.add_argument("submission_dir", nargs="?", default=None)
    args = ap.parse_args()
    root = Path(args.submission_dir).resolve() if args.submission_dir else Path(__file__).resolve().parent.parent

    # remove bytecode caches left by earlier runs so they are neither scanned
    # nor shipped
    import shutil
    for d in root.rglob("__pycache__"):
        shutil.rmtree(d, ignore_errors=True)

    files, errors = _scan_files(root)
    binaries = [f for f in files if _is_binary(f)]
    if binaries:
        errors.append("binary files: " + ", ".join(str(f.relative_to(root)) for f in binaries))

    total = sum(f.stat().st_size for f in files)
    big = [f for f in files if f.stat().st_size > 500 * 1024]
    if len(files) > 50:
        errors.append("too many files: %d > 50" % len(files))
    if big:
        errors.append("files >500KB: " + ", ".join(str(f.relative_to(root)) for f in big))
    if total > 2 * 1024 * 1024:
        errors.append("total size %.1f KB > 2048 KB" % (total / 1024))

    errors.extend(_check_frontmatter(root))
    errors.extend(_check_scripts(root))
    errors.extend(_check_content(root, files))

    print("submission dir : %s" % root)
    print("text files     : %d (<=50 required)" % len(files))
    print("total size     : %.1f KB (<=2048 required)" % (total / 1024))
    print("binaries       : %d" % len(binaries))
    print("symlinks       : %d" % sum(1 for e in errors if "symlink" in e))
    if errors:
        print("\nFAIL (%d issues):" % len(errors))
        for e in errors:
            print("  - " + e)
        return 1
    print("\nPASS: submission directory is compliant.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
