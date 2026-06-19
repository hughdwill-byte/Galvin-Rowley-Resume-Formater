#!/usr/bin/env python3
"""User-friendly launcher for the Galvin-Rowley shortlist formatter.

V6: source information document is now expected to be named
    gre-shortlist-full-report.docx
It also accepts common Windows/OneDrive copied variants.
"""
from __future__ import annotations

import os
import re
import subprocess
import sys
from datetime import datetime
from pathlib import Path
from typing import Iterable, List, Tuple

ROOT = Path(__file__).resolve().parent
LOG_PATH = ROOT / "formatter_run_log.txt"
SCRIPT_NAME = "shortlist_reformatter.py"
OUTPUT_MAIN = "galvin-rowley-shortlist-report-final.docx"
OUTPUT_ALT = "galvin-rowley-shortlist-report-final-new.docx"

SOURCE_EXACT = [
    "gre-shortlist-full-report.docx",
    "gre-shortlist-full-report (1).docx",
    "gre-shortlist-full-report(1).docx",
    # Tolerate the previous accidental .dox name if it still exists in someone's folder.
    "gre-shortlist-full-report.dox",
    "gre-shortlist-full-report.dox.docx",
    "gre-shortlist-full-report (1).dox",
    "gre-shortlist-full-report(1).dox",
    # Backwards-compatible old names, so existing folders still work.
    "gre-sample shortlist summary from custom gpt-editable.docx",
    "gre-sample shortlist summary from custom gpt-editable (1).docx",
    "gre-sample shortlist summary from custom gpt-editable(1).docx",
]
TEMPLATE_EXACT = [
    "galvin-rowley-shortlist-report-template-edit.docx",
    "galvin-rowley-shortlist-report-template-edit (1).docx",
    "galvin-rowley-shortlist-report-template-edit(1).docx",
]


def log(message: str = "") -> None:
    print(message)
    with LOG_PATH.open("a", encoding="utf-8") as fh:
        fh.write(message + "\n")


def normalise(name: str) -> str:
    name = name.lower().replace("&", " and ")
    # Remove all supported Word-ish extensions, including the requested .dox.
    name = re.sub(r"\.(docx|dox)$", "", name, flags=re.I)
    name = re.sub(r"[^a-z0-9]+", " ", name)
    return re.sub(r"\s+", " ", name).strip()


def all_word_files() -> List[Path]:
    files: List[Path] = []
    for pattern in ("*.docx", "*.dox", "*/*.docx", "*/*.dox"):
        for path in ROOT.glob(pattern):
            if not path.is_file():
                continue
            if path.name.startswith("~$"):
                continue
            if "galvin-rowley-shortlist-report-final" in path.name.lower():
                continue
            files.append(path)
    # Unique, stable order.
    seen = set()
    unique: List[Path] = []
    for path in files:
        key = str(path.resolve()).lower()
        if key not in seen:
            unique.append(path)
            seen.add(key)
    return unique


# Backwards-compatible function name used in the error handler text.
def all_docx_files() -> List[Path]:
    return all_word_files()


def score(path: Path, kind: str) -> int:
    name = normalise(path.name)
    score_value = 0
    if kind == "source":
        positive = ["gre", "shortlist", "full", "report", "sample", "summary", "custom", "gpt", "editable"]
        negative = ["galvin", "rowley", "template", "final", "output"]
    else:
        positive = ["galvin", "rowley", "shortlist", "report", "template", "edit"]
        negative = ["gre", "sample", "custom", "gpt", "full", "final", "output"]
    for token in positive:
        if token in name:
            score_value += 4
    for token in negative:
        if token in name:
            score_value -= 6
    return score_value


def choose_newest(paths: Iterable[Path]) -> Path:
    return sorted(paths, key=lambda p: p.stat().st_mtime, reverse=True)[0]


def find_word_file(kind: str) -> Path:
    exact_names = SOURCE_EXACT if kind == "source" else TEMPLATE_EXACT
    exact_matches: List[Path] = []
    for name in exact_names:
        direct = ROOT / name
        if direct.exists():
            exact_matches.append(direct)
        for nested in ROOT.glob(f"*/{name}"):
            if nested.exists():
                exact_matches.append(nested)
    if exact_matches:
        return choose_newest(exact_matches)

    files = all_word_files()
    if not files:
        raise FileNotFoundError(
            f"No .docx or .dox files were found in this folder or one folder below it: {ROOT}"
        )

    ranked: List[Tuple[int, Path]] = sorted(((score(p, kind), p) for p in files), key=lambda item: item[0], reverse=True)
    best_score = ranked[0][0]
    best = [p for s, p in ranked if s == best_score]
    if best_score <= 0:
        found = "\n".join(f"  - {p.relative_to(ROOT)}" for p in files)
        raise FileNotFoundError(
            f"Could not identify the {kind} document. Word files found:\n{found}"
        )
    return choose_newest(best)


def ensure_python_docx() -> None:
    try:
        import docx  # noqa: F401
        return
    except Exception:
        log("Installing required package: python-docx")
        with LOG_PATH.open("a", encoding="utf-8") as fh:
            result = subprocess.run(
                [sys.executable, "-m", "pip", "install", "python-docx"],
                stdout=fh,
                stderr=fh,
                text=True,
            )
        if result.returncode != 0:
            raise RuntimeError("Could not install python-docx. See formatter_run_log.txt for details.")


def run() -> int:
    LOG_PATH.write_text("", encoding="utf-8")
    log("Galvin-Rowley Shortlist Report Generator - V6")
    log("==============================================")
    log("Expected source information document: gre-shortlist-full-report.docx")
    log("Also accepted: gre-shortlist-full-report (1).docx / gre-shortlist-full-report(1).docx")
    log(f"Started: {datetime.now():%Y-%m-%d %H:%M:%S}")
    log(f"Folder:  {ROOT}")
    log(f"Python:  {sys.executable}")
    log("")

    script_path = ROOT / SCRIPT_NAME
    if not script_path.exists():
        raise FileNotFoundError(f"{SCRIPT_NAME} is missing from this folder.")

    ensure_python_docx()

    source = find_word_file("source")
    template = find_word_file("template")
    output = ROOT / OUTPUT_MAIN
    if output.exists():
        output = ROOT / OUTPUT_ALT

    log(f"Source information document: {source.name}")
    log(f"Template/style document:     {template.name}")
    log(f"Output document:             {output.name}")
    log("")
    log("Generating report...")

    cmd = [
        sys.executable,
        str(script_path),
        "--source", str(source),
        "--template", str(template),
        "--output", str(output),
    ]
    with LOG_PATH.open("a", encoding="utf-8") as fh:
        result = subprocess.run(cmd, cwd=str(ROOT), stdout=fh, stderr=fh, text=True)
    if result.returncode != 0:
        raise RuntimeError("The formatter failed. See formatter_run_log.txt for details.")

    if not output.exists():
        raise RuntimeError("The formatter finished but the output DOCX was not created.")

    log("")
    log("DONE. Created:")
    log(str(output))
    log("")
    try:
        os.startfile(str(output))  # type: ignore[attr-defined]
    except Exception:
        pass
    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(run())
    except Exception as exc:
        log("")
        log(f"ERROR: {exc}")
        log("")
        log("Word files visible to this launcher:")
        for path in all_word_files():
            try:
                rel = path.relative_to(ROOT)
            except ValueError:
                rel = path
            log(f"  - {rel}")
        log("")
        log("Fix: put gre-shortlist-full-report.dox and the Galvin-Rowley template document in this same folder, then run again.")
        raise SystemExit(1)
