#!/usr/bin/env python3
"""
bullet_harvest.py — distill a folder of old resumes into a deduplicated
bullet inventory.

Walks a folder of .docx / .pdf / .txt resumes, extracts bullet-like lines,
fuzzy-clusters near-duplicates, and writes one markdown inventory showing
each unique bullet, its frequency across files, and any meaningfully
different wording variants.

Usage:
  python bullet_harvest.py ~/Documents/old_resumes -o harvested_bullets.md

Deps: pip install python-docx pdfplumber rapidfuzz
"""

from __future__ import annotations

import argparse
import re
import sys
from collections import defaultdict
from pathlib import Path

from rapidfuzz import fuzz

BULLET_PREFIX = re.compile(r"^\s*[•▪‣◦o\-\u2013\u2014\*]+\s+")
# Lines that are almost certainly headers/contact/skills, not accomplishment bullets
SKIP_PATTERNS = re.compile(
    r"^(languages|libraries|tools|technical skills|skills|education|experience|"
    r"projects|certifications|summary|professional summary|relevant coursework|"
    r"references|contact)\b[:\s]|@|linkedin\.com|github\.com|^\(?\d{3}\)?[\s.-]?\d{3}",
    re.IGNORECASE,
)
SIMILARITY = 85  # token_set_ratio threshold: same accomplishment, different wording
VARIANT_GAP = 97  # below this, variants are shown; above, treated as identical


def extract_text_lines(path: Path) -> list[str]:
    suffix = path.suffix.lower()
    try:
        if suffix == ".docx":
            from docx import Document
            return [p.text for p in Document(str(path)).paragraphs]
        if suffix == ".pdf":
            import pdfplumber
            lines: list[str] = []
            with pdfplumber.open(str(path)) as pdf:
                for page in pdf.pages:
                    lines.extend((page.extract_text() or "").split("\n"))
            return lines
        if suffix == ".txt":
            return path.read_text(errors="replace").split("\n")
    except Exception as e:
        print(f"  ! skipped {path.name}: {e}", file=sys.stderr)
    return []


def is_bullet(line: str) -> bool:
    stripped = BULLET_PREFIX.sub("", line).strip()
    if not (40 <= len(stripped) <= 500):
        return False
    if SKIP_PATTERNS.search(stripped):
        return False
    # Skill-group lines ("Data Engineering: Snowflake, dbt, ...")
    if ":" in stripped[:32]:
        return False
    # Headline lines ("Data Engineer - Python - SQL - ...")
    if stripped.count(" - ") >= 3 or stripped.count(" | ") >= 2:
        return False
    # Job title lines ending in a state abbreviation ("..., Houston, TX")
    if re.search(r",\s+[A-Z]{2}$", stripped):
        return False
    # Project title lines ("Clinic Revenue Pipeline — Personal Project")
    if re.search(r"[—–-]\s*(Personal|Academic|Team|Capstone|Group)\s+Project\s*$",
                 stripped, re.IGNORECASE):
        return False
    # Accomplishment bullets start with a verb-ish capitalized word and
    # contain lowercase prose (filters out ALL-CAPS headers and name lines)
    letters = [c for c in stripped if c.isalpha()]
    if letters and sum(c.isupper() for c in letters) / len(letters) > 0.4:
        return False
    return True


def normalize(text: str) -> str:
    text = BULLET_PREFIX.sub("", text)
    return re.sub(r"\s+", " ", text).strip()


def harvest(folder: Path) -> dict[str, list[tuple[str, str]]]:
    """Return {cluster_representative: [(variant_text, filename), ...]}"""
    clusters: list[list[tuple[str, str]]] = []
    files = sorted(
        p for p in folder.rglob("*")
        if p.suffix.lower() in (".docx", ".pdf", ".txt") and not p.name.startswith("~$")
    )
    if not files:
        sys.exit(f"No .docx/.pdf/.txt files found under {folder}")
    print(f"Scanning {len(files)} files...")

    for path in files:
        for raw in extract_text_lines(path):
            if not raw or not is_bullet(raw):
                continue
            text = normalize(raw)
            placed = False
            for cluster in clusters:
                if fuzz.token_set_ratio(text.lower(), cluster[0][0].lower()) >= SIMILARITY:
                    cluster.append((text, path.name))
                    placed = True
                    break
            if not placed:
                clusters.append([(text, path.name)])

    # Representative = longest variant (usually the most detailed telling)
    result = {}
    for cluster in clusters:
        rep = max((t for t, _ in cluster), key=len)
        result[rep] = cluster
    return result


def write_inventory(clusters: dict, out_path: Path):
    ordered = sorted(clusters.items(), key=lambda kv: -len(kv[1]))
    with open(out_path, "w") as f:
        f.write("# Harvested Bullet Inventory\n\n")
        f.write(f"Unique accomplishments: {len(ordered)}\n\n")
        f.write("Frequency = how many resume files contained a version of this bullet.\n")
        f.write("High frequency = core story; frequency 1 = rare bullet worth reviewing —\n")
        f.write("either a forgotten gem or something you cut for a reason.\n\n---\n\n")
        for i, (rep, variants) in enumerate(ordered, 1):
            files = sorted({fn for _, fn in variants})
            f.write(f"## {i}. (in {len(files)} file{'s' if len(files) != 1 else ''})\n\n")
            f.write(f"{rep}\n\n")
            shown = set()
            for text, _ in variants:
                if text == rep or text.lower() in shown:
                    continue
                if fuzz.ratio(text.lower(), rep.lower()) < VARIANT_GAP:
                    f.write(f"- *variant:* {text}\n")
                    shown.add(text.lower())
            if shown:
                f.write("\n")
            f.write(f"*sources: {', '.join(files[:6])}"
                    f"{' …' if len(files) > 6 else ''}*\n\n---\n\n")
    print(f"Wrote {len(ordered)} unique bullets to {out_path}")


def main():
    ap = argparse.ArgumentParser(description="Distill old resumes into a bullet inventory.")
    ap.add_argument("folder", help="Folder containing old resumes (searched recursively)")
    ap.add_argument("-o", "--output", default="harvested_bullets.md")
    args = ap.parse_args()
    clusters = harvest(Path(args.folder).expanduser())
    write_inventory(clusters, Path(args.output))


if __name__ == "__main__":
    main()
