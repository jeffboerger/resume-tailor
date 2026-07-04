#!/usr/bin/env python3
"""
cover_letter.py — assemble a tailored one-page cover letter from
master_cover_letter.yaml, using the same JD-matching engine as resume_tailor.

The engine picks: opener (by role family) + [WHY THIS COMPANY] slot (always
left for YOU to fill — never send a letter with brackets in it) + the two
proof blocks that best match the JD + a closer (local variant for Central
Florida employers).

Usage:
  python cover_letter.py --jd jd.txt --company Disney --role "Data Engineer"
  python cover_letter.py --url "https://boards.greenhouse.io/..." --company Acme --role "Data Engineer"

Deps: same as resume_tailor (pyyaml, python-docx, rapidfuzz, requests, bs4)
"""

from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

import yaml
from docx import Document
from docx.shared import Pt, Inches

# Shared engine — same folder, same matching logic as the resume
from resume_tailor import (load_corpus, find_keywords, score_item,
                           fetch_jd_from_url, resolve_keywords_dir)


def pick_role_family(role: str) -> str:
    r = role.lower()
    if "analyst" in r:
        return "data_analyst"
    if "software" in r or "swe" in r:
        return "swe"
    return "data_engineer"


def assemble(master: dict, jd_kw: dict, company: str, role: str) -> list[str]:
    fam = pick_role_family(role)
    fmt = lambda s: re.sub(r"\s+", " ", s).strip().format(company=company, role=role)

    blocks = sorted(master["proof_blocks"],
                    key=lambda b: -score_item(b["tags"], jd_kw))
    chosen = blocks[:2]

    is_local = any(k.lower() in company.lower() for k in master["local_keywords"]) or \
               any(k.lower() in " ".join(jd_kw) for k in master["local_keywords"])
    closer = master["closers"]["local" if is_local else "default"]

    return ([master["greeting"].format(company=company),
             fmt(master["openers"][fam]),
             fmt(master["why_company_slot"])]
            + [fmt(b["text"]) for b in chosen]
            + [fmt(closer)],
            [b["name"] for b in chosen], is_local)


def write_docx(paragraphs: list[str], signature: str, path: Path):
    doc = Document()
    for s in doc.sections:
        s.top_margin = s.bottom_margin = Inches(0.8)
        s.left_margin = s.right_margin = Inches(1.0)
    style = doc.styles["Normal"]
    style.font.name = "Calibri"
    style.font.size = Pt(11)
    for text in paragraphs:
        p = doc.add_paragraph(text)
        p.paragraph_format.space_after = Pt(10)
    for line in signature.strip().split("\n"):
        p = doc.add_paragraph(line)
        p.paragraph_format.space_after = Pt(0)
    doc.save(path)


def main():
    ap = argparse.ArgumentParser(description="Tailor a cover letter to a JD.")
    ap.add_argument("--jd")
    ap.add_argument("--url")
    ap.add_argument("--company", required=True)
    ap.add_argument("--role", required=True)
    ap.add_argument("--master", default="master_cover_letter.yaml")
    ap.add_argument("--keywords-dir", default="data")
    ap.add_argument("--outdir", default="output")
    args = ap.parse_args()

    if args.url:
        jd_text = fetch_jd_from_url(args.url)
    elif args.jd:
        jd_text = Path(args.jd).read_text()
    else:
        sys.exit("Provide --jd or --url")

    corpus = load_corpus(resolve_keywords_dir(args.keywords_dir),
                         Path("keyword_frequencies.csv"))
    jd_kw = find_keywords(corpus, jd_text)
    master = yaml.safe_load(Path(args.master).read_text())

    paragraphs, block_names, is_local = assemble(master, jd_kw, args.company, args.role)

    outdir = Path(args.outdir)
    outdir.mkdir(exist_ok=True)
    slug = lambda s: "".join(w[:1].upper() + w[1:] for w in re.split(r"[^A-Za-z0-9]+", s) if w)
    path = outdir / f"Boerger_CoverLetter_{slug(args.company)}_{slug(args.role)}.docx"
    write_docx(paragraphs, master["signature"], path)

    print(f"Letter:  {path}")
    print(f"Blocks:  {', '.join(block_names)}  |  closer: {'local' if is_local else 'default'}")
    print("\n>>> OPEN IT AND FILL THE [WHY THIS COMPANY] SLOT BEFORE SENDING <<<")


if __name__ == "__main__":
    main()
