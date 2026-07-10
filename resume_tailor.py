#!/usr/bin/env python3
"""
resume_tailor.py — generate a job-specific resume from a master YAML.

Pipeline:
  1. Load JD (--jd file or --url)
  2. Extract JD keywords using the keyword_finder corpus (word-boundary +
     fuzzy matching, weighted by category)
  3. Score every bullet/project/skill in master_resume.yaml by tag overlap
  4. Reorder: projects ranked by relevance, skills front-loaded, headline
     and summary keyword-matched — NOTHING is ever invented, only selected
  5. Write Boerger_Resume_{Company}_{Role}.docx + a tailoring report

Usage:
  python resume_tailor.py --jd jd.txt --company Disney --role "Data Engineer"
  python resume_tailor.py --url https://boards.greenhouse.io/... --company NBCU --role "Data Engineer"

Deps: pip install pyyaml python-docx rapidfuzz requests beautifulsoup4
"""

from __future__ import annotations

import argparse
import csv
import json
import re
import sys
from collections import Counter
from pathlib import Path

import requests
import yaml
from bs4 import BeautifulSoup
from rapidfuzz import fuzz
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH

# ---------------------------------------------------------------------------
# Keyword corpus
# ---------------------------------------------------------------------------

# Categories that matter most for DE/DA screening get heavier weight.
CATEGORY_WEIGHTS = {
    "data engineering": 3.0,
    "etl tools": 3.0,
    "databases": 2.5,
    "cloud services": 2.5,
    "big data frameworks": 2.5,
    "programming languages": 2.0,
    "python libraries": 2.0,
    "analytics": 2.0,
    "visualization tools": 2.0,
    "data governance": 1.5,
    "data science": 1.5,
    "mlops": 1.5,
    "concepts": 1.0,
    "advanced concepts": 1.0,
    "soft skills": 0.5,
}
DEFAULT_WEIGHT = 1.0

# Short/ambiguous tokens that only count as exact word-boundary matches.
NOISE = {"or", "ar", "rn", "pr", "ui", "os", "gui", "c", "r", "e", "go",
         "lan", "flex", "art", "creative", "abuse"}


def load_frequencies(path: Path) -> dict[str, float]:
    """keyword -> pct_of_jds from a jd_harvest keyword_frequencies.csv"""
    freqs: dict[str, float] = {}
    with open(path, newline="", encoding="utf-8-sig") as f:
        for row in csv.DictReader(f):
            try:
                freqs[row["keyword"].lower().strip()] = float(row["pct_of_jds"])
            except (KeyError, ValueError):
                continue
    return freqs



def resolve_keywords_dir(arg: str) -> Path:
    """Resolve the corpus location: the given path if it exists, else the
    sibling keyword_finder repo. Keeps one source of truth for the corpus."""
    p = Path(arg)
    if p.is_dir():
        return p
    sibling = Path(__file__).resolve().parent.parent / "keyword_finder" / "data"
    if sibling.is_dir():
        return sibling
    sys.exit(f"Keyword corpus not found: tried '{p}' and '{sibling}'. "
             "Pass --keywords-dir explicitly.")


def load_corpus(data_dir: Path, freq_path: Path | None = None) -> dict[str, float]:
    """Load keyword -> weight from the keyword_finder CSVs.

    If a jd_harvest frequency file is provided, blend market frequency into
    the weights gently: multiplier ranges 0.7x (never seen in target-market
    JDs) to 1.2x (seen in 50%+). Deliberately mild — frequency data reflects
    whatever market the harvested JDs came from, which may lag the current
    target."""
    corpus: dict[str, float] = {}
    weighted = data_dir / "data_jobs_keywords.csv"
    if weighted.exists():
        with open(weighted, newline="", encoding="utf-8-sig") as f:
            for row in csv.reader(f):
                if not row or row[0].lower().strip() == "keyword":
                    continue
                kw = row[0].lower().strip()
                cat = row[1].lower().strip() if len(row) > 1 else ""
                corpus[kw] = CATEGORY_WEIGHTS.get(cat, DEFAULT_WEIGHT)
    for name, w in (("industry_keywords.csv", 1.0), ("soft_skills_keywords.csv", 0.5)):
        p = data_dir / name
        if p.exists():
            with open(p, newline="", encoding="utf-8-sig") as f:
                for row in csv.reader(f):
                    if not row or row[0].lower().strip() == "keyword":
                        continue
                    corpus.setdefault(row[0].lower().strip(), w)
    if not corpus:
        sys.exit(f"No keyword CSVs found in {data_dir}")
    if freq_path and freq_path.exists():
        freqs = load_frequencies(freq_path)
        for kw in corpus:
            pct = freqs.get(kw, 0.0)
            corpus[kw] *= 0.7 + min(pct, 50.0) / 100.0
        print(f"Blended market frequencies from {freq_path.name} "
              f"({len(freqs)} keywords)")
    return corpus


# ---------------------------------------------------------------------------
# JD ingestion
# ---------------------------------------------------------------------------

def fetch_jd_from_url(url: str) -> str:
    """Fetch a JD. Uses Greenhouse/Lever JSON APIs when possible (clean text,
    no nav junk); falls back to HTML text extraction."""
    headers = {"User-Agent": "Mozilla/5.0"}

    gh = re.search(r"greenhouse\.io/(?:embed/job_app\?.*token=|(?:[\w-]+)/jobs/)(\d+)", url)
    board = re.search(r"boards\.greenhouse\.io/([\w-]+)/jobs/(\d+)", url)
    if board:
        api = f"https://boards-api.greenhouse.io/v1/boards/{board.group(1)}/jobs/{board.group(2)}"
        r = requests.get(api, headers=headers, timeout=20)
        if r.ok:
            content = r.json().get("content", "")
            return BeautifulSoup(content, "html.parser").get_text(" ", strip=True)

    lever = re.search(r"jobs\.lever\.co/([\w-]+)/([\w-]+)", url)
    if lever:
        api = f"https://api.lever.co/v0/postings/{lever.group(1)}/{lever.group(2)}"
        r = requests.get(api, headers=headers, timeout=20)
        if r.ok:
            j = r.json()
            parts = [j.get("descriptionPlain", "")]
            for lst in j.get("lists", []):
                parts.append(lst.get("text", ""))
                parts.append(BeautifulSoup(lst.get("content", ""), "html.parser").get_text(" ", strip=True))
            return "\n".join(parts)

    ashby = re.search(r"jobs\.ashbyhq\.com/([\w.-]+)/([0-9a-f-]{36})", url)
    if ashby:
        org, job_id = ashby.group(1), ashby.group(2)
        # Same posting API jobhunt.py uses for Ashby boards
        api = f"https://api.ashbyhq.com/posting-api/job-board/{org}?includeCompensation=true"
        r = requests.get(api, headers=headers, timeout=20)
        if r.ok:
            for job in r.json().get("jobs", []):
                if job.get("id") == job_id:
                    html = job.get("descriptionHtml") or job.get("descriptionPlain", "")
                    return BeautifulSoup(html, "html.parser").get_text(" ", strip=True)
        # Fallback: Ashby embeds the full JD in the page's meta description
        r = requests.get(url, headers=headers, timeout=20)
        if r.ok:
            soup = BeautifulSoup(r.text, "html.parser")
            meta = soup.find("meta", attrs={"name": "description"}) or \
                   soup.find("meta", attrs={"property": "og:description"})
            if meta and meta.get("content"):
                return meta["content"]

    r = requests.get(url, headers=headers, timeout=20)
    r.raise_for_status()
    soup = BeautifulSoup(r.text, "html.parser")
    for tag in soup(["script", "style", "nav", "header", "footer"]):
        tag.decompose()
    return soup.get_text(" ", strip=True)


# ---------------------------------------------------------------------------
# Matching (word-boundary exact first, fuzzy as fallback)
# ---------------------------------------------------------------------------

def find_keywords(corpus: dict[str, float], text: str) -> dict[str, float]:
    """Return {keyword: weight} for corpus keywords present in text.
    Word-boundary regex for exact matches; token_set_ratio fuzzy fallback
    for multi-word keywords only (prevents java->javascript bleed)."""
    text_l = text.lower()
    found: dict[str, float] = {}
    for kw, w in corpus.items():
        if kw in NOISE:
            continue
        if re.search(r"(?<![a-z0-9])" + re.escape(kw) + r"(?:s|es)?(?![a-z0-9])", text_l):
            found[kw] = w
        elif " " in kw and len(kw) > 8:
            if fuzz.partial_ratio(kw, text_l) >= 95:
                found[kw] = w
    return found


def score_item(tags: list[str], jd_kw: dict[str, float]) -> float:
    """Relevance of one bullet/project to the JD, via tag<->keyword overlap."""
    score = 0.0
    for tag in tags:
        t = tag.lower()
        if t in jd_kw:
            score += jd_kw[t]
            continue
        for kw, w in jd_kw.items():
            if fuzz.token_set_ratio(t, kw) >= 90:
                score += w * 0.8
                break
    return score


# ---------------------------------------------------------------------------
# Tailoring logic — selection and reordering only
# ---------------------------------------------------------------------------

def tailor(master: dict, jd_kw: dict[str, float], role: str) -> dict:
    out = {"contact": master["contact"], "education": master["education"]}

    # Headline: base + top matched skills from the truthful pool
    pool = master["headline_skills_pool"]
    ranked_pool = sorted(pool, key=lambda s: -score_item([s], jd_kw))
    matched_sk = [s for s in ranked_pool if score_item([s], jd_kw) > 0][:5]
    if len(matched_sk) < 3:
        matched_sk = ranked_pool[:5]
    role_l = role.lower()
    if "analyst" in role_l:
        base, summary_key = "Data Analyst", "data_analyst"
    elif "software" in role_l or "swe" in role_l:
        base, summary_key = "Software Engineer", "swe"
    else:
        base, summary_key = master["headline_base"], "data_engineer"
    out["headline"] = f"{base} - " + " - ".join(matched_sk)
    out["summary"] = master["summaries"][summary_key].strip()

    # Skills: same items, matched ones first within each line
    skills = {}
    for group, items in master["skills"].items():
        skills[group] = sorted(items, key=lambda s: -score_item([s], jd_kw))
    out["skills"] = skills

    # Experience: keep order (reverse-chron is sacred), rank bullets within
    # each job, drop lowest-scoring bullets below min_bullets only if they
    # score zero — a true zero adds length without relevance
    exp = []
    for job in master["experience"]:
        scored = [(score_item(b["tags"], jd_kw), b) for b in job["bullets"]]
        scored.sort(key=lambda t: -t[0])
        keep = [b for s, b in scored if s > 0]
        if len(keep) < job.get("min_bullets", len(scored)):
            keep = [b for _, b in scored][: max(job.get("min_bullets", 3), len(keep))]
        keep = keep[: job.get("max_bullets", 5)]
        exp.append({**{k: job[k] for k in ("title", "org", "location", "dates")},
                    "bullets": keep})
    out["experience"] = exp

    # Projects: rank whole projects by total relevance, take top N
    max_p = master.get("max_projects", 3)
    ranked = sorted(
        master["projects"],
        key=lambda p: -sum(score_item(b["tags"], jd_kw) for b in p["bullets"]),
    )
    selected = []
    for p in ranked[:max_p]:
        pb = sorted(p["bullets"], key=lambda b: -score_item(b["tags"], jd_kw))
        selected.append({**p, "bullets": pb[: p.get("max_bullets", 5)]})
    out["projects"] = selected
    out["project_scores"] = {
        p["name"]: round(sum(score_item(b["tags"], jd_kw) for b in p["bullets"]), 1)
        for p in master["projects"]
    }
    return out



# ---------------------------------------------------------------------------
# Page budget — simulate rendered height, enforce a page cap by trimming
# ---------------------------------------------------------------------------
# Calibri line heights (pt) at the resume's font sizes; usable page = 720pt
# (11in - 2*0.5in margins). Chars/line measured empirically from renders.
PAGE_PT = 720.0
LH = {"body": 14.0, "heading": 15.0, "name": 24.0, "dates": 13.2}
CHARS_BODY, CHARS_BULLET = 105, 98
import math

def _lines(text, width):
    return max(1, math.ceil(len(re.sub(r"\s+", " ", text).strip()) / width))

def _bullet_h(text):
    return _lines(text, CHARS_BULLET) * LH["body"] + 2   # 2pt space_after

def _job_block_h(job):
    h = LH["body"] + 0 + LH["dates"] + 2                  # title + dates
    return h + sum(_bullet_h(b["text"]) for b in job["bullets"])

def _blocks(t):
    """Atomic layout blocks (heading glue + keep-together), mirroring write_docx."""
    header = LH["name"] + 1 + LH["dates"] + 4 + LH["heading"] + 6
    blocks = [("header", header)]
    blocks.append(("summary", LH["heading"] + 3 + _lines(t["summary"], CHARS_BODY) * LH["body"] + 6))
    skills_h = LH["heading"] + 3 + sum(
        _lines(f"{g}: " + ", ".join(items), CHARS_BODY) * LH["body"] + 1
        for g, items in t["skills"].items()) + 5
    blocks.append(("skills", skills_h))
    for i, job in enumerate(t["experience"]):
        h = _job_block_h(job) + (LH["heading"] + 3 if i == 0 else 0)
        blocks.append((f"exp:{job['org']}", h))
    for i, proj in enumerate(t["projects"]):
        h = _job_block_h(proj) + (LH["heading"] + 3 if i == 0 else 0)
        blocks.append((f"proj:{proj['name']}", h))
    e = t["education"]
    edu = (LH["heading"] + 3 + LH["body"] + LH["dates"] + 2
           + _lines("Relevant coursework: " + e["coursework"], CHARS_BODY) * LH["body"] + 2
           + _lines("Certifications: " + e["certifications"], CHARS_BODY) * LH["body"])
    blocks.append(("education", edu))
    return blocks

def simulate_pages(t):
    """Fill pages block-by-block the way keep_with_next forces Word to."""
    pages, cursor = 1, 0.0
    for _, h in _blocks(t):
        if cursor + h > PAGE_PT and cursor > 0:
            pages += 1
            cursor = 0.0
        cursor += h
    return pages, cursor

def enforce_page_budget(t, jd_kw, max_pages=2):
    """Drop lowest-relevance bullets (respecting floors) until it fits."""
    t["trimmed"] = []
    while True:
        pages, _ = simulate_pages(t)
        if pages <= max_pages:
            return t
        candidates = []   # (score, kind, container, idx)
        for job in t["experience"]:
            if len(job["bullets"]) > 3:   # experience floor
                for i, b in enumerate(job["bullets"]):
                    candidates.append((score_item(b["tags"], jd_kw), job, i))
        for proj in t["projects"]:
            if len(proj["bullets"]) > 2:  # project floor
                for i, b in enumerate(proj["bullets"]):
                    candidates.append((score_item(b["tags"], jd_kw), proj, i))
        if not candidates:
            return t                      # nothing left to trim; accept overflow
        score, container, idx = min(candidates, key=lambda c: c[0])
        cut = container["bullets"].pop(idx)
        name = container.get("org") or container.get("name")
        t["trimmed"].append(f"{name}: {cut['text'][:60].strip()}... (score {score:.1f})")


# ---------------------------------------------------------------------------
# DOCX output (ATS-clean: single column, standard headings, no tables/graphics)
# ---------------------------------------------------------------------------

def _hr(paragraph):
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
    p = paragraph._p.get_or_add_pPr()
    borders = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), "6")
    bottom.set(qn("w:color"), "444444")
    borders.append(bottom)
    p.append(borders)


def write_docx(t: dict, path: Path):
    doc = Document()
    for section in doc.sections:
        section.top_margin = section.bottom_margin = Inches(0.5)
        section.left_margin = section.right_margin = Inches(0.6)

    style = doc.styles["Normal"]
    style.font.name = "Calibri"
    style.font.size = Pt(10)

    def para(text="", bold=False, size=None, space_after=2, italic=False,
             keep_next=False):
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(space_after)
        p.paragraph_format.keep_with_next = keep_next
        r = p.add_run(text)
        r.bold, r.italic = bold, italic
        if size:
            r.font.size = Pt(size)
        return p

    def heading(text):
        # keep_with_next prevents a heading stranded at a page bottom
        # while its content flows to the next page
        p = para(text.upper(), bold=True, size=12, space_after=3,
                 keep_next=True)
        _hr(p)
        return p

    def bullet(text, keep_next=False):
        p = doc.add_paragraph(style="List Bullet")
        p.paragraph_format.space_after = Pt(2)
        p.paragraph_format.keep_together = True   # never split one bullet across pages
        p.paragraph_format.keep_with_next = keep_next
        p.add_run(re.sub(r"\s+", " ", text).strip())

    c = t["contact"]
    name_p = para(c["name"], bold=True, size=18, space_after=1)
    name_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    contact_p = para(
        f"{c['phone']} | {c['email']} | {c['linkedin']} | {c['website']} | {c['github']}",
        size=9.5, space_after=4,
    )
    contact_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    head_p = para(t["headline"], bold=True, size=12, space_after=6)
    head_p.alignment = WD_ALIGN_PARAGRAPH.CENTER

    heading("Professional Summary")
    para(re.sub(r"\s+", " ", t["summary"]), space_after=6)

    heading("Technical Skills")
    for group, items in t["skills"].items():
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(1)
        p.add_run(f"{group}: ").bold = True
        p.add_run(", ".join(items))
    doc.paragraphs[-1].paragraph_format.space_after = Pt(6)

    heading("Experience")
    for job in t["experience"]:
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.keep_with_next = True
        p.add_run(f"{job['title']}, {job['org']}, {job['location']}").bold = True
        para(job["dates"], italic=True, size=9.5, space_after=2, keep_next=True)
        for i, b in enumerate(job["bullets"]):
            bullet(b["text"], keep_next=(i < len(job["bullets"]) - 1))

    heading("Projects")
    for proj in t["projects"]:
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.keep_with_next = True
        p.add_run(f"{proj['name']} - {proj['label']}").bold = True
        para(proj["dates"], italic=True, size=9.5, space_after=2, keep_next=True)
        for i, b in enumerate(proj["bullets"]):
            bullet(b["text"], keep_next=(i < len(proj["bullets"]) - 1))

    heading("Education and Certifications")
    e = t["education"]
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.keep_with_next = True
    p.add_run(f"{e['degree']}, {e['school']}").bold = True
    para(e["date"], italic=True, size=9.5, space_after=2, keep_next=True)
    para("Relevant coursework: " + re.sub(r"\s+", " ", e["coursework"]).strip(),
         keep_next=True)
    p = doc.add_paragraph()
    p.add_run("Certifications: ").bold = True
    p.add_run(re.sub(r"\s+", " ", e["certifications"]).strip())

    doc.save(path)


# ---------------------------------------------------------------------------
# PDF export — LibreOffice if present, else docx2pdf (uses MS Word on macOS)
# ---------------------------------------------------------------------------

def export_pdf(docx_path: Path) -> Path | None:
    import shutil, subprocess
    pdf_path = docx_path.with_suffix(".pdf")
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if soffice:
        subprocess.run(
            [soffice, "--headless", "--convert-to", "pdf",
             "--outdir", str(docx_path.parent), str(docx_path)],
            check=True, capture_output=True,
        )
        return pdf_path if pdf_path.exists() else None
    try:
        from docx2pdf import convert  # requires Microsoft Word installed
        convert(str(docx_path), str(pdf_path))
        return pdf_path if pdf_path.exists() else None
    except ImportError:
        print("PDF skipped: install LibreOffice, or `pip install docx2pdf` (needs MS Word).")
        return None




def coverage_score(jd_kw: dict, text: str) -> float:
    text_l = text.lower()
    hit = sum(w for kw, w in jd_kw.items()
              if re.search(r"(?<![a-z0-9])" + re.escape(kw) + r"(?:s|es)?(?![a-z0-9])", text_l))
    total = sum(jd_kw.values())
    return 100 * hit / total if total else 0

def load_baseline_text(path: Path) -> str:
    if path.suffix.lower() == ".docx":
        from docx import Document as _Doc
        return " ".join(p.text for p in _Doc(str(path)).paragraphs)
    return path.read_text()

# ---------------------------------------------------------------------------
# Report
# ---------------------------------------------------------------------------

def write_report(path: Path, jd_kw: dict, t: dict, resume_text: str,
                 baseline_score: float | None = None):
    resume_l = resume_text.lower()
    have, missing = [], []
    for kw, w in sorted(jd_kw.items(), key=lambda kv: -kv[1]):
        (have if re.search(r"(?<![a-z0-9])" + re.escape(kw) + r"(?:s|es)?(?![a-z0-9])", resume_l)
         else missing).append((kw, w))
    total_w = sum(w for _, w in have) + sum(w for _, w in missing)
    score = 100 * sum(w for _, w in have) / total_w if total_w else 0

    with open(path, "w") as f:
        if baseline_score is not None:
            f.write(f"BASELINE (static resume): {baseline_score:.1f}%\n")
            f.write(f"TAILORED:                 {score:.1f}%  "
                    f"({score - baseline_score:+.1f})\n")
        else:
            f.write(f"WEIGHTED MATCH SCORE: {score:.1f}%\n")
        f.write(f"JD keywords found: {len(jd_kw)} | covered: {len(have)} | gaps: {len(missing)}\n\n")
        f.write("PROJECT RANKING FOR THIS JD:\n")
        for name, s in sorted(t["project_scores"].items(), key=lambda kv: -kv[1]):
            mark = "  [included]" if any(p["name"] == name for p in t["projects"]) else "  [cut]     "
            f.write(f"{mark} {s:>6}  {name}\n")
        f.write("\nGAPS — JD keywords NOT in the tailored resume (review manually;\n")
        f.write("only add ones you can truthfully claim):\n")
        for kw, w in missing[:40]:
            f.write(f"  {kw}  (weight {w})\n")
        pages, last = simulate_pages(t)
        f.write(f"\nPAGE BUDGET: est. {pages} page(s); last page ~{100*last/PAGE_PT:.0f}% full\n")
        for line in t.get("trimmed", []):
            f.write(f"  auto-trimmed: {line}\n")
        f.write("\nCOVERED (top 30 by weight):\n")
        for kw, w in have[:30]:
            f.write(f"  {kw}\n")


# ---------------------------------------------------------------------------

def main():
    ap = argparse.ArgumentParser(description="Tailor resume to a job description.")
    ap.add_argument("--jd", help="Path to JD .txt file")
    ap.add_argument("--url", help="URL of job posting")
    ap.add_argument("--company", required=True)
    ap.add_argument("--role", required=True)
    ap.add_argument("--master", default="master_resume.yaml")
    ap.add_argument("--keywords-dir", default="data", help="keyword_finder data dir")
    ap.add_argument("--outdir", default="output")
    ap.add_argument("--baseline", help="Static resume (.txt/.docx) to score for before/after comparison")
    ap.add_argument("--freq", help="keyword_frequencies.csv from jd_harvest "
                    "(auto-detected in cwd if present; pass 'off' to disable)")
    ap.add_argument("--pdf", action="store_true",
                    help="Also export a PDF alongside the docx")
    args = ap.parse_args()

    if args.url:
        jd_text = fetch_jd_from_url(args.url)
    elif args.jd:
        jd_text = Path(args.jd).read_text()
    else:
        sys.exit("Provide --jd or --url")

    if args.freq == "off":
        freq_path = None
    elif args.freq:
        freq_path = Path(args.freq)
    else:
        freq_path = Path("keyword_frequencies.csv")  # auto-detect
    corpus = load_corpus(resolve_keywords_dir(args.keywords_dir), freq_path)
    jd_kw = find_keywords(corpus, jd_text)
    master = yaml.safe_load(Path(args.master).read_text())
    t = tailor(master, jd_kw, args.role)
    t = enforce_page_budget(t, jd_kw, master.get("max_pages", 2))

    outdir = Path(args.outdir)
    outdir.mkdir(exist_ok=True)
    slug = lambda s: "".join(w[:1].upper() + w[1:] for w in re.split(r"[^A-Za-z0-9]+", s) if w)
    base = f"Boerger_Resume_{slug(args.company)}_{slug(args.role)}"
    docx_path = outdir / f"{base}.docx"
    write_docx(t, docx_path)
    if args.pdf:
        pdf = export_pdf(docx_path)
        if pdf:
            print(f"PDF:     {pdf}")

    # Rebuild plain text of tailored resume for honest before/after scoring
    resume_text = " ".join(
        [t["headline"], t["summary"]]
        + [f"{k}: " + ", ".join(v) for k, v in t["skills"].items()]
        + [b["text"] for j in t["experience"] for b in j["bullets"]]
        + [b["text"] for p in t["projects"] for b in p["bullets"]]
        + [t["education"]["coursework"], t["education"]["certifications"]]
    )
    baseline_score = None
    if args.baseline:
        baseline_score = coverage_score(jd_kw, load_baseline_text(Path(args.baseline)))
    report_path = outdir / f"{base}_report.txt"
    write_report(report_path, jd_kw, t, resume_text, baseline_score)

    print(f"Resume:  {docx_path}")
    print(f"Report:  {report_path}")


if __name__ == "__main__":
    main()
