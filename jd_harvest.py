#!/usr/bin/env python3
"""
jd_harvest.py — mine a folder of saved job descriptions to (1) measure how
often each existing corpus keyword appears across real postings, and
(2) discover candidate keywords the corpus doesn't have yet.

Outputs:
  keyword_frequencies.csv  — keyword, category, jd_count, pct  (drop-in data
                             for frequency-weighted scoring)
  candidate_keywords.csv   — new terms ranked by how many JDs contain them
                             (review manually; add keepers to the corpus CSVs)

Usage:
  python jd_harvest.py ~/Documents/saved_jds --keywords-dir ../keyword_finder/data

Deps: pip install python-docx pdfplumber rapidfuzz
"""

from __future__ import annotations

import argparse
import csv
import re
import sys
from collections import Counter, defaultdict
from pathlib import Path

# ---------------------------------------------------------------------------
# Text extraction (same approach as bullet_harvest)
# ---------------------------------------------------------------------------

def extract_text(path: Path) -> str:
    suffix = path.suffix.lower()
    try:
        if suffix == ".docx":
            from docx import Document
            return " ".join(p.text for p in Document(str(path)).paragraphs)
        if suffix == ".pdf":
            import pdfplumber
            with pdfplumber.open(str(path)) as pdf:
                return " ".join((page.extract_text() or "") for page in pdf.pages)
        if suffix in (".txt", ".md"):
            text = path.read_text(errors="replace")
            # skip the metadata header block save_jds prepends (KEY: value lines)
            lines = text.split("\n")
            i = 0
            while i < len(lines) and re.match(r"^[A-Z]+:\s", lines[i]):
                i += 1
            return "\n".join(lines[i:])
    except Exception as e:
        print(f"  ! skipped {path.name}: {e}", file=sys.stderr)
    return ""


# ---------------------------------------------------------------------------
# Corpus loading + matching (word-boundary, plural-tolerant)
# ---------------------------------------------------------------------------

def load_corpus(data_dir: Path) -> dict[str, str]:
    """keyword -> category ('' if uncategorized)"""
    corpus: dict[str, str] = {}
    files = ["data_jobs_keywords.csv", "industry_keywords.csv", "soft_skills_keywords.csv"]
    for name in files:
        p = data_dir / name
        if not p.exists():
            continue
        with open(p, newline="", encoding="utf-8-sig") as f:
            for row in csv.reader(f):
                if not row or row[0].lower().strip() == "keyword":
                    continue
                kw = row[0].lower().strip()
                cat = row[1].lower().strip() if len(row) > 1 else ""
                corpus.setdefault(kw, cat)
    if not corpus:
        sys.exit(f"No keyword CSVs found in {data_dir}")
    return corpus


NOISE = {"c", "r", "e", "go", "or", "ar", "rn", "pr", "ui", "os", "bi",
         "gui", "lan", "flex", "art", "creative"}

def keywords_in(text_l: str, corpus: dict) -> set:
    found = set()
    for kw in corpus:
        if kw in NOISE:
            continue
        if re.search(r"(?<![a-z0-9])" + re.escape(kw) + r"(?:s|es)?(?![a-z0-9])", text_l):
            found.add(kw)
    return found


# ---------------------------------------------------------------------------
# Candidate discovery — n-grams present across multiple JDs, not in corpus
# ---------------------------------------------------------------------------

STOPWORDS = set("""
a an and are as at be been by can do for from has have if in into is it its of
on or our that the their there these this to we will with you your years year
experience work working ability strong required requirements preferred plus
including include includes team teams role position job candidate skills
knowledge related field bachelor degree equivalent must may other more than
using use used new all any such well who what when where how also each per
across within us other own s not no than least benefits pay salary equal
opportunity employer applicants status without regard etc looking seeking
help ensure ensures develop developing based day support supports
build builds building maintain maintains maintained maintaining design designs
designing designed create creates creating creating similar clearly complete
accurate reliable various multiple ideal deep hands-on hands
mdash nbsp ndash amp rsquo lsquo ldquo rdquo hellip bull
race color religion sex gender orientation identity veteran disability
national origin age law employer applicable committed diverse qualified
compensation dental medical vision paid annual salary bonus insurance
duties responsibilities qualifications description summary location locations
employees employee employment full-time part-time apply application join
company organization culture members individuals opportunities offer offers
competitive comprehensive excellent flexible essential important effective
""".split())

def tokenize(text_l: str) -> list[str]:
    return re.findall(r"[a-z][a-z0-9+#./-]{1,29}", text_l)

def ngrams_of(tokens: list[str]) -> set:
    grams = set()
    for n in (1, 2, 3):
        for i in range(len(tokens) - n + 1):
            gram = tokens[i:i + n]
            if gram[0] in STOPWORDS or gram[-1] in STOPWORDS:
                continue
            if any(len(w) < 2 for w in gram):
                continue
            grams.add(" ".join(gram))
    return grams


def main():
    ap = argparse.ArgumentParser(description="Mine saved JDs for keyword data.")
    ap.add_argument("folder", help="Folder of saved job descriptions (recursive)")
    ap.add_argument("--keywords-dir", default="data")
    ap.add_argument("--min-jds", type=int, default=3,
                    help="Candidate keywords must appear in at least this many JDs")
    ap.add_argument("--top", type=int, default=150,
                    help="Max candidate keywords to output")
    args = ap.parse_args()

    corpus = load_corpus(Path(args.keywords_dir))
    folder = Path(args.folder).expanduser()
    files = sorted(p for p in folder.rglob("*")
                   if p.suffix.lower() in (".docx", ".pdf", ".txt", ".md")
                   and not p.name.startswith("~$"))
    if not files:
        sys.exit(f"No JD files found under {folder}")
    print(f"Scanning {len(files)} files...")

    kw_docs: Counter = Counter()          # corpus keyword -> #JDs containing it
    candidate_docs: Counter = Counter()   # candidate n-gram -> #JDs containing it
    n_jds = 0

    for path in files:
        text_l = extract_text(path).lower()
        if len(text_l) < 200:              # too short to be a JD
            continue
        n_jds += 1
        for kw in keywords_in(text_l, corpus):
            kw_docs[kw] += 1
        for gram in ngrams_of(tokenize(text_l)):
            candidate_docs[gram] += 1

    print(f"Processed {n_jds} JDs")

    # --- Output 1: frequency of existing corpus keywords ---
    with open("keyword_frequencies.csv", "w", newline="") as f:
        w = csv.writer(f)
        w.writerow(["keyword", "category", "jd_count", "pct_of_jds"])
        for kw, count in kw_docs.most_common():
            w.writerow([kw, corpus[kw], count, round(100 * count / n_jds, 1)])
    print(f"keyword_frequencies.csv — {len(kw_docs)} corpus keywords seen "
          f"({len(corpus) - len(kw_docs)} corpus keywords never appeared)")

    # --- Output 2: candidate new keywords ---
    # Exclude grams already in corpus (or contained within a corpus keyword).
    # Precomputed set lookups instead of per-gram regex sweeps: O(1) per gram
    # (the regex version was ~2,300 searches per gram — minutes at 400+ JDs).
    def norm(w):
        return w[:-2] if w.endswith("es") else (w[:-1] if w.endswith("s") else w)
    def variants(phrase):
        ws = phrase.split()
        return {phrase, " ".join(ws[:-1] + [norm(ws[-1])])} if ws else {phrase}
    corpus_exact = set()
    corpus_subphrases = set()        # every contiguous sub-phrase of every kw
    for kw in corpus:
        corpus_exact |= variants(kw)
        ws = kw.split()
        for i in range(len(ws)):
            for j in range(i + 1, len(ws) + 1):
                corpus_subphrases |= variants(" ".join(ws[i:j]))
    def is_new(gram):
        for v in variants(gram):
            if v in corpus_exact or v in corpus_subphrases:
                return False         # gram is (or sits inside) a corpus keyword
        ws = gram.split()            # does the gram contain a corpus keyword?
        for i in range(len(ws)):
            for j in range(i + 1, len(ws) + 1):
                for v in variants(" ".join(ws[i:j])):
                    if v in corpus_exact:
                        return False
        return True

    candidates = [(g, c) for g, c in candidate_docs.most_common()
                  if c >= args.min_jds and is_new(g)]
    with open("candidate_keywords.csv", "w", newline="") as f:
        w = csv.writer(f)
        w.writerow(["candidate", "jd_count", "pct_of_jds"])
        for g, c in candidates[: args.top]:
            w.writerow([g, c, round(100 * c / n_jds, 1)])
    print(f"candidate_keywords.csv — {min(len(candidates), args.top)} new terms "
          f"appearing in >= {args.min_jds} JDs (review before adding to corpus)")


if __name__ == "__main__":
    main()
