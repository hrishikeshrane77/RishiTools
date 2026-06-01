r"""
suggest_rules.py

Analyze unmapped_log.csv (produced by file_to_archive.py) and surface candidate
additions to the keyword maps in file_to_archive.py.

What it looks for:
  - Repeat senders not in VIP_PEOPLE / DIRECT_REPORTS (3+ events)
  - Sender domains that show up repeatedly
  - Top subject keywords (unigrams) and phrases (bigrams) across unmapped emails

Output:
  digests/unmapped_suggestions_<YYYY-MM-DD>.md

Usage:
    python suggest_rules.py            # last 7 days (default)
    python suggest_rules.py --days 30  # last 30 days
    python suggest_rules.py --days 0   # all-time
"""

import argparse
import csv
import os
import re
import sys
from collections import Counter, defaultdict
from datetime import datetime, timedelta, timezone

SCRIPT_DIR  = os.path.dirname(os.path.abspath(__file__))
LOG_PATH    = os.path.join(SCRIPT_DIR, "unmapped_log.csv")
DIGESTS_DIR = os.path.join(SCRIPT_DIR, "digests")

# Mirror of the maps in file_to_archive.py — used to filter out senders already routed.
KNOWN_VIP = {
    "jyoti.gera@gehealthcare.com",
    "philip.rackliffe@gehealthcare.com",
    "sylvain.mestrallet@gehealthcare.com",
    "lucas.delaney@gehealthcare.com",
    "karley.yoder@gehealthcare.com",
    "akel.akel@gehealthcare.com",
    "roshy.francis@gehealthcare.com",
    "marc.schaepkens@gehealthcare.com",
    "mayank.vijayvergia@gehealthcare.com",
    "dagfinn.saetre@gehealthcare.com",
}
KNOWN_DRS = {
    "frederic.frugier@gehealthcare.com",
    "francois.kotian@gehealthcare.com",
    "bard.moseng@gehealthcare.com",
    "vivek.sachdev@gehealthcare.com",
    "dan.schneidewend@gehealthcare.com",
    "stenroar.snare@gehealthcare.com",
    "erikn.steen@gehealthcare.com",
}

STOPWORDS = {
    "the","a","an","and","or","but","for","to","of","in","on","at","by","from",
    "with","is","are","was","were","be","been","being","have","has","had","do",
    "does","did","will","would","should","could","may","might","must","can",
    "this","that","these","those","i","you","he","she","it","we","they","my",
    "your","his","her","its","our","their","me","him","us","them","what","which",
    "who","when","where","why","how","all","each","every","both","few","more",
    "most","other","some","such","no","nor","not","only","own","same","so",
    "than","too","very","just","fwd","re","ext","please","thanks","thank","hi",
    "hello","regards","best","get","got","like","new","old","mail","email","sent",
    "received","update","updates","meeting","call","time","today","tomorrow",
    "yesterday","week","month","day","year","ge","healthcare","gehealthcare",
    "rishi","rane","reply","forwarded","external","internal","question","quick",
}

WORD_RE = re.compile(r"[A-Za-z][A-Za-z0-9'&\-]+")


def load_log(days):
    """Load rows from the log, filtered to last `days` (0 = all)."""
    if not os.path.exists(LOG_PATH):
        return []
    cutoff = None
    if days and days > 0:
        cutoff = datetime.now(timezone.utc) - timedelta(days=days)
    rows = []
    with open(LOG_PATH, "r", encoding="utf-8", newline="") as f:
        for r in csv.DictReader(f):
            if cutoff:
                try:
                    ts = datetime.fromisoformat(r.get("timestamp", ""))
                    if ts < cutoff:
                        continue
                except Exception:
                    pass
            rows.append(r)
    return rows


def tokenize(text):
    return [w.lower() for w in WORD_RE.findall(text or "")]


def ngrams(tokens, n):
    return [" ".join(tokens[i:i + n]) for i in range(len(tokens) - n + 1)]


def domain_of(smtp):
    s = (smtp or "").lower()
    return s.split("@", 1)[1] if "@" in s else ""


def analyze(rows):
    out = {"total": len(rows)}

    # --- Repeat senders (exclude known)
    sender_counts   = Counter()
    sender_names    = {}
    sender_subjects = defaultdict(list)
    for r in rows:
        smtp = (r.get("sender_smtp") or "").lower()
        if not smtp or smtp in KNOWN_VIP or smtp in KNOWN_DRS:
            continue
        sender_counts[smtp] += 1
        sender_names[smtp] = r.get("sender_name") or ""
        sender_subjects[smtp].append(r.get("subject") or "")
    out["repeat_senders"] = [
        (s, c, sender_names[s], sender_subjects[s][:3])
        for s, c in sender_counts.most_common(20) if c >= 3
    ]

    # --- Domain frequency
    domain_counts = Counter()
    for r in rows:
        d = domain_of(r.get("sender_smtp", ""))
        if d:
            domain_counts[d] += 1
    out["domains"] = [(d, c) for d, c in domain_counts.most_common(15) if c >= 3]

    # --- Subject unigrams
    unigram_counts = Counter()
    for r in rows:
        toks = [t for t in tokenize(r.get("subject", ""))
                if t not in STOPWORDS and len(t) > 2]
        unigram_counts.update(toks)
    out["top_unigrams"] = [(w, c) for w, c in unigram_counts.most_common(25) if c >= 3]

    # --- Subject bigrams
    bigram_counts = Counter()
    for r in rows:
        toks = [t for t in tokenize(r.get("subject", "")) if len(t) > 2]
        bigram_counts.update(ngrams(toks, 2))
    out["top_bigrams"] = [(b, c) for b, c in bigram_counts.most_common(20) if c >= 3]

    # --- Source folder breakdown
    src_counts = Counter()
    for r in rows:
        src_counts[r.get("source_folder", "?")] += 1
    out["by_source"] = src_counts.most_common()

    return out


def render(out, days):
    L = []
    window = "all time" if not days else f"last {days} days"
    L.append(f"# Unmapped Email Suggestions — {window}")
    L.append(f"\n_Generated {datetime.now(timezone.utc).strftime('%Y-%m-%d %H:%M UTC')}_\n")
    L.append(f"**Total unmapped events:** {out['total']}\n")

    if out["by_source"]:
        L.append("## By source folder")
        for s, c in out["by_source"]:
            L.append(f"- `{s}` — {c}")
        L.append("")

    L.append("## Candidate VIP / Team adds (3+ events, not already mapped)")
    if out["repeat_senders"]:
        L.append("\n| Count | Sender | Display name | Sample subjects |")
        L.append("|---:|---|---|---|")
        for s, c, name, subjs in out["repeat_senders"]:
            sample = "; ".join((x or "")[:55] for x in subjs)
            L.append(f"| {c} | `{s}` | {name} | {sample} |")
    else:
        L.append("\n_None._")

    L.append("\n## Sender domains (3+ events)")
    if out["domains"]:
        for d, c in out["domains"]:
            L.append(f"- `{d}` × {c}")
    else:
        L.append("_None._")

    L.append("\n## Top subject keywords (3+ events, stopwords removed)")
    if out["top_unigrams"]:
        for w, c in out["top_unigrams"]:
            L.append(f"- **{w}** × {c}")
    else:
        L.append("_None._")

    L.append("\n## Top subject phrases (bigrams, 3+ events)")
    if out["top_bigrams"]:
        for b, c in out["top_bigrams"]:
            L.append(f"- **{b}** × {c}")
    else:
        L.append("_None._")

    L.append("\n---\n_Source log: `unmapped_log.csv`_")
    return "\n".join(L)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--days", type=int, default=7,
                    help="window in days (0 = all-time). default: 7")
    args = ap.parse_args()

    rows = load_log(args.days)
    if not rows:
        print(f"No unmapped events in last {args.days} days. Log: {LOG_PATH}")
        sys.exit(0)

    out = analyze(rows)
    md  = render(out, args.days)

    os.makedirs(DIGESTS_DIR, exist_ok=True)
    fname = f"unmapped_suggestions_{datetime.now(timezone.utc).strftime('%Y-%m-%d')}.md"
    fpath = os.path.join(DIGESTS_DIR, fname)
    with open(fpath, "w", encoding="utf-8") as f:
        f.write(md)

    print(f"Wrote {fpath}")
    print(f"  {out['total']} unmapped events analyzed (window: {args.days} days)")
    print(f"  candidates: {len(out['repeat_senders'])} senders, "
          f"{len(out['domains'])} domains, {len(out['top_unigrams'])} unigrams, "
          f"{len(out['top_bigrams'])} bigrams")


if __name__ == "__main__":
    main()
