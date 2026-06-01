"""
perf_review.py

Pivot summary_signals.jsonl by direct report to produce year-round, evidence-
backed performance-review material. Feed the resulting markdown to Claude for
final synthesis, or paste directly into review docs.

Usage:
    python perf_review.py --person "Erik Steen" --year 2026
    python perf_review.py --person "Frederic Frugier" --quarter 2026-Q1
    python perf_review.py --all-directs --from 2026-01-01 --to 2026-06-30
    python perf_review.py --all-directs --year 2026 --docx

Output:
    digests/perf_review_<person-slug>_<range>.md   (per --person)
    digests/perf_review_all_<range>.md             (per --all-directs)
"""

from __future__ import annotations
import argparse
import json
import re
import sys
from collections import Counter, defaultdict
from datetime import date, datetime, timedelta
from pathlib import Path

ROOT          = Path(__file__).resolve().parent
SIGNALS_FILE  = ROOT / "summary_signals.jsonl"
DIGEST_DIR    = ROOT / "digests"

# Mirrors the list in inbox_triage.py — kept in sync intentionally; if you
# change directs there, change them here too.
DIRECT_REPORTS = [
    "Frederic Frugier",
    "Francois Kotian",
    "Bard Moseng",
    "Vivek Sachdev",
    "Dan Schneidewend",
    "Sten Roar Snare",
    "Erik Steen",
]

BUCKET_LABELS = {
    "GOING_WELL":     "Wins / Going Well",
    "ACCOMPLISHMENT": "Accomplishments Delivered",
    "RECOGNIZE":      "Recognition Received",
    "DECISION":       "Decisions Owned",
    "CUSTOMER_VOICE": "Customer Voice",
    "NEEDS_FOCUS":    "Issues / Risks Owned",
    "OPPORTUNITY":    "Opportunities Surfaced",
    "TALENT":         "Talent / Org Moves",
    "EXTERNAL":       "External Signals",
}

CONTRIB_LABELS = {
    "delivery":   "Delivery",
    "leadership": "Leadership",
    "decision":   "Decision-making",
    "customer":   "Customer engagement",
    "talent-dev": "Talent development",
    "innovation": "Innovation / ATD",
    "risk-mgmt":  "Risk management",
}

# --------------------------- date / range helpers ---------------------------

def parse_iso_date(s: str) -> date:
    return datetime.strptime(s, "%Y-%m-%d").date()

def year_bounds(y: int) -> tuple[date, date, str]:
    return date(y, 1, 1), date(y, 12, 31), f"{y}"

def quarter_bounds(spec: str) -> tuple[date, date, str]:
    # accepts "2026-Q1" / "2026Q1" / "Q1-2026"
    m = re.fullmatch(r"(\d{4})[-]?Q([1-4])|Q([1-4])[-](\d{4})", spec.strip(), re.I)
    if not m:
        raise SystemExit(f"--quarter expects e.g. 2026-Q1, got {spec!r}")
    if m.group(1):
        y, q = int(m.group(1)), int(m.group(2))
    else:
        y, q = int(m.group(4)), int(m.group(3))
    starts = {1: (1,1), 2: (4,1), 3: (7,1), 4: (10,1)}
    ends   = {1: (3,31), 2: (6,30), 3: (9,30), 4: (12,31)}
    return date(y, *starts[q]), date(y, *ends[q]), f"{y}-Q{q}"

def resolve_range(args) -> tuple[date, date, str]:
    if args.year:    return year_bounds(int(args.year))
    if args.quarter: return quarter_bounds(args.quarter)
    if args.frm or args.to:
        if not (args.frm and args.to):
            raise SystemExit("Both --from and --to are required for custom ranges.")
        s, e = parse_iso_date(args.frm), parse_iso_date(args.to)
        return s, e, f"{s.isoformat()}_to_{e.isoformat()}"
    # default: current calendar year
    return year_bounds(date.today().year)

# --------------------------- jsonl load / filter ----------------------------

def load_signals(path: Path) -> list[dict]:
    if not path.exists():
        print(f"WARN: signals file not found at {path}", file=sys.stderr)
        return []
    out = []
    with path.open("r", encoding="utf-8") as f:
        for ln, raw in enumerate(f, 1):
            raw = raw.strip()
            if not raw: continue
            try:
                out.append(json.loads(raw))
            except Exception as e:
                print(f"WARN: parse error line {ln}: {e}", file=sys.stderr)
    return out

def in_range(rec: dict, start: date, end: date) -> bool:
    s = rec.get("sent_date") or (rec.get("captured_at") or "")[:10]
    if not s: return False
    try:
        d = parse_iso_date(s)
    except Exception:
        return False
    return start <= d <= end

def slugify(name: str) -> str:
    return re.sub(r"[^a-z0-9]+", "-", name.lower()).strip("-")

# --------------------------- formatting -------------------------------------

def fmt_evidence_line(r: dict) -> str:
    flags = []
    if r.get("magnitude") == "high":        flags.append("HIGH")
    if r.get("status") in ("blocked", "escalated"): flags.append(r["status"].upper())
    if r.get("sentiment") == "positive":    flags.append("POS")
    if r.get("sentiment") == "negative":    flags.append("NEG")
    if r.get("growth_signal"):              flags.append("GROWTH")
    flag_str = f" *[{' · '.join(flags)}]*" if flags else ""
    sent    = r.get("sent_date") or ""
    headline = (r.get("headline") or "").strip() or "(no headline)"
    out = [f"- **{headline}**{flag_str}"]
    meta = []
    if r.get("contribution_type"):  meta.append(f"contrib={CONTRIB_LABELS.get(r['contribution_type'], r['contribution_type'])}")
    if r.get("segment") and r["segment"] != "NONE": meta.append(f"seg={r['segment']}")
    if r.get("project") and r["project"] != "GENERAL": meta.append(f"proj={r['project']}")
    if r.get("customer"):           meta.append(f"customer={r['customer']}")
    if r.get("metric"):             meta.append(f"metric={r['metric']}")
    if r.get("tags"):               meta.append("tags=" + ",".join(r["tags"]))
    if meta:
        out.append(f"    - _{' · '.join(meta)}_")
    if r.get("evidence"):
        out.append(f"    - evidence: \"{r['evidence']}\"")
    if r.get("growth_signal") and r.get("growth_note"):
        out.append(f"    - growth: {r['growth_note']}")
    sender = r.get("sender_name") or r.get("sender") or "(unknown)"
    out.append(f"    - source: {sender} · {sent} · subj: {(r.get('subject') or '')[:120]}")
    return "\n".join(out)

def person_section(name: str, recs: list[dict]) -> str:
    """Render one direct report's evidence as markdown."""
    lines = [f"## {name}", ""]
    if not recs:
        lines.append("_No signals in range._")
        lines.append("")
        return "\n".join(lines)

    # Topline
    by_bucket = Counter(r.get("bucket", "?") for r in recs)
    by_contrib = Counter(r.get("contribution_type", "") for r in recs if r.get("contribution_type"))
    by_mag = Counter(r.get("magnitude", "?") for r in recs)
    growths = sum(1 for r in recs if r.get("growth_signal"))
    customers = sorted({r["customer"] for r in recs if r.get("customer")})
    projects = sorted({r["project"] for r in recs if r.get("project") and r["project"] != "GENERAL"})
    segments = sorted({r["segment"] for r in recs if r.get("segment") and r["segment"] != "NONE"})

    lines.append("### At a Glance")
    lines.append("")
    lines.append(f"- Signals: **{len(recs)}**  ·  Growth flags: **{growths}**")
    lines.append(f"- By bucket: " + ", ".join(f"{k}={v}" for k, v in by_bucket.most_common()))
    if by_contrib:
        lines.append(f"- Contribution type: " + ", ".join(f"{CONTRIB_LABELS.get(k,k)}={v}"
                                                          for k, v in by_contrib.most_common()))
    lines.append(f"- Magnitude mix: " + ", ".join(f"{k}={v}" for k, v in by_mag.most_common()))
    if customers: lines.append(f"- Customers touched: {', '.join(customers)}")
    if projects:  lines.append(f"- Projects touched: {', '.join(projects)}")
    if segments:  lines.append(f"- Segments: {', '.join(segments)}")
    lines.append("")

    # Bucket sections in review-friendly order
    order = ["ACCOMPLISHMENT", "GOING_WELL", "RECOGNIZE", "DECISION",
             "CUSTOMER_VOICE", "NEEDS_FOCUS", "OPPORTUNITY", "TALENT", "EXTERNAL"]
    grouped: dict[str, list[dict]] = defaultdict(list)
    for r in recs:
        grouped[r.get("bucket", "?")].append(r)

    for b in order:
        items = grouped.get(b, [])
        if not items: continue
        lines.append(f"### {BUCKET_LABELS.get(b, b)}  ({len(items)})")
        lines.append("")
        for r in sorted(items, key=lambda x: x.get("sent_date", ""), reverse=True):
            lines.append(fmt_evidence_line(r))
            lines.append("")

    # Growth-area cross-cut
    growth_items = [r for r in recs if r.get("growth_signal")]
    if growth_items:
        lines.append(f"### Growth / Coaching Areas  ({len(growth_items)})")
        lines.append("")
        for r in sorted(growth_items, key=lambda x: x.get("sent_date", ""), reverse=True):
            lines.append(fmt_evidence_line(r))
            lines.append("")

    return "\n".join(lines)

def render(person_filter: str | None, recs: list[dict],
           start: date, end: date, label: str) -> str:
    lines: list[str] = []
    title_who = person_filter if person_filter else "All Direct Reports"
    lines.append(f"# Performance-Review Evidence — {title_who}")
    lines.append("")
    lines.append(f"Range: **{start.isoformat()} → {end.isoformat()}**  ·  "
                 f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M')}")
    lines.append("")
    lines.append("> Evidence-rich, year-round signal feed for performance reviews. "
                 "Items flagged GROWTH represent coaching/development opportunities. "
                 "Items flagged HIGH are ELT-grade signals. Feed to Claude for final synthesis "
                 "or paste verbatim into review docs.")
    lines.append("")

    by_person: dict[str, list[dict]] = defaultdict(list)
    for r in recs:
        for n in r.get("attributed_to", []) or []:
            by_person[n].append(r)

    if person_filter:
        lines.append(person_section(person_filter, by_person.get(person_filter, [])))
    else:
        # Order matches DIRECT_REPORTS
        for name in DIRECT_REPORTS:
            lines.append(person_section(name, by_person.get(name, [])))
            lines.append("---")
            lines.append("")

    # Synthesis hints
    lines.append("## Synthesis Hints (for Claude)")
    lines.append("")
    lines.append("- For each person, write: Summary · Strengths (evidence-backed) · Key Outcomes · "
                 "Growth Areas · Recommendations.")
    lines.append("- Cite specific evidence lines, including the source subject/date.")
    lines.append("- Match the register Rishi uses with ELT: plain, specific, no hype, no buzzwords.")
    lines.append("- If GROWTH items repeat a theme (e.g. communication, delivery slips), call that out as a pattern.")
    lines.append("")
    return "\n".join(lines) + "\n"

def write_docx(md_text: str, out_path: Path) -> bool:
    try:
        from docx import Document
    except Exception as e:
        print(f"WARN: --docx requested but python-docx not installed: {e}", file=sys.stderr)
        return False
    doc = Document()
    for raw in md_text.splitlines():
        line = raw.rstrip()
        if   line.startswith("# "):    doc.add_heading(line[2:], level=1)
        elif line.startswith("## "):   doc.add_heading(line[3:], level=2)
        elif line.startswith("### "):  doc.add_heading(line[4:], level=3)
        elif line.startswith("#### "): doc.add_heading(line[5:], level=4)
        elif line.startswith("- "):    doc.add_paragraph(line[2:], style="List Bullet")
        elif line.startswith("    - "):
            doc.add_paragraph(line[6:], style="List Bullet 2")
        else:
            if line.strip(): doc.add_paragraph(line)
            else: doc.add_paragraph("")
    doc.save(out_path)
    return True

# --------------------------- main -------------------------------------------

def main():
    ap = argparse.ArgumentParser(description="Pivot signals by direct report for performance reviews.")
    target = ap.add_mutually_exclusive_group(required=True)
    target.add_argument("--person", help='Direct report full name, e.g. "Erik Steen"')
    target.add_argument("--all-directs", action="store_true", help="One section per direct report")
    rng = ap.add_mutually_exclusive_group()
    rng.add_argument("--year",    help="Calendar year, e.g. 2026")
    rng.add_argument("--quarter", help="Quarter, e.g. 2026-Q1")
    ap.add_argument("--from", dest="frm", help="Range start YYYY-MM-DD (use with --to)")
    ap.add_argument("--to",   dest="to",  help="Range end YYYY-MM-DD")
    ap.add_argument("--min-conf", type=float, default=0.5)
    ap.add_argument("--include-low-conf", action="store_true")
    ap.add_argument("--docx", action="store_true")
    ap.add_argument("--signals", default=str(SIGNALS_FILE))
    ap.add_argument("--out-dir", default=str(DIGEST_DIR))
    args = ap.parse_args()

    if args.person and args.person not in DIRECT_REPORTS:
        print(f"WARN: '{args.person}' not in known direct reports. Known: {DIRECT_REPORTS}",
              file=sys.stderr)

    start, end, label = resolve_range(args)
    sig_path = Path(args.signals)
    out_dir  = Path(args.out_dir); out_dir.mkdir(parents=True, exist_ok=True)

    all_recs = load_signals(sig_path)
    in_window = [r for r in all_recs if in_range(r, start, end)]
    min_conf = 0.0 if args.include_low_conf else args.min_conf
    filtered = [r for r in in_window if float(r.get("confidence", 0.0)) >= min_conf]
    print(f"Loaded {len(all_recs)} total, {len(in_window)} in range, {len(filtered)} after conf filter.")

    if not filtered:
        print("No signals in range. Nothing to write.")
        return 1

    md = render(args.person if args.person else None, filtered, start, end, label)
    who = slugify(args.person) if args.person else "all"
    md_path = out_dir / f"perf_review_{who}_{label}.md"
    md_path.write_text(md, encoding="utf-8")
    print(f"Wrote markdown: {md_path}")

    if args.docx:
        dx_path = out_dir / f"perf_review_{who}_{label}.docx"
        if write_docx(md, dx_path):
            print(f"Wrote docx:     {dx_path}")
    return 0

if __name__ == "__main__":
    raise SystemExit(main())
