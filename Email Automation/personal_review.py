"""
personal_review.py

Roll up summary_signals.jsonl into a self-review brief, scoped to Rishi's
correspondence with a focus person (Jyoti by default). Outputs high-fidelity
markdown for feeding to Claude or pasting into a review document.

Usage:
    python personal_review.py --year 2026
    python personal_review.py --quarter 2026-Q1
    python personal_review.py --from 2026-01-01 --to 2026-06-30
    python personal_review.py --year 2026 --with jyoti.gera@gehealthcare.com
    python personal_review.py --year 2026 --with-all-elt
    python personal_review.py --year 2026 --docx

Output:
    digests/personal_review_<focus-slug>_<range>.md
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

# Default focus person — Rishi's manager.
DEFAULT_FOCUS = ["jyoti.gera@gehealthcare.com"]

# Broader ELT group, for --with-all-elt.
ELT_FOCUS = [
    "jyoti.gera@gehealthcare.com",
    "philip.rackliffe@gehealthcare.com",
    "karley.yoder@gehealthcare.com",
    "akel.akel@gehealthcare.com",
    "roshy.francis@gehealthcare.com",
    "lucas.delaney@gehealthcare.com",
    "marc.schaepkens@gehealthcare.com",
    "mayank.vijayvergia@gehealthcare.com",
    "dagfinn.saetre@gehealthcare.com",
    "peter.arduini@gehealthcare.com",
]

RISHI_EMAIL = "rishi.rane@gehealthcare.com"

# Review-doc order: lead with what Rishi delivered/decided, then the dialogue
# (asks/feedback), then where he's pushing forward.
BUCKET_ORDER = [
    ("ACCOMPLISHMENT", "What I Delivered"),
    ("DECISION",       "Decisions I Made / Surfaced"),
    ("GOING_WELL",     "What's Going Well"),
    ("RECOGNIZE",      "Recognition (given and received)"),
    ("CUSTOMER_VOICE", "Customer Voice I Surfaced"),
    ("NEEDS_FOCUS",    "Issues I Raised / Owned"),
    ("OPPORTUNITY",    "Opportunities I'm Pushing"),
    ("TALENT",         "Talent / Org Calls"),
    ("EXTERNAL",       "External Context I Brought In"),
]

# --------------------------- range helpers ----------------------------------

def parse_iso_date(s: str) -> date:
    return datetime.strptime(s, "%Y-%m-%d").date()

def year_bounds(y: int) -> tuple[date, date, str]:
    return date(y, 1, 1), date(y, 12, 31), f"{y}"

def quarter_bounds(spec: str) -> tuple[date, date, str]:
    m = re.fullmatch(r"(\d{4})[-]?Q([1-4])|Q([1-4])[-](\d{4})", spec.strip(), re.I)
    if not m:
        raise SystemExit(f"--quarter expects e.g. 2026-Q1, got {spec!r}")
    if m.group(1):
        y, q = int(m.group(1)), int(m.group(2))
    else:
        y, q = int(m.group(4)), int(m.group(3))
    starts = {1:(1,1), 2:(4,1), 3:(7,1), 4:(10,1)}
    ends   = {1:(3,31), 2:(6,30), 3:(9,30), 4:(12,31)}
    return date(y, *starts[q]), date(y, *ends[q]), f"{y}-Q{q}"

def month_bounds(yyyy_mm: str) -> tuple[date, date, str]:
    y, m = yyyy_mm.split("-"); y, m = int(y), int(m)
    s = date(y, m, 1)
    e = (date(y, 12, 31) if m == 12 else date(y, m+1, 1) - timedelta(days=1))
    return s, e, s.strftime("%Y-%m")

def resolve_range(args) -> tuple[date, date, str]:
    if args.year:    return year_bounds(int(args.year))
    if args.quarter: return quarter_bounds(args.quarter)
    if args.month:   return month_bounds(args.month)
    if args.frm or args.to:
        if not (args.frm and args.to):
            raise SystemExit("Both --from and --to are required for custom ranges.")
        s, e = parse_iso_date(args.frm), parse_iso_date(args.to)
        return s, e, f"{s.isoformat()}_to_{e.isoformat()}"
    return year_bounds(date.today().year)

# --------------------------- loading / filtering ----------------------------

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

def participants_of(rec: dict) -> set[str]:
    """All SMTPs on the thread (sender + To + CC). Older rows may lack To/CC."""
    parts = set()
    p = rec.get("participants")
    if isinstance(p, list) and p:
        parts.update(x.lower() for x in p if isinstance(x, str))
    if rec.get("sender"):    parts.add(rec["sender"].lower())
    for k in ("to", "cc"):
        v = rec.get(k)
        if isinstance(v, list):
            parts.update(x.lower() for x in v if isinstance(x, str))
    return parts

def matches_focus(rec: dict, focus_set: set[str]) -> bool:
    return bool(participants_of(rec) & focus_set)

def slugify(s: str) -> str:
    return re.sub(r"[^a-z0-9]+", "-", s.lower()).strip("-")

# --------------------------- formatting -------------------------------------

def fmt_line(rec: dict) -> str:
    flags = []
    if rec.get("magnitude") == "high":          flags.append("HIGH")
    if rec.get("direction_io") == "outbound":   flags.append("OUT")
    else:                                       flags.append("IN")
    if rec.get("status") in ("escalated", "blocked"): flags.append(rec["status"].upper())
    if rec.get("sentiment") == "positive":      flags.append("POS")
    if rec.get("sentiment") == "negative":      flags.append("NEG")
    if rec.get("confidence", 0) < 0.7:          flags.append(f"CONF={rec['confidence']:.2f}")
    flag_str = f" *[{' · '.join(flags)}]*" if flags else ""
    headline = (rec.get("headline") or "").strip() or "(no headline)"
    out = [f"- **{headline}**{flag_str}"]
    meta = []
    if rec.get("segment") and rec["segment"] != "NONE": meta.append(f"seg={rec['segment']}")
    if rec.get("project") and rec["project"] != "GENERAL": meta.append(f"proj={rec['project']}")
    if rec.get("customer"):           meta.append(f"customer={rec['customer']}")
    if rec.get("metric"):             meta.append(f"metric={rec['metric']}")
    if rec.get("time_horizon"):       meta.append(f"horizon={rec['time_horizon']}")
    if rec.get("tags"):               meta.append("tags=" + ",".join(rec["tags"]))
    if meta:
        out.append(f"    - _{' · '.join(meta)}_")
    if rec.get("evidence"):
        out.append(f"    - evidence: \"{rec['evidence']}\"")
    sender = rec.get("sender_name") or rec.get("sender") or "(unknown)"
    sent = rec.get("sent_date") or ""
    out.append(f"    - source: {sender} · {sent} · subj: {(rec.get('subject') or '')[:120]}")
    return "\n".join(out)

def render(recs: list[dict], start: date, end: date, label: str,
           focus_emails: list[str], focus_label: str) -> str:
    lines: list[str] = []
    lines.append(f"# Personal Review Brief — {focus_label}  ·  {label}")
    lines.append("")
    lines.append(f"Range: **{start.isoformat()} → {end.isoformat()}**  ·  "
                 f"Focus: {', '.join(focus_emails)}  ·  "
                 f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M')}")
    lines.append("")
    lines.append("> Self-review evidence drawn from correspondence with the focus person(s). "
                 "Each item is a single email reduced to a structured record. "
                 "OUT = Rishi sent it; IN = Rishi received it. Feed to Claude for synthesis "
                 "or paste verbatim into a review/perf doc.")
    lines.append("")

    # Topline
    total = len(recs)
    by_b = Counter(r.get("bucket", "?") for r in recs)
    by_io = Counter(r.get("direction_io", "?") for r in recs)
    by_mag = Counter(r.get("magnitude", "?") for r in recs)
    by_seg = Counter((r.get("segment") or "NONE") for r in recs)
    projects = sorted({r["project"] for r in recs if r.get("project") and r["project"] != "GENERAL"})
    customers = sorted({r["customer"] for r in recs if r.get("customer")})
    hi = [r for r in recs if r.get("magnitude") == "high"]

    lines.append("## At a Glance")
    lines.append("")
    lines.append(f"- Total signals on focus thread: **{total}**")
    lines.append(f"- Direction: " + ", ".join(f"{k}={v}" for k, v in by_io.most_common()))
    lines.append(f"- By bucket: " + ", ".join(f"{k}={v}" for k, v in by_b.most_common()))
    lines.append(f"- Magnitude mix: " + ", ".join(f"{k}={v}" for k, v in by_mag.most_common()))
    if projects:  lines.append(f"- Projects touched: {', '.join(projects)}")
    if customers: lines.append(f"- Customers touched: {', '.join(customers)}")
    lines.append(f"- Segment mix: " + ", ".join(f"{k}={v}" for k, v in by_seg.most_common()))
    if hi: lines.append(f"- HIGH-magnitude items: **{len(hi)}** (see ★ section below)")
    lines.append("")

    # Headline reel
    if hi:
        lines.append("## ★ High-Magnitude Reel")
        lines.append("")
        for r in sorted(hi, key=lambda x: x.get("sent_date", ""), reverse=True):
            lines.append(fmt_line(r)); lines.append("")
        lines.append("")

    # Bucket sections
    by_bucket = defaultdict(list)
    for r in recs:
        by_bucket[r.get("bucket", "?")].append(r)
    for key, title in BUCKET_ORDER:
        items = by_bucket.get(key, [])
        if not items: continue
        out_items = [r for r in items if r.get("direction_io") == "outbound"]
        in_items  = [r for r in items if r.get("direction_io") != "outbound"]
        lines.append(f"## {title}  ({len(items)})")
        lines.append("")
        if out_items:
            lines.append(f"### Outbound — Rishi sent ({len(out_items)})")
            lines.append("")
            for r in sorted(out_items, key=lambda x: x.get("sent_date", ""), reverse=True):
                lines.append(fmt_line(r)); lines.append("")
        if in_items:
            lines.append(f"### Inbound — Rishi received ({len(in_items)})")
            lines.append("")
            for r in sorted(in_items, key=lambda x: x.get("sent_date", ""), reverse=True):
                lines.append(fmt_line(r)); lines.append("")
        lines.append("")

    # Synthesis hints for Claude
    lines.append("---")
    lines.append("")
    lines.append("## Synthesis Hints (for Claude)")
    lines.append("")
    lines.append("- Build Rishi's self-review around: Summary · Accomplishments · Key Decisions · "
                 "Working-relationship quality with the focus person · Growth areas Rishi himself surfaced.")
    lines.append("- Lead with OUT items for accomplishments and decisions (Rishi's voice).")
    lines.append("- Use IN items as supporting context (what Jyoti asked / endorsed / pushed back on).")
    lines.append("- HIGH-magnitude items deserve a sentence each; LOW-magnitude items roll up into themes.")
    lines.append("- Keep ELT register: plain, specific, no buzzwords, no hype.")
    lines.append("")
    return "\n".join(lines) + "\n"

def write_docx(md: str, out_path: Path) -> bool:
    try:
        from docx import Document
    except Exception as e:
        print(f"WARN: --docx requested but python-docx not installed: {e}", file=sys.stderr)
        return False
    doc = Document()
    for raw in md.splitlines():
        line = raw.rstrip()
        if   line.startswith("# "):    doc.add_heading(line[2:], level=1)
        elif line.startswith("## "):   doc.add_heading(line[3:], level=2)
        elif line.startswith("### "):  doc.add_heading(line[4:], level=3)
        elif line.startswith("- "):    doc.add_paragraph(line[2:], style="List Bullet")
        elif line.startswith("    - "): doc.add_paragraph(line[6:], style="List Bullet 2")
        else:
            if line.strip(): doc.add_paragraph(line)
            else: doc.add_paragraph("")
    doc.save(out_path)
    return True

# --------------------------- main -------------------------------------------

def main():
    ap = argparse.ArgumentParser(description="Roll up signals on Rishi's correspondence with a focus person.")
    rng = ap.add_mutually_exclusive_group()
    rng.add_argument("--year",    help="Calendar year, e.g. 2026")
    rng.add_argument("--quarter", help="Quarter, e.g. 2026-Q1")
    rng.add_argument("--month",   help="Calendar month, e.g. 2026-04")
    ap.add_argument("--from", dest="frm", help="Range start YYYY-MM-DD (use with --to)")
    ap.add_argument("--to",   dest="to",  help="Range end YYYY-MM-DD")
    ap.add_argument("--with", dest="focus", action="append", default=None,
                    help="SMTP of focus person; repeat to add multiple. Default: jyoti.gera@gehealthcare.com")
    ap.add_argument("--with-all-elt", action="store_true",
                    help="Use the full ELT set (overrides --with)")
    ap.add_argument("--min-conf", type=float, default=0.5)
    ap.add_argument("--include-low-conf", action="store_true")
    ap.add_argument("--docx", action="store_true")
    ap.add_argument("--signals", default=str(SIGNALS_FILE))
    ap.add_argument("--out-dir", default=str(DIGEST_DIR))
    args = ap.parse_args()

    if args.with_all_elt:
        focus = ELT_FOCUS[:]
        focus_label = "All ELT"
    elif args.focus:
        focus = [e.strip().lower() for e in args.focus if e.strip()]
        focus_label = focus[0].split("@")[0].title() if len(focus) == 1 else f"{len(focus)} focus people"
    else:
        focus = DEFAULT_FOCUS[:]
        focus_label = "Jyoti Gera"

    focus_set = {e.lower() for e in focus}

    start, end, label = resolve_range(args)
    sig_path = Path(args.signals)
    out_dir = Path(args.out_dir); out_dir.mkdir(parents=True, exist_ok=True)

    all_recs = load_signals(sig_path)
    in_window = [r for r in all_recs if in_range(r, start, end)]
    on_focus  = [r for r in in_window if matches_focus(r, focus_set)]
    min_conf = 0.0 if args.include_low_conf else args.min_conf
    filtered = [r for r in on_focus if float(r.get("confidence", 0.0)) >= min_conf]
    print(f"Loaded {len(all_recs)} total · {len(in_window)} in range · "
          f"{len(on_focus)} on focus thread · {len(filtered)} after conf filter.")

    if not filtered:
        print("No signals match. Nothing to write.")
        print("Tips: widen the date range, lower --min-conf, or add --include-low-conf.")
        print("      For older rows lacking To/CC, only sender is matched.")
        return 1

    md = render(filtered, start, end, label, focus, focus_label)
    slug = slugify(focus[0].split("@")[0]) if not args.with_all_elt else "all-elt"
    md_path = out_dir / f"personal_review_{slug}_{label}.md"
    md_path.write_text(md, encoding="utf-8")
    print(f"Wrote markdown: {md_path}")

    if args.docx:
        dx = out_dir / f"personal_review_{slug}_{label}.docx"
        if write_docx(md, dx):
            print(f"Wrote docx:     {dx}")
    return 0

if __name__ == "__main__":
    raise SystemExit(main())
