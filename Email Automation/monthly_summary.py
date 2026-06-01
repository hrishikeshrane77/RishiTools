"""
monthly_summary.py

Roll up rich signals captured by inbox_triage.py (summary_signals.jsonl) into a
high-fidelity markdown brief for a chosen date range. The output is designed
to be pasted into Claude for final synthesis — not auto-summarized locally.

Usage:
    python monthly_summary.py --month 2026-04
    python monthly_summary.py --from 2026-03-01 --to 2026-03-31
    python monthly_summary.py --last 30d
    python monthly_summary.py --month 2026-04 --docx
    python monthly_summary.py --month 2026-04 --include-low-conf
    python monthly_summary.py --month 2026-04 --thread-dedup

Output:
    digests/monthly_summary_<range>.md   (always)
    digests/monthly_summary_<range>.docx (if --docx)
"""

from __future__ import annotations
import argparse
import json
import re
import sys
from collections import defaultdict, Counter
from datetime import date, datetime, timedelta
from pathlib import Path

ROOT          = Path(__file__).resolve().parent
SIGNALS_FILE  = ROOT / "summary_signals.jsonl"
DIGEST_DIR    = ROOT / "digests"

# Render order — matches the categories Rishi asked for, in exec-update flow
BUCKET_ORDER = [
    ("GOING_WELL",     "Going Well"),
    ("ACCOMPLISHMENT", "Accomplishments to Highlight"),
    ("NEEDS_FOCUS",    "Needs Focus"),
    ("OPPORTUNITY",    "Opportunities to Improve"),
    ("DECISION",       "Decisions (made / pending)"),
    ("CUSTOMER_VOICE", "Customer Voice"),
    ("RECOGNIZE",      "People to Recognize"),
    ("TALENT",         "Talent / Org Moves"),
    ("EXTERNAL",       "External Signals"),
]

DEFAULT_MIN_CONF = 0.5

# --------------------------- date / range helpers ---------------------------

def parse_iso_date(s: str) -> date:
    return datetime.strptime(s, "%Y-%m-%d").date()

def month_bounds(yyyy_mm: str) -> tuple[date, date, str]:
    y, m = yyyy_mm.split("-")
    y, m = int(y), int(m)
    start = date(y, m, 1)
    if m == 12:
        end = date(y, 12, 31)
    else:
        end = date(y, m + 1, 1) - timedelta(days=1)
    label = start.strftime("%Y-%m")
    return start, end, label

def last_n_bounds(spec: str) -> tuple[date, date, str]:
    # supports "30d", "7d", "90d"
    m = re.fullmatch(r"(\d+)d", spec.strip().lower())
    if not m:
        raise SystemExit(f"--last expects e.g. '30d', got {spec!r}")
    n = int(m.group(1))
    end = date.today()
    start = end - timedelta(days=n - 1)
    return start, end, f"last{n}d_{end.isoformat()}"

def resolve_range(args) -> tuple[date, date, str]:
    if args.month:
        return month_bounds(args.month)
    if args.last:
        return last_n_bounds(args.last)
    if args.frm or args.to:
        if not (args.frm and args.to):
            raise SystemExit("Both --from and --to are required for custom ranges.")
        s, e = parse_iso_date(args.frm), parse_iso_date(args.to)
        return s, e, f"{s.isoformat()}_to_{e.isoformat()}"
    # default: current calendar month
    return month_bounds(date.today().strftime("%Y-%m"))

# --------------------------- jsonl load / filter ----------------------------

def load_signals(path: Path) -> list[dict]:
    if not path.exists():
        print(f"WARN: signals file not found at {path}", file=sys.stderr)
        return []
    out = []
    with path.open("r", encoding="utf-8") as f:
        for ln, raw in enumerate(f, 1):
            raw = raw.strip()
            if not raw:
                continue
            try:
                out.append(json.loads(raw))
            except Exception as e:
                print(f"WARN: parse error line {ln}: {e}", file=sys.stderr)
    return out

def in_range(rec: dict, start: date, end: date) -> bool:
    s = rec.get("sent_date") or ""
    if not s:
        # fall back to captured_at if sent_date is missing
        s = (rec.get("captured_at") or "")[:10]
    if not s:
        return False
    try:
        d = parse_iso_date(s)
    except Exception:
        return False
    return start <= d <= end

def thread_dedup(records: list[dict]) -> list[dict]:
    """Keep one record per thread_id — prefer higher magnitude, then most recent."""
    mag_rank = {"high": 3, "medium": 2, "low": 1, "": 0}
    by_thread: dict[str, dict] = {}
    no_thread = []
    for r in records:
        tid = r.get("thread_id") or ""
        if not tid:
            no_thread.append(r); continue
        prev = by_thread.get(tid)
        if prev is None:
            by_thread[tid] = r; continue
        r_score = (mag_rank.get(r.get("magnitude", ""), 0), r.get("sent_date", ""))
        p_score = (mag_rank.get(prev.get("magnitude", ""), 0), prev.get("sent_date", ""))
        if r_score > p_score:
            by_thread[tid] = r
    return list(by_thread.values()) + no_thread

# --------------------------- markdown rendering -----------------------------

def fmt_item(rec: dict) -> str:
    flags = []
    if rec.get("magnitude") == "high":           flags.append("MAG=HIGH")
    if rec.get("status") in ("blocked", "escalated"): flags.append(rec["status"].upper())
    if rec.get("direction") == "forward":        flags.append("FWD")
    if rec.get("growth_signal"):                 flags.append("GROWTH")
    if rec.get("priority_sender"):               flags.append(f"VIP:{rec['priority_sender']}")
    if rec.get("confidence", 0) < 0.7:           flags.append(f"CONF={rec['confidence']:.2f}")
    flag_str = f"  *[{' · '.join(flags)}]*" if flags else ""
    headline = (rec.get("headline") or "").strip() or "(no headline)"
    sender = rec.get("sender_name") or rec.get("sender") or "(unknown)"
    subject = (rec.get("subject") or "").strip()
    sent = rec.get("sent_date") or ""
    lines = [f"- **{headline}**{flag_str}"]
    # one-line meta
    meta_bits = []
    if rec.get("segment") and rec["segment"] != "NONE": meta_bits.append(f"seg={rec['segment']}")
    if rec.get("project") and rec["project"] != "GENERAL": meta_bits.append(f"proj={rec['project']}")
    if rec.get("customer"):           meta_bits.append(f"customer={rec['customer']}")
    if rec.get("metric"):             meta_bits.append(f"metric={rec['metric']}")
    if rec.get("sentiment") and rec["sentiment"] != "neutral":
        meta_bits.append(f"sent={rec['sentiment']}")
    if rec.get("time_horizon"):       meta_bits.append(f"horizon={rec['time_horizon']}")
    if rec.get("attributed_to"):      meta_bits.append(f"attributed={','.join(rec['attributed_to'])}")
    if rec.get("contribution_type"):  meta_bits.append(f"contrib={rec['contribution_type']}")
    if rec.get("tags"):               meta_bits.append("tags=" + ",".join(rec["tags"]))
    if meta_bits:
        lines.append(f"    - _{' · '.join(meta_bits)}_")
    if rec.get("people"):
        lines.append(f"    - people: {', '.join(rec['people'])}")
    if rec.get("evidence"):
        lines.append(f"    - evidence: \"{rec['evidence']}\"")
    if rec.get("growth_signal") and rec.get("growth_note"):
        lines.append(f"    - growth: {rec['growth_note']}")
    lines.append(f"    - from: {sender} · {sent} · subj: {subject[:120]}")
    return "\n".join(lines)

def group_by(records: list[dict], key: str) -> dict:
    out = defaultdict(list)
    for r in records:
        out[r.get(key) or ""].append(r)
    return out

def render(records: list[dict], start: date, end: date, label: str,
           min_conf: float, include_directs_section: bool = True) -> str:
    lines: list[str] = []
    lines.append(f"# Monthly Exec-Summary Signals — {label}")
    lines.append("")
    lines.append(f"Range: **{start.isoformat()} → {end.isoformat()}**  ·  "
                 f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M')}")
    lines.append("")
    lines.append("> This file is raw, evidence-rich signal data for feeding to Claude. "
                 "Each item is a single email reduced to a structured record. "
                 "Use the headings as buckets; ignore items flagged LOW CONF if you want a tighter pass.")
    lines.append("")
    # Topline counts
    total = len(records)
    by_b = Counter(r.get("bucket", "?") for r in records)
    by_seg = Counter((r.get("segment") or "NONE") for r in records)
    by_mag = Counter((r.get("magnitude") or "?") for r in records)
    by_dir = Counter((r.get("direction") or "?") for r in records)
    lines.append("## At a Glance")
    lines.append("")
    lines.append(f"- Total signals: **{total}**")
    lines.append(f"- By bucket: " + ", ".join(f"{k}={v}" for k, v in by_b.most_common()))
    lines.append(f"- By segment: " + ", ".join(f"{k}={v}" for k, v in by_seg.most_common()))
    lines.append(f"- By magnitude: " + ", ".join(f"{k}={v}" for k, v in by_mag.most_common()))
    lines.append(f"- Direction (forward vs backward): " + ", ".join(f"{k}={v}" for k, v in by_dir.most_common()))
    high_mag = [r for r in records if r.get("magnitude") == "high"]
    if high_mag:
        lines.append(f"- HIGH-magnitude items: **{len(high_mag)}** (see ★ section below)")
    lines.append("")

    # Headline reel — the highest-magnitude items across all buckets
    if high_mag:
        lines.append("## ★ High-Magnitude Reel")
        lines.append("")
        for r in sorted(high_mag, key=lambda x: x.get("sent_date", ""), reverse=True):
            lines.append(fmt_item(r))
            lines.append("")
        lines.append("")

    # Bucket sections
    by_bucket = group_by(records, "bucket")
    for key, title in BUCKET_ORDER:
        items = by_bucket.get(key, [])
        if not items:
            continue
        lines.append(f"## {title}  ({len(items)})")
        lines.append("")
        # sub-group by segment, then project
        by_seg_local = group_by(items, "segment")
        for seg in sorted(by_seg_local.keys(),
                          key=lambda s: (s == "NONE", s)):
            seg_items = by_seg_local[seg]
            seg_label = seg if seg and seg != "NONE" else "Cross / Unscoped"
            lines.append(f"### Segment: {seg_label}  ({len(seg_items)})")
            lines.append("")
            by_proj_local = group_by(seg_items, "project")
            for proj in sorted(by_proj_local.keys()):
                proj_items = by_proj_local[proj]
                proj_label = proj if proj and proj != "GENERAL" else "GENERAL"
                lines.append(f"#### {proj_label}  ({len(proj_items)})")
                lines.append("")
                # newest first within group
                for r in sorted(proj_items, key=lambda x: x.get("sent_date", ""), reverse=True):
                    lines.append(fmt_item(r))
                    lines.append("")
        lines.append("")

    # Direct-report cross-cut (lightweight summary; perf_review.py is the deep tool)
    if include_directs_section:
        dr_items = [r for r in records if r.get("attributed_to")]
        if dr_items:
            lines.append("## Direct-Report Cross-Cut (preview — see perf_review.py for depth)")
            lines.append("")
            by_dr = defaultdict(list)
            for r in dr_items:
                for n in r.get("attributed_to", []):
                    by_dr[n].append(r)
            for name in sorted(by_dr.keys()):
                items = by_dr[name]
                growths = sum(1 for x in items if x.get("growth_signal"))
                lines.append(f"### {name}  ({len(items)} signal(s){' · GROWTH=' + str(growths) if growths else ''})")
                lines.append("")
                for r in sorted(items, key=lambda x: x.get("sent_date", ""), reverse=True)[:10]:
                    lines.append(fmt_item(r))
                    lines.append("")

    # Footer guidance for Claude
    lines.append("---")
    lines.append("")
    lines.append("## Synthesis Hints (for Claude)")
    lines.append("")
    lines.append("- Treat each bulleted item as a discrete, evidence-backed signal.")
    lines.append("- Prefer HIGH magnitude and lower-confidence items grouped under their bucket.")
    lines.append("- For Rishi's exec summary, produce: Going Well · Accomplishments · Needs Focus · "
                 "Opportunities · Decisions · People to Recognize. Keep ELT register: plain, specific, no hype.")
    lines.append("- For per-person performance evidence, use the Direct-Report Cross-Cut section.")
    lines.append("- Ignore items flagged CONF=<0.5 unless they reinforce a theme already present in higher-conf items.")
    lines.append("")
    return "\n".join(lines) + "\n"

# --------------------------- docx (optional) --------------------------------

def write_docx(md_text: str, out_path: Path) -> bool:
    try:
        from docx import Document   # python-docx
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
            p = doc.add_paragraph(line[6:], style="List Bullet 2")
            p.paragraph_format.left_indent = None
        else:
            if line.strip():
                doc.add_paragraph(line)
            else:
                doc.add_paragraph("")
    doc.save(out_path)
    return True

# --------------------------- main -------------------------------------------

def main():
    ap = argparse.ArgumentParser(description="Roll up exec-summary signals for a date range.")
    g = ap.add_mutually_exclusive_group()
    g.add_argument("--month", help="Calendar month, e.g. 2026-04")
    g.add_argument("--last",  help="Trailing window, e.g. 30d")
    ap.add_argument("--from", dest="frm", help="Range start YYYY-MM-DD (use with --to)")
    ap.add_argument("--to",   dest="to",  help="Range end YYYY-MM-DD")
    ap.add_argument("--min-conf", type=float, default=DEFAULT_MIN_CONF,
                    help=f"Drop signals below this confidence (default {DEFAULT_MIN_CONF})")
    ap.add_argument("--include-low-conf", action="store_true",
                    help="Keep low-conf signals (overrides --min-conf to 0).")
    ap.add_argument("--thread-dedup", action="store_true",
                    help="Keep one signal per ConversationID (highest magnitude wins).")
    ap.add_argument("--docx", action="store_true", help="Also emit a .docx alongside .md")
    ap.add_argument("--signals", default=str(SIGNALS_FILE),
                    help=f"Path to signals jsonl (default {SIGNALS_FILE})")
    ap.add_argument("--out-dir", default=str(DIGEST_DIR),
                    help=f"Directory to write the brief (default {DIGEST_DIR})")
    args = ap.parse_args()

    start, end, label = resolve_range(args)
    sig_path = Path(args.signals)
    out_dir  = Path(args.out_dir); out_dir.mkdir(parents=True, exist_ok=True)

    all_recs = load_signals(sig_path)
    print(f"Loaded {len(all_recs)} signal(s) from {sig_path}")
    in_window = [r for r in all_recs if in_range(r, start, end)]
    print(f"In range {start} -> {end}: {len(in_window)}")

    min_conf = 0.0 if args.include_low_conf else args.min_conf
    filtered = [r for r in in_window if float(r.get("confidence", 0.0)) >= min_conf]
    if min_conf > 0:
        print(f"After confidence >= {min_conf}: {len(filtered)}")
    if args.thread_dedup:
        before = len(filtered)
        filtered = thread_dedup(filtered)
        print(f"Thread-dedup: {before} -> {len(filtered)}")

    if not filtered:
        print("No signals in range. Nothing to write.")
        return 1

    md = render(filtered, start, end, label, min_conf)
    md_path = out_dir / f"monthly_summary_{label}.md"
    md_path.write_text(md, encoding="utf-8")
    print(f"Wrote markdown: {md_path}")

    if args.docx:
        dx_path = out_dir / f"monthly_summary_{label}.docx"
        if write_docx(md, dx_path):
            print(f"Wrote docx:     {dx_path}")

    return 0

if __name__ == "__main__":
    raise SystemExit(main())
