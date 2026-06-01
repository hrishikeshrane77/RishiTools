r"""
recommend_folders.py  —  weekly folder structure recommendation analysis.

Read-only. Does NOT touch your mailbox. Scans:
  - last 7 days of internal mail in your Inbox
  - existing @-folder sizes
  - action_cache.json from the daily triage runs
  - VIP / direct-report / customer / newsletter sender maps in file_to_archive.py

Outputs a markdown brief at:
    C:\Hrishi\RishiTools\Email Automation\recommendations\folder_recommendations_<YYYY-MM-DD>.md

Run weekly (Monday mornings) — manually, by Task Scheduler, or by the schedule MCP.

Usage:
    python recommend_folders.py
    python recommend_folders.py --window-days 14    # override scan window
    python recommend_folders.py --force             # re-run even if state is fresh
"""

import argparse
import json
import re
import sys
import win32com.client
from collections import Counter
from datetime import datetime, timedelta, timezone
from pathlib import Path

# ========== Config =============================================================
WORKSPACE         = Path(r"C:\Hrishi\RishiTools\Email Automation")
CACHE_FILE        = WORKSPACE / "action_cache.json"
RECOMMENDATIONS_DIR = WORKSPACE / "recommendations"
STATE_FILE        = RECOMMENDATIONS_DIR / ".last_run"
CADENCE_DAYS      = 7              # cooldown unless --force

SCAN_WINDOW_DAYS  = 7              # how far back to scan inbox for high-volume senders
INTERNAL_DOMAINS  = {"gehealthcare.com", "ge.com"}

# @-folders to size up
INBOX_AT_FOLDERS = [
    "@ACTION_REQUIRED",
    "@DEADLINE",
    "@OWE_REPLY",
    "@FYI",
    "@REVIEW",
    "@DELEGATABLE",
    "@NEWSLETTERS",
    "@CUSTOMER",
    "@VIP",
    "@ACTIONS_FOR_TEAM",
]

# Volume thresholds
MIN_SENDER_VOLUME      = 5    # high-volume uncategorized cutoff
MIN_TOKEN_FREQ         = 4    # token must appear in N+ unclassified messages
LARGE_FOLDER_THRESHOLD = 50   # @-folder size that warrants split-or-bankrupt
SMALL_FOLDER_THRESHOLD = 0    # empty/near-empty cutoff (set to 0 = strictly empty)

# Try importing sender/keyword config from file_to_archive.py — graceful fallback
try:
    from file_to_archive import VIP_PEOPLE, DIRECT_REPORTS
    SHARED_CONFIG_OK = True
except Exception as e:
    print(f"WARNING: could not import VIP/Direct maps from file_to_archive.py: {e}")
    VIP_PEOPLE = {}
    DIRECT_REPORTS = {}
    SHARED_CONFIG_OK = False

# Optional: load newsletter / whitelist sets from inbox_triage.py if available
try:
    from inbox_triage import NEWSLETTER_SENDERS, WHITELIST_SENDERS, AUTO_MOVE_RULES, VIP_TIERS
except Exception:
    NEWSLETTER_SENDERS = set()
    WHITELIST_SENDERS = set()
    AUTO_MOVE_RULES = {}
    VIP_TIERS = {}

# Stop tokens (subject noise filter)
STOP_TOKENS = {
    "re", "fw", "fwd", "the", "a", "an", "and", "or", "of", "to", "for", "in",
    "on", "at", "with", "by", "is", "are", "was", "were", "be", "been", "as",
    "from", "this", "that", "it", "i", "you", "we", "they", "he", "she", "us",
    "our", "your", "their", "my", "if", "but", "not", "no", "yes", "do", "does",
    "did", "have", "has", "had", "will", "would", "could", "should", "may",
    "automatic", "reply", "meeting", "call", "review", "update", "updates",
    "question", "questions", "hi", "hello", "thanks", "regards",
}
TOKEN_RX = re.compile(r"[a-zA-Z][a-zA-Z0-9_\-]{2,}")


# ========== Helpers ============================================================

def to_utc_naive(dt):
    """Convert any datetime to tz-aware UTC. Name kept for back-compat — now AWARE."""
    if dt is None:
        return None
    try:
        if dt.tzinfo is not None:
            return dt.astimezone(timezone.utc)
        return dt.astimezone().astimezone(timezone.utc)
    except Exception:
        return None


def sender_smtp(msg):
    try:
        if msg.SenderEmailType == "EX":
            try:
                addr = msg.Sender.GetExchangeUser().PrimarySmtpAddress
            except Exception:
                addr = msg.SenderEmailAddress or ""
        else:
            addr = msg.SenderEmailAddress or ""
        return (addr or "").lower()
    except Exception:
        return ""


def sender_domain(addr):
    return addr.split("@")[-1].lower() if "@" in addr else ""


def is_internal(addr):
    return sender_domain(addr) in INTERNAL_DOMAINS


def subject_tokens(subj):
    if not subj:
        return []
    return [t for t in TOKEN_RX.findall(subj.lower())
            if t not in STOP_TOKENS and not t.isdigit()]


def cadence_due(force=False):
    if force:
        return True
    if not STATE_FILE.exists():
        return True
    try:
        last = datetime.fromisoformat(STATE_FILE.read_text(encoding="utf-8").strip())
    except Exception:
        return True
    return (datetime.now(timezone.utc) - last) >= timedelta(days=CADENCE_DAYS)


def mark_run():
    STATE_FILE.parent.mkdir(parents=True, exist_ok=True)
    STATE_FILE.write_text(datetime.now(timezone.utc).isoformat(), encoding="utf-8")


def build_known_senders():
    """All sender SMTPs already covered by a rule."""
    known = set()
    known.update(s.lower() for s in VIP_PEOPLE.keys())
    known.update(s.lower() for s in DIRECT_REPORTS.keys())
    known.update(s.lower() for s in NEWSLETTER_SENDERS)
    known.update(s.lower() for s in WHITELIST_SENDERS)
    known.update(s.lower() for s in AUTO_MOVE_RULES.keys())
    for tinfo in VIP_TIERS.values():
        known.update(s.lower() for s in tinfo.get("senders", set()))
    return known


# ========== Analyses ===========================================================

def scan_inbox_senders(inbox, window_days):
    """Return (sender_counts, token_counts, example_subjects).
    Scans Inbox top-level only (in-window messages).
    """
    cutoff = datetime.now(timezone.utc) - timedelta(days=window_days)
    sender_counts = Counter()
    token_counts = Counter()
    examples = {}    # token -> [subjects]
    total_scanned = 0
    try:
        items = inbox.Items
        items.Sort("[ReceivedTime]", True)
    except Exception:
        items = inbox.Items
    for msg in items:
        total_scanned += 1
        if total_scanned > 5000:
            break
        try:
            rt = to_utc_naive(msg.ReceivedTime)
            if rt and rt < cutoff:
                break
        except Exception:
            continue
        try:
            mc = getattr(msg, "MessageClass", "") or ""
            if not mc.startswith("IPM.Note"):
                continue
            subj = msg.Subject or ""
            addr = sender_smtp(msg)
        except Exception:
            continue
        if not addr or not is_internal(addr):
            continue
        sender_counts[addr] += 1
        for tok in subject_tokens(subj):
            token_counts[tok] += 1
            if tok not in examples:
                examples[tok] = []
            if len(examples[tok]) < 3:
                examples[tok].append(subj[:80])
    return sender_counts, token_counts, examples, total_scanned


def size_at_folders(inbox):
    """Return list of (folder_name, item_count) tuples."""
    sizes = []
    for fname in INBOX_AT_FOLDERS:
        try:
            f = inbox.Folders[fname]
            sizes.append((fname, f.Items.Count))
        except Exception:
            sizes.append((fname, None))    # missing
    return sizes


def analyze_action_cache():
    """Return (general_token_counts, general_examples) from action_cache.json.
    Looks at items the project tagger labeled GENERAL."""
    token_counts = Counter()
    examples = {}
    if not CACHE_FILE.exists():
        return token_counts, examples
    try:
        cache = json.loads(CACHE_FILE.read_text(encoding="utf-8"))
    except Exception:
        return token_counts, examples
    for _eid, rec in (cache or {}).items():
        if not isinstance(rec, dict):
            continue
        proj = (rec.get("project") or "GENERAL").upper()
        if proj != "GENERAL":
            continue
        summary = rec.get("summary", "")
        for tok in subject_tokens(summary):
            token_counts[tok] += 1
            if tok not in examples:
                examples[tok] = []
            if len(examples[tok]) < 3:
                examples[tok].append(summary[:80])
    return token_counts, examples


# ========== Report builder =====================================================

def build_markdown(sender_counts, token_counts_inbox, examples_inbox,
                  folder_sizes, cache_tokens, cache_examples,
                  total_scanned, window_days, known_senders):
    now = datetime.now()
    lines = []
    lines.append(f"# Inbox folder recommendations — {now.strftime('%Y-%m-%d %H:%M')}")
    lines.append("")
    lines.append(f"_Generated by `recommend_folders.py` based on the last {window_days} days of mail._")
    lines.append(f"_Scanned: {total_scanned} inbox items · {sum(sender_counts.values())} internal_")
    lines.append(f"_Known senders already covered by rules: {len(known_senders)}_")
    lines.append("")

    # 1. High-volume uncategorized senders
    high_vol = [(s, n) for s, n in sender_counts.items()
                if n >= MIN_SENDER_VOLUME and s not in known_senders]
    high_vol.sort(key=lambda x: -x[1])
    lines.append("## 1. High-volume senders not covered by any rule")
    lines.append("")
    lines.append(f"_Senders with ≥{MIN_SENDER_VOLUME} emails in window, NOT in VIP / Direct / Newsletter / auto-move._")
    lines.append("")
    if not high_vol:
        lines.append("_None — your rule set is keeping up with volume._")
    else:
        lines.append("| Count | Sender | Suggested action |")
        lines.append("|------:|--------|------------------|")
        for s, n in high_vol[:20]:
            sugg = ("Add to VIP_PEOPLE in file_to_archive.py"
                    if n >= MIN_SENDER_VOLUME * 3
                    else "Consider DIRECT_REPORTS or AUTO_MOVE_RULES")
            lines.append(f"| {n} | `{s}` | {sugg} |")
    lines.append("")

    # 2. Recurring tokens in inbox subjects
    high_tokens = [(t, n) for t, n in token_counts_inbox.items() if n >= MIN_TOKEN_FREQ]
    high_tokens.sort(key=lambda x: -x[1])
    lines.append("## 2. Recurring subject tokens (this week's inbox)")
    lines.append("")
    lines.append(f"_Tokens appearing in ≥{MIN_TOKEN_FREQ} subjects this window. Candidates for new PROJECT_KEYWORDS, new archive sub-folders, or auto-move rules._")
    lines.append("")
    if not high_tokens:
        lines.append("_None._")
    else:
        lines.append("| Count | Token | Examples |")
        lines.append("|------:|-------|----------|")
        for t, n in high_tokens[:20]:
            ex = " · ".join(examples_inbox.get(t, [])[:2])
            lines.append(f"| {n} | `{t}` | {ex[:120]} |")
    lines.append("")

    # 3. Recurring tokens in GENERAL-tagged cache (LLM couldn't classify)
    cache_high = [(t, n) for t, n in cache_tokens.items() if n >= MIN_TOKEN_FREQ]
    cache_high.sort(key=lambda x: -x[1])
    lines.append("## 3. Tokens repeating in unclassified (GENERAL) extracted actions")
    lines.append("")
    lines.append("_From `action_cache.json` — items where the LLM tagger couldn't pick a known project. If these repeat, add to PROJECT_KEYWORDS in inbox_triage.py._")
    lines.append("")
    if not cache_high:
        lines.append("_None — project tagger is catching most patterns._")
    else:
        lines.append("| Count | Token | Examples |")
        lines.append("|------:|-------|----------|")
        for t, n in cache_high[:20]:
            ex = " · ".join(cache_examples.get(t, [])[:2])
            lines.append(f"| {n} | `{t}` | {ex[:120]} |")
    lines.append("")

    # 4. Folder activity
    lines.append("## 4. @-folder activity")
    lines.append("")
    lines.append("| Folder | Items | Note |")
    lines.append("|--------|------:|------|")
    for fname, count in folder_sizes:
        if count is None:
            note = "**missing — create if needed**"
            display = "—"
        elif count >= LARGE_FOLDER_THRESHOLD:
            note = f"**consider split or bankruptcy (≥{LARGE_FOLDER_THRESHOLD})**"
            display = str(count)
        elif count == SMALL_FOLDER_THRESHOLD:
            note = "empty — consider deleting if unused"
            display = str(count)
        else:
            note = ""
            display = str(count)
        lines.append(f"| `{fname}` | {display} | {note} |")
    lines.append("")

    # 5. Suggested actions
    lines.append("## 5. Top suggestions this week")
    lines.append("")
    suggestions = []
    if high_vol:
        s, n = high_vol[0]
        suggestions.append(f"- Add `{s}` ({n} emails) to VIP_PEOPLE or DIRECT_REPORTS in `file_to_archive.py`.")
    if cache_high:
        t, n = cache_high[0]
        suggestions.append(f"- Add `{t.upper()}` to `PROJECT_KEYWORDS` in `inbox_triage.py` (saw {n} times in unclassified mail).")
    elif high_tokens:
        t, n = high_tokens[0]
        suggestions.append(f"- Token `{t}` appears {n}× this week — verify it maps to an existing project tag.")
    big = [(n, c) for n, c in folder_sizes if c is not None and c >= LARGE_FOLDER_THRESHOLD]
    if big:
        n, c = big[0]
        suggestions.append(f"- `{n}` at {c} items. Time for a bankruptcy pass.")
    if not suggestions:
        suggestions.append("- No structural changes recommended. Current rules are holding up.")
    lines.extend(suggestions)
    lines.append("")

    return "\n".join(lines)


# ========== Main ===============================================================

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--window-days", type=int, default=SCAN_WINDOW_DAYS)
    ap.add_argument("--force", action="store_true",
                    help="ignore cadence and run anyway")
    args = ap.parse_args()

    if not cadence_due(force=args.force):
        try:
            last = STATE_FILE.read_text(encoding="utf-8").strip()
        except Exception:
            last = "(unknown)"
        print(f"[SKIP] cadence not due. last run: {last}")
        print(f"       use --force to override.")
        return

    print("=" * 78)
    print(f"  recommend_folders.py — read-only weekly analysis")
    print("=" * 78)
    print(f"  window:      last {args.window_days} day(s)")
    print(f"  output dir:  {RECOMMENDATIONS_DIR}")
    print(f"  cache:       {CACHE_FILE}")
    print(f"  shared cfg:  {'imported from file_to_archive.py' if SHARED_CONFIG_OK else 'NOT IMPORTED (using empty defaults)'}")
    print()

    print("Connecting to Outlook...")
    outlook = win32com.client.Dispatch("Outlook.Application")
    ns = outlook.GetNamespace("MAPI")
    inbox = ns.GetDefaultFolder(6)

    print(f"Scanning inbox for last {args.window_days} day(s)...")
    sender_counts, token_counts, examples, total_scanned = scan_inbox_senders(
        inbox, args.window_days
    )
    print(f"  scanned {total_scanned} items; {len(sender_counts)} distinct internal senders")

    print("Sizing @-folders...")
    folder_sizes = size_at_folders(inbox)
    for n, c in folder_sizes:
        print(f"  {n:<22}  {('?' if c is None else c):>5}")

    print("Analyzing action_cache.json...")
    cache_tokens, cache_examples = analyze_action_cache()
    print(f"  {sum(cache_tokens.values())} tokens across GENERAL-tagged items")

    known_senders = build_known_senders()
    print(f"\nBuilding markdown brief...")
    md = build_markdown(
        sender_counts, token_counts, examples,
        folder_sizes, cache_tokens, cache_examples,
        total_scanned, args.window_days, known_senders,
    )
    RECOMMENDATIONS_DIR.mkdir(parents=True, exist_ok=True)
    out_path = RECOMMENDATIONS_DIR / f"folder_recommendations_{datetime.now().strftime('%Y-%m-%d')}.md"
    out_path.write_text(md, encoding="utf-8")
    print(f"\nWritten: {out_path}")
    mark_run()
    print(f"State marked. Next eligible run: {datetime.now(timezone.utc) + timedelta(days=CADENCE_DAYS):%Y-%m-%d}")


if __name__ == "__main__":
    main()
+ timedelta(days=CADENCE_DAYS):%Y-%m-%d}")


if __name__ == "__main__":
    main()
