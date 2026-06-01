"""
backfill_signals.py

One-time bootstrap: walk the @-folders that already contain triaged mail and
run the same Phase 2.6 signal extraction across everything in the lookback
window. Writes to summary_signals.jsonl so monthly_summary.py / perf_review.py
/ personal_review.py have data to work with immediately.

Usage:
    python backfill_signals.py                       # last 90 days, all @-folders
    python backfill_signals.py --days 30             # last 30 days only
    python backfill_signals.py --folders @ACTION_REQUIRED @DEADLINE
    python backfill_signals.py --dry-run             # show what would be processed
    python backfill_signals.py --include-sent        # also scan Sent Items

Idempotent: items already in summary_signals_seen.json are skipped.

Requires Ollama running (the inbox_triage script's auto-start applies here too —
or run `start_ollama.bat` first).
"""

from __future__ import annotations
import argparse
import json
import sys
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime, timedelta, timezone
from pathlib import Path

# Reuse all the heavy lifting from inbox_triage. Module import is safe — main()
# is guarded under __name__ == "__main__".
import inbox_triage as it

# Default folders to scan. Edit / pass --folders to override.
DEFAULT_FOLDERS = [
    "@ACTION_REQUIRED",
    "@DEADLINE",
    "@OWE_REPLY",
    "@FYI",
    "@REVIEW",
    "@DELEGATABLE",
    "@VIP",
    "@CUSTOMER",
    "@ACTIONS_FOR_TEAM",
    "@ACTIONS_CLOSED",
    "@NONE",
    "@TO_FILE",
]

def resolve_folder(ns, folder_name: str):
    """Try to resolve `folder_name` from any of the candidate parent paths used
    in inbox_triage. Returns Outlook Folder or None."""
    # Candidate parents, in priority order:
    candidates = []
    # 1. Under 0_AVS in Online Archive (the new home from AT_FOLDERS_PARENT_PATH).
    if it.AT_FOLDERS_PARENT_PATH:
        candidates.append(it.AT_FOLDERS_PARENT_PATH)
    # 2. Legacy: directly under Inbox.
    candidates.append(("Inbox",))
    for path in candidates:
        try:
            cur = ns.Folders[path[0]]
            for p in path[1:]:
                cur = cur.Folders[p]
            # final hop: the @-folder itself
            for sub in cur.Folders:
                if (sub.Name or "").lower() == folder_name.lower():
                    return sub
        except Exception:
            continue
    # 3. Fallback: scan Inbox directly
    try:
        inbox = ns.GetDefaultFolder(6)
        for sub in inbox.Folders:
            if (sub.Name or "").lower() == folder_name.lower():
                return sub
    except Exception:
        pass
    return None

def collect_items_from_folder(folder, since_dt, max_items=10_000):
    """Return list of (msg, sender_smtp, subject) within since_dt."""
    out = []
    if folder is None:
        return out
    try:
        items = folder.Items
        try:
            items.Sort("[ReceivedTime]", True)
        except Exception:
            try:
                items.Sort("[SentOn]", True)
            except Exception:
                pass
    except Exception as e:
        print(f"  cannot read items: {e}")
        return out

    scanned = 0
    for m in items:
        scanned += 1
        if scanned > max_items:
            print(f"  cap {max_items} hit, stopping folder walk")
            break
        # received or sent time — use whichever exists, treat as filter
        try:
            tm = getattr(m, "ReceivedTime", None) or getattr(m, "SentOn", None)
            tm = it.archive_to_utc_naive(tm) if (it.ARCHIVE_ROUTING_AVAILABLE and tm) else tm
        except Exception:
            tm = None
        if tm is not None and tm < since_dt:
            # items are sorted desc, so we can stop
            break
        try:
            subj = m.Subject or ""
            sender = it.sender_email(m) or ""
            out.append((m, sender, subj))
        except Exception:
            continue
    return out

def backfill(args):
    # --- Setup
    it.load_context()
    if not it.ollama_ready():
        if it.OLLAMA_AUTO_START:
            print("Ollama not running, attempting auto-start...")
            if not it.ensure_ollama_running():
                print("ERROR: Ollama not reachable. Start it manually and retry.", file=sys.stderr)
                return 2
        else:
            print("ERROR: Ollama not reachable. Start it (start_ollama.bat) and retry.", file=sys.stderr)
            return 2

    outlook, ns, _inbox = it.connect_outlook()
    since_dt = datetime.now(timezone.utc) - timedelta(days=args.days)
    folders = args.folders or DEFAULT_FOLDERS

    # --- Walk folders, build batch
    print(f"Scanning {len(folders)} folder(s) for mail since {since_dt.isoformat()}")
    batch = []     # (msg, sender, subject)
    seen_eids = set()
    for fname in folders:
        f = resolve_folder(ns, fname)
        if f is None:
            print(f"  [SKIP] {fname} not found")
            continue
        items = collect_items_from_folder(f, since_dt)
        # de-dup by EntryID across folders (some items appear via legacy + new paths)
        kept = []
        for tup in items:
            try:
                eid = tup[0].EntryID
            except Exception:
                eid = ""
            if eid and eid in seen_eids:
                continue
            if eid:
                seen_eids.add(eid)
            kept.append(tup)
        print(f"  [OK]   {fname}: collected {len(kept)} item(s)")
        batch.extend(kept)

    sent_batch = []
    if args.include_sent:
        print(f"Scanning Sent Items for last {args.days * 24}h...")
        try:
            sent_batch = it.collect_sent_for_signals(ns, args.days * 24)
        except Exception as e:
            print(f"  sent scan error: {e}")

    print(f"\nTotal candidates: inbound={len(batch)}  outbound={len(sent_batch)}")

    if args.dry_run:
        print("\nDRY-RUN: not calling LLM, not writing jsonl. First 10 candidates:")
        for i, tup in enumerate(batch[:10], 1):
            _, snd, subj = tup
            print(f"  {i:>3}.  {snd:<40}  {subj[:80]}")
        return 0

    if not batch and not sent_batch:
        print("Nothing to backfill. Exiting.")
        return 0

    # --- Run capture_signals (reuses the existing pipeline)
    run_ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    t0 = time.time()
    stats = it.capture_signals(batch, sent_batch, run_ts)
    dt = time.time() - t0

    print()
    print("=" * 60)
    print(f"BACKFILL DONE in {dt:.1f}s")
    print(f"  wrote:      {stats['written']}")
    print(f"  inbound:    {stats.get('inbound', 0)}")
    print(f"  outbound:   {stats.get('outbound', 0)}")
    print(f"  skipped seen: {stats['skipped_seen']}")
    print(f"  skipped NONE: {stats['skipped_none']}")
    bb = stats.get("by_bucket", {})
    if bb:
        print(f"  by bucket:  " + ", ".join(f"{k}={v}" for k, v in
                                            sorted(bb.items(), key=lambda x: -x[1])))
    print(f"  signals file: {it.SIGNALS_FILE}")
    print("=" * 60)
    return 0

def main():
    ap = argparse.ArgumentParser(description="Backfill exec-summary + perf-review signals from existing @-folders.")
    ap.add_argument("--days", type=int, default=90, help="Lookback window in days (default 90)")
    ap.add_argument("--folders", nargs="*", default=None,
                    help="Specific @-folders to scan; defaults to all known @-folders")
    ap.add_argument("--include-sent", action="store_true",
                    help="Also scan Sent Items for outbound signals")
    ap.add_argument("--dry-run", action="store_true",
                    help="Show what would be processed; no LLM calls, no writes")
    args = ap.parse_args()
    try:
        return backfill(args)
    except KeyboardInterrupt:
        print("\nInterrupted.", file=sys.stderr)
        return 130

if __name__ == "__main__":
    raise SystemExit(main())
