r"""
file_to_archive.py

Move aged emails from Inbox subfolders into the AVS archive folder structure
under \\Online Archive - Rishi.Rane@gehealthcare.com\Archive\0_AVS\.

Applies a top-down precedence (first match wins):
  1. VIP sender                  -> 0_VIP/<person>
  2. Direct report 1:1           -> 0_Team/<name>
  3. CVIS team identified        -> 1-CVIS/<team>/{Programs|IB|Future}
  4. AVS-Cross initiative        -> 2-AVS-Cross/<name>
  5. Hiring / Review / Topics    -> 3-People/<sub>
  6. Budget                      -> 4-Budget
  7. BD (Swan, DCAR, etc.)       -> 5-BD/<name>
  8. Competitive intel           -> 7-Comp Intel
  9. Travel                      -> 8_Travel
 10. Otherwise                   -> 6-Reference/Docs   (or leave in place)

Default is DRY_RUN=True. Set to False to actually move.

Usage:
    python file_to_archive.py
"""

import csv
import hashlib
import json
import os
import re
import sys
import urllib.request
import yaml
import win32com.client
from datetime import datetime, timedelta, timezone

# ========== Config =============================================================
DRY_RUN              = False          # set False to actually move
MAX_MOVES            = 500           # safety cap per run
MIN_AGE_DAYS         = 7             # only file emails older than this
                                     # (unmatched fallback is now driven by
                                     #  routing_rules.yaml -> unmatched_folder)

# Learning loop: log every email where route() returned no match.
# Used by suggest_rules.py to recommend new keywords / VIPs on Fridays.
UNMAPPED_LOG = "unmapped_log.csv"    # written to same dir as this script

# Inbox subfolders to scan (each must exist directly under Inbox)
SOURCE_FOLDERS = [
    "@TO_FILE",         # manual queue — post-action items, file immediately (no age check)
    "@FYI",
    "@REVIEW",
    "@DELEGATABLE",
    "@NEWSLETTERS",
    "@CUSTOMER",
    "@DEADLINE",        # closed-out deadline items
    "@OWE_REPLY",       # replied items
    "@ACTION_REQUIRED", # closed-out actions
    "@VIP",
    "@ACTIONS_FOR_TEAM",
    "@NONE",            # NONE-classified items aged out -> 6-Reference/Noise-Archive
    "@ACTIONS_CLOSED",  # manual done-tray for completed action items
]

# Per-source overrides
NONE_ARCHIVE_AGE_DAYS      = 14   # @NONE aged into Noise-Archive after this
NEWSLETTER_DELETE_AGE_DAYS = 30   # @NEWSLETTERS soft-deleted after this

# ----- YAML rules file (single source of truth for all routing logic) ----------
RULES_YAML = "routing_rules.yaml"   # in same dir as this script


def _yaml_path():
    return os.path.join(os.path.dirname(os.path.abspath(__file__)), RULES_YAML)


def _fatal(msg):
    print(f"FATAL: {msg}")
    sys.exit(1)


def _load_rules_file():
    """Load and validate routing_rules.yaml. Fails loud on any problem."""
    path = _yaml_path()
    if not os.path.exists(path):
        _fatal(f"{RULES_YAML} not found at {path}")
    try:
        with open(path, "r", encoding="utf-8") as f:
            cfg = yaml.safe_load(f)
    except yaml.YAMLError as e:
        _fatal(f"{RULES_YAML} is malformed: {e}")
    if not isinstance(cfg, dict):
        _fatal(f"{RULES_YAML} must be a mapping at the top level")
    if "archive_root" not in cfg or not isinstance(cfg["archive_root"], dict):
        _fatal(f"{RULES_YAML} missing required 'archive_root' mapping")
    ar = cfg["archive_root"]
    if "store" not in ar or "path" not in ar:
        _fatal(f"{RULES_YAML}: archive_root needs both 'store' and 'path'")
    if not isinstance(cfg.get("rules"), list) or not cfg["rules"]:
        _fatal(f"{RULES_YAML}: 'rules' must be a non-empty list")

    compiled = []
    for i, r in enumerate(cfg["rules"]):
        if not isinstance(r, dict):
            _fatal(f"{RULES_YAML}: rule #{i} is not a mapping")
        name   = r.get("name")
        folder = r.get("folder")
        if not name or not folder:
            _fatal(f"{RULES_YAML}: rule #{i} missing 'name' or 'folder'")
        has_matcher = ("sender" in r) or ("keywords" in r) or ("all_of" in r)
        if not has_matcher:
            _fatal(f"{RULES_YAML}: rule '{name}' needs at least one of sender/keywords/all_of")
        out = {"name": name, "folder": folder}
        # Folder path as tuple (used to look up Outlook folder objects)
        out["folder_tuple"] = tuple(p for p in folder.split("/") if p)
        if "sender" in r:
            out["sender"] = str(r["sender"]).lower()
        if "keywords" in r:
            try:
                out["keywords"] = [re.compile(p, re.IGNORECASE) for p in r["keywords"]]
            except re.error as e:
                _fatal(f"{RULES_YAML}: rule '{name}' has bad regex: {e}")
        if "all_of" in r:
            groups = []
            for g_idx, group in enumerate(r["all_of"]):
                if not isinstance(group, list):
                    _fatal(f"{RULES_YAML}: rule '{name}' all_of[{g_idx}] must be a list")
                try:
                    groups.append([re.compile(p, re.IGNORECASE) for p in group])
                except re.error as e:
                    _fatal(f"{RULES_YAML}: rule '{name}' all_of[{g_idx}] bad regex: {e}")
            out["all_of"] = groups
        compiled.append(out)

    return cfg, compiled


# Load at module import — fails loud if anything is wrong.
_CFG, RULES = _load_rules_file()

# Archive root (from YAML)
ARCHIVE_STORE = _CFG["archive_root"]["store"]
ARCHIVE_ROOT  = tuple(_CFG["archive_root"]["path"])

# Single bucket for everything route() doesn't match. None = leave in place.
UNMATCHED_FOLDER = _CFG.get("unmatched_folder")  # e.g. "@UNROUTED"
UNMATCHED_FOLDER_TUPLE = (
    tuple(p for p in UNMATCHED_FOLDER.split("/") if p) if UNMATCHED_FOLDER else None
)

# Optional LLM rescue: when no rule matches, ask Ollama to pick a folder.
# Disabled silently if Ollama unreachable — items just fall through to
# UNMATCHED_FOLDER. Decisions cached per email fingerprint.
_LLM_CFG            = _CFG.get("llm_rescue") or {}
LLM_RESCUE_ENABLED  = bool(_LLM_CFG.get("enabled"))
LLM_MODEL           = _LLM_CFG.get("model", "llama3.2:1b")
LLM_URL             = _LLM_CFG.get("ollama_url", "http://localhost:11434/api/generate")
LLM_TIMEOUT_SEC     = float(_LLM_CFG.get("timeout_sec", 30))
LLM_CACHE_FILE      = os.path.join(
    os.path.dirname(os.path.abspath(__file__)),
    _LLM_CFG.get("cache_file", "llm_rescue_cache.json"),
)
_LLM_CACHE = None      # lazy-loaded


def _llm_cache():
    global _LLM_CACHE
    if _LLM_CACHE is not None:
        return _LLM_CACHE
    try:
        with open(LLM_CACHE_FILE, "r", encoding="utf-8") as f:
            _LLM_CACHE = json.load(f)
    except Exception:
        _LLM_CACHE = {}
    return _LLM_CACHE


def _llm_cache_save():
    if _LLM_CACHE is None:
        return
    try:
        with open(LLM_CACHE_FILE, "w", encoding="utf-8") as f:
            json.dump(_LLM_CACHE, f, indent=2)
    except Exception as e:
        print(f"  [WARN] LLM cache save failed: {e}")


def _email_fingerprint(smtp, subject, received_iso):
    base = f"{(smtp or '').lower()}|{(subject or '').strip().lower()}|{received_iso or ''}"
    return hashlib.sha1(base.encode("utf-8")).hexdigest()[:16]


def llm_rescue_route(blob, smtp, subject, received_iso, target_folders):
    """Ask Ollama to pick a folder from target_folders. Returns folder path
    string or None. Silent on Ollama failure (graceful fallback)."""
    if not LLM_RESCUE_ENABLED:
        return None

    fp = _email_fingerprint(smtp, subject, received_iso)
    cache = _llm_cache()
    if fp in cache:
        cached = cache[fp].get("folder")
        if cached is None:
            return None   # we asked before; LLM said NONE — don't waste a call
        # Validate cached folder still exists in Outlook
        ft = tuple(p for p in cached.split("/") if p)
        if ft in target_folders:
            return cached
        # Folder gone — invalidate and re-ask
        del cache[fp]

    # Build prompt with the live folder list
    folder_paths = sorted("/".join(t) for t in target_folders.keys() if t)
    folder_list = "\n".join(f"- {p}" for p in folder_paths)
    excerpt = blob[:2000]
    prompt = (
        "Pick exactly ONE folder for this email from the list below, or "
        "respond NONE if no folder fits.\n\n"
        f"FOLDERS:\n{folder_list}\n\n"
        f"EMAIL:\n{excerpt}\n\n"
        "Reply with just the folder path (e.g. '5-BD/Project_Swan') or the "
        "single word NONE. No explanation."
    )

    try:
        req = urllib.request.Request(
            LLM_URL,
            data=json.dumps({
                "model": LLM_MODEL,
                "prompt": prompt,
                "stream": False,
                "options": {"temperature": 0.0, "num_predict": 60},
            }).encode("utf-8"),
            headers={"Content-Type": "application/json"},
        )
        with urllib.request.urlopen(req, timeout=LLM_TIMEOUT_SEC) as resp:
            data = json.loads(resp.read().decode("utf-8"))
        raw = (data.get("response") or "").strip().strip('"').strip("'")
    except Exception:
        # Ollama down or error — silent fallback
        return None

    ts = datetime.now(timezone.utc).isoformat(timespec="seconds")
    subj_prev = (subject or "")[:80]

    if not raw or raw.upper() == "NONE":
        cache[fp] = {"folder": None, "ts": ts, "subject_preview": subj_prev}
        _llm_cache_save()
        return None

    ft = tuple(p for p in raw.split("/") if p)
    if ft not in target_folders:
        # LLM hallucinated a folder that doesn't exist
        cache[fp] = {"folder": None, "hallucinated": raw, "ts": ts,
                     "subject_preview": subj_prev}
        _llm_cache_save()
        return None

    cache[fp] = {"folder": raw, "ts": ts, "subject_preview": subj_prev}
    _llm_cache_save()
    return raw

# Where the @-folders live. Default: same as ARCHIVE_ROOT (inside 0_AVS).
# Set to None to fall back to the default Inbox.
AT_FOLDERS_PARENT_PATH = (ARCHIVE_STORE,) + ARCHIVE_ROOT

# ----- Backwards-compat exports: derived from RULES so other scripts
# (inbox_triage.py, recommend_folders.py) that import VIP_PEOPLE / DIRECT_REPORTS
# keep working unchanged.
VIP_PEOPLE = {
    r["sender"]: r["folder_tuple"][-1]
    for r in RULES
    if "sender" in r and r["folder"].startswith("0_VIP/")
}
DIRECT_REPORTS = {
    r["sender"]: r["folder_tuple"][-1]
    for r in RULES
    if "sender" in r and r["folder"].startswith("0_Team/")
}

# ========== Helpers ============================================================

def _rule_matches(rule, blob, sender):
    """Apply a single rule's matchers. Returns True if the email satisfies them.
    Combine semantics when multiple matchers are present:
      sender + keywords:  both must match
      sender + all_of:    both must match
      keywords + all_of:  both must match
    """
    if "sender" in rule and sender != rule["sender"]:
        return False
    if "keywords" in rule and not any(p.search(blob) for p in rule["keywords"]):
        return False
    if "all_of" in rule:
        for group in rule["all_of"]:
            if not any(p.search(blob) for p in group):
                return False
    return True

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

def log_unmapped(source_folder, smtp, name, subject, destination):
    """Append a row to unmapped_log.csv. Only subject + sender — no body."""
    try:
        script_dir = os.path.dirname(os.path.abspath(__file__))
        path = os.path.join(script_dir, UNMAPPED_LOG)
        new_file = not os.path.exists(path)
        with open(path, "a", newline="", encoding="utf-8") as f:
            w = csv.writer(f)
            if new_file:
                w.writerow(["timestamp", "source_folder", "sender_smtp",
                            "sender_name", "subject", "destination"])
            w.writerow([
                datetime.now(timezone.utc).isoformat(timespec="seconds"),
                source_folder,
                smtp or "",
                name or "",
                (subject or "")[:200],
                destination or "",
            ])
    except Exception as e:
        print(f"  [WARN] unmapped log write failed: {e}")

def age_days(msg):
    try:
        rt = to_utc_naive(msg.ReceivedTime)
        if rt is None:
            return 0
        return max(0, (datetime.now(timezone.utc) - rt).days)
    except Exception:
        return 0

# ========== Routing logic ======================================================

def route(msg, target_folders):
    """Apply the precedence rules. Returns (folder_obj, label) or (None, None).

    Uses the FULL email context for routing decisions:
      - subject
      - sender display name
      - full body (no truncation)
      - all recipient display names (To + CC)
      - attachment filenames
    Regex search is fast on tens of KB so cost is negligible.
    """
    try:
        subj = msg.Subject or ""
        try:
            body = msg.Body or ""
        except Exception:
            body = ""
        try:
            sender_name = msg.SenderName or ""
        except Exception:
            sender_name = ""
        # Recipient display names — to + cc
        recip_names = []
        try:
            for r in msg.Recipients:
                try:
                    recip_names.append(r.Name or "")
                except Exception:
                    continue
        except Exception:
            pass
        # Attachment filenames
        attach_names = []
        try:
            for i in range(1, msg.Attachments.Count + 1):
                try:
                    attach_names.append(msg.Attachments.Item(i).FileName or "")
                except Exception:
                    continue
        except Exception:
            pass
    except Exception:
        return (None, None)
    # Compose the full-context blob the keyword matchers see.
    blob = "\n".join([
        f"SUBJECT: {subj}",
        f"FROM: {sender_name}",
        f"TO/CC: {', '.join(recip_names)}",
        f"ATTACHMENTS: {', '.join(attach_names)}",
        f"BODY: {body}",   # full body, no truncation
    ])
    s = sender_smtp(msg)

    # Walk rules top-down; first match wins (mirrors original precedence).
    for rule in RULES:
        if not _rule_matches(rule, blob, s):
            continue
        f = target_folders.get(rule["folder_tuple"])
        if f is not None:
            return (f, rule["folder"])
        # Folder didn't resolve in Outlook — skip this rule and try next.

    # No rule matched. main() handles the unmatched-bucket fallback.
    return (None, None)

# ========== Folder resolution ==================================================

def resolve(ns, path_parts):
    try:
        cur = ns.Folders[path_parts[0]]
        for p in path_parts[1:]:
            cur = cur.Folders[p]
        return cur
    except Exception:
        return None

def build_target_folder_map(ns):
    """Return dict keyed by archive-relative path tuple -> Folder object.
    e.g. ("0_VIP", "Jyoti") -> <Folder>
    """
    archive_root = resolve(ns, (ARCHIVE_STORE,) + ARCHIVE_ROOT)
    if archive_root is None:
        print(f"FATAL: cannot resolve archive root {'/'.join((ARCHIVE_STORE,) + ARCHIVE_ROOT)}")
        sys.exit(1)
    out = {}
    # Walk archive_root and record every subfolder by its path tuple under archive_root
    def walk(folder, prefix):
        try:
            for sf in folder.Folders:
                pp = prefix + (sf.Name,)
                out[pp] = sf
                walk(sf, pp)
        except Exception:
            pass
    walk(archive_root, ())
    # Also add the archive root itself with empty prefix? Not needed.
    return out

# ========== Main ===============================================================

def main():
    global DRY_RUN
    # CLI flag overrides the module-level constant. Lets inbox_triage.py menu
    # launch this in preview mode without editing the file.
    import argparse
    ap = argparse.ArgumentParser()
    ap.add_argument("--dry-run", action="store_true",
                    help="preview moves without changing the mailbox")
    ap.add_argument("--live", action="store_true",
                    help="force live mode regardless of DRY_RUN constant")
    args = ap.parse_args()
    if args.dry_run:
        DRY_RUN = True
    elif args.live:
        DRY_RUN = False

    # ---- Tee stdout to a timestamped log so the full run is reviewable ----
    _script_dir = os.path.dirname(os.path.abspath(__file__))
    _logs_dir   = os.path.join(_script_dir, "logs")
    try:
        os.makedirs(_logs_dir, exist_ok=True)
    except Exception:
        pass
    _log_path = os.path.join(
        _logs_dir,
        f"file_to_archive_{datetime.now().strftime('%Y-%m-%d_%H%M%S')}.log",
    )

    class _TeeLog:
        def __init__(_s, path):
            _s.file = open(path, "w", encoding="utf-8", buffering=1)
            _s.stdout = sys.stdout
        def write(_s, txt):
            _s.stdout.write(txt)
            try: _s.file.write(txt)
            except Exception: pass
        def flush(_s):
            _s.stdout.flush()
            try: _s.file.flush()
            except Exception: pass

    _tee = None
    try:
        _tee = _TeeLog(_log_path)
        sys.stdout = _tee
    except Exception as e:
        print(f"  [WARN] log tee disabled ({e}); proceeding without file log.")

    print("=" * 78)
    print(f"  file_to_archive.py — {'DRY-RUN (no moves)' if DRY_RUN else 'LIVE (will move)'}")
    print("=" * 78)
    print(f"  log file:        {_log_path}")
    print(f"  source folders:  {SOURCE_FOLDERS}")
    print(f"  archive root:    {ARCHIVE_STORE}/{'/'.join(ARCHIVE_ROOT)}")
    print(f"  min age (days):  {MIN_AGE_DAYS}")
    print(f"  max moves:       {MAX_MOVES}")
    print(f"  unmatched:       {'-> ' + UNMATCHED_FOLDER if UNMATCHED_FOLDER else 'leave in place'}")
    print()

    outlook = win32com.client.Dispatch("Outlook.Application")
    ns = outlook.GetNamespace("MAPI")
    inbox = ns.GetDefaultFolder(6)

    # Resolve where the @-folders live (default: under 0_AVS in archive)
    at_root = inbox
    at_label = "Inbox (fallback)"
    if AT_FOLDERS_PARENT_PATH:
        r = resolve(ns, AT_FOLDERS_PARENT_PATH)
        if r is not None:
            at_root = r
            at_label = "/".join(AT_FOLDERS_PARENT_PATH)
        else:
            print(f"WARNING: @-folders parent not resolvable; using Inbox.")
    print(f"  @-folders parent: {at_label}")

    # Build archive target map
    targets = build_target_folder_map(ns)
    print(f"  resolved {len(targets)} archive subfolder(s)")
    print(f"  loaded {len(RULES)} routing rule(s) from {RULES_YAML}")

    # Fail loud if any rule points at a folder that doesn't exist in Outlook.
    missing = [r for r in RULES if r["folder_tuple"] not in targets]
    if missing:
        print()
        print(f"FATAL: {len(missing)} rule(s) point to folders that don't exist in archive:")
        for r in missing:
            print(f"    - rule '{r['name']}'  ->  {r['folder']}")
        print(f"  Create the folders, or fix the paths in {RULES_YAML}.")
        sys.exit(1)
    print()

    cutoff = datetime.now(timezone.utc) - timedelta(days=MIN_AGE_DAYS)

    grand_scanned = 0
    grand_moved   = 0
    by_dest = {}     # archive path -> count
    by_source = {}   # source folder -> {scanned, moved}

    for sf_name in SOURCE_FOLDERS:
        try:
            src = at_root.Folders[sf_name]
        except Exception:
            print(f"  [SKIP] source folder not found: {at_label}/{sf_name}")
            continue
        print(f"\n--- Scanning {at_label}/{sf_name} ---")
        scanned = 0
        moved   = 0
        try:
            items = list(src.Items)   # snapshot to avoid iteration issues during moves
        except Exception as e:
            print(f"  could not list items: {e}")
            continue
        # Sort newest first so we don't skip early on date check
        try:
            items.sort(key=lambda m: to_utc_naive(m.ReceivedTime) or datetime.now(timezone.utc),
                       reverse=True)
        except Exception:
            pass
        for msg in items:
            if grand_moved >= MAX_MOVES:
                print(f"  [CAP] hit MAX_MOVES={MAX_MOVES} — stopping")
                break
            scanned += 1
            grand_scanned += 1
            # Source-specific age threshold
            ad = age_days(msg)
            if sf_name == "@TO_FILE":
                min_age = 0       # user explicitly queued — file now
            elif sf_name == "@NONE":
                min_age = NONE_ARCHIVE_AGE_DAYS
            elif sf_name == "@NEWSLETTERS":
                min_age = NEWSLETTER_DELETE_AGE_DAYS
            else:
                min_age = MIN_AGE_DAYS
            if ad < min_age:
                continue

            # @NEWSLETTERS aged out -> soft-delete
            if sf_name == "@NEWSLETTERS":
                subj = (msg.Subject or "")[:60]
                if DRY_RUN:
                    print(f"  [DRY-DEL] [@NEWSLETTERS aged {ad}d] {subj}")
                else:
                    try:
                        msg.Delete()
                        print(f"  [DEL]     [@NEWSLETTERS aged {ad}d] {subj}")
                        moved += 1
                        grand_moved += 1
                        by_dest["DELETED (newsletter)"] = by_dest.get("DELETED (newsletter)", 0) + 1
                    except Exception as e:
                        print(f"  [ERR] newsletter delete failed: {e}")
                continue

            # Route
            target, label = route(msg, targets)
            original_route_missed = target is None

            # LLM rescue: if rules missed, ask Ollama to pick a folder.
            # Silent no-op if Ollama unreachable; cached by fingerprint so
            # the same email is never re-classified.
            if target is None and LLM_RESCUE_ENABLED:
                smtp = sender_smtp(msg)
                subj_full = msg.Subject or ""
                try:
                    body_excerpt = (msg.Body or "")[:3000]
                except Exception:
                    body_excerpt = ""
                received_iso = ""
                try:
                    rt = to_utc_naive(msg.ReceivedTime)
                    if rt:
                        received_iso = rt.isoformat(timespec="seconds")
                except Exception:
                    pass
                blob_for_llm = (
                    f"FROM: {smtp}\n"
                    f"SUBJECT: {subj_full}\n\n"
                    f"{body_excerpt}"
                )
                llm_folder = llm_rescue_route(
                    blob_for_llm, smtp, subj_full, received_iso, targets
                )
                if llm_folder:
                    ft = tuple(p for p in llm_folder.split("/") if p)
                    f = targets.get(ft)
                    if f is not None:
                        target = f
                        label = f"{llm_folder} (LLM)"

            # Single unmatched bucket: everything still unrouted goes here.
            if target is None and UNMATCHED_FOLDER_TUPLE is not None:
                ub = targets.get(UNMATCHED_FOLDER_TUPLE)
                if ub is not None:
                    target = ub
                    label = f"{UNMATCHED_FOLDER} (unmatched)"

            # Learning loop: log every email that route() didn't classify, regardless
            # of where it eventually ended up via fallback. Captures sender + subject only.
            if original_route_missed:
                try:
                    log_unmapped(
                        sf_name,
                        sender_smtp(msg),
                        msg.SenderName or "",
                        msg.Subject or "",
                        label if target is not None else "stayed-put",
                    )
                except Exception:
                    pass

            if target is None:
                continue
            try:
                subj = (msg.Subject or "")[:65]
            except Exception:
                subj = "(no subject)"
            if DRY_RUN:
                print(f"  [DRY] [{label:<30}]  {ad:>3}d  {subj}")
            else:
                try:
                    msg.Move(target)
                    print(f"  [MOV] [{label:<30}]  {ad:>3}d  {subj}")
                    moved += 1
                    grand_moved += 1
                    by_dest[label] = by_dest.get(label, 0) + 1
                except Exception as e:
                    print(f"  [ERR] move failed: {e} | {subj}")
        by_source[sf_name] = {"scanned": scanned, "moved": moved}
        print(f"  {sf_name}: scanned={scanned}, moved={moved}")
        if grand_moved >= MAX_MOVES:
            break

    print()
    print("=" * 78)
    print("  SUMMARY")
    print("=" * 78)
    print(f"  grand total scanned: {grand_scanned}")
    print(f"  grand total moved:   {grand_moved}  ({'DRY-RUN' if DRY_RUN else 'LIVE'})")
    if by_source:
        print(f"\n  by source folder:")
        for k, v in by_source.items():
            print(f"    {k:<22}  scanned={v['scanned']:>4}  moved={v['moved']:>4}")
    if by_dest:
        print(f"\n  by archive destination:")
        for k, n in sorted(by_dest.items(), key=lambda x: -x[1]):
            print(f"    {n:>4}  {k}")

    # ---- Close log tee and auto-open the file so the audit trail surfaces ----
    if _tee is not None:
        print()
        print(f"  log saved: {_log_path}")
        try:
            sys.stdout = _tee.stdout
            _tee.file.close()
        except Exception:
            pass
        try:
            if os.name == "nt":
                os.startfile(_log_path)  # Windows — opens in default text editor
        except Exception as e:
            print(f"  (could not auto-open log: {e})")


if __name__ == "__main__":
    main()
         print(f"  (could not auto-open log: {e})")


if __name__ == "__main__":
    main()
