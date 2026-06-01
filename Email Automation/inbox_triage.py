"""
inbox_triage.py

Setup:
    pip install pywin32 requests
    ollama serve         # tray app or `start_ollama.bat`
    ollama pull llama3.2:3b

Run:
    python inbox_triage.py
"""

import warnings
warnings.filterwarnings("ignore", category=DeprecationWarning)

import win32com.client
import requests
import json
import csv
import os
import re
import time
import threading
import subprocess
import sys
import hashlib
from datetime import datetime, timedelta, timezone
from pathlib import Path
from concurrent.futures import ThreadPoolExecutor, as_completed

# Archive routing: import the shared routing logic from file_to_archive.py.
# Keep all routing rules (VIP_PEOPLE, DIRECT_REPORTS, keywords) in that file
# so this script and the standalone archiver stay in sync.
try:
    from file_to_archive import (
        route as archive_route,
        build_target_folder_map as build_archive_targets,
        age_days as archive_age_days,
        to_utc_naive as archive_to_utc_naive,
        DRY_RUN as ARCHIVE_DRY_RUN_FROM_MODULE,  # not used directly; just documents source
    )
    ARCHIVE_ROUTING_AVAILABLE = True
except Exception as _import_err:
    print(f"WARNING: could not import archive routing from file_to_archive.py: {_import_err}")
    ARCHIVE_ROUTING_AVAILABLE = False

# ---------- Config ----------
OLLAMA_URL = "http://localhost:11434/api/generate"
MODEL = "llama3.2:3b"
LOG_PATH = Path("triage_log.csv")
RUN_LOG_DIR = Path("logs") / "runs"   # per-run action logs (.xlsx); see write_run_log()
RUN_LOG_KEEP = 2                       # how many recent run logs to retain (rotates older)
RUN_ACTIONS = []                       # in-memory action records for the current run
RUN_STARTED = None                     # datetime stamp set at the top of main()
ROUTED_THIS_RUN = set()                # id(msg) of items already moved to a final @folder
                                       # this run — prevents a message that was routed in
                                       # Phase 1C (VIP / CUSTOMER / NEWSLETTER / AUTO-MOVE)
                                       # from being re-routed in Phase 2.5, and dedups
                                       # thread fan-out so the same item isn't moved twice.
DRY_RUN = False               # TRUE for safe test run; flip to False to actually act
SINCE_HOURS = 2160           # window of recent mail to process (~90 days)
UNREAD_ONLY = False          # set True after first validation pass
BODY_CHARS = 0               # 0 = subject+sender only (fastest); raise if quality drops
INTERNAL_DOMAINS = {"gehealthcare.com", "ge.com"}  # anything else = external
# Never delete or auto-action mail from these senders (case-insensitive SMTP)
WHITELIST_SENDERS = {
    "jyoti.gera@gehealthcare.com",
    "philip.rackliffe@gehealthcare.com",
}

# Auto-move rules: sender -> folder path (tuple of folder names from store root)
# These run BEFORE whitelist (move ≠ delete, safe for whitelisted senders).
AUTO_MOVE_RULES = {
    "jyoti.gera@gehealthcare.com": (
        "Online Archive - Rishi.Rane@gehealthcare.com",
        "Archive", "0_AVS", "0_VIP", "Jyoti",
    ),
    "sylvain.mestrallet@gehealthcare.com": (
        "Online Archive - Rishi.Rane@gehealthcare.com",
        "Archive", "0_AVS", "0_VIP", "Sylvain",
    ),
    "philip.rackliffe@gehealthcare.com": (
        "Online Archive - Rishi.Rane@gehealthcare.com",
        "Archive", "0_AVS", "0_VIP", "Philip R",
    ),
    "frederic.frugier@gehealthcare.com": (
        "Online Archive - Rishi.Rane@gehealthcare.com",
        "Archive", "0_AVS", "0_Team", "Fred",
    ),
    "francois.kotian@gehealthcare.com": (
        "Online Archive - Rishi.Rane@gehealthcare.com",
        "Archive", "0_AVS", "0_Team", "Francois",
    ),
    "bard.moseng@gehealthcare.com": (
        "Online Archive - Rishi.Rane@gehealthcare.com",
        "Archive", "0_AVS", "0_Team", "Bard",
    ),
    "vivek.sachdev@gehealthcare.com": (
        "Online Archive - Rishi.Rane@gehealthcare.com",
        "Archive", "0_AVS", "0_Team", "Vivek",
    ),
    "dan.schneidewend@gehealthcare.com": (
        "Online Archive - Rishi.Rane@gehealthcare.com",
        "Archive", "0_AVS", "0_Team", "Dan",
    ),
    "stenroar.snare@gehealthcare.com": (
        "Online Archive - Rishi.Rane@gehealthcare.com",
        "Archive", "0_AVS", "0_Team", "Sten",
    ),
    "erikn.steen@gehealthcare.com": (
        "Online Archive - Rishi.Rane@gehealthcare.com",
        "Archive", "0_AVS", "0_Team", "Erik",
    ),
}
MAX_MOVES = 200                # safety cap: stop after this many moves per run

# --- Action Report config ---
CONTEXT_FILE          = Path(r"C:\Hrishi\RishiTools\Email Automation\CONTEXT.md")
CACHE_FILE            = Path(r"C:\Hrishi\RishiTools\Email Automation\action_cache.json")
PROCESSED_FILE        = Path(r"C:\Hrishi\RishiTools\Email Automation\processed_ids.json")
THREAD_DEDUP_ENABLED  = True            # keep only newest per ConversationID
ACTION_REPORT_ENABLED = True
ACTION_REPORT_TO      = "Rishi.Rane@gehealthcare.com"
ACTION_REPORT_SUBJECT = "Inbox Action Report"
ACTION_BODY_CHARS     = 1500            # chars per email sent to LLM for extraction
SEND_REPORT           = True            # True = send immediately; False = save as draft

# Move messages into Inbox subfolders based on extracted action category.
# Set value to None to skip moving for that category.
ACTION_FOLDERS = {
    "ACTION_REQUIRED": "@ACTION_REQUIRED",
    "OWE_REPLY":       "@OWE_REPLY",
    "DEADLINE":        "@DEADLINE",
    "FYI":             "@FYI",
    "NONE":            None,            # stay in inbox
    # Auxiliary routing folders (not category outputs — overrides applied in _apply_rows):
    "_REVIEW":           "@REVIEW",
    "_DELEGATABLE":      "@DELEGATABLE",
    "_NEWSLETTERS":      "@NEWSLETTERS",
    "_CUSTOMER":         "@CUSTOMER",
    "_VIP":              "@VIP",
    "_ACTIONS_FOR_TEAM": "@ACTIONS_FOR_TEAM",
    "_NONE":             "@NONE",                # quiet bucket for NONE-classified internal
    "_ACTIONS_CLOSED":   "@ACTIONS_CLOSED",      # manual "done" tray for completed actions
    "_TO_FILE":          "@TO_FILE",             # ONLY folder Phase 3 archives — drag items here when ready to file
}

# Route NONE-category items to @NONE bucket (off inbox top-level). Items
# stay there until Rishi manually moves them to @TO_FILE for archival.
ROUTE_NONE_TO_FOLDER       = True
NONE_FOLDER                = "@NONE"
NONE_ARCHIVE_AGE_DAYS      = 14   # only used if @NONE is added back to ARCHIVE_SOURCE_FOLDERS
# Only used if @NEWSLETTERS is added back to ARCHIVE_SOURCE_FOLDERS
NEWSLETTER_DELETE_AGE_DAYS = 30
PARALLEL_LLM = max(4, (os.cpu_count() or 4) - 2)  # leave 2 cores headroom, min 4

# Per-sender batching: bundle all of one sender's emails into a single LLM call.
# Huge speedup vs one call per email when a few senders dominate the inbox.
BATCH_PER_SENDER       = True           # group by sender for action extraction
BATCH_MAX_PER_SENDER   = 5              # if a sender has more, split into chunks of this size (was 10 — too slow on 3B model)
BATCH_BODY_CHARS       = 500            # chars per email when batching (was 800 — trims prompt size)
BATCH_TIMEOUT_BASE_S   = 180            # base timeout per LLM call (was 90)
BATCH_TIMEOUT_PER_EMAIL_S = 60          # additional seconds per email in the batch (was 20)
BATCH_CONTEXT_CHARS    = 2000           # cap CONTEXT.md inclusion at this many chars to keep prompts fast (0 = no cap)

# Testing toggle: restrict action extraction to only these senders.
# Empty list = no filter (process everyone). Each entry is matched as a
# case-insensitive substring against the SMTP address, so "eigil" matches
# eigil.samset@gehealthcare.com. Leave [] for normal runs.
TEST_ONLY_SENDERS = []

# ============================================================================
# === Productivity additions (#1-15 from playbook) ===========================
# ============================================================================

# --- #1 VIP tiers: tier 1 = above Jyoti (CEO chain), tier 2 = AVS/ELT, tier 3 = direct reports.
# Tier 1 & 2 emails are NEVER auto-deleted and get an [VIP-<label>] prefix in the report.
VIP_TIERS = {
    "tier1_above": {
        "label": "EXEC",
        "senders": {
            # CEO chain — fill in as appropriate
            "peter.arduini@gehealthcare.com",
        },
    },
    "tier2_avs_elt": {
        "label": "ELT",
        "senders": {
            "jyoti.gera@gehealthcare.com",
            "philip.rackliffe@gehealthcare.com",
            "karley.yoder@gehealthcare.com",
            "akel.akel@gehealthcare.com",
            "roshy.francis@gehealthcare.com",
            "lucas.delaney@gehealthcare.com",
            "marc.schaepkens@gehealthcare.com",
            "mayank.vijayvergia@gehealthcare.com",
            "dagfinn.saetre@gehealthcare.com",
            "eigil.samset@gehealthcare.com",
        },
    },
    "tier3_directs": {
        "label": "DIRECT",
        "senders": {
            "frederic.frugier@gehealthcare.com",
            "francois.kotian@gehealthcare.com",
            "bard.moseng@gehealthcare.com",
            "vivek.sachdev@gehealthcare.com",
            "dan.schneidewend@gehealthcare.com",
            "stenroar.snare@gehealthcare.com",
            "erikn.steen@gehealthcare.com",
        },
    },
}

# --- #2 Project/topic tagging: regex-match subject+body, falls back to LLM.
PROJECT_KEYWORDS = {
    "WWPP":   [r"\bwwpp\b", r"world\s*wide\s*product\s*planning"],
    "WWTP":   [r"\bwwtp\b"],
    "OPIO":   [r"\bopio\b"],
    "SUTTER": [r"\bsutter\b"],
    "PLEXUS": [r"\bplexus\b"],
    "AVAM":   [r"\bavam\b"],
    "HOSHIN": [r"\bhoshin\b", r"hoshin\s*kanri"],
    "AAH":    [r"\badvocate\b", r"\baurora\b", r"\baah\b"],
    "CVUS":   [r"\bcvus\b"],
    "ICAR":   [r"\bicar\b"],
    "IGS":    [r"\bigs\b"],
    "CCP":    [r"\bccp\b"],
    "NPI":    [r"\bnpi\b"],
    "ATD":    [r"\batd\b"],
    "SII":    [r"\bsii\b"],
    "PCS":    [r"\bpcs\b"],
}
PROJECT_TAG_DEFAULT = "GENERAL"

# --- #3 Confidence-threshold review queue
CONFIDENCE_REVIEW_THRESHOLD = 0.7
REVIEW_FOLDER = "@REVIEW"

# --- #4 Stale-item escalation
STALE_DAYS_WARN     = 3     # prefix [STALE] in the report and on the message
STALE_DAYS_CRITICAL = 7     # prefix [CRITICAL]

# --- #5 Two-pass model: fast triage classifier first, deep extract only on candidates.
TWO_PASS_ENABLED = True
TRIAGE_MODEL     = "llama3.2:1b"   # fast first-pass; you must `ollama pull` this once
DEEP_MODEL       = MODEL           # current model = deep model
TRIAGE_ESCALATE_CATS = {"ACTION_REQUIRED", "DEADLINE", "OWE_REPLY"}
TRIAGE_CHUNK_SIZE        = 10      # was 25 — smaller = more reliable on 1B model
TRIAGE_PARALLEL_WORKERS  = max(4, (os.cpu_count() or 4) - 2)
TRIAGE_BODY_CHARS        = 250     # was 400 — keep triage prompts very tight

# --- #6 Customer-domain whitelist (override external-delete)
CUSTOMER_DOMAINS = {
    "sutter.org",
    "sutterhealth.org",
    "aah.org",
    "advocatehealth.com",
    "mayo.edu",
    "mayoclinic.org",
    "clevelandclinic.org",
    "kp.org",
}
CUSTOMER_FOLDER = "@CUSTOMER"

# --- #8 DEADLINE → Outlook task auto-create
DEADLINE_AUTO_TASK = True

# --- #10 Monthly markdown digest
DIGEST_DIR = Path(r"C:\Hrishi\RishiTools\Email Automation\digests")
DIGEST_GENERATE = True

# --- #10b Exec-summary signal capture (feeds monthly_summary.py)
# Tags each internal email into one of 5 exec-summary buckets and appends
# a row to summary_signals.jsonl. Run monthly_summary.py to roll up by date range.
SIGNALS_ENABLED         = True
SIGNALS_FILE            = Path(r"C:\Hrishi\RishiTools\Email Automation\summary_signals.jsonl")
SIGNALS_DEDUP_FILE      = Path(r"C:\Hrishi\RishiTools\Email Automation\summary_signals_seen.json")
SIGNALS_BODY_CHARS      = 1800        # chars sent to deep extractor (Pass B)
SIGNALS_PARALLEL        = max(2, (os.cpu_count() or 4) // 2)
# Two-pass signal extraction (Phase 2.6):
#   Pass A (cheap): SIGNALS_CLASSIFY_MODEL picks bucket only — fast, drops noise.
#   Pass B (deep):  SIGNALS_MODEL fills the rich 18-field schema. Only runs
#                    when Pass A returned a non-NONE bucket. Avoids paying
#                    deep-model cost on the ~70% of inbox that is FYI/NONE.
# REQUIRED ONCE on a fresh box:
#   ollama pull llama3.2:3b
#   ollama pull llama3.1:8b
SIGNALS_TWO_PASS            = True
SIGNALS_CLASSIFY_MODEL      = "llama3.2:1b"     # Pass A: fast bucket classifier
SIGNALS_MODEL               = "llama3.2:3b"     # Pass B: deep rich-schema extractor
SIGNALS_CLASSIFY_BODY_CHARS = 600               # small prompt for Pass A speed
SIGNALS_KEEP_NONE       = True        # write NONE rows too (set False once tuned)
SIGNALS_TIMEOUT_S       = 180         # accommodates 8B inference
SIGNALS_INCLUDE_SENT    = True        # also scan Sent Items for Rishi's outbound signals
SIGNALS_SENT_LOOKBACK_H = SINCE_HOURS # match the inbound window unless overridden
SIGNALS_SENT_MAX_ITEMS  = 500         # safety cap on Sent scan per run

# --- #10c Auto-emit markdown rollups at end of run (Phase 2.8)
# Each scheduled triage drops fresh markdown briefs into digests/ so you always
# have an up-to-date file ready to paste into Claude. Skips silently if there
# are no signals in window. Perf/personal default OFF because they're typically
# on-demand at review time, not nightly.
AUTO_EMIT_MONTHLY_SUMMARY = True
AUTO_EMIT_PERF_REVIEW     = False
AUTO_EMIT_PERSONAL_REVIEW = False
AUTO_EMIT_WINDOW_DAYS     = 30

# --- #11 Attachments manifest CSV
ATTACHMENT_MANIFEST = Path(r"C:\Hrishi\RishiTools\Email Automation\attachments_manifest.csv")

# --- #13 Thread re-entry detection
REPLY_IN_DETECT       = True
SENT_LOOKBACK_DAYS    = 60
REPLY_IN_LABEL        = "[REPLY-IN]"

# --- #14 Delegate-detection
DELEGATE_PHRASES = [
    r"your\s+team\s+can",
    r"your\s+team\s+should",
    r"please\s+have\s+your\s+team",
    r"have\s+(?:someone\s+from\s+)?your\s+team",
    r"your\s+org\s+can",
    r"please\s+assign",
    r"can\s+you\s+delegate",
    r"could\s+you\s+delegate",
    r"who\s+on\s+your\s+team",
    r"someone\s+from\s+your\s+staff",
]
DELEGATE_FOLDER = "@DELEGATABLE"

# --- #15 Newsletter routing
NEWSLETTER_SENDERS = {
    "communications@gehealthcare.com",
    "no-reply@gehealthcare.com",
    "noreply@gehealthcare.com",
    "internal.comms@gehealthcare.com",
}
NEWSLETTER_NAME_TOKENS = ["newsletter", "weekly digest", "comms", "bulletin", "announce"]
NEWSLETTER_FOLDER = "@NEWSLETTERS"

# --- VIP folder (tier 1+2 surfaced here)
VIP_FOLDER = "@VIP"

# --- Where the @-folders live. Default: under 0_AVS in the Online Archive,
# so the live Inbox stays minimal (only fresh arrivals). Set to None to fall
# back to creating them directly under Inbox (legacy behavior).
AT_FOLDERS_PARENT_PATH = (
    "Online Archive - Rishi.Rane@gehealthcare.com",
    "Archive",
    "0_AVS",
)

# --- #16 Sent-mail scan: move outbound asks to a tracker folder in Inbox
SENT_ACTIONS_ENABLED   = True
ACTIONS_FOR_TEAM_FOLDER = "@ACTIONS_FOR_TEAM"
# Subject must START with "Action Needed" or "Action Requested" (case-insensitive).
# Leading RE:/FW:/FWD: prefixes are stripped before the check so replies/forwards
# on an action thread still match.
SENT_ACTIONS_SUBJECT_RX = r"^(?:(?:re|fw|fwd)\s*:\s*)*(?:action\s+(?:needed|requested)|help\s+needed|please\s+review)\b"
SENT_ACTIONS_LOOKBACK_DAYS = 14      # how far back into Sent to scan (2 weeks)

# --- #16b Sent-ask tracker xlsx log (Phase 0B writes a row per moved item)
SENT_ACTIONS_XLSX_ENABLED = True
SENT_ACTIONS_XLSX_PATH    = r"C:\Hrishi\RishiTools\Email Automation\actions_tracker.xlsx"
# Columns: Sent Date | Action (subject) | To | Outlook Link | EntryID (dedupe key)

# --- #17 Phase 3: Archive aged items into 0_AVS folder tree.
# Uses the routing rules defined in file_to_archive.py (VIP_PEOPLE, DIRECT_REPORTS,
# CVIS team keywords, AVS-Cross initiatives, etc.) so both scripts agree.
ARCHIVE_PHASE_ENABLED      = True
ARCHIVE_PHASE_DRY_RUN      = False   # independent of DRY_RUN above; flip to True to preview

# --- Menu mode (set at runtime by CLI --mode or interactive menu) -------------
# Triage levels — each does more than the last:
#   "clean"   -> Phases 0B, 0, 1A, 1B, 1Z      Clean       (clear clutter; no LLM)
#                (1Z = safe deletes: Teams + auto-replies/OOO by subject)
#   "route"   -> + PRE, 1C, 2                  Deep Clean  (Clean + sort into @-folders; no LLM)
#   "analyze" -> + 2.1, 2.3, 2.5, 2.7          Analyze     (Deep Clean + LLM + digest; Ollama)
#   "all"     -> + 2.6, 2.8, 3                 Full Run    (Analyze + signals + rollups + archive)
MENU_MODE = "all"

# Tier-comparison helper. Higher number = runs more phases.
_MODE_TIER = {"clean": 1, "route": 2, "analyze": 3, "all": 4}
def _mode_at_least(level):
    return _MODE_TIER.get(MENU_MODE, 4) >= _MODE_TIER[level]
ARCHIVE_MIN_AGE_DAYS       = 0       # @TO_FILE is a manual tray — file immediately, no age gate
ARCHIVE_MAX_MOVES_PER_RUN  = 300     # safety cap inside one inbox_triage run
# Only @TO_FILE gets archived. Everything else sits in its @-folder until
# Rishi manually drags items into @TO_FILE. Auto-archive of @NONE and
# auto-delete of @NEWSLETTERS are OFF (folder not listed below).
ARCHIVE_SOURCE_FOLDERS = [
    "@TO_FILE",
]

# --- #18 Phase 4: weekly folder-recommendation analysis.
# Surfaces patterns: high-volume uncategorized senders, recurring subject tokens
# in GENERAL-tagged mail, archive-routing misses, folder-size outliers. Output:
# a markdown brief you read before your weekly inbox-grooming session.
RECOMMENDATIONS_ENABLED     = True
RECOMMENDATIONS_CADENCE_DAYS = 7        # only run analysis this often
RECOMMENDATIONS_DIR          = Path(r"C:\Hrishi\RishiTools\Email Automation\recommendations")
RECOMMENDATIONS_STATE        = Path(r"C:\Hrishi\RishiTools\Email Automation\recommendations\.last_run")
RECOMMENDATIONS_FORCE        = False    # True = ignore cadence and run anyway
# Volume thresholds for recommendations
REC_MIN_SENDER_VOLUME        = 5        # surface uncategorized senders with >= this count
REC_MIN_TOKEN_FREQ           = 4        # subject tokens appearing in >= N emails
REC_LARGE_FOLDER_THRESHOLD   = 50       # @-folders with > this count get a split recommendation

# --- Ollama auto-start ---
OLLAMA_AUTO_START   = True              # launch Ollama if not running
OLLAMA_NUM_PARALLEL = 10                # env var used when auto-starting
OLLAMA_KEEP_ALIVE   = "15m"
OLLAMA_FORCE_RESTART = True             # True = kill existing Ollama and relaunch with our env
ATTACHMENT_DIR = Path(r"C:\Hrishi\0-AVS\7-Emails\Attachments")
SAVE_ATTACHMENTS = True      # save attachments from internal messages

# Category -> Outlook folder name (created under Inbox if missing)
CATEGORY_FOLDERS = {
    "ACTION":    None,       # all None = keep everything in Inbox, just tag
    "WAITING":   None,
    "READ":      None,
    "REFERENCE": None,
    "ARCHIVE":   None,
}

# Category -> Outlook category tag (must exist in Outlook, or rename below)
CATEGORY_TAGS = {
    "ACTION":    None,       # tagging disabled
    "WAITING":   None,
    "READ":      None,
    "REFERENCE": None,
    "ARCHIVE":   None,
}

PROMPT = """You are an email triage assistant for a CTO. Classify the email below into exactly one category.

Categories:
- ACTION: needs my response or decision, more than 2 minutes of work
- WAITING: I'm waiting on someone else's reply or deliverable
- READ: informational, no action, but worth reading
- REFERENCE: keep for future lookup (contracts, decisions, key threads)
- ARCHIVE: newsletter, automated notification, or noise

Respond as JSON only, no other text:
{"category": "ACTION|WAITING|READ|REFERENCE|ARCHIVE", "reason": "<one sentence>", "confidence": 0.0-1.0}

EMAIL:
From: %s
Subject: %s
Body: %s
"""

# Loaded once at startup so we don't hit disk per email
CONTEXT_CACHE = ""

def load_context():
    global CONTEXT_CACHE
    try:
        if CONTEXT_FILE.exists():
            CONTEXT_CACHE = CONTEXT_FILE.read_text(encoding="utf-8")
            print(f"Loaded context: {CONTEXT_FILE} ({len(CONTEXT_CACHE)} chars)")
        else:
            CONTEXT_CACHE = ""
            print(f"No context file at {CONTEXT_FILE} — running without org context")
    except Exception as e:
        CONTEXT_CACHE = ""
        print(f"Context load error: {e}")

def load_action_cache():
    """Returns dict: EntryID -> {category, summary, due, priority, extracted_at}"""
    if not CACHE_FILE.exists():
        return {}
    try:
        return json.loads(CACHE_FILE.read_text(encoding="utf-8"))
    except Exception as e:
        print(f"Cache load error: {e} — starting fresh")
        return {}

def save_action_cache(cache):
    try:
        CACHE_FILE.parent.mkdir(parents=True, exist_ok=True)
        CACHE_FILE.write_text(
            json.dumps(cache, indent=2, ensure_ascii=False, default=str),
            encoding="utf-8",
        )
    except Exception as e:
        print(f"Cache save error: {e}")

def load_processed_ids():
    if not PROCESSED_FILE.exists():
        return set()
    try:
        return set(json.loads(PROCESSED_FILE.read_text(encoding="utf-8")))
    except Exception as e:
        print(f"Processed-ids load error: {e} — starting empty")
        return set()

def save_processed_ids(ids):
    try:
        PROCESSED_FILE.parent.mkdir(parents=True, exist_ok=True)
        PROCESSED_FILE.write_text(
            json.dumps(sorted(ids), indent=0), encoding="utf-8"
        )
    except Exception as e:
        print(f"Processed-ids save error: {e}")

def dedup_by_thread(batch):
    """Group (msg, sender, subject) by ConversationID. Keep newest per thread.
    Returns (winners_list, thread_extras dict[conv_id -> list of extra messages]).
    """
    by_thread = {}
    no_conv = []
    for msg, sender, subject in batch:
        try:
            conv_id = getattr(msg, "ConversationID", None) or ""
        except Exception:
            conv_id = ""
        try:
            received = _to_utc_naive(msg.ReceivedTime) or datetime.now(timezone.utc)
        except Exception:
            received = datetime.now(timezone.utc)
        if conv_id:
            by_thread.setdefault(conv_id, []).append((msg, sender, subject, received))
        else:
            no_conv.append((msg, sender, subject))
    winners = []
    thread_extras = {}
    for conv_id, items in by_thread.items():
        items.sort(key=lambda x: x[3], reverse=True)
        winner_msg, w_sender, w_subj, _ = items[0]
        winners.append((winner_msg, w_sender, w_subj))
        if len(items) > 1:
            thread_extras[conv_id] = [(m, s, j) for (m, s, j, _) in items[1:]]
    winners.extend(no_conv)  # no-conv messages each treated as own thread
    return winners, thread_extras

ACTION_PROMPT = """You are an executive assistant for Rishi Rane (CTO of CVIS at GE HealthCare).
Use the CONTEXT below to inform your judgment (people, priorities, glossary, priority rules).

%s

Read the email and extract any key action item, deadline, or FYI worth noting.

Return ONLY JSON, no other text:
{
  "category": "ACTION_REQUIRED" | "DEADLINE" | "FYI" | "OWE_REPLY" | "NONE",
  "summary": "<one-line description, max 20 words>",
  "due": "<date/timeframe if mentioned, else empty>",
  "priority": "high" | "medium" | "low"
}

CATEGORY PRECEDENCE — evaluate in this order, first match wins:
1. DEADLINE — a specific date or commitment is mentioned (also populate "due")
2. ACTION_REQUIRED — a QUESTION for Rishi or an ask for his decision/approval/input
                    (even without a specific date). A "?" addressed to Rishi qualifies.
3. OWE_REPLY — someone is waiting on Rishi's reply but no new question or deadline
4. FYI — informational, no action, no question
5. NONE — noise / nothing to track

EMAIL:
From: %s
Subject: %s
Body: %s
"""

# ---------- Outlook helpers ----------
def connect_outlook():
    outlook = win32com.client.Dispatch("Outlook.Application")
    ns = outlook.GetNamespace("MAPI")
    inbox = ns.GetDefaultFolder(6)  # 6 = olFolderInbox
    return outlook, ns, inbox

def sender_domain(msg):
    """Return lowercase SMTP domain of sender, or '' if unknown."""
    try:
        if msg.SenderEmailType == "EX":
            try:
                addr = msg.Sender.GetExchangeUser().PrimarySmtpAddress
            except Exception:
                addr = msg.SenderEmailAddress or ""
        else:
            addr = msg.SenderEmailAddress or ""
        return addr.split("@")[-1].lower() if "@" in addr else ""
    except Exception:
        return ""

def is_external(msg):
    d = sender_domain(msg)
    return bool(d) and d not in INTERNAL_DOMAINS

def sender_email(msg):
    """Return lowercase SMTP email of sender, or '' if unknown."""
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

def recipient_smtps(msg):
    """Return (to_list, cc_list) of lowercase SMTP addresses for the message.
    Resolves Exchange recipients to their primary SMTP address."""
    to_list, cc_list = [], []
    try:
        recips = getattr(msg, "Recipients", None)
        if recips is None:
            return to_list, cc_list
        for r in recips:
            try:
                addr = ""
                try:
                    if r.AddressEntry and r.AddressEntry.Type == "EX":
                        ex = r.AddressEntry.GetExchangeUser()
                        addr = (ex.PrimarySmtpAddress if ex else "") or ""
                except Exception:
                    addr = ""
                if not addr:
                    addr = getattr(r, "Address", "") or ""
                addr = (addr or "").strip().lower()
                if not addr or "@" not in addr:
                    continue
                # Type: 1 = To, 2 = CC, 3 = BCC
                t = getattr(r, "Type", 1)
                if t == 2:    cc_list.append(addr)
                else:         to_list.append(addr)
            except Exception:
                continue
    except Exception:
        pass
    # dedupe preserving order
    def _dedupe(xs):
        seen = set(); out = []
        for x in xs:
            if x not in seen:
                seen.add(x); out.append(x)
        return out
    return _dedupe(to_list), _dedupe(cc_list)

def is_whitelisted(msg):
    return sender_email(msg) in WHITELIST_SENDERS

# --- Stable cross-folder message fingerprint --------------------------------
# Outlook EntryID changes when a message is moved between folders. Internet
# Message-ID is stable but often empty for internal Exchange items. We compute
# a content-fingerprint from sender SMTP + normalized subject + received
# timestamp so the store-backed report can rejoin cache entries with moved
# messages reliably.
_RE_SUBJ_PREFIX = re.compile(r"^(?:\s*(?:re|fw|fwd|aw|sv|tr)\s*:\s*)+", re.IGNORECASE)

def _normalize_subject(subj):
    s = (subj or "").strip()
    # strip chained RE:/FW:/FWD:/AW:/SV:/TR: prefixes
    s = _RE_SUBJ_PREFIX.sub("", s)
    s = " ".join(s.split())
    return s.lower()

def msg_fingerprint(sender_smtp, subject, received_iso):
    """Compute a stable id for a message based on content, not Outlook EntryID."""
    s = (sender_smtp or "").strip().lower()
    subj = _normalize_subject(subject)
    rcv = (received_iso or "").split(".")[0]  # drop microseconds
    raw = f"{s}|{subj}|{rcv}".encode("utf-8", errors="ignore")
    return hashlib.md5(raw).hexdigest()[:16]

def _msg_fingerprint_from_outlook(m):
    """Compute fingerprint from a live Outlook MailItem."""
    try:
        smtp = sender_email(m)
    except Exception:
        smtp = ""
    try:
        subj = m.Subject or ""
    except Exception:
        subj = ""
    try:
        rcv_dt = _to_utc_naive(m.ReceivedTime)
        rcv = rcv_dt.isoformat() if rcv_dt else ""
    except Exception:
        rcv = ""
    return msg_fingerprint(smtp, subj, rcv)

# --- Productivity-pack helpers --------------------------------------------------

# Pre-compile regex sets for hot paths
_COMPILED_PROJECT = {
    tag: [re.compile(p, re.IGNORECASE) for p in pats]
    for tag, pats in PROJECT_KEYWORDS.items()
}
_COMPILED_DELEGATE = [re.compile(p, re.IGNORECASE) for p in DELEGATE_PHRASES]

# --- Question / deadline post-LLM detectors (safety net) ---
# These run AFTER the LLM classifies. If the model missed an obvious signal,
# we bump the category to match Rishi's filing intent.
_QUESTION_SIGNALS = [
    r"\?",                                       # any direct question anywhere
    # direct ask to Rishi
    r"\bcan\s+you\b",
    r"\bcould\s+you\b",
    r"\bwould\s+you\b",
    r"\bwill\s+you\b",
    r"\bdo\s+you\b",
    r"\bare\s+you\b",
    # follow-up / delegation
    r"\bfollow[-\s]up\b",
    r"\bplease\s+(?:follow|advise|approve|decide|confirm|review|sign\s*off)\b",
    r"\bneed\s+(?:your|a)\s+(?:input|approval|decision|view|thoughts|sign[-\s]off|response)\b",
    r"\byour\s+(?:thoughts|input|approval|view|call|guidance|direction)\b",
    # interrogatives — when these start a sentence, it's almost always a question
    r"(?:^|\.\s+|\n\s*)what\s+(?:can|should|are|is|do|will|would)\b",
    r"(?:^|\.\s+|\n\s*)how\s+(?:can|should|do|will|would)\b",
    r"(?:^|\.\s+|\n\s*)why\s+(?:are|is|do|did|would)\b",
    r"(?:^|\.\s+|\n\s*)when\s+(?:can|will|should)\b",
    r"(?:^|\.\s+|\n\s*)who\s+(?:can|should|will)\b",
    # explicit asks
    r"\bwhat\s+do\s+you\s+think\b",
    r"\bare\s+you\s+(?:ok|good|fine)\s+with\b",
    r"\bthoughts\?\b",
    r"\bplease\s+(?:provide|share|send)\b",
    r"\bcan\s+(?:we|you|i)\s+(?:get|have|discuss|align)\b",
]
_DEADLINE_SIGNALS = [
    r"\bby\s+(?:mon|tue|wed|thu|fri|sat|sun)",
    r"\bby\s+(?:next|this)\s+\w+\b",
    r"\bby\s+\d{1,2}[/-]\d{1,2}",
    r"\bby\s+(?:jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)\b",
    r"\bbefore\s+(?:eoq|eod|eow|cob|end\s+of)\b",
    r"\bdue\s+(?:on|by|date|in)\b",
    r"\bdeadline\b",
    r"\bneed\s+(?:by|before)\b",
    r"\brespond\s+by\b",
    r"\bdecision\s+(?:by|needed\s+by)\b",
]
_C_QUESTION = [re.compile(p, re.IGNORECASE) for p in _QUESTION_SIGNALS]
_C_DEADLINE = [re.compile(p, re.IGNORECASE) for p in _DEADLINE_SIGNALS]

def detect_category_overrides(subject, body, current_cat):
    """Apply precedence post-LLM:
      DEADLINE > ACTION_REQUIRED > whatever LLM said.
    Returns (new_cat, override_reason or '').
    """
    blob = (subject or "") + "\n" + (body or "")[:3000]
    # 1. Deadline signal -> DEADLINE
    if any(p.search(blob) for p in _C_DEADLINE):
        if current_cat != "DEADLINE":
            return ("DEADLINE", "deadline-signal-detected")
        return (current_cat, "")
    # 2. Question signal -> at minimum ACTION_REQUIRED
    if any(p.search(blob) for p in _C_QUESTION):
        if current_cat in ("FYI", "OWE_REPLY", "NONE"):
            return ("ACTION_REQUIRED", "question-signal-detected")
        return (current_cat, "")
    return (current_cat, "")

def match_project_tag(subject, body, llm_tag=None):
    """Return the first project tag whose keyword fires in subject or body.
    If none match and llm_tag is provided, prefer it; else PROJECT_TAG_DEFAULT."""
    blob = (subject or "") + "\n" + (body or "")
    for tag, pats in _COMPILED_PROJECT.items():
        for p in pats:
            if p.search(blob):
                return tag
    if llm_tag and str(llm_tag).strip():
        return str(llm_tag).strip().upper()
    return PROJECT_TAG_DEFAULT

def is_delegate_able(body):
    """True if body contains delegation phrasing."""
    if not body:
        return False
    return any(p.search(body) for p in _COMPILED_DELEGATE)

def is_customer_domain(msg):
    return sender_domain(msg) in CUSTOMER_DOMAINS

def vip_tier_of(msg):
    """Return (tier_key, label) if sender is in any VIP tier, else (None, None)."""
    s = sender_email(msg)
    if not s:
        return (None, None)
    for tier_key, info in VIP_TIERS.items():
        if s in info["senders"]:
            return (tier_key, info["label"])
    return (None, None)

def is_newsletter(msg):
    s = sender_email(msg)
    if s in NEWSLETTER_SENDERS:
        return True
    name = ""
    try:
        name = (msg.SenderName or "").lower()
    except Exception:
        name = ""
    return any(t in name for t in NEWSLETTER_NAME_TOKENS)

def age_days(msg):
    """Days since msg was received."""
    try:
        rt = _to_utc_naive(msg.ReceivedTime)
        if rt is None:
            return 0
        return max(0, (datetime.now(timezone.utc) - rt).days)
    except Exception:
        return 0

def stale_prefix(d):
    """Return [CRITICAL] / [STALE] / '' based on age in days."""
    if d >= STALE_DAYS_CRITICAL:
        return "[CRITICAL]"
    if d >= STALE_DAYS_WARN:
        return "[STALE]"
    return ""

def create_outlook_task(outlook, subject, body, due_str=""):
    """Create an Outlook Task. Returns task obj or None on failure."""
    try:
        t = outlook.CreateItem(3)   # 3 = olTaskItem
        t.Subject = f"[INBOX] {subject[:200]}"
        t.Body = body or ""
        # Best-effort date parse
        for fmt in ("%Y-%m-%d", "%m/%d/%Y", "%d-%b-%Y", "%b %d %Y", "%B %d %Y"):
            try:
                t.DueDate = datetime.strptime(due_str.strip(), fmt)
                break
            except Exception:
                continue
        t.Save()
        record_run_action("task", subject=subject,
                          detail=f"Outlook task created{(' due ' + due_str.strip()) if due_str.strip() else ''}",
                          category="TASK", phase="2.5 Task")
        return t
    except Exception as e:
        print(f"  task-create error: {e}")
        return None

def append_attachment_manifest(row):
    """Append a row to attachments_manifest.csv. Creates header on first write."""
    try:
        ATTACHMENT_MANIFEST.parent.mkdir(parents=True, exist_ok=True)
        new = not ATTACHMENT_MANIFEST.exists()
        with ATTACHMENT_MANIFEST.open("a", newline="", encoding="utf-8") as f:
            w = csv.writer(f)
            if new:
                w.writerow(["saved_at", "filename", "sender_email", "sender_name",
                            "subject", "received", "project_tag", "size_bytes"])
            w.writerow(row)
    except Exception as e:
        print(f"  manifest write error: {e}")

_COMPILED_SENT_ACTIONS = [re.compile(SENT_ACTIONS_SUBJECT_RX, re.IGNORECASE)]

XLSX_HEADERS = ["Sent Date", "Action", "To", "Outlook Link", "EntryID", "Status", "Filed Date"]

def _ensure_xlsx_schema(ws):
    """Ensure the worksheet has all 7 columns. Migrates legacy 5-col files."""
    current = [c.value for c in ws[1]] if ws.max_row >= 1 else []
    if current == XLSX_HEADERS:
        return
    for i, h in enumerate(XLSX_HEADERS, start=1):
        ws.cell(row=1, column=i, value=h)
    # Backfill Status=OPEN for any pre-existing rows missing it
    for row in ws.iter_rows(min_row=2):
        if len(row) >= 6 and (row[5].value is None or row[5].value == ""):
            ws.cell(row=row[0].row, column=6, value="OPEN")

def _append_action_to_xlsx(path, sent_dt, subject, to_recips, entry_id):
    """#16b — Append a row to the Sent-ask tracker xlsx. Dedupes on EntryID.
    Creates the file with headers if missing. Requires openpyxl."""
    try:
        from openpyxl import Workbook, load_workbook
    except ImportError:
        print("  [xlsx-log] openpyxl not installed - skipping")
        return
    import os
    if not os.path.exists(path):
        os.makedirs(os.path.dirname(path), exist_ok=True)
        wb = Workbook()
        ws = wb.active
        ws.title = "Actions"
        ws.append(XLSX_HEADERS)
    else:
        wb = load_workbook(path)
        ws = wb["Actions"] if "Actions" in wb.sheetnames else wb.active
        _ensure_xlsx_schema(ws)
    # dedupe by EntryID (col E)
    existing = {row[4].value for row in ws.iter_rows(min_row=2) if row[4].value}
    if entry_id and entry_id in existing:
        wb.close()
        return
    link = f"outlook:{entry_id}" if entry_id else ""
    ws.append([
        sent_dt.strftime("%Y-%m-%d %H:%M") if sent_dt else "",
        subject or "",
        to_recips or "",
        link,
        entry_id or "",
        "OPEN",
        "",
    ])
    if link:
        last = ws.max_row
        ws.cell(row=last, column=4).hyperlink = link
        ws.cell(row=last, column=4).style = "Hyperlink"
    wb.save(path)
    wb.close()

def sync_actions_for_team_to_xlsx(folder_objs_aux):
    """Append any @ACTIONS_FOR_TEAM item not yet in actions_tracker.xlsx,
    then reconcile: rows whose EntryID is no longer in the folder -> Status=FILED.
    Idempotent. Returns (appended, marked_filed)."""
    if not (SENT_ACTIONS_XLSX_ENABLED and SENT_ACTIONS_XLSX_PATH):
        return (0, 0)
    folder = folder_objs_aux.get(ACTIONS_FOR_TEAM_FOLDER)
    if folder is None:
        return (0, 0)
    try:
        from openpyxl import load_workbook
    except ImportError:
        print("  [xlsx-sync] openpyxl not installed - skipping")
        return (0, 0)
    import os
    path = SENT_ACTIONS_XLSX_PATH
    # Snapshot folder contents
    live_ids = set()
    live_meta = {}   # eid -> (sent_dt, subj, to)
    try:
        items = list(folder.Items)
    except Exception:
        items = []
    for m in items:
        try:
            eid  = getattr(m, "EntryID", "") or ""
            if not eid:
                continue
            subj = getattr(m, "Subject", "") or ""
            so   = _to_utc_naive(getattr(m, "SentOn", None)) if hasattr(m, "SentOn") else None
            to_  = getattr(m, "To", "") or ""
        except Exception:
            continue
        live_ids.add(eid)
        live_meta[eid] = (so, subj, to_)
    # Append new items (the helper dedupes on EntryID internally)
    appended = 0
    for eid, (so, subj, to_) in live_meta.items():
        # Pre-check to keep `appended` accurate (helper is silent on dedupe)
        try:
            if os.path.exists(path):
                wb = load_workbook(path)
                ws = wb["Actions"] if "Actions" in wb.sheetnames else wb.active
                existing = {row[4].value for row in ws.iter_rows(min_row=2) if row[4].value}
                wb.close()
                if eid in existing:
                    continue
        except Exception:
            pass
        try:
            _append_action_to_xlsx(path, so, subj, to_, eid)
            appended += 1
        except Exception as xe:
            print(f"  [xlsx-sync] append failed for '{subj[:60]}': {xe}")
    # Reconcile: anything in xlsx not in live_ids -> Status=FILED
    marked = 0
    if os.path.exists(path):
        try:
            wb = load_workbook(path)
            ws = wb["Actions"] if "Actions" in wb.sheetnames else wb.active
            _ensure_xlsx_schema(ws)
            today_str = datetime.now(timezone.utc).strftime("%Y-%m-%d")
            for row in ws.iter_rows(min_row=2):
                eid = row[4].value
                status = row[5].value
                if eid and eid not in live_ids and status != "FILED":
                    ws.cell(row=row[0].row, column=6, value="FILED")
                    if not row[6].value:
                        ws.cell(row=row[0].row, column=7, value=today_str)
                    marked += 1
            wb.save(path)
            wb.close()
        except Exception as e:
            print(f"  [xlsx-sync] reconcile failed: {e}")
    return (appended, marked)

def scan_sent_for_actions(ns, target_folder, lookback_days=SENT_ACTIONS_LOOKBACK_DAYS):
    """#16 — Scan Sent Items for outbound asks matching SENT_ACTIONS_KEYWORDS
    in the subject; move matches into target_folder (@ACTIONS_FOR_TEAM).
    Idempotent: already-moved items won't be in Sent anymore so they're skipped.
    """
    moved = 0
    scanned = 0
    matched = 0
    if not SENT_ACTIONS_ENABLED or target_folder is None:
        print("  scan disabled or target folder missing — skipping")
        return moved
    try:
        sent = ns.GetDefaultFolder(5)   # 5 = olFolderSentMail
    except Exception as e:
        print(f"  Sent folder not accessible: {e}")
        return moved
    cutoff = (datetime.now(timezone.utc) - timedelta(days=lookback_days)).replace(tzinfo=None)
    try:
        items = sent.Items
        items.Sort("[SentOn]", True)
    except Exception:
        items = sent.Items
    # Pre-load ConversationIDs already in @ACTIONS_FOR_TEAM so we don't move
    # a "RE:" reply whose original is already filed.
    dest_conv_ids = set()
    try:
        for d in target_folder.Items:
            try:
                cid = getattr(d, "ConversationID", "") or ""
                if cid:
                    dest_conv_ids.add(cid)
            except Exception:
                continue
    except Exception:
        pass
    # Within this run, only move the most recent message per ConversationID.
    # items is sorted SentOn desc, so first hit per conv IS the most recent.
    seen_conv_ids = set()
    for m in items:
        scanned += 1
        if scanned > 10000:        # safety cap
            print(f"  scan cap reached at {scanned} items — stopping")
            break
        try:
            so = _to_utc_naive(m.SentOn) if hasattr(m, "SentOn") else None
        except Exception:
            so = None
        if so and so < cutoff:
            break
        try:
            subj = m.Subject or ""
        except Exception:
            continue
        # Subject must start with "Action Needed" or "Action Requested"
        # (RE:/FW: prefixes allowed). Recipient identity doesn't matter.
        if not any(p.match(subj) for p in _COMPILED_SENT_ACTIONS):
            continue
        # Dedup: skip if same conversation already in destination OR already
        # moved earlier in this same run (most-recent-per-conv wins).
        try:
            cid = getattr(m, "ConversationID", "") or ""
        except Exception:
            cid = ""
        if cid and cid in dest_conv_ids:
            continue
        if cid and cid in seen_conv_ids:
            continue
        if cid:
            seen_conv_ids.add(cid)
        matched += 1
        if DRY_RUN:
            print(f"  [SENT-MOVE-DRY] {subj[:80]}")
            continue
        # capture metadata BEFORE the move (post-move references can be flaky)
        try:
            _eid  = getattr(m, "EntryID", "") or ""
            _to   = getattr(m, "To", "") or ""
        except Exception:
            _eid, _to = "", ""
        try:
            m.Move(target_folder)
            moved += 1
            print(f"  [SENT-MOVE   ] {subj[:80]}")
            record_run_action("moved", sender="(sent by me)", subject=subj,
                              detail=f"-> {ACTIONS_FOR_TEAM_FOLDER} (to {_to})",
                              category="SENT-ASK", phase="0B Sent-ask")
            if SENT_ACTIONS_XLSX_ENABLED and SENT_ACTIONS_XLSX_PATH:
                try:
                    _append_action_to_xlsx(SENT_ACTIONS_XLSX_PATH, so, subj, _to, _eid)
                except Exception as xe:
                    print(f"  [xlsx-log] failed for '{subj[:60]}': {xe}")
        except Exception as e:
            print(f"  sent-move error: {e} | subj={subj[:60]}")
    print(f"  scanned={scanned}  matched={matched}  moved={moved}")
    return moved

def build_sent_conv_index(ns, lookback_days=SENT_LOOKBACK_DAYS):
    """Scan Sent Items for ConversationIDs within lookback window.
    Returns dict: conv_id -> most-recent sent datetime (UTC naive)."""
    idx = {}
    if not REPLY_IN_DETECT:
        return idx
    try:
        sent = ns.GetDefaultFolder(5)   # 5 = olFolderSentMail
    except Exception as e:
        print(f"  Sent folder not accessible: {e}")
        return idx
    cutoff = (datetime.now(timezone.utc) - timedelta(days=lookback_days)).replace(tzinfo=None)
    try:
        items = sent.Items
        items.Sort("[SentOn]", True)
    except Exception:
        items = sent.Items
    scanned = 0
    for m in items:
        scanned += 1
        if scanned > 5000:   # safety cap
            break
        try:
            so = _to_utc_naive(m.SentOn) if hasattr(m, "SentOn") else None
        except Exception:
            so = None
        if so and so < cutoff:
            break
        try:
            cid = getattr(m, "ConversationID", None) or ""
        except Exception:
            cid = ""
        if not cid:
            continue
        cur = idx.get(cid)
        if cur is None or (so and so > cur):
            idx[cid] = so or datetime.now(timezone.utc)
    print(f"  Sent-folder conversation index: {len(idx)} threads "
          f"(scanned {scanned} sent items, lookback={lookback_days}d)")
    return idx

def resolve_folder_path(ns, path_parts):
    """Walk a folder path tuple from a top-level store. Returns folder or None."""
    if not path_parts:
        return None
    try:
        current = ns.Folders[path_parts[0]]
        for p in path_parts[1:]:
            current = current.Folders[p]
        return current
    except Exception as e:
        print(f"  folder resolve error for {path_parts}: {e}")
        return None

def save_attachments(msg, debug=False, stats=None):
    """Save non-inline attachments from a message. Returns count saved."""
    saved = 0
    if stats is None:
        stats = {}
    try:
        atts = msg.Attachments
        n_att = atts.Count
    except Exception as e:
        if debug:
            print(f"    att: Attachments access failed: {e}")
        return 0
    if n_att == 0:
        stats["msgs_with_no_att"] = stats.get("msgs_with_no_att", 0) + 1
        return 0
    stats["msgs_with_att"] = stats.get("msgs_with_att", 0) + 1
    stats["total_att_seen"] = stats.get("total_att_seen", 0) + n_att
    if debug:
        print(f"    att: {n_att} attachment(s) on this message")
    ATTACHMENT_DIR.mkdir(parents=True, exist_ok=True)
    for i in range(1, n_att + 1):
        try:
            att = atts.Item(i)
            fname = att.FileName or f"attachment_{i}"
            atype = getattr(att, "Type", None)
            if atype != 1:
                stats["skip_type"] = stats.get("skip_type", 0) + 1
                if debug:
                    print(f"    att: skip '{fname}' Type={atype} (not olByValue)")
                continue
            cid = ""
            try:
                cid = att.PropertyAccessor.GetProperty(
                    "http://schemas.microsoft.com/mapi/proptag/0x3712001F") or ""
            except Exception:
                cid = ""
            if cid:
                stats["skip_inline"] = stats.get("skip_inline", 0) + 1
                if debug:
                    print(f"    att: skip inline '{fname}' (Content-ID={cid})")
                continue
            target = ATTACHMENT_DIR / fname
            if target.exists():
                stats["skip_exists"] = stats.get("skip_exists", 0) + 1
                if debug:
                    print(f"    att: skip '{fname}' (already exists)")
                continue
            att.SaveAsFile(str(target))
            stats["saved"] = stats.get("saved", 0) + 1
            print(f"    att: SAVED '{fname}'")
            saved += 1
            record_run_action("attachment", msg=msg, detail=f"saved '{fname}' -> {ATTACHMENT_DIR}",
                              category="ATTACHMENT", phase="0 Attachments")
            # #11 Append to attachments manifest
            try:
                size_b = target.stat().st_size if target.exists() else 0
                subj_str = ""
                sender_addr = ""
                sender_name_str = ""
                received_str = ""
                proj = PROJECT_TAG_DEFAULT
                try:
                    subj_str = (msg.Subject or "")[:200]
                except Exception:
                    pass
                try:
                    sender_addr = sender_email(msg)
                    sender_name_str = msg.SenderName or ""
                except Exception:
                    pass
                try:
                    received_str = _to_utc_naive(msg.ReceivedTime).isoformat()
                except Exception:
                    pass
                try:
                    proj = match_project_tag(subj_str, "", None)
                except Exception:
                    pass
                append_attachment_manifest([
                    datetime.now().isoformat(),
                    fname, sender_addr, sender_name_str,
                    subj_str, received_str, proj, size_b,
                ])
            except Exception as me:
                print(f"    manifest write error: {me}")
        except Exception as e:
            stats["error"] = stats.get("error", 0) + 1
            print(f"  attachment error on item {i}: {e}")
    return saved

def ensure_folder(parent, name):
    """Find or create a subfolder under `parent`. Case-insensitive match;
    retries once if Add() appears to silently no-op."""
    if not name:
        return None
    name_lc = name.lower()
    # First scan
    for f in parent.Folders:
        try:
            if (f.Name or "").lower() == name_lc:
                print(f"  folder OK (exists): {parent.Name}/{f.Name}")
                return f
        except Exception:
            continue
    # Attempt create
    print(f"  folder CREATING: {parent.Name}/{name}")
    try:
        new_f = parent.Folders.Add(name)
    except Exception as e:
        print(f"  folder CREATE FAILED: {parent.Name}/{name} :: {e}")
        return None
    # Verify by re-scanning (Outlook COM sometimes needs a fresh enum)
    for f in parent.Folders:
        try:
            if (f.Name or "").lower() == name_lc:
                print(f"  folder CREATED:  {parent.Name}/{f.Name}  (FolderPath={getattr(f, 'FolderPath', '?')})")
                return f
        except Exception:
            continue
    # Fallback: return the object Add() handed back
    if new_f is not None:
        print(f"  folder CREATED (unverified): {parent.Name}/{name}")
        return new_f
    print(f"  folder MISSING after create: {parent.Name}/{name}")
    return None

def _to_utc_naive(dt):
    """Convert any datetime (aware or naive-assumed-local) to NAIVE UTC.

    All cutoffs in this module are naive UTC, so every message timestamp
    must be normalized to the same form before comparison.
    """
    if dt is None:
        return None
    if dt.tzinfo is not None:
        return dt.astimezone(timezone.utc).replace(tzinfo=None)
    # assume naive == local
    return dt.astimezone().astimezone(timezone.utc).replace(tzinfo=None)

def recent_messages(inbox, since_hours, unread_only):
    cutoff = datetime.now(timezone.utc) - timedelta(hours=since_hours)
    cutoff_naive_utc = cutoff.replace(tzinfo=None)
    cutoff_local = cutoff.astimezone().replace(tzinfo=None)
    print(f"  cutoff (UTC): {cutoff_naive_utc}")
    items_all = inbox.Items
    try:
        items_all.Sort("[ReceivedTime]", True)
    except Exception as e:
        print(f"  sort warning: {e}")
    # Server-side filter — DASL URN form is locale-independent (UTC ISO time)
    cutoff_iso = cutoff.strftime("%Y-%m-%dT%H:%M:%SZ")
    filter_dasl = (
        "@SQL=\"urn:schemas:httpmail:datereceived\" >= '" + cutoff_iso + "'"
    )
    print(f"  restrict: {filter_dasl}")
    items = items_all
    try:
        restricted = items_all.Restrict(filter_dasl)
        n_restrict = restricted.Count
        n_total = items_all.Count
        print(f"  restrict returned {n_restrict} of {n_total} inbox items")
        # Fall back if restrict returns 0 but inbox isn't empty
        if n_restrict > 0 or n_total == 0:
            items = restricted
        else:
            print("  restrict returned 0 — falling back to full scan")
    except Exception as e:
        print(f"  restrict failed, falling back to full scan: {e}")
    # Peek at top 3 mail items' timestamps for diagnostics
    peeked = 0
    for m in items:
        if peeked >= 3:
            break
        try:
            mc = getattr(m, "MessageClass", "") or ""
            if not (mc.startswith("IPM.Note") or getattr(m, "Class", None) == 43):
                continue
            rt = m.ReceivedTime
            rt_naive = rt.replace(tzinfo=None)
            print(f"  sample: received_raw={rt} tz={rt.tzinfo} naive={rt_naive} subject={(m.Subject or '')[:50]}")
            peeked += 1
        except Exception as e:
            print(f"  sample error: {e}")
    total_seen = 0
    skipped_old = 0
    skipped_class = 0
    skipped_unread = 0
    skipped_err = 0
    sample_err = None
    class_hist = {}
    out = []
    meeting_responses = []
    meeting_cancels = []
    for msg in items:
        total_seen += 1
        try:
            cls_id = getattr(msg, "Class", None)
            mc = getattr(msg, "MessageClass", "") or ""
            # Accept anything that's a Note (mail) — covers IPM.Note, IPM.Note.SMIME, etc.
            is_mail = mc.startswith("IPM.Note") or cls_id == 43
            # Meeting response items (accept/decline/tentative) — for auto-delete
            is_meeting_resp = mc.startswith("IPM.Schedule.Meeting.Resp")
            # Meeting cancellation — auto-process (remove from calendar + delete notice)
            is_meeting_cancel = mc.startswith("IPM.Schedule.Meeting.Canceled")
            if not is_mail and not is_meeting_resp and not is_meeting_cancel:
                try:
                    rt_check = _to_utc_naive(msg.ReceivedTime)
                    if rt_check >= cutoff_naive_utc:
                        key = f"Class={cls_id} MessageClass={mc or '?'}"
                        class_hist[key] = class_hist.get(key, 0) + 1
                except Exception:
                    pass
                skipped_class += 1
                continue
            rt = _to_utc_naive(msg.ReceivedTime)
            if rt < cutoff_naive_utc:
                skipped_old += 1
                continue
            if is_meeting_resp:
                meeting_responses.append(msg)
                continue
            if is_meeting_cancel:
                meeting_cancels.append(msg)
                continue
            if unread_only and not msg.UnRead:
                skipped_unread += 1
                continue
            out.append(msg)
        except Exception as e:
            skipped_err += 1
            if sample_err is None:
                sample_err = repr(e)
            continue
    print(f"  inbox scan: seen={total_seen}, kept={len(out)}, "
          f"meeting_resp={len(meeting_responses)}, "
          f"meeting_cancel={len(meeting_cancels)}, "
          f"old={skipped_old}, non_mail_class={skipped_class}, "
          f"unread_filter={skipped_unread}, errors={skipped_err}")
    if sample_err:
        print(f"  first error sample: {sample_err}")
    if class_hist:
        print("  non-mail items in window:")
        for k, n in sorted(class_hist.items(), key=lambda x: -x[1]):
            print(f"    {n:>4}  {k}")
    return out, meeting_responses, meeting_cancels

# ---------- Ollama ----------
def classify(sender, subject, body):
    prompt = PROMPT % (sender, subject, body[:BODY_CHARS])
    r = requests.post(OLLAMA_URL, json={
        "model": MODEL,
        "prompt": prompt,
        "format": "json",
        "stream": False,
    }, timeout=90)
    r.raise_for_status()
    raw = r.json().get("response", "")
    try:
        return json.loads(raw)
    except json.JSONDecodeError:
        return {"category": "READ", "reason": "parse error", "confidence": 0.0}

# --- Phase logging helpers -----------------------------------------------------
def phase_banner(num, name, sub=""):
    bar = "=" * 78
    print()
    print(bar)
    title = f"  PHASE {num} — {name}"
    if sub:
        title += f"   ({sub})"
    print(title)
    print(bar)

def phase_step(msg):
    print(f"  ▸ {msg}")

def phase_summary(num, msg):
    print(f"  ✓ PHASE {num} SUMMARY: {msg}")

ALLOWED_CATS = {"ACTION_REQUIRED", "DEADLINE", "FYI", "OWE_REPLY", "NONE"}
UNKNOWN_CATS = {}   # raw-cat -> count, for end-of-run diagnostics
UNKNOWN_CATS_LOCK = threading.Lock()

def _normalize_cat(raw):
    """Coerce LLM category output to one of ALLOWED_CATS; fallback NONE.
    Tracks unrecognized values so we can surface them at the end of the run."""
    if raw is None or raw == "":
        return "NONE"
    c = str(raw).strip().upper().replace("-", "_").replace(" ", "_")
    # Map common synonyms the model sometimes emits
    synonyms = {
        "ACTION": "ACTION_REQUIRED",
        "REPLY":  "OWE_REPLY",
        "OWED_REPLY": "OWE_REPLY",
        "INFO":   "FYI",
        "FYI_ONLY": "FYI",
        "DUE":    "DEADLINE",
    }
    c = synonyms.get(c, c)
    if c in ALLOWED_CATS:
        return c
    with UNKNOWN_CATS_LOCK:
        UNKNOWN_CATS[str(raw)] = UNKNOWN_CATS.get(str(raw), 0) + 1
    return "NONE"

def _sanitize(d):
    """In-place: ensure required keys exist and category is normalized."""
    if not isinstance(d, dict):
        return {"category": "NONE", "summary": "parse error",
                "due": "", "priority": "low",
                "project": PROJECT_TAG_DEFAULT, "confidence": 0.0, "delegatable": False}
    d["category"] = _normalize_cat(d.get("category"))
    d.setdefault("summary", "")
    d.setdefault("due", "")
    pri = str(d.get("priority", "low")).strip().lower()
    d["priority"] = pri if pri in {"high", "medium", "low"} else "low"
    # New fields
    proj = str(d.get("project", "") or "").strip().upper().replace(" ", "_")
    d["project"] = proj or PROJECT_TAG_DEFAULT
    try:
        d["confidence"] = float(d.get("confidence", 0.0))
    except Exception:
        d["confidence"] = 0.0
    d["confidence"] = max(0.0, min(1.0, d["confidence"]))
    deleg = d.get("delegatable", False)
    if isinstance(deleg, str):
        deleg = deleg.strip().lower() in {"true", "yes", "1"}
    d["delegatable"] = bool(deleg)
    return d

def extract_actions(sender, subject, body):
    """Returns dict with keys: category, summary, due, priority."""
    ctx_block = ""
    if CONTEXT_CACHE:
        ctx_block = "CONTEXT:\n" + CONTEXT_CACHE + "\n"
    prompt = ACTION_PROMPT % (ctx_block, sender, subject, body[:ACTION_BODY_CHARS])
    r = requests.post(OLLAMA_URL, json={
        "model": MODEL,
        "prompt": prompt,
        "format": "json",
        "stream": False,
    }, timeout=120)
    r.raise_for_status()
    raw = r.json().get("response", "")
    try:
        d = json.loads(raw)
    except json.JSONDecodeError:
        return {"category": "NONE", "summary": "parse error", "due": "", "priority": "low"}
    return _sanitize(d)

ACTION_PROMPT_BATCH = """You are an executive assistant for Rishi Rane (CTO of CVIS at GE HealthCare).
Use the CONTEXT below to inform your judgment (people, priorities, glossary, priority rules).

%s

Below are %d emails from the SAME sender: %s
Analyze EACH email independently and return one action item per email, in the SAME ORDER as listed.

Return ONLY a JSON object with key "items" containing an array of exactly %d entries:
{
  "items": [
    {"category":   "ACTION_REQUIRED|DEADLINE|FYI|OWE_REPLY|NONE",
     "summary":    "<one-line description, max 20 words>",
     "due":        "<ISO date YYYY-MM-DD if a specific date is mentioned, else empty>",
     "priority":   "high|medium|low",
     "project":    "<short project/topic tag in UPPERCASE if recognizable from subject/body, else GENERAL>",
     "confidence": <0.0-1.0 — how sure you are about the category>,
     "delegatable": <true|false — true if a direct report could handle this without Rishi>}
  ]
}

CATEGORY PRECEDENCE — evaluate in this exact order. First match wins:

1. DEADLINE — the email mentions a SPECIFIC DATE, week, or commitment that Rishi
   must track (e.g. "by Friday", "before EOQ", "May 23 review", "respond by Mon").
   If you pick DEADLINE you MUST populate "due" with an ISO date.

2. ACTION_REQUIRED — the email contains a QUESTION FOR RISHI, an ask for his
   decision/approval/input, or a request for him to do something. Signals:
   * the subject or body contains a direct question to him (ending with "?")
   * phrases like "can you", "could you", "please advise", "need your input",
     "your thoughts", "what do you think", "approve?", "decide", "OK?", "?".
   This applies even if NO specific date is given.

3. OWE_REPLY — someone is explicitly waiting on a reply from Rishi but there is
   no new question/ask and no deadline. Mostly "following up" / "circling back"
   threads where Rishi already engaged.

4. FYI — status / decision / news Rishi should know about but no action needed
   and no question directed at him.

5. NONE — noise, automated notifications, irrelevant CCs, nothing to track.

Rules of thumb:
- If you see a "?" addressed to Rishi anywhere, the category is at minimum ACTION_REQUIRED.
- If a date is named AND a question is asked, prefer DEADLINE.
- Never use OWE_REPLY when a fresh question or deadline is present.

EMAILS:
%s
"""

TRIAGE_PROMPT_BATCH = """You are a fast email triage classifier. For each email below, output ONLY the category.

Categories:
- ACTION_REQUIRED: recipient must respond, decide, approve, or do something
- DEADLINE: a specific date or commitment is mentioned
- OWE_REPLY: someone is waiting on a reply
- FYI: informational, no action
- NONE: nothing notable

Return ONLY a JSON object: {"cats": ["CAT1", "CAT2", ...]} with exactly %d entries in the same order as the emails below.

EMAILS:
%s
"""

def triage_batch(items):
    """Fast first-pass classification using TRIAGE_MODEL.
    items: list of (subject, body) tuples.
    Returns list of N category strings."""
    n = len(items)
    if n == 0:
        return []
    blocks = []
    for i, (subj, body) in enumerate(items, 1):
        b = (body or "")[:TRIAGE_BODY_CHARS]
        blocks.append(f"[{i}] Subject: {subj}\n    Body: {b}")
    prompt = TRIAGE_PROMPT_BATCH % (n, "\n\n".join(blocks))
    # Generous timeout: 60s base + 15s per email (1B model is fast but token-bound)
    timeout_s = 60 + 15 * n
    try:
        r = requests.post(OLLAMA_URL, json={
            "model": TRIAGE_MODEL,
            "prompt": prompt,
            "format": "json",
            "stream": False,
        }, timeout=timeout_s)
        r.raise_for_status()
    except Exception as e:
        print(f"  triage call failed ({n} items): {type(e).__name__}: {e} — falling back to all-deep")
        return ["ACTION_REQUIRED"] * n   # safe fallback: deep-extract everything
    raw = r.json().get("response", "")
    cats = []
    try:
        parsed = json.loads(raw)
        if isinstance(parsed, dict):
            cats = parsed.get("cats", []) or []
        elif isinstance(parsed, list):
            cats = parsed
    except json.JSONDecodeError:
        cats = []
    out = []
    for i in range(n):
        c = cats[i] if i < len(cats) else "ACTION_REQUIRED"
        out.append(_normalize_cat(c))
    return out

def extract_actions_batch(sender, items):
    """Bundle multiple emails from one sender into a single LLM call.
    items: list of (subject, body) tuples.
    Returns list of N action dicts in the same order.
    """
    n = len(items)
    if n == 0:
        return []
    ctx_block = ""
    if CONTEXT_CACHE:
        ctx_text = CONTEXT_CACHE
        if BATCH_CONTEXT_CHARS and len(ctx_text) > BATCH_CONTEXT_CHARS:
            ctx_text = ctx_text[:BATCH_CONTEXT_CHARS] + "\n[...context truncated...]\n"
        ctx_block = "CONTEXT:\n" + ctx_text + "\n"
    blocks = []
    for i, (subj, body) in enumerate(items, 1):
        b = (body or "")[:BATCH_BODY_CHARS]
        blocks.append(f"[{i}] Subject: {subj}\n    Body: {b}")
    emails_block = "\n\n".join(blocks)
    prompt = ACTION_PROMPT_BATCH % (ctx_block, n, sender, n, emails_block)
    # Timeout scales with batch size
    timeout_s = BATCH_TIMEOUT_BASE_S + BATCH_TIMEOUT_PER_EMAIL_S * n
    r = requests.post(OLLAMA_URL, json={
        "model": DEEP_MODEL,
        "prompt": prompt,
        "format": "json",
        "stream": False,
    }, timeout=timeout_s)
    r.raise_for_status()
    raw = r.json().get("response", "")
    arr = []
    try:
        parsed = json.loads(raw)
        if isinstance(parsed, dict):
            arr = parsed.get("items", []) or []
        elif isinstance(parsed, list):
            arr = parsed
    except json.JSONDecodeError:
        arr = []
    # Pad / truncate to exact length so caller-side zip is safe
    out = []
    for i in range(n):
        d = arr[i] if i < len(arr) and isinstance(arr[i], dict) else {
            "category": "NONE", "summary": "parse error / missing item",
            "due": "", "priority": "low",
        }
        out.append(_sanitize(d))
    return out

# ---------- Exec-summary signal extraction ----------
# Tags an email into one of 9 buckets for the monthly exec summary, plus rich
# fields (sentiment, magnitude, customer, segment, etc.). Output is appended to
# summary_signals.jsonl; monthly_summary.py rolls this up into a high-fidelity
# markdown brief you can feed to Claude for final synthesis.
SIGNAL_BUCKETS = {
    "GOING_WELL":     "Wins, positive momentum, milestones hit, traction.",
    "NEEDS_FOCUS":    "Risks, slips, escalations, blockers, quality/customer issues.",
    "OPPORTUNITY":    "Ideas, asks, openings, ATD/SII/NPI possibilities worth pursuing.",
    "ACCOMPLISHMENT": "Specific concrete things Rishi or his team delivered/shipped/closed.",
    "RECOGNIZE":      "Named individuals doing standout work — peers, directs, partners.",
    "DECISION":       "Decisions made or pending that Rishi should surface to Jyoti/ELT.",
    "CUSTOMER_VOICE": "Direct customer/partner feedback — Sutter, AAH, Plexus, others.",
    "TALENT":         "Hiring, attrition, people moves, org changes, headcount actions.",
    "EXTERNAL":       "Competitor, analyst, regulatory, press, market-level signals.",
    "NONE":           "Noise, no exec-summary value, automated, irrelevant CC.",
}

SEGMENT_TAGS = {"ICAR", "CVUS", "IGS", "CCP", "AVS-CROSS", "NONE"}

# Direct reports — used to (a) auto-attribute signals, (b) prompt the LLM to
# extract growth/coaching signals, (c) feed perf_review.py. Keep email lowercase.
DIRECT_REPORTS = [
    {"name": "Frederic Frugier",  "email": "frederic.frugier@gehealthcare.com",
     "aliases": ["frederic", "frugier", "fred frugier"]},
    {"name": "Francois Kotian",   "email": "francois.kotian@gehealthcare.com",
     "aliases": ["francois", "kotian"]},
    {"name": "Bard Moseng",       "email": "bard.moseng@gehealthcare.com",
     "aliases": ["bard", "moseng"]},
    {"name": "Vivek Sachdev",     "email": "vivek.sachdev@gehealthcare.com",
     "aliases": ["vivek", "sachdev"]},
    {"name": "Dan Schneidewend",  "email": "dan.schneidewend@gehealthcare.com",
     "aliases": ["dan", "schneidewend"]},
    {"name": "Sten Roar Snare",   "email": "stenroar.snare@gehealthcare.com",
     "aliases": ["sten", "sten roar", "snare", "sten-roar"]},
    {"name": "Erik Steen",        "email": "erikn.steen@gehealthcare.com",
     "aliases": ["erik", "erik n steen", "erikn", "steen"]},
]

CONTRIBUTION_TYPES = {
    "delivery", "leadership", "decision", "customer",
    "talent-dev", "innovation", "risk-mgmt",
}

def _direct_report_canonical(text):
    """Return list of direct-report canonical names mentioned anywhere in `text`.
    Matches full name, email, or any alias as a whole word."""
    if not text:
        return []
    t = text.lower()
    matched = []
    for dr in DIRECT_REPORTS:
        if dr["email"].lower() in t:
            matched.append(dr["name"]); continue
        if dr["name"].lower() in t:
            matched.append(dr["name"]); continue
        for alias in dr["aliases"]:
            # whole-word alias match; protects against "vivek" matching "vivekanand" etc.
            if re.search(rf"\b{re.escape(alias.lower())}\b", t):
                matched.append(dr["name"]); break
    # dedupe, preserve order
    seen = set(); out = []
    for n in matched:
        if n not in seen:
            seen.add(n); out.append(n)
    return out

SIGNAL_PROMPT = """You are an executive assistant for Rishi Rane (CTO of CVIS at GE HealthCare).
Read the email below and produce a rich signal record. This feeds (a) Rishi's monthly
executive summary and (b) year-round performance-review evidence for his direct reports.
Use the CONTEXT to ground people, priorities, glossary, and CVIS segment mapping.

__CTX__

RISHI'S DIRECT REPORTS (treat any mention of these people as performance-review evidence):
__DIRECTS__

PICK EXACTLY ONE BUCKET:
- GOING_WELL: wins, positive momentum, milestones hit.
- NEEDS_FOCUS: risks, slips, escalations, blockers, customer/quality issues.
- OPPORTUNITY: ideas, asks, openings, new tech / NPI / ATD / SII possibilities.
- ACCOMPLISHMENT: a specific concrete deliverable Rishi or his team shipped/closed.
- RECOGNIZE: a named individual doing standout work (always extract their names).
- DECISION: a decision made or pending that Rishi would surface to Jyoti/ELT.
- CUSTOMER_VOICE: direct customer/partner feedback (positive or negative).
- TALENT: hiring, attrition, people moves, org/headcount changes.
- EXTERNAL: competitor, analyst, regulatory, press, market signal.
- NONE: noise, no exec-summary value, automated, irrelevant CC.

Return ONLY a JSON object with EXACTLY these keys:
{
  "bucket":            "GOING_WELL|NEEDS_FOCUS|OPPORTUNITY|ACCOMPLISHMENT|RECOGNIZE|DECISION|CUSTOMER_VOICE|TALENT|EXTERNAL|NONE",
  "headline":          "<one polished sentence Rishi could paste into an ELT update, max 28 words, plain language, no hype>",
  "evidence":          "<short verbatim quote or close paraphrase from the email, max 35 words>",
  "people":            ["<full name>", "..."],
  "customer":          "<named customer/partner if mentioned (Sutter, AAH, Plexus, Mayo, etc.) else empty>",
  "project":           "<short UPPERCASE project/topic tag if recognizable (WWPP, WWTP, NPI, ATD, SII, OPIO, SUTTER, AAH, PLEXUS, HOSHIN, AVAM) else GENERAL>",
  "segment":           "ICAR|CVUS|IGS|CCP|AVS-CROSS|NONE",
  "sentiment":         "positive|neutral|negative",
  "magnitude":         "low|medium|high",
  "time_horizon":      "immediate|quarter|year|longterm",
  "direction":         "forward|backward",
  "status":            "decided|pending|blocked|escalated|informational",
  "metric":            "<any verbatim number/$/%/date worth surfacing, e.g. '+12% YoY' or 'slip 2 weeks' or '$3.2M' or empty>",
  "tags":              ["<short kebab-case tag>", "..."],
  "attributed_to":     ["<full name of direct report this signal is ABOUT, exact match from the list above>", "..."],
  "contribution_type": "<delivery|leadership|decision|customer|talent-dev|innovation|risk-mgmt|none — only set when attributed_to is non-empty>",
  "growth_signal":     <true|false — true only when the signal indicates a COACHING/DEVELOPMENT opportunity for an attributed direct report (missed deadline, communication gap, escalation they own, quality issue they own). Default false.>,
  "growth_note":       "<one short sentence on the growth/coaching angle if growth_signal=true, else empty>",
  "confidence":        <0.0-1.0>
}

Rules:
- Prefer NONE over guessing. Confidence < 0.5 on a non-NONE bucket -> bucket = NONE.
- RECOGNIZE bucket REQUIRES at least one full name in "people".
- CUSTOMER_VOICE bucket REQUIRES "customer" populated.
- TALENT bucket REQUIRES "people" populated (the person being hired/promoted/leaving).
- magnitude=high means ELT-grade significance (escalation, major win, named-customer impact, >$1M, public exposure).
- direction=forward for asks/plans/upcoming; direction=backward for results/reports/decisions taken.
- attributed_to: ONLY use exact full names from the direct-reports list above. Empty list if no direct report is involved.
- contribution_type guidance: delivery=shipping a milestone; leadership=running a forum, aligning peers; decision=they made a call; customer=they handled a customer; talent-dev=hiring/coaching; innovation=ATD/new tech; risk-mgmt=managed a risk/escalation.
- growth_signal=true ONLY when the email shows a development area for an attributed direct report. Be conservative. Default false. Do NOT mark growth_signal for non-direct-reports.
- No invented facts. Evidence must be traceable to the email body or subject.
- Keep headline executive-grade: specific, plain, no jargon-as-drama, no buzzwords.
- "tags" should be 0-5 short kebab-case tags (e.g. "fda-510k", "atd-pivot", "headcount-req").

EMAIL:
From:        __FROM__
Sender name: __SENDER__
Subject:     __SUBJECT__
Sent:        __SENT__
Body:
__BODY__
"""

_SIGNAL_BUCKET_KEYS = set(SIGNAL_BUCKETS.keys())
_SENTIMENT_OK   = {"positive", "neutral", "negative"}
_MAGNITUDE_OK   = {"low", "medium", "high"}
_HORIZON_OK     = {"immediate", "quarter", "year", "longterm"}
_DIRECTION_OK   = {"forward", "backward"}
_STATUS_OK      = {"decided", "pending", "blocked", "escalated", "informational"}

def _enum(v, ok, default):
    s = str(v or "").strip().lower()
    return s if s in ok else default

_DIRECT_REPORT_NAMES = {dr["name"] for dr in DIRECT_REPORTS}

def _sanitize_signal(d):
    """Normalize and validate an LLM signal dict."""
    if not isinstance(d, dict):
        d = {}
    b = str(d.get("bucket", "NONE")).strip().upper()
    if b not in _SIGNAL_BUCKET_KEYS:
        b = "NONE"
    out = {}
    out["bucket"]       = b
    out["headline"]     = str(d.get("headline", "")).strip()[:320]
    out["evidence"]     = str(d.get("evidence", "")).strip()[:400]
    ppl = d.get("people", [])
    if isinstance(ppl, str):
        ppl = [p.strip() for p in re.split(r"[,;]", ppl) if p.strip()]
    if not isinstance(ppl, list):
        ppl = []
    out["people"]       = [str(p).strip() for p in ppl if str(p).strip()][:8]
    out["customer"]     = str(d.get("customer", "")).strip()[:80]
    out["project"]      = str(d.get("project", "GENERAL")).strip().upper() or "GENERAL"
    seg = str(d.get("segment", "NONE")).strip().upper()
    out["segment"]      = seg if seg in SEGMENT_TAGS else "NONE"
    out["sentiment"]    = _enum(d.get("sentiment"),    _SENTIMENT_OK, "neutral")
    out["magnitude"]    = _enum(d.get("magnitude"),    _MAGNITUDE_OK, "low")
    out["time_horizon"] = _enum(d.get("time_horizon"), _HORIZON_OK,   "immediate")
    out["direction"]    = _enum(d.get("direction"),    _DIRECTION_OK, "backward")
    out["status"]       = _enum(d.get("status"),       _STATUS_OK,    "informational")
    out["metric"]       = str(d.get("metric", "")).strip()[:120]
    tags = d.get("tags", [])
    if isinstance(tags, str):
        tags = [t.strip() for t in re.split(r"[,;]", tags) if t.strip()]
    if not isinstance(tags, list):
        tags = []
    out["tags"] = [re.sub(r"[^a-z0-9-]", "-", str(t).strip().lower()).strip("-")
                   for t in tags if str(t).strip()][:5]
    out["tags"] = [t for t in out["tags"] if t]
    # Perf-review fields
    att = d.get("attributed_to", [])
    if isinstance(att, str):
        att = [p.strip() for p in re.split(r"[,;]", att) if p.strip()]
    if not isinstance(att, list):
        att = []
    # Only keep names that match the canonical direct-report list
    out["attributed_to"] = [n for n in (str(x).strip() for x in att) if n in _DIRECT_REPORT_NAMES][:7]
    ct = str(d.get("contribution_type", "")).strip().lower()
    out["contribution_type"] = ct if ct in CONTRIBUTION_TYPES else ""
    gs = d.get("growth_signal", False)
    if isinstance(gs, str):
        gs = gs.strip().lower() in {"true", "yes", "1"}
    out["growth_signal"] = bool(gs)
    out["growth_note"]   = str(d.get("growth_note", "")).strip()[:240]
    # Only allow growth_signal=True if a direct report is attributed
    if out["growth_signal"] and not out["attributed_to"]:
        out["growth_signal"] = False
        out["growth_note"]   = ""
    # contribution_type only meaningful when attributed
    if not out["attributed_to"]:
        out["contribution_type"] = ""
    try:
        out["confidence"] = float(d.get("confidence", 0.0))
    except Exception:
        out["confidence"] = 0.0
    out["confidence"] = max(0.0, min(1.0, out["confidence"]))
    # Bucket-specific integrity rules — demote suspicious classifications
    if out["bucket"] != "NONE" and out["confidence"] < 0.5:
        out["bucket"] = "NONE"
    if out["bucket"] == "RECOGNIZE"      and not out["people"]:   out["bucket"] = "NONE"
    if out["bucket"] == "CUSTOMER_VOICE" and not out["customer"]: out["bucket"] = "NONE"
    if out["bucket"] == "TALENT"         and not out["people"]:   out["bucket"] = "NONE"
    return out

def _priority_sender_tier(sender_email):
    """Return VIP tier label for a sender ('EXEC', 'ELT', 'DIRECT', or '')."""
    s = (sender_email or "").lower()
    for tier_key in ("tier1_above", "tier2_avs_elt", "tier3_directs"):
        tier = VIP_TIERS.get(tier_key, {})
        if s in {x.lower() for x in tier.get("senders", set())}:
            return tier.get("label", "")
    return ""

def _directs_block():
    """Render direct-report list for the LLM prompt."""
    lines = []
    for dr in DIRECT_REPORTS:
        aliases = ", ".join(dr["aliases"])
        lines.append(f"- {dr['name']} <{dr['email']}>  (aliases: {aliases})")
    return "\n".join(lines)

# Pass A — fast classifier. Returns just the bucket so we can short-circuit
# the expensive deep extraction on the ~70% of inbox that is FYI/NONE.
SIGNAL_CLASSIFY_PROMPT = """You are an executive assistant for Rishi Rane (CTO of CVIS at GE HealthCare).
Pick exactly ONE bucket for this email. Output JSON only.

BUCKETS:
- GOING_WELL: a win, milestone hit, positive momentum, traction
- NEEDS_FOCUS: risk, slip, blocker, escalation, customer/quality issue
- OPPORTUNITY: an idea, ask, opening, new tech / NPI / ATD / SII possibility
- ACCOMPLISHMENT: a specific concrete thing Rishi or his team shipped/closed
- RECOGNIZE: a named individual doing standout work (peers, directs, partners)
- DECISION: a decision made or pending that Rishi would surface to Jyoti/ELT
- CUSTOMER_VOICE: direct customer/partner feedback (positive or negative)
- TALENT: hiring, attrition, people moves, org/headcount changes
- EXTERNAL: competitor, analyst, regulatory, press, market signal
- NONE: noise, automated, irrelevant CC, no exec-summary value

Be CONSERVATIVE. When in doubt, return NONE. Confidence < 0.6 -> NONE.

Return ONLY: {"bucket": "GOING_WELL|NEEDS_FOCUS|OPPORTUNITY|ACCOMPLISHMENT|RECOGNIZE|DECISION|CUSTOMER_VOICE|TALENT|EXTERNAL|NONE", "confidence": 0.0-1.0}

EMAIL:
From:    __FROM__
Subject: __SUBJECT__
Body:
__BODY__
"""

def classify_signal_bucket(sender_email, subject, body, is_outbound=False):
    """Pass A — return (bucket, confidence). Cheap & fast. On any error -> NONE."""
    direction_hint = "(this is OUTBOUND mail Rishi sent)" if is_outbound else ""
    prompt = (SIGNAL_CLASSIFY_PROMPT
        .replace("__FROM__",    (sender_email or "") + " " + direction_hint)
        .replace("__SUBJECT__", (subject or "")[:200])
        .replace("__BODY__",    (body or "")[:SIGNALS_CLASSIFY_BODY_CHARS])
    )
    try:
        r = requests.post(OLLAMA_URL, json={
            "model": SIGNALS_CLASSIFY_MODEL,
            "prompt": prompt,
            "format": "json",
            "stream": False,
        }, timeout=60)
        r.raise_for_status()
        raw = r.json().get("response", "")
        d = json.loads(raw) if raw else {}
    except Exception:
        d = {}
    b = str(d.get("bucket", "NONE")).strip().upper()
    if b not in _SIGNAL_BUCKET_KEYS:
        b = "NONE"
    try:
        c = float(d.get("confidence", 0.0))
    except Exception:
        c = 0.0
    c = max(0.0, min(1.0, c))
    # Be strict at Pass A — under-confident = NONE
    if b != "NONE" and c < 0.6:
        b = "NONE"
    return b, c

def extract_signal(sender_email, sender_name, subject, body, sent_dt, is_outbound=False):
    """Returns sanitized signal dict for one email. Network/JSON errors -> NONE.

    When SIGNALS_TWO_PASS is True:
      - Pass A: classify bucket with cheap model. If NONE, skip Pass B.
      - Pass B: deep extractor fills the rich 18-field schema (only if not NONE).
    """
    # Pass A — cheap classification short-circuit
    if SIGNALS_TWO_PASS:
        pre_bucket, pre_conf = classify_signal_bucket(sender_email, subject, body,
                                                     is_outbound=is_outbound)
        if pre_bucket == "NONE":
            return _sanitize_signal({
                "bucket": "NONE", "headline": "", "evidence": "",
                "people": [], "customer": "", "project": "GENERAL", "segment": "NONE",
                "sentiment": "neutral", "magnitude": "low", "time_horizon": "immediate",
                "direction": "backward", "status": "informational", "metric": "",
                "tags": [], "attributed_to": [], "contribution_type": "",
                "growth_signal": False, "growth_note": "",
                "confidence": pre_conf,
            })
        # Pass A returned a candidate bucket — fall through to deep Pass B for rich fields.

    ctx_block = ""
    if CONTEXT_CACHE:
        ctx_chunk = CONTEXT_CACHE if not BATCH_CONTEXT_CHARS else CONTEXT_CACHE[:BATCH_CONTEXT_CHARS]
        ctx_block = "CONTEXT:\n" + ctx_chunk + "\n"
    if is_outbound:
        ctx_block += ("\nDIRECTION: This is an OUTBOUND email Rishi himself sent. "
                      "Treat it as direct evidence of Rishi's decisions, recognition he gave, "
                      "asks he made, or commitments he set. If Rishi is recognizing a direct "
                      "report or peer, use RECOGNIZE bucket. If he is making a decision/ask, "
                      "use DECISION or OPPORTUNITY accordingly.\n")
    else:
        ctx_block += "\nDIRECTION: This is an INBOUND email Rishi received.\n"
    if SIGNALS_TWO_PASS:
        ctx_block += (f"\nPASS-A HINT: Pass A classified this as {pre_bucket} "
                      f"(conf={pre_conf:.2f}). Use this as a strong prior, but you may "
                      f"override if the body clearly fits a different bucket.\n")
    model = SIGNALS_MODEL or MODEL
    sent_s = sent_dt.strftime("%Y-%m-%d") if sent_dt else ""
    prompt = (SIGNAL_PROMPT
        .replace("__CTX__",     ctx_block)
        .replace("__DIRECTS__", _directs_block())
        .replace("__FROM__",    sender_email or "")
        .replace("__SENDER__",  sender_name or "")
        .replace("__SUBJECT__", (subject or "")[:200])
        .replace("__SENT__",    sent_s)
        .replace("__BODY__",    (body or "")[:SIGNALS_BODY_CHARS])
    )
    try:
        r = requests.post(OLLAMA_URL, json={
            "model": model,
            "prompt": prompt,
            "format": "json",
            "stream": False,
        }, timeout=SIGNALS_TIMEOUT_S)
        r.raise_for_status()
        raw = r.json().get("response", "")
        d = json.loads(raw)
    except Exception:
        d = {}
    return _sanitize_signal(d)

def _load_signals_seen():
    if not SIGNALS_DEDUP_FILE.exists():
        return set()
    try:
        return set(json.loads(SIGNALS_DEDUP_FILE.read_text(encoding="utf-8")))
    except Exception:
        return set()

def _save_signals_seen(seen):
    try:
        SIGNALS_DEDUP_FILE.write_text(
            json.dumps(sorted(seen)[-5000:]),   # cap on disk
            encoding="utf-8",
        )
    except Exception as e:
        print(f"  signals: dedup save failed: {e}")

def append_signal_row(rec):
    """Append one JSON row to summary_signals.jsonl."""
    try:
        SIGNALS_FILE.parent.mkdir(parents=True, exist_ok=True)
        with SIGNALS_FILE.open("a", encoding="utf-8") as f:
            f.write(json.dumps(rec, ensure_ascii=False) + "\n")
    except Exception as e:
        print(f"  signals: append failed: {e}")

def collect_sent_for_signals(ns, lookback_h):
    """Pull recent Sent Items in the lookback window for signal capture.
    Returns list of (msg, sender_smtp, subject) — same shape as internal_batch."""
    out = []
    try:
        sent = ns.GetDefaultFolder(5)   # 5 = olFolderSentMail
    except Exception as e:
        print(f"  signals: Sent folder not accessible: {e}")
        return out
    cutoff = (datetime.now(timezone.utc) - timedelta(hours=lookback_h)).replace(tzinfo=None)
    try:
        items = sent.Items
        items.Sort("[SentOn]", True)
    except Exception:
        items = sent.Items
    scanned = 0
    for m in items:
        scanned += 1
        if scanned > 10000:
            break
        try:
            so = archive_to_utc_naive(m.SentOn) if (ARCHIVE_ROUTING_AVAILABLE and hasattr(m, "SentOn")) else None
        except Exception:
            so = None
        if so and so < cutoff:
            break
        try:
            subj = m.Subject or ""
            # use Outlook user as sender SMTP — that's Rishi
            try:
                sender_smtp = (m.SendUsingAccount.SmtpAddress if m.SendUsingAccount else "") or ACTION_REPORT_TO
            except Exception:
                sender_smtp = ACTION_REPORT_TO
            out.append((m, sender_smtp, subj))
        except Exception:
            continue
        if len(out) >= SIGNALS_SENT_MAX_ITEMS:
            print(f"  signals: Sent cap {SIGNALS_SENT_MAX_ITEMS} hit (scanned={scanned})")
            break
    print(f"  signals: collected {len(out)} sent item(s) from last {lookback_h}h (scanned={scanned})")
    return out

def capture_signals(inbound_batch, outbound_batch, run_ts):
    """Phase 2.6 — for every email in this run (inbound + Rishi's outbound),
    classify into an exec-summary bucket and append to summary_signals.jsonl.
    Deduped by EntryID so re-runs don't double-count."""
    if not SIGNALS_ENABLED or (not inbound_batch and not outbound_batch):
        return {"written": 0, "by_bucket": {}, "skipped_seen": 0, "skipped_none": 0,
                "inbound": 0, "outbound": 0}
    seen = _load_signals_seen()
    to_run = []       # list of (eid, tup, is_outbound)
    skipped_seen = 0
    for tup in (inbound_batch or []):
        msg_obj = tup[0]
        try:    eid = msg_obj.EntryID
        except Exception: eid = ""
        if eid and eid in seen:
            skipped_seen += 1; continue
        to_run.append((eid, tup, False))
    for tup in (outbound_batch or []):
        msg_obj = tup[0]
        try:    eid = msg_obj.EntryID
        except Exception: eid = ""
        if eid and eid in seen:
            skipped_seen += 1; continue
        to_run.append((eid, tup, True))
    inbound_n  = sum(1 for _, _, o in to_run if not o)
    outbound_n = sum(1 for _, _, o in to_run if o)
    print(f"  signals: {len(to_run)} new to classify "
          f"(inbound={inbound_n}, outbound={outbound_n}, skipped seen={skipped_seen})")
    if not to_run:
        return {"written": 0, "by_bucket": {}, "skipped_seen": skipped_seen, "skipped_none": 0,
                "inbound": 0, "outbound": 0}

    def _one(item):
        eid, (msg_obj, sender, subject), is_outbound = item
        body = ""
        sender_name = ""
        sent_dt = None
        conv_id = ""
        to_list, cc_list = [], []
        try:
            body = msg_obj.Body or ""
        except Exception:
            pass
        try:
            sender_name = msg_obj.SenderName or ""
        except Exception:
            pass
        try:
            sent_dt = msg_obj.SentOn
            try:
                sent_dt = archive_to_utc_naive(sent_dt) if ARCHIVE_ROUTING_AVAILABLE else sent_dt
            except Exception:
                pass
        except Exception:
            sent_dt = None
        try:
            conv_id = msg_obj.ConversationID or ""
        except Exception:
            conv_id = ""
        try:
            to_list, cc_list = recipient_smtps(msg_obj)
        except Exception:
            to_list, cc_list = [], []
        sig = extract_signal(sender, sender_name, subject, body, sent_dt,
                             is_outbound=is_outbound)
        return (eid, sender, sender_name, subject, sent_dt, conv_id, sig,
                is_outbound, to_list, cc_list)

    written = 0
    skipped_none = 0
    by_bucket = {}
    start_t = time.time()
    with ThreadPoolExecutor(max_workers=SIGNALS_PARALLEL) as ex:
        futures = {ex.submit(_one, it): it for it in to_run}
        for i, fut in enumerate(as_completed(futures), 1):
            try:
                (eid, sender, sender_name, subject, sent_dt, conv_id, sig,
                 is_outbound, to_list, cc_list) = fut.result()
            except Exception as e:
                print(f"  signals: error {e}")
                continue
            if sig["bucket"] == "NONE" and not SIGNALS_KEEP_NONE:
                skipped_none += 1
                if eid:
                    seen.add(eid)
                continue
            # Deterministic attribution fallback: scan sender + people + subject
            # + evidence for direct-report mentions. Union with what LLM flagged.
            scan_text = " ".join([
                sender or "", sender_name or "",
                " ".join(sig.get("people", [])),
                subject or "",
                sig.get("evidence", "") or "",
            ])
            det_attr = _direct_report_canonical(scan_text)
            merged_attr = list({n for n in (sig.get("attributed_to", []) + det_attr)})
            # Stable order matching DIRECT_REPORTS
            order = {dr["name"]: i for i, dr in enumerate(DIRECT_REPORTS)}
            merged_attr.sort(key=lambda n: order.get(n, 99))
            sig["attributed_to"] = merged_attr
            # If we attributed via fallback and LLM had contribution_type empty,
            # default to "delivery" only when sender IS the direct report
            # (they emailed about their own work). Otherwise leave empty.
            if merged_attr and not sig.get("contribution_type"):
                if any((dr["email"].lower() == (sender or "").lower())
                       for dr in DIRECT_REPORTS if dr["name"] in merged_attr):
                    sig["contribution_type"] = "delivery"
            # Participants — all SMTPs Rishi is talking with on this thread.
            # personal_review.py uses this to filter conversations with a focus
            # person (Jyoti by default).
            participants = sorted(set((to_list or []) + (cc_list or []) + [sender]))
            row = {
                "captured_at":       run_ts,
                "sent_date":         sent_dt.strftime("%Y-%m-%d") if sent_dt else "",
                "entry_id":          eid,
                "thread_id":         conv_id,
                "direction_io":      "outbound" if is_outbound else "inbound",
                "is_outbound":       bool(is_outbound),
                "sender":            sender,
                "sender_name":       sender_name,
                "priority_sender":   _priority_sender_tier(sender),
                "to":                to_list,
                "cc":                cc_list,
                "participants":      participants,
                "subject":           (subject or "")[:240],
                "bucket":            sig["bucket"],
                "headline":          sig["headline"],
                "evidence":          sig["evidence"],
                "people":            sig["people"],
                "customer":          sig["customer"],
                "project":           sig["project"],
                "segment":           sig["segment"],
                "sentiment":         sig["sentiment"],
                "magnitude":         sig["magnitude"],
                "time_horizon":      sig["time_horizon"],
                "direction":         sig["direction"],
                "status":            sig["status"],
                "metric":            sig["metric"],
                "tags":              sig["tags"],
                "attributed_to":     sig["attributed_to"],
                "contribution_type": sig["contribution_type"],
                "growth_signal":     sig["growth_signal"],
                "growth_note":       sig["growth_note"],
                "confidence":        sig["confidence"],
            }
            append_signal_row(row)
            record_run_action("signal", sender=sender_name or sender, subject=subject,
                              detail=f"bucket={sig['bucket']}",
                              category=("outbound" if is_outbound else "inbound"),
                              confidence=sig.get("confidence", ""), phase="2.6 Signals")
            written += 1
            by_bucket[sig["bucket"]] = by_bucket.get(sig["bucket"], 0) + 1
            if eid:
                seen.add(eid)
            if i % 10 == 0 or i == len(to_run):
                elapsed = time.time() - start_t
                eta = (len(to_run) - i) * (elapsed / i) if i > 0 else 0
                print(f"  signals: [{i:>3}/{len(to_run)}] written={written} "
                      f"none={skipped_none} ETA={eta:.0f}s")
    _save_signals_seen(seen)
    return {"written": written, "by_bucket": by_bucket,
            "skipped_seen": skipped_seen, "skipped_none": skipped_none,
            "inbound": inbound_n, "outbound": outbound_n}

# ---------- Apply + log ----------
def apply_action(msg, cls, folders, ext=False):
    cat = cls.get("category", "READ")
    # Never act on a classify failure — leave message untouched
    if cls.get("_error"):
        return
    # Soft-delete external ARCHIVE/READ mail (goes to Deleted Items, recoverable)
    if ext and cat in ("ARCHIVE", "READ"):
        if DRY_RUN:
            return
        try:
            msg.Delete()
        except Exception:
            pass
        return
    if DRY_RUN:
        return
    tag = CATEGORY_TAGS.get(cat)
    if tag:
        existing = [c.strip() for c in (msg.Categories or "").split(",") if c.strip()]
        if tag not in existing:
            existing.append(tag)
            msg.Categories = ", ".join(existing)
    target = folders.get(cat)
    if target:
        msg.Move(target)
    else:
        try:
            msg.Save()
        except Exception:
            pass

def log_decision(row):
    new = not LOG_PATH.exists()
    with LOG_PATH.open("a", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        if new:
            w.writerow(["timestamp", "sender", "subject", "category", "reason", "confidence"])
        w.writerow(row)

# ---------- Per-run action log (xlsx, last RUN_LOG_KEEP runs) ----------
def _rl_msg_fields(m):
    """Best-effort (sender, subject) read off an Outlook item. Call BEFORE a
    Move/Delete — post-move COM references can be flaky. Never raises."""
    s = sub = ""
    try:
        s = getattr(m, "SenderName", "") or ""
    except Exception:
        s = ""
    try:
        sub = getattr(m, "Subject", "") or ""
    except Exception:
        sub = ""
    return s, sub

def record_run_action(action, msg=None, sender="", subject="",
                      detail="", category="", phase="", confidence=""):
    """Record one action taken this run (moved / deleted / filed / signal /
    task / attachment). Reads sender/subject off `msg` when not supplied.
    Stamps the current mode (LIVE / DRY-RUN). Never raises."""
    try:
        if msg is not None and (not sender or not subject):
            s, sub = _rl_msg_fields(msg)
            sender = sender or s
            subject = subject or sub
        RUN_ACTIONS.append({
            "time":       datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "phase":      phase or "",
            "action":     action or "",
            "sender":     sender or "",
            "subject":    (subject or "")[:240],
            "detail":     detail or "",
            "category":   category or "",
            "confidence": confidence,
            "mode":       "DRY-RUN" if DRY_RUN else "LIVE",
        })
    except Exception:
        pass

def write_run_log():
    """Write this run's actions to logs/runs/run_<ts>.xlsx (Summary + Actions
    sheets) and keep only the last RUN_LOG_KEEP run files. Safe no-op if
    openpyxl is missing; never raises."""
    try:
        from openpyxl import Workbook
        from openpyxl.styles import Font, PatternFill, Alignment
    except ImportError:
        print("  [run-log] openpyxl not installed - skipping run log")
        return
    try:
        RUN_LOG_DIR.mkdir(parents=True, exist_ok=True)
        started = RUN_STARTED or datetime.now()
        stamp = started.strftime("%Y-%m-%d_%H%M%S")
        path = RUN_LOG_DIR / f"run_{stamp}.xlsx"

        hdr_font = Font(bold=True, color="FFFFFF")
        hdr_fill = PatternFill("solid", fgColor="005EB8")  # GEHC blue

        def _style_header_row(ws):
            for c in ws[ws.max_row]:
                c.font = hdr_font
                c.fill = hdr_fill
                c.alignment = Alignment(vertical="center")

        wb = Workbook()

        # --- Summary sheet ---
        ws = wb.active
        ws.title = "Summary"
        ws.append(["inbox_triage run log"])
        ws["A1"].font = Font(bold=True, size=14)
        ws.append(["Run started", started.strftime("%Y-%m-%d %H:%M:%S")])
        ws.append(["Mode", "DRY-RUN (no changes)" if DRY_RUN else "LIVE"])
        ws.append(["Total actions", len(RUN_ACTIONS)])
        ws.append([])
        ws.append(["Action", "Count"]); _style_header_row(ws)
        acounts = {}
        for r in RUN_ACTIONS:
            acounts[r["action"]] = acounts.get(r["action"], 0) + 1
        for k in sorted(acounts):
            ws.append([k, acounts[k]])
        ws.append([])
        ws.append(["By phase", "Count"]); _style_header_row(ws)
        pcounts = {}
        for r in RUN_ACTIONS:
            pcounts[r["phase"]] = pcounts.get(r["phase"], 0) + 1
        for k in sorted(pcounts):
            ws.append([k or "(none)", pcounts[k]])
        ws.column_dimensions["A"].width = 30
        ws.column_dimensions["B"].width = 42

        # --- Actions sheet (one row per action) ---
        wsa = wb.create_sheet("Actions")
        wsa.append(["Time", "Phase", "Action", "Sender", "Subject",
                    "Detail / Target", "Category", "Confidence", "Mode"])
        _style_header_row(wsa)
        for r in RUN_ACTIONS:
            wsa.append([
                r["time"], r["phase"], r["action"], r["sender"], r["subject"],
                r["detail"], r["category"], r["confidence"], r["mode"],
            ])
        widths = [20, 16, 12, 26, 52, 36, 12, 11, 9]
        for i, w in enumerate(widths, start=1):
            wsa.column_dimensions[chr(64 + i)].width = w
        wsa.freeze_panes = "A2"
        try:
            wsa.auto_filter.ref = wsa.dimensions
        except Exception:
            pass

        wb.save(path)
        wb.close()
        print(f"  [run-log] wrote {path}  ({len(RUN_ACTIONS)} action row(s))")

        # --- Rotate: keep only the last RUN_LOG_KEEP run logs ---
        runs = sorted(RUN_LOG_DIR.glob("run_*.xlsx"))
        for old in runs[:-RUN_LOG_KEEP]:
            try:
                old.unlink()
                print(f"  [run-log] pruned old log {old.name}")
            except Exception:
                pass
    except Exception as e:
        print(f"  [run-log] failed to write run log: {e}")

# ---------- Main ----------
def ollama_ready():
    try:
        r = requests.get(OLLAMA_URL.replace("/api/generate", "/api/tags"), timeout=3)
        return r.status_code == 200
    except Exception:
        return False

def ensure_ollama_running():
    """Auto-launch Ollama if not running. Returns True when ready, False on failure."""
    already = ollama_ready()
    if already and not OLLAMA_FORCE_RESTART:
        print(f"Ollama already running at {OLLAMA_URL}")
        print(f"  (assumed running with whatever env vars were set when it started)")
        return True

    if already and OLLAMA_FORCE_RESTART:
        print("Ollama running — killing for restart with desired env vars...")
        try:
            subprocess.run(["taskkill", "/IM", "ollama.exe", "/F"],
                           stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
            time.sleep(2)
        except Exception as e:
            print(f"  taskkill failed: {e}")

    print(f"Launching Ollama with OLLAMA_NUM_PARALLEL={OLLAMA_NUM_PARALLEL}, "
          f"OLLAMA_KEEP_ALIVE={OLLAMA_KEEP_ALIVE}...")
    env = os.environ.copy()
    env["OLLAMA_NUM_PARALLEL"] = str(OLLAMA_NUM_PARALLEL)
    env["OLLAMA_KEEP_ALIVE"] = OLLAMA_KEEP_ALIVE
    try:
        if os.name == "nt":
            DETACHED_PROCESS = 0x00000008
            CREATE_NEW_PROCESS_GROUP = 0x00000200
            subprocess.Popen(
                ["ollama", "serve"],
                env=env,
                creationflags=DETACHED_PROCESS | CREATE_NEW_PROCESS_GROUP,
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
            )
        else:
            subprocess.Popen(
                ["ollama", "serve"], env=env,
                stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
                start_new_session=True,
            )
    except FileNotFoundError:
        print("ERROR: `ollama` not found in PATH. Install Ollama from https://ollama.com")
        return False
    except Exception as e:
        print(f"ERROR launching Ollama: {e}")
        return False

    # Poll for readiness
    print("  waiting for Ollama to come up...")
    for i in range(30):
        time.sleep(1)
        if ollama_ready():
            print(f"  Ollama ready after {i+1}s")
            return True
    print("ERROR: Ollama did not become ready within 30s")
    return False

def build_actions_by_cat_from_store(cache, action_folder_objs, extra_folder_objs=None):
    """Build the report from LIVE folder contents (source of truth), enriched
    with cache where possible.

    Folder membership decides category — an item in @ACTION_REQUIRED is by
    definition an ACTION_REQUIRED item. Sender / subject / received come from
    the live message. Cache provides summary, due, priority, project — blank
    if no match. Cache misses still appear in the report (visibility > silence).

    Sources:
      - action_folder_objs: primary parent (0_AVS)
      - extra_folder_objs:  legacy Inbox/@... locations to also scan during
                            transition (until you delete them manually)

    Join precedence for cache enrichment: fp -> imid -> entry_id.

    Returns a dict shaped like the live actions_by_cat: cat -> [rec, ...].
    """
    # Map folder key -> (display_location, report_category).
    # @REVIEW and @DELEGATABLE are folded into ACTION_REQUIRED for the report;
    # the location column makes the routing visible.
    surface = {
        "ACTION_REQUIRED":   ("@ACTION_REQUIRED",   "ACTION_REQUIRED"),
        "OWE_REPLY":         ("@OWE_REPLY",         "OWE_REPLY"),
        "DEADLINE":          ("@DEADLINE",          "DEADLINE"),
        "FYI":               ("@FYI",               "FYI"),
        "_REVIEW":           ("@REVIEW",            "ACTION_REQUIRED"),
        "_DELEGATABLE":      ("@DELEGATABLE",       "ACTION_REQUIRED"),
        "_ACTIONS_FOR_TEAM": ("@ACTIONS_FOR_TEAM",  "ACTIONS_FOR_TEAM"),
    }

    sources = [("primary", action_folder_objs or {})]
    if extra_folder_objs:
        if isinstance(extra_folder_objs, dict):
            sources.append(("legacy", extra_folder_objs))
        else:
            for i, d in enumerate(extra_folder_objs):
                sources.append((f"extra{i}", d or {}))

    # Build cache indexes. A given cache record can be indexed under multiple keys.
    by_fp   = {}   # fingerprint -> rec
    by_imid = {}   # internet_message_id -> rec
    by_eid  = {}   # entry_id -> rec
    for eid, rec in (cache or {}).items():
        if not isinstance(rec, dict):
            continue
        cat = rec.get("category", "NONE")
        if cat in ("NONE", "", None):
            continue
        fp = rec.get("fp") or ""
        # Backfill fp for older records that have the source fields but no fp.
        if not fp:
            smtp = rec.get("sender_smtp") or ""
            subj = rec.get("subject") or ""
            rcv  = rec.get("received") or ""
            if smtp and subj and rcv:
                fp = msg_fingerprint(smtp, subj, rcv)
                rec["fp"] = fp  # persist so next save_action_cache writes it
        if fp:
            by_fp[fp] = rec
        imid = rec.get("internet_message_id") or ""
        if imid:
            by_imid[imid] = rec
        by_eid[eid] = rec

    out = {}
    seen_fp = set()             # dedup across primary + legacy
    enriched = {"fp": 0, "imid": 0, "eid": 0, "miss": 0}
    folder_hits = {}            # "primary:@ACTION_REQUIRED" -> live count

    for src_label, src_dict in sources:
        for fkey, (display_loc, report_cat) in surface.items():
            fobj = src_dict.get(fkey)
            if fobj is None:
                continue
            try:
                items = fobj.Items
            except Exception:
                continue
            live_count = 0
            try:
                for m in items:
                    live_count += 1
                    # Pull live attrs (these are the source of truth).
                    try:
                        subj = m.Subject or ""
                    except Exception:
                        subj = ""
                    try:
                        smtp = sender_email(m) or ""
                    except Exception:
                        smtp = ""
                    try:
                        sname = getattr(m, "SenderName", "") or smtp
                    except Exception:
                        sname = smtp or ""
                    try:
                        rcv_dt = _to_utc_naive(m.ReceivedTime)
                        rcv = rcv_dt.isoformat() if rcv_dt else ""
                    except Exception:
                        rcv = ""

                    # Compute fingerprint for dedup + cache join.
                    fp = ""
                    if smtp or subj:
                        try:
                            fp = msg_fingerprint(smtp, subj, rcv)
                        except Exception:
                            fp = ""

                    if fp and fp in seen_fp:
                        continue
                    if fp:
                        seen_fp.add(fp)

                    # Try to enrich from cache.
                    rec_cache = None
                    if fp and fp in by_fp:
                        rec_cache = by_fp[fp]
                        enriched["fp"] += 1
                    if rec_cache is None:
                        try:
                            live_imid = m.PropertyAccessor.GetProperty(
                                "http://schemas.microsoft.com/mapi/proptag/0x1035001F"
                            ) or ""
                        except Exception:
                            live_imid = ""
                        if live_imid and live_imid in by_imid:
                            rec_cache = by_imid[live_imid]
                            enriched["imid"] += 1
                    if rec_cache is None:
                        try:
                            live_eid = m.EntryID
                        except Exception:
                            live_eid = ""
                        if live_eid and live_eid in by_eid:
                            rec_cache = by_eid[live_eid]
                            enriched["eid"] += 1
                    if rec_cache is None:
                        enriched["miss"] += 1

                    # Age for stale flagging.
                    age = ""
                    try:
                        age = age_days(m)
                    except Exception:
                        pass

                    loc_label = (display_loc if src_label == "primary"
                                 else f"{display_loc} (legacy Inbox)")

                    row = {
                        "sender_name": sname,
                        "subject":     subj,
                        "received":    rcv,
                        "location":    loc_label,
                        "age_days":    age,
                        # cache-derived; blank if no match
                        "summary":     (rec_cache or {}).get("summary", ""),
                        "due":         (rec_cache or {}).get("due", ""),
                        "priority":    (rec_cache or {}).get("priority", "medium"),
                        "project":     (rec_cache or {}).get("project", ""),
                    }
                    # @ACTIONS_FOR_TEAM items are outbound — show To + Sent + Days-open
                    # instead of From + Received. SentOn lives on the message; recipients
                    # come from Recipients collection.
                    if report_cat == "ACTIONS_FOR_TEAM":
                        try:
                            to_l, cc_l = recipient_smtps(m)
                            row["to_recipients"] = ", ".join(to_l[:6]) + (
                                f" (+{len(to_l)-6})" if len(to_l) > 6 else "")
                        except Exception:
                            row["to_recipients"] = ""
                        try:
                            son = _to_utc_naive(m.SentOn) if hasattr(m, "SentOn") else None
                            row["sent_date"] = son.strftime("%Y-%m-%d") if son else ""
                            row["days_open"] = (datetime.now(timezone.utc) - son).days if son else ""
                        except Exception:
                            row["sent_date"] = ""
                            row["days_open"] = ""
                        # Reply-in: did anyone respond on this thread? Walk the
                        # ConversationItems and check if any newer message in the same
                        # thread is NOT from Rishi. Best-effort, fails to "" silently.
                        replied = ""
                        try:
                            conv = m.GetConversation() if hasattr(m, "GetConversation") else None
                            if conv is not None:
                                items_conv = conv.GetRootItems()
                                # Walk all items; check for any inbound newer than this sent
                                _sent_on = _to_utc_naive(m.SentOn) if hasattr(m, "SentOn") else None
                                self_smtp = (ACTION_REPORT_TO or "").lower()
                                inbound_after = False
                                def _walk(root):
                                    nonlocal inbound_after
                                    try:
                                        children = conv.GetChildren(root)
                                    except Exception:
                                        return
                                    for ch in children:
                                        try:
                                            ch_smtp = (sender_email(ch) or "").lower()
                                            ch_dt = _to_utc_naive(ch.ReceivedTime) if hasattr(ch, "ReceivedTime") else None
                                            if (ch_smtp and ch_smtp != self_smtp
                                                and _sent_on and ch_dt and ch_dt > _sent_on):
                                                inbound_after = True
                                                return
                                        except Exception:
                                            pass
                                        _walk(ch)
                                for root in items_conv:
                                    _walk(root)
                                    if inbound_after:
                                        break
                                replied = "Yes" if inbound_after else "No"
                        except Exception:
                            replied = ""
                        row["replied"] = replied
                    out.setdefault(report_cat, []).append(row)
            except Exception:
                continue
            folder_hits[f"{src_label}:{display_loc}"] = live_count

    try:
        total_out = sum(len(v) for v in out.values())
        print(f"  store-report: surfaced {total_out} item(s) from live folders  |  "
              f"cache enrichment: fp={enriched['fp']} imid={enriched['imid']} "
              f"eid={enriched['eid']} miss={enriched['miss']}  |  "
              f"folders: {folder_hits}  |  "
              f"cache: {len(by_eid)} entries (fp={len(by_fp)}, imid={len(by_imid)})")
    except Exception:
        pass

    return out


def build_report_html(actions_by_cat, total_processed, when):
    """Build an HTML email body grouping extracted actions by category."""
    def esc(s):
        return (s or "").replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")

    titles = {
        "ACTIONS_FOR_TEAM": "Actions I've Assigned to the Team",
        "ACTION_REQUIRED":  "Action Required",
        "OWE_REPLY":        "You Owe a Reply",
        "DEADLINE":         "Deadlines / Commitments",
        "FYI":              "FYI",
    }
    # ACTIONS_FOR_TEAM goes first — these are things Rishi is waiting on.
    order = ["ACTIONS_FOR_TEAM", "ACTION_REQUIRED", "OWE_REPLY", "DEADLINE", "FYI"]
    prio_order = {"high": 0, "medium": 1, "low": 2}

    html = []
    html.append(f"<p>Generated {when}. {total_processed} open action item(s) across action folders.</p>")
    for cat in order:
        items = actions_by_cat.get(cat, [])
        if not items:
            continue
        html.append(f"<h3>{titles[cat]} ({len(items)})</h3>")
        html.append("<table cellpadding='6' cellspacing='0' border='1' style='border-collapse:collapse;border:1px solid #ccc;'>")

        if cat == "ACTIONS_FOR_TEAM":
            # Outbound view: To / Sent / Days open / Replied / Subject / Action
            items.sort(key=lambda x: (-(int(x.get("days_open") or 0)),
                                       x.get("subject", "")))
            html.append("<tr style='background:#fff4e5;'>"
                        "<th>To</th><th>Sent</th><th>Days Open</th>"
                        "<th>Replied?</th><th>Subject</th><th>Action</th></tr>")
            for it in items:
                html.append(
                    "<tr>"
                    f"<td>{esc(it.get('to_recipients',''))}</td>"
                    f"<td>{esc(it.get('sent_date',''))}</td>"
                    f"<td>{esc(str(it.get('days_open','')))}</td>"
                    f"<td>{esc(it.get('replied',''))}</td>"
                    f"<td>{esc(it.get('subject','')[:120])}</td>"
                    f"<td>{esc(it.get('summary',''))}</td>"
                    "</tr>"
                )
        else:
            items.sort(key=lambda x: (prio_order.get(x.get("priority", "low"), 3),
                                       x.get("received", "")))
            html.append("<tr style='background:#f4f4f4;'>"
                        "<th>Priority</th><th>From</th><th>Subject</th>"
                        "<th>Action</th><th>Due</th><th>Location</th></tr>")
            for it in items:
                html.append(
                    "<tr>"
                    f"<td>{esc(it.get('priority',''))}</td>"
                    f"<td>{esc(it.get('sender_name',''))}</td>"
                    f"<td>{esc(it.get('subject','')[:120])}</td>"
                    f"<td>{esc(it.get('summary',''))}</td>"
                    f"<td>{esc(it.get('due',''))}</td>"
                    f"<td>{esc(it.get('location',''))}</td>"
                    "</tr>"
                )
        html.append("</table>")
    if not any(actions_by_cat.get(c) for c in order):
        html.append("<p><em>No action items found in the scanned window.</em></p>")
    return "".join(html)

def _recommendations_due():
    """True if cadence has elapsed (or RECOMMENDATIONS_FORCE)."""
    if RECOMMENDATIONS_FORCE:
        return True
    if not RECOMMENDATIONS_STATE.exists():
        return True
    try:
        last = datetime.fromisoformat(RECOMMENDATIONS_STATE.read_text(encoding="utf-8").strip())
    except Exception:
        return True
    return (datetime.now(timezone.utc) - last) >= timedelta(days=RECOMMENDATIONS_CADENCE_DAYS)

def _mark_recommendations_run():
    try:
        RECOMMENDATIONS_STATE.parent.mkdir(parents=True, exist_ok=True)
        RECOMMENDATIONS_STATE.write_text(datetime.now(timezone.utc).isoformat(), encoding="utf-8")
    except Exception as e:
        print(f"  rec state write error: {e}")

# Tokens that are noise in subjects — exclude from frequency analysis
_REC_STOP_TOKENS = {
    "re", "fw", "fwd", "the", "a", "an", "and", "or", "of", "to", "for", "in",
    "on", "at", "with", "by", "is", "are", "was", "were", "be", "been", "as",
    "from", "this", "that", "it", "i", "you", "we", "they", "he", "she", "us",
    "our", "your", "their", "my", "if", "but", "not", "no", "yes", "do", "does",
    "did", "have", "has", "had", "will", "would", "could", "should", "may",
    "automatic", "reply", "meeting", "call", "review", "update", "updates",
    "question", "questions", "hi", "hello", "thanks", "regards",
}
_REC_TOKEN_RX = re.compile(r"[a-zA-Z][a-zA-Z0-9_\-]{2,}")

def _subject_tokens(subj):
    if not subj:
        return []
    raw = _REC_TOKEN_RX.findall(subj.lower())
    return [t for t in raw if t not in _REC_STOP_TOKENS and not t.isdigit()]

def write_folder_recommendations(internal_batch, action_cache, inbox, folder_objs_aux,
                                 unmatched_archive=None):
    """Produce a markdown brief on patterns that suggest new folders / rules.
    Returns the path to the written file, or None.
    """
    if not RECOMMENDATIONS_ENABLED:
        return None
    if not _recommendations_due():
        try:
            last = RECOMMENDATIONS_STATE.read_text(encoding="utf-8").strip()
        except Exception:
            last = "(unknown)"
        print(f"  [SKIP] recommendations cadence not due. last run: {last}")
        print(f"         set RECOMMENDATIONS_FORCE=True to override.")
        return None

    # Build the set of senders we already route automatically (so we can flag
    # newcomers that are NOT yet captured by VIP / Directs / etc.).
    known_senders = set()
    try:
        for tinfo in VIP_TIERS.values():
            known_senders.update(s.lower() for s in tinfo.get("senders", set()))
    except Exception:
        pass
    known_senders.update(WHITELIST_SENDERS)
    known_senders.update(s.lower() for s in AUTO_MOVE_RULES.keys())
    known_senders.update(s.lower() for s in NEWSLETTER_SENDERS)
    if ARCHIVE_ROUTING_AVAILABLE:
        try:
            from file_to_archive import VIP_PEOPLE as _VP, DIRECT_REPORTS as _DR
            known_senders.update(s.lower() for s in _VP.keys())
            known_senders.update(s.lower() for s in _DR.keys())
        except Exception:
            pass

    # === Analysis 1: high-volume uncategorized senders ===
    sender_counts = {}
    for msg_obj, _s, _subj in internal_batch:
        addr = sender_email(msg_obj) or ""
        if not addr or addr in known_senders:
            continue
        sender_counts[addr] = sender_counts.get(addr, 0) + 1
    high_vol_uncat = sorted(
        ((s, n) for s, n in sender_counts.items() if n >= REC_MIN_SENDER_VOLUME),
        key=lambda x: -x[1],
    )

    # === Analysis 2: recurring tokens in GENERAL-tagged extracted mail ===
    # Pull from action_cache: only items with project tag GENERAL (no recognized project)
    token_counts = {}
    general_subj_examples = {}   # token -> [list of subjects]
    for eid, rec in (action_cache or {}).items():
        if not isinstance(rec, dict):
            continue
        proj = (rec.get("project") or "GENERAL").upper()
        if proj != "GENERAL":
            continue
        summary = rec.get("summary", "")
        # Try to recover subject if it leaked into summary (best-effort)
        toks = _subject_tokens(summary)
        for t in toks:
            token_counts[t] = token_counts.get(t, 0) + 1
            general_subj_examples.setdefault(t, []).append(summary[:80])
    recurring_tokens = sorted(
        ((t, n) for t, n in token_counts.items() if n >= REC_MIN_TOKEN_FREQ),
        key=lambda x: -x[1],
    )[:20]

    # === Analysis 3: @-folder sizes (split / archive recommendations) ===
    folder_sizes = []
    for fname, fobj in folder_objs_aux.items():
        try:
            count = fobj.Items.Count
        except Exception:
            count = 0
        folder_sizes.append((fname, count))
    folder_sizes.sort(key=lambda x: -x[1])
    large_folders = [(n, c) for n, c in folder_sizes if c >= REC_LARGE_FOLDER_THRESHOLD]
    empty_folders = [(n, c) for n, c in folder_sizes if c == 0]

    # === Analysis 4: archive misses (couldn't route during Phase 3) ===
    unmatched_archive = unmatched_archive or []

    # === Compose markdown ===
    now = datetime.now()
    out_path = RECOMMENDATIONS_DIR / f"folder_recommendations_{now.strftime('%Y-%m-%d')}.md"
    lines = []
    lines.append(f"# Inbox folder recommendations — {now.strftime('%Y-%m-%d %H:%M')}\n")
    lines.append(f"_Generated by inbox_triage.py based on the last week of mail._\n")

    lines.append("## 1. High-volume senders not yet categorized\n")
    lines.append(f"_Senders with >= {REC_MIN_SENDER_VOLUME} emails this window who are not in any VIP/Direct/Newsletter/auto-move list._\n")
    if not high_vol_uncat:
        lines.append("_None._\n")
    else:
        lines.append("| Count | Sender | Suggested action |")
        lines.append("|------:|--------|------------------|")
        for s, n in high_vol_uncat[:20]:
            suggestion = (
                "Add to VIP/Directs tier"
                if n >= REC_MIN_SENDER_VOLUME * 3
                else "Consider auto-move rule or sender-folder"
            )
            lines.append(f"| {n} | `{s}` | {suggestion} |")
        lines.append("")

    lines.append("## 2. Recurring topics in GENERAL-tagged mail\n")
    lines.append(f"_Subject tokens appearing in >= {REC_MIN_TOKEN_FREQ} emails the project tagger could not classify. Candidates for new PROJECT_KEYWORDS or archive sub-folders._\n")
    if not recurring_tokens:
        lines.append("_None._\n")
    else:
        lines.append("| Count | Token | Examples |")
        lines.append("|------:|-------|----------|")
        for t, n in recurring_tokens:
            examples = " · ".join((general_subj_examples.get(t) or [])[:2])
            lines.append(f"| {n} | `{t}` | {examples[:100]} |")
        lines.append("")

    lines.append("## 3. Folder activity\n")
    lines.append("_Current state of inbox @-folders._\n")
    lines.append("| Folder | Items |")
    lines.append("|--------|------:|")
    for fname, count in folder_sizes:
        lines.append(f"| {fname} | {count} |")
    lines.append("")
    if large_folders:
        lines.append(f"**Consider splitting** (>= {REC_LARGE_FOLDER_THRESHOLD} items): "
                     + ", ".join(f"`{n}` ({c})" for n, c in large_folders))
        lines.append("")
    if empty_folders:
        lines.append("**Empty folders** (consider deleting if not used): "
                     + ", ".join(f"`{n}`" for n, _ in empty_folders))
        lines.append("")

    lines.append("## 4. Archive routing misses\n")
    lines.append("_Items Phase 3 could not place (precedence rules didn't match). If a pattern recurs, add a new keyword or folder._\n")
    if not unmatched_archive:
        lines.append("_None._\n")
    else:
        # Group by sender domain
        by_domain = {}
        for sender, subj in unmatched_archive[:200]:
            dom = sender.split("@")[-1] if "@" in sender else "unknown"
            by_domain.setdefault(dom, []).append((sender, subj))
        lines.append("| Domain | Count | Sample subjects |")
        lines.append("|--------|------:|-----------------|")
        for dom, items in sorted(by_domain.items(), key=lambda x: -len(x[1]))[:15]:
            samples = " · ".join(s[:60] for _, s in items[:3])
            lines.append(f"| {dom} | {len(items)} | {samples[:120]} |")
        lines.append("")

    lines.append("## 5. Suggested actions for next week\n")
    suggestions = []
    if high_vol_uncat:
        top_sender, top_n = high_vol_uncat[0]
        suggestions.append(f"- Add `{top_sender}` ({top_n} emails) to either VIP_TIERS or DIRECT_REPORTS in `file_to_archive.py`.")
    if recurring_tokens:
        top_tok, top_n = recurring_tokens[0]
        suggestions.append(f"- Add `{top_tok.upper()}` to `PROJECT_KEYWORDS` (saw {top_n} times in unclassified mail).")
    if large_folders:
        n, c = large_folders[0]
        suggestions.append(f"- `{n}` is at {c} items. Time for a bankruptcy pass or split.")
    if not suggestions:
        suggestions.append("- No structural changes recommended this week. Current rules are coping.")
    lines.extend(suggestions)
    lines.append("")

    # Write
    try:
        RECOMMENDATIONS_DIR.mkdir(parents=True, exist_ok=True)
        out_path.write_text("\n".join(lines), encoding="utf-8")
        _mark_recommendations_run()
        return out_path
    except Exception as e:
        print(f"  recommendations write error: {e}")
        return None

def write_monthly_digest(actions_by_cat, stale_items=None):
    """#10 — append today's actions to a month-stamped markdown digest.
    Organizes as: Category > Project > Sender > items.
    Idempotent-ish: each run appends a timestamped section.
    """
    if not DIGEST_GENERATE:
        return None
    try:
        DIGEST_DIR.mkdir(parents=True, exist_ok=True)
    except Exception as e:
        print(f"  digest dir create error: {e}")
        return None
    now = datetime.now()
    path = DIGEST_DIR / f"inbox_log_{now.strftime('%Y-%m')}.md"
    titles = {
        "ACTION_REQUIRED": "Action Required",
        "OWE_REPLY":       "You Owe a Reply",
        "DEADLINE":        "Deadlines / Commitments",
        "FYI":             "FYI",
    }
    order = ["ACTION_REQUIRED", "OWE_REPLY", "DEADLINE", "FYI"]
    lines = []
    lines.append(f"\n## Run @ {now.strftime('%Y-%m-%d %H:%M')}\n")
    total = sum(len(actions_by_cat.get(c, [])) for c in order)
    lines.append(f"_{total} action item(s) extracted._\n")

    if stale_items:
        lines.append(f"### Stale (>= {STALE_DAYS_WARN}d)\n")
        for s in stale_items[:50]:
            lines.append(f"- **{s['level']}** {s['age_days']}d · {s['sender']} · {s['subject'][:90]}")
        lines.append("")

    for cat in order:
        items = actions_by_cat.get(cat, [])
        if not items:
            continue
        lines.append(f"### {titles[cat]} ({len(items)})\n")
        # Group by project, then sender
        by_proj = {}
        for it in items:
            by_proj.setdefault(it.get("project", "GENERAL"), []).append(it)
        for proj in sorted(by_proj.keys()):
            lines.append(f"#### {proj}\n")
            by_sender = {}
            for it in by_proj[proj]:
                by_sender.setdefault(it.get("sender_name", "(unknown)"), []).append(it)
            for snd in sorted(by_sender.keys()):
                lines.append(f"**{snd}**")
                for it in by_sender[snd]:
                    flags = []
                    if it.get("reply_in"):       flags.append("REPLY-IN")
                    if it.get("delegatable"):    flags.append("DELEGATABLE")
                    if it.get("stale"):          flags.append(it["stale"].strip("[]"))
                    if it.get("confidence", 1) < CONFIDENCE_REVIEW_THRESHOLD:
                        flags.append(f"LOW-CONF={it['confidence']:.2f}")
                    flag_str = " · ".join(flags)
                    flag_str = f"  *[{flag_str}]*" if flag_str else ""
                    due = f"  (due: {it['due']})" if it.get("due") else ""
                    lines.append(f"- {it.get('summary','')}{due}{flag_str}")
                    lines.append(f"  - Subject: {it.get('subject','')[:120]}")
                lines.append("")
        lines.append("")
    body = "\n".join(lines) + "\n"
    try:
        with path.open("a", encoding="utf-8") as f:
            f.write(body)
        print(f"  digest appended: {path}")
        return path
    except Exception as e:
        print(f"  digest write error: {e}")
        return None

def send_report(outlook, body_html):
    mail = outlook.CreateItem(0)  # 0 = MailItem
    mail.To = ACTION_REPORT_TO
    mail.Subject = f"{ACTION_REPORT_SUBJECT} — {datetime.now().strftime('%Y-%m-%d %H:%M')}"
    mail.HTMLBody = body_html
    if SEND_REPORT:
        mail.Send()
        return "sent"
    else:
        mail.Save()
        return "saved as draft"

def print_actions_summary():
    mode = "DRY-RUN (no changes)" if DRY_RUN else "LIVE (will modify mailbox)"
    print("=" * 78)
    print(f"  inbox_triage.py — {mode}")
    print("=" * 78)
    print(f"  Window:               last {SINCE_HOURS} hours (~{SINCE_HOURS//24} days)")
    print(f"  Internal domains:     {', '.join(sorted(INTERNAL_DOMAINS))}")
    print(f"  Whitelisted senders:  {len(WHITELIST_SENDERS)} ({', '.join(sorted(WHITELIST_SENDERS)) or 'none'})")
    print(f"  Auto-move rules:      {len(AUTO_MOVE_RULES)} sender(s), cap MAX_MOVES={MAX_MOVES}")
    for s, p in AUTO_MOVE_RULES.items():
        print(f"      {s}  ->  {'/'.join(p)}")
    print(f"  Parallel LLM workers: {PARALLEL_LLM}")
    print(f"  Models:               triage={TRIAGE_MODEL} (two-pass={TWO_PASS_ENABLED}), deep={DEEP_MODEL}")
    print(f"  Save attachments:     {SAVE_ATTACHMENTS}  ({ATTACHMENT_DIR})")
    print(f"  Action report:        {ACTION_REPORT_ENABLED}  (to={ACTION_REPORT_TO}, "
          f"{'send' if SEND_REPORT else 'draft'})")
    # Productivity-pack toggles
    vip1 = len(VIP_TIERS["tier1_above"]["senders"])
    vip2 = len(VIP_TIERS["tier2_avs_elt"]["senders"])
    vip3 = len(VIP_TIERS["tier3_directs"]["senders"])
    print(f"  VIP tiers:            EXEC={vip1}, ELT={vip2}, DIRECT={vip3}  -> {VIP_FOLDER}")
    print(f"  Project keywords:     {len(PROJECT_KEYWORDS)} tags ({', '.join(sorted(PROJECT_KEYWORDS.keys()))})")
    print(f"  Confidence review:    < {CONFIDENCE_REVIEW_THRESHOLD} -> {REVIEW_FOLDER}")
    print(f"  Stale thresholds:     STALE>={STALE_DAYS_WARN}d, CRITICAL>={STALE_DAYS_CRITICAL}d")
    print(f"  Customer domains:     {len(CUSTOMER_DOMAINS)} ({', '.join(sorted(CUSTOMER_DOMAINS))}) -> {CUSTOMER_FOLDER}")
    print(f"  Newsletter senders:   {len(NEWSLETTER_SENDERS)}  -> {NEWSLETTER_FOLDER}")
    print(f"  DEADLINE auto-task:   {DEADLINE_AUTO_TASK}")
    print(f"  Monthly digest:       {DIGEST_GENERATE}  ({DIGEST_DIR})")
    print(f"  Attach manifest:      {ATTACHMENT_MANIFEST}")
    print(f"  REPLY-IN detect:      {REPLY_IN_DETECT}  (Sent lookback={SENT_LOOKBACK_DAYS}d)")
    print(f"  Delegate phrases:     {len(DELEGATE_PHRASES)}  -> {DELEGATE_FOLDER}")
    print(f"  Sent-ask tracker:     {SENT_ACTIONS_ENABLED}  (subject ~ {SENT_ACTIONS_SUBJECT_RX} -> {ACTIONS_FOR_TEAM_FOLDER})")
    print(f"  Archive Phase 3:      {ARCHIVE_PHASE_ENABLED}  "
          f"(min_age={ARCHIVE_MIN_AGE_DAYS}d, cap={ARCHIVE_MAX_MOVES_PER_RUN}, "
          f"{'DRY-RUN' if ARCHIVE_PHASE_DRY_RUN else 'LIVE'}, "
          f"import_ok={ARCHIVE_ROUTING_AVAILABLE})")
    print(f"  Folder recommender:   in separate script (recommend_folders.py); run weekly")
    print()
    print("  Actions this run will take (in order):")
    print(f"    Phase 0B - Scan Sent Items, move asks (subject starts with 'Action Needed', 'Action Requested', 'Help Needed', or 'Please Review') -> {ACTIONS_FOR_TEAM_FOLDER}")
    print("    Phase 0  - Download non-inline attachments + write manifest CSV")
    print("    Phase 1A - Soft-delete meeting responses (accept/decline/tentative)")
    print("    Phase 1B - Remove meeting cancellations from calendar + soft-delete notice")
    print("    Phase 1C - Per message: auto-move (rules) -> VIP tier -> whitelist -> Teams-del")
    print("              -> NEWSLETTER -> CUSTOMER-domain keep -> external-del -> internal-keep")
    print("    Phase 2  - Internal mail logged as KEEP")
    print("    Phase 2.1- Stale scan of @ACTION_REQUIRED (>=3d=STALE, >=7d=CRITICAL)")
    if ACTION_REPORT_ENABLED:
        if TWO_PASS_ENABLED:
            print("    Phase 2.3- Fast triage classifier (1B model) -> only ACTION/DEADLINE/OWE")
            print("              candidates go to deep extraction; FYI/NONE get triage-stubs")
        print("    Phase 2.5- Deep extract: cat + summary + due + priority + project + ")
        print("              confidence + delegatable; route LOW-CONF -> @REVIEW, ")
        print("              DELEGATABLE -> @DELEGATABLE, DEADLINE -> Outlook task")
        if SIGNALS_ENABLED:
            if SIGNALS_TWO_PASS:
                model_desc = f"two-pass: classify={SIGNALS_CLASSIFY_MODEL}, deep={SIGNALS_MODEL}"
            else:
                model_desc = f"single-pass: {SIGNALS_MODEL or MODEL}"
            print(f"    Phase 2.6- Capture exec-summary + perf-review signals (9 buckets, rich schema)")
            print(f"              inbound + Sent Items -> {SIGNALS_FILE.name}")
            print(f"              {model_desc}  ·  parallel={SIGNALS_PARALLEL}  ·  sent cap={SIGNALS_SENT_MAX_ITEMS}")
            print(f"              consume via: monthly_summary.py / perf_review.py / personal_review.py")
        print("    Phase 2.7- Append monthly markdown digest + send HTML action report")
        emits = []
        if AUTO_EMIT_MONTHLY_SUMMARY: emits.append("monthly_summary")
        if AUTO_EMIT_PERF_REVIEW:     emits.append("perf_review (all-directs)")
        if AUTO_EMIT_PERSONAL_REVIEW: emits.append("personal_review")
        if emits:
            print(f"    Phase 2.8- Auto-emit rollups: {', '.join(emits)}  "
                  f"(window={AUTO_EMIT_WINDOW_DAYS}d)")
        else:
            print(f"    Phase 2.8- Auto-emit rollups: OFF (toggle AUTO_EMIT_* in config)")
    if ARCHIVE_PHASE_ENABLED:
        ar_state = "DRY-RUN" if ARCHIVE_PHASE_DRY_RUN else "LIVE"
        print(f"    Phase 3  - File items from {ARCHIVE_SOURCE_FOLDERS} into 0_AVS")
        print(f"              using routing in file_to_archive.py  "
              f"(min_age={ARCHIVE_MIN_AGE_DAYS}d, {ar_state}, cap {ARCHIVE_MAX_MOVES_PER_RUN}/run)")
        print(f"              Drag items into @TO_FILE when you want them archived; "
              f"nothing else is auto-archived.")
    print("    [weekly folder-recommendation analysis is now a separate script:")
    print("                 python recommend_folders.py ]")
    print()
    print("  Markdown rollups (consume summary_signals.jsonl, no Outlook needed):")
    print(f"    monthly_summary.py    -> exec-summary brief for any date range -> {DIGEST_DIR.name}\\monthly_summary_*.md")
    print( "                            python monthly_summary.py --last 30d")
    print( "                            python monthly_summary.py --month 2026-04 --docx")
    print(f"    perf_review.py        -> per-direct-report evidence for reviews   -> {DIGEST_DIR.name}\\perf_review_*.md")
    print( "                            python perf_review.py --all-directs --year 2026")
    print( "                            python perf_review.py --person \"Erik Steen\" --quarter 2026-Q1")
    print(f"    personal_review.py    -> your correspondence with Jyoti (or ELT)  -> {DIGEST_DIR.name}\\personal_review_*.md")
    print( "                            python personal_review.py --year 2026")
    print( "                            python personal_review.py --year 2026 --with-all-elt --docx")
    print(f"    backfill_signals.py   -> one-time bootstrap from existing @-folders -> {SIGNALS_FILE.name}")
    print( "                            python backfill_signals.py --days 90 --include-sent")
    print("=" * 78)
    print()

def _parse_args():
    """CLI flags to override the scan window without editing config."""
    import argparse
    ap = argparse.ArgumentParser(
        description="Daily inbox triage. Default = full window (SINCE_HOURS in config).",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""\
Common runs:
  python inbox_triage.py                    # default full scan (90d window)
  python inbox_triage.py --days 7           # quick scan: only last 7 days
  python inbox_triage.py --fresh            # full scan + ignore processed_ids cache
  python inbox_triage.py --days 1 --fresh   # re-process last 24h from scratch
""",
    )
    g = ap.add_mutually_exclusive_group()
    g.add_argument("--days", type=int,
                   help="Override scan window to N days (e.g. --days 7 for weekly)")
    g.add_argument("--hours", type=int,
                   help="Override scan window to N hours (fine-grained)")
    ap.add_argument("--fresh", action="store_true",
                    help="Ignore processed_ids.json — re-classify items even if seen before. "
                         "Does NOT clear action_cache.json (keeps LLM results).")
    ap.add_argument("--clear-cache", action="store_true",
                    help="Also clear action_cache.json before run. Forces re-LLM-extraction.")
    ap.add_argument("--menu", nargs="?", const="triage", default=None,
                    choices=["triage", "fast", "full"],
                    help="Interactive menu. 'triage' (default landing) = tier picker; "
                         "'fast' = top 6 tasks; 'full' = all utilities. "
                         "'--menu' alone = triage.")
    ap.add_argument("--mode", choices=["clean", "route", "analyze", "all"], default=None,
                    help="Triage level (each does more than the last). "
                         "'clean'   = Clean (clear clutter; no LLM). "
                         "'route'   = Deep Clean (Clean + sort into @-folders; no LLM). "
                         "'analyze' = Analyze (Deep Clean + LLM extract + digest; Ollama). "
                         "'all'     = Full Run (Analyze + signals + rollups + archive).")
    return ap.parse_args()


def _prompt(label, default=None):
    """input() with optional default shown.
    If default is provided, empty input returns the default.
    If no default is given, the function re-prompts until the user enters
    a non-empty value (forces an explicit selection — no Enter-to-default)."""
    suffix = f" [{default}]" if default else ""
    while True:
        try:
            v = input(f"  {label}{suffix}: ").strip()
        except KeyboardInterrupt:
            print("\n  aborted.")
            sys.exit(0)
        if v:
            return v
        if default:
            return default
        print("  selection required — please enter a choice.")


def _menu_window_pick():
    """Sub-menu: pick the scan window for inbox_triage.py.
    Returns (hours_or_None, fresh_flag)."""
    print()
    print("  -- Scan window --")
    print("    1. Quick      — last 7 days (incremental)")
    print("    2. Full       — last 90 days (default)")
    print("    3. Fresh full — last 90 days, re-classify everything")
    print("    4. Custom     — enter N days")
    print("    b. back")
    while True:
        choice = _prompt("pick [1-4 / b]")
        if choice == "1":
            return (7 * 24, False)
        if choice == "2":
            return (None, False)
        if choice == "3":
            return (None, True)
        if choice == "4":
            try:
                n = int(_prompt("days", "7"))
                return (n * 24, False)
            except Exception:
                print("  invalid input — try again")
                continue
        if choice.lower() == "b":
            return ("back", False)
        print("  invalid choice — pick 1/2/3/4/b")


def _menu_mode_pick():
    """Sub-menu: pick the cumulative phase tier for the triage run.
    Returns one of: 'clean' | 'route' | 'analyze' | 'all' | 'back'."""
    print()
    print("  -- Triage level (each does more than the last) --")
    print("    1. Clean       — clear clutter (meetings, Teams, OOO)        (no LLM)")
    print("    2. Deep Clean  — Clean + sort remaining mail into @-folders  (no LLM)")
    print("    3. Analyze     — Deep Clean + LLM action extract + digest    (Ollama)")
    print("    4. Full Run    — Analyze + signals + rollups + archive       (Ollama)")
    print("    b. back")
    while True:
        choice = _prompt("pick [1-4 / b]").lower()
        if choice == "1":
            return "clean"
        if choice == "2":
            return "route"
        if choice == "3":
            return "analyze"
        if choice == "4":
            return "all"
        if choice == "b":
            return "back"
        print("  invalid choice — pick 1/2/3/4/b")


def _menu_triage_compose():
    """Custom triage composer: scope + window + dry-run.
    Returns a settings dict or None (user backed out)."""
    mode = _menu_mode_pick()
    if mode == "back":
        return None
    hrs, fresh = _menu_window_pick()
    if hrs == "back":
        return None
    # Dry-run only meaningful for ALL (Phase 3 archive runs in that mode).
    dry = False
    if mode == "all":
        ans = _prompt("ARCHIVE_PHASE dry-run preview? [y/N]", "n").lower()
        dry = ans.startswith("y")
    return {"hours": hrs, "fresh": fresh, "dry_archive": dry, "mode": mode}


def _run_external_script(script_name, extra_args=None):
    """Launch one of the sibling scripts as a subprocess (live, blocking)."""
    import sys
    here = Path(__file__).resolve().parent
    target = here / script_name
    if not target.exists():
        print(f"  ERROR: {target} not found")
        return
    cmd = [sys.executable, str(target)] + (extra_args or [])
    print(f"\n  launching: {' '.join(cmd)}\n")
    try:
        subprocess.run(cmd, check=False)
    except Exception as e:
        print(f"  launch error: {e}")


def _menu_triage_default():
    """Default landing menu — top-level cumulative tier picker for daily triage.
    Plain-language labels. Press 'M' to switch to the full utilities menu, 'q'
    to quit. Returns a settings dict, '__FULL__', or sys.exits on q."""
    while True:
        print()
        print("=" * 70)
        print("  INBOX TRIAGE — pick a level (each does more than the last)")
        print("=" * 70)
        print("  1. Clean       — clear clutter (meetings, Teams, OOO)        (no LLM, ~30s)")
        print("  2. Deep Clean  — Clean + sort remaining mail into @-folders  (no LLM, ~1m)")
        print("  3. Analyze     — Deep Clean + LLM action extract + digest    (Ollama, ~5m)")
        print("  4. Full Run    — Analyze + signals + rollups + archive       (Ollama, ~10m)")
        print("  " + "-" * 66)
        print("  5. Actions for Team — refresh delegation tracker (xlsx)      (Ollama)")
        print()
        print("  M. utilities (custom tier, monthly summary, perf review, archive setup, ...)")
        print("  q. quit")
        print()
        c = _prompt("pick [1-5 / M / q]").lower()
        if c == "q":
            print("  quitting.")
            sys.exit(0)
        if c == "m":
            return "__FULL__"
        if c == "1":
            return {"hours": None, "fresh": False, "dry_archive": False, "mode": "clean"}
        if c == "2":
            return {"hours": None, "fresh": False, "dry_archive": False, "mode": "route"}
        if c == "3":
            return {"hours": None, "fresh": False, "dry_archive": False, "mode": "analyze"}
        if c == "4":
            return {"hours": None, "fresh": False, "dry_archive": False, "mode": "all"}
        if c == "5":
            try:
                import importlib
                import action_required_tracker as art
                importlib.reload(art)   # pick up edits without restarting
                art.main()
            except SystemExit:
                pass   # art.main() may sys.exit on connection failure
            except Exception as e:
                print(f"  Actions-for-Team tracker error: {e}")
            print()
            print("  (returning to menu — pick again or 'q' to quit)")
            continue
        print("  invalid choice — pick 1/2/3/4/5/M/q")


def _menu_main_fast():
    """Compact menu — the 6 things Rishi runs most. Press 'M' to switch to the
    full utilities menu. Returns either a settings dict (caller runs triage) or
    None (handled here — caller should exit cleanly)."""
    year = str(datetime.now().year)
    while True:
        print()
        print("=" * 60)
        print("  EMAIL AUTOMATION — fast menu")
        print("=" * 60)
        print("  1. Run triage now (default 90d window)")
        print("  2. Quick triage (7d incremental)")
        print(f"  3. Generate monthly summary (last 30d)  -> {DIGEST_DIR.name}\\")
        print(f"  4. Generate personal review (Jyoti, {year})  -> {DIGEST_DIR.name}\\")
        print(f"  5. Generate perf review (all directs, {year})  -> {DIGEST_DIR.name}\\")
        print( "  6. Open digests folder")
        print()
        print("  M. show full menu (archive utils, backfill, recommender, ...)")
        print("  q. quit")
        print()
        c = _prompt("pick [1-6 / M / q]").lower()
        if c == "q":
            print("  quitting.")
            sys.exit(0)
        if c == "m":
            return "__FULL__"
        if c == "1":
            return {"hours": None, "fresh": False, "dry_archive": False}
        if c == "2":
            return {"hours": 7 * 24, "fresh": False, "dry_archive": False}
        if c == "3":
            _run_external_script("monthly_summary.py", ["--last", "30d"])
            continue
        if c == "4":
            _run_external_script("personal_review.py", ["--year", year])
            continue
        if c == "5":
            _run_external_script("perf_review.py", ["--all-directs", "--year", year])
            continue
        if c == "6":
            try:
                subprocess.Popen(["explorer", str(DIGEST_DIR)])
                print(f"  opened {DIGEST_DIR}")
            except Exception as e:
                print(f"  could not open folder: {e}")
            continue
        print("  invalid choice — pick 1-6 / M / q")


def _menu_main():
    """Top-level interactive menu. Drills into the chosen action.
    Returns (action_dict_or_None) — if dict, main() should run with those settings.
    """
    while True:
        print()
        print("=" * 60)
        print("  EMAIL AUTOMATION — main menu")
        print("=" * 60)
        print("  -- Triage --")
        print("  1. Run daily inbox triage (this script)")
        print()
        print("  -- ON-DEMAND TASKS --")
        print("  2. Generate monthly summary (date range)")
        print("       -> monthly_summary.py")
        print("  3. Generate personal review (Jyoti / ELT)")
        print("       -> personal_review.py")
        print("  4. Generate perf review for direct reports")
        print("       -> perf_review.py")
        print("  5. Backfill signals from existing @-folders (one-time bootstrap)")
        print("       -> backfill_signals.py")
        print("  6. Setup / re-verify archive folder structure")
        print("       -> setup_archive_folders.py")
        print("  7. Archive aged @-folder items (standalone, no LLM)")
        print("       -> file_to_archive.py")
        print("  8. Weekly folder-structure recommendations")
        print("       -> recommend_folders.py")
        print("  9. Dump current archive tree to text file")
        print("       -> list_archive_folders.py")
        print(" 10. Suggest new routing rules (learning loop)")
        print("       -> suggest_rules.py")
        print()
        print("  F. switch to fast menu")
        print("  q. quit without doing anything")
        print()
        top = _prompt("pick [1-10 / F / q]")
        tl = top.lower()
        if tl == "q":
            print("  quitting.")
            sys.exit(0)
        if tl == "f":
            return "__FAST__"
        year = str(datetime.now().year)
        if top == "1":
            # Drill into triage options — cumulative tier express paths + custom
            print()
            print("  -- Daily inbox triage (each level does more than the last, all 90d) --")
            print("    1. Clean       — clear clutter (meetings, Teams, OOO)        (no LLM)")
            print("    2. Deep Clean  — Clean + sort remaining mail into @-folders  (no LLM)")
            print("    3. Analyze     — Deep Clean + LLM action extract + digest    (Ollama)")
            print("    4. Full Run    — Analyze + signals + rollups + archive       (Ollama)")
            print("    5. Custom (pick tier, window, dry-run)")
            print("    b. back")
            sub = _prompt("pick [1-5 / b]")
            if sub.lower() == "b":
                continue
            if sub == "1":
                return {"hours": None, "fresh": False, "dry_archive": False, "mode": "clean"}
            if sub == "2":
                return {"hours": None, "fresh": False, "dry_archive": False, "mode": "route"}
            if sub == "3":
                return {"hours": None, "fresh": False, "dry_archive": False, "mode": "analyze"}
            if sub == "4":
                return {"hours": None, "fresh": False, "dry_archive": False, "mode": "all"}
            if sub == "5":
                composed = _menu_triage_compose()
                if composed is None:
                    continue
                return composed
            print("  invalid choice")
            continue
        if top == "2":
            print()
            print("  -- Monthly summary --")
            print("    1. Last 30 days")
            print("    2. Last 7 days")
            print("    3. This month")
            print("    4. Custom (YYYY-MM)")
            print("    b. back")
            sub = _prompt("pick [1-4 / b]")
            if sub.lower() == "b": continue
            if sub == "1":
                _run_external_script("monthly_summary.py", ["--last", "30d"])
            elif sub == "2":
                _run_external_script("monthly_summary.py", ["--last", "7d"])
            elif sub == "3":
                ym = datetime.now().strftime("%Y-%m")
                _run_external_script("monthly_summary.py", ["--month", ym])
            elif sub == "4":
                ym = _prompt("YYYY-MM", datetime.now().strftime("%Y-%m"))
                _run_external_script("monthly_summary.py", ["--month", ym])
            continue
        if top == "3":
            print()
            print("  -- Personal review --")
            print(f"    1. Jyoti, year {year}")
            print(f"    2. Jyoti, current quarter")
            print(f"    3. All ELT, year {year}")
            print( "    4. Custom focus email (year)")
            print( "    b. back")
            sub = _prompt("pick [1-4 / b]")
            if sub.lower() == "b": continue
            if sub == "1":
                _run_external_script("personal_review.py", ["--year", year])
            elif sub == "2":
                q = (datetime.now().month - 1) // 3 + 1
                _run_external_script("personal_review.py", ["--quarter", f"{year}-Q{q}"])
            elif sub == "3":
                _run_external_script("personal_review.py", ["--year", year, "--with-all-elt"])
            elif sub == "4":
                em = _prompt("focus email (SMTP)", "jyoti.gera@gehealthcare.com")
                _run_external_script("personal_review.py", ["--year", year, "--with", em])
            continue
        if top == "4":
            print()
            print("  -- Perf review --")
            print(f"    1. All directs, year {year}")
            print(f"    2. All directs, current quarter")
            print( "    3. One direct, year")
            print( "    b. back")
            sub = _prompt("pick [1-3 / b]")
            if sub.lower() == "b": continue
            if sub == "1":
                _run_external_script("perf_review.py", ["--all-directs", "--year", year])
            elif sub == "2":
                q = (datetime.now().month - 1) // 3 + 1
                _run_external_script("perf_review.py", ["--all-directs", "--quarter", f"{year}-Q{q}"])
            elif sub == "3":
                name = _prompt('full name (e.g. "Erik Steen")', "Erik Steen")
                _run_external_script("perf_review.py", ["--person", name, "--year", year])
            continue
        if top == "5":
            print()
            print("  -- Backfill signals --")
            print("    1. Last 90 days, inbound only (~15-20 min)")
            print("    2. Last 90 days, inbound + Sent (~30-40 min) — recommended for first run")
            print("    3. Custom days")
            print("    4. Dry-run preview")
            print("    b. back")
            sub = _prompt("pick [1-4 / b]")
            if sub.lower() == "b": continue
            if sub == "1":
                _run_external_script("backfill_signals.py", ["--days", "90"])
            elif sub == "2":
                _run_external_script("backfill_signals.py", ["--days", "90", "--include-sent"])
            elif sub == "3":
                d = _prompt("days", "30")
                _run_external_script("backfill_signals.py", ["--days", d, "--include-sent"])
            elif sub == "4":
                _run_external_script("backfill_signals.py", ["--days", "90", "--dry-run"])
            continue
        if top == "6":
            _run_external_script("setup_archive_folders.py")
            continue
        if top == "7":
            print()
            print("  -- Standalone archive routing --")
            print("    1. Dry-run preview")
            print("    2. Live (actually move)")
            print("    b. back")
            sub = _prompt("pick [1-2 / b]")
            if sub.lower() == "b":
                continue
            if sub == "1":
                _run_external_script("file_to_archive.py", ["--dry-run"])
            elif sub == "2":
                _run_external_script("file_to_archive.py")
            continue
        if top == "8":
            print()
            print("  -- Folder-structure recommendations --")
            print("    1. Run if cadence due (default 7d)")
            print("    2. Force run now (ignore cadence)")
            print("    b. back")
            sub = _prompt("pick [1-2 / b]")
            if sub.lower() == "b":
                continue
            if sub == "1":
                _run_external_script("recommend_folders.py")
            elif sub == "2":
                _run_external_script("recommend_folders.py", ["--force"])
            continue
        if top == "9":
            _run_external_script("list_archive_folders.py")
            continue
        if top == "10":
            print()
            print("  -- Suggest new routing rules (learning loop) --")
            print("    1. Last 7 days  (default)")
            print("    2. Last 30 days")
            print("    3. All time")
            print("    4. Custom days")
            print("    b. back")
            sub = _prompt("pick [1-4 / b]")
            if sub.lower() == "b":
                continue
            if sub == "1":
                _run_external_script("suggest_rules.py", ["--days", "7"])
            elif sub == "2":
                _run_external_script("suggest_rules.py", ["--days", "30"])
            elif sub == "3":
                _run_external_script("suggest_rules.py", ["--days", "0"])
            elif sub == "4":
                d = _prompt("days", "14")
                _run_external_script("suggest_rules.py", ["--days", d])
            continue
        print("  invalid choice — pick 1-10 / F / q")




def main():
    global SINCE_HOURS, ARCHIVE_PHASE_DRY_RUN, MENU_MODE, RUN_STARTED
    args = _parse_args()
    # Stamp the run + reset the in-memory action log (written out at run end)
    RUN_STARTED = datetime.now()
    RUN_ACTIONS.clear()
    ROUTED_THIS_RUN.clear()
    # Resolve scan window from CLI flags / interactive menu
    fresh = bool(args.fresh)
    # If no explicit execution flags were passed, force the menu so the script
    # never auto-runs without an interactive selection. Any of these flags
    # counts as "the user told me what to do, skip the menu":
    #   --hours / --days / --mode / --fresh / --clear-cache
    _explicit_cli = any([
        args.hours is not None,
        args.days is not None,
        args.mode is not None,
        args.fresh,
        args.clear_cache,
    ])
    if args.menu is None and not _explicit_cli:
        args.menu = "triage"
        print("(no flags — defaulting to interactive menu; pass --mode/--days/--hours to skip)")
    if args.menu:
        # Three-tier menu navigation:
        #   'triage' = default tier picker (Clean/Route/Analyze/ALL/Custom + M -> full)
        #   'fast'   = top-6 tasks shortcut (M -> full)
        #   'full'   = all utilities (F -> fast)
        level = args.menu
        sel = None
        while True:
            if level == "triage":
                sel = _menu_triage_default()
                if sel == "__FULL__":
                    level = "full"; continue
            elif level == "fast":
                sel = _menu_main_fast()
                if sel == "__FULL__":
                    level = "full"; continue
            else:
                sel = _menu_main()
                if sel == "__FAST__":
                    level = "fast"; continue
            break
        if isinstance(sel, dict):
            if sel.get("hours") is not None:
                SINCE_HOURS = sel["hours"]
            fresh = fresh or sel.get("fresh", False)
            if sel.get("dry_archive"):
                ARCHIVE_PHASE_DRY_RUN = True
                print("MENU: ARCHIVE_PHASE_DRY_RUN forced to True for this run.")
            if sel.get("mode"):
                MENU_MODE = sel["mode"]
        else:
            print("MENU: nothing to run — exiting.")
            return
    elif args.hours is not None:
        SINCE_HOURS = max(1, args.hours)
    elif args.days is not None:
        SINCE_HOURS = max(1, args.days * 24)
    # CLI --mode overrides any default (and applies when no menu was shown)
    if args.mode:
        MENU_MODE = args.mode
    _tier_desc = {
        "clean":   "Clean (clear clutter; no LLM)",
        "route":   "Deep Clean (Clean + sort remaining mail into @-folders; no LLM)",
        "analyze": "Analyze (Deep Clean + LLM action extract + digest)",
        "all":     "Full Run (Analyze + signals + rollups + archive)",
    }
    print(f"MODE: '{MENU_MODE}' tier — {_tier_desc.get(MENU_MODE, MENU_MODE)}.")
    # Apply fresh-scan effect: skip the processed_ids load by clearing the file
    if fresh:
        try:
            PROCESSED_FILE.unlink(missing_ok=True)
            print(f"FRESH MODE: cleared {PROCESSED_FILE} — all in-window mail will be re-classified.")
        except Exception as e:
            print(f"FRESH MODE: could not clear {PROCESSED_FILE}: {e}")
    if args.clear_cache:
        try:
            CACHE_FILE.unlink(missing_ok=True)
            print(f"CLEAR-CACHE: removed {CACHE_FILE} — LLM extraction will re-run on all items.")
        except Exception as e:
            print(f"CLEAR-CACHE: could not clear {CACHE_FILE}: {e}")
    print(f"Scan window: SINCE_HOURS={SINCE_HOURS} (~{SINCE_HOURS//24}d) | fresh={fresh} | clear_cache={args.clear_cache}")
    print()

    print_actions_summary()
    load_context()
    # Ollama setup — only needed for tiers that use the LLM (Analyze, Full Run).
    # Clean and Deep Clean skip this entirely so they run even if Ollama is down.
    if ACTION_REPORT_ENABLED and _mode_at_least("analyze"):
        if OLLAMA_AUTO_START:
            if not ensure_ollama_running():
                print("Aborting: Ollama unavailable. "
                      "Set ACTION_REPORT_ENABLED=False, or pick Clean / Deep Clean "
                      "(neither needs Ollama).")
                return
        elif not ollama_ready():
            print("ERROR: Ollama not reachable at", OLLAMA_URL)
            print("Start it, or pick Clean / Deep Clean (neither needs Ollama).")
            return
    elif ACTION_REPORT_ENABLED:
        print(f"Tier '{MENU_MODE}' doesn't need LLM — skipping Ollama startup.")
    outlook, ns, inbox = connect_outlook()

    # Diagnostic: list current Inbox subfolders
    print("Current Inbox subfolders:")
    try:
        names = [f.Name for f in inbox.Folders]
        if names:
            for n in sorted(names):
                print(f"    - {n}")
        else:
            print("    (none)")
    except Exception as e:
        print(f"    could not list: {e}")

    # Pre-create action folders early (independent of whether any internal mail exists)
    # Resolve where the @-folders live. Default 0_AVS in Online Archive; fall
    # back to Inbox if the path can't be resolved.
    at_folders_root = inbox
    at_folders_label = "Inbox (fallback)"
    if AT_FOLDERS_PARENT_PATH:
        resolved = resolve_folder_path(ns, AT_FOLDERS_PARENT_PATH)
        if resolved is not None:
            at_folders_root = resolved
            at_folders_label = "/".join(AT_FOLDERS_PARENT_PATH)
        else:
            print(f"WARNING: AT_FOLDERS_PARENT_PATH not resolvable "
                  f"({'/'.join(AT_FOLDERS_PARENT_PATH)}); falling back to Inbox.")

    phase_banner("SETUP", f"Ensure @-folders exist under {at_folders_label}",
                 f"{len([v for v in ACTION_FOLDERS.values() if v])} folder(s)")
    folder_objs_aux = {}     # keyed by folder NAME (e.g. "@VIP" -> Folder)
    for cat, fname in ACTION_FOLDERS.items():
        if fname:
            try:
                f = ensure_folder(at_folders_root, fname)
                if f is not None:
                    folder_objs_aux[fname] = f
            except Exception as fe:
                print(f"  could not ensure folder '{fname}': {fe}")
    # Post-check: re-enumerate subfolders of the chosen parent
    print(f"Verifying @-folders are visible under {at_folders_label}:")
    try:
        existing_names = { (f.Name or "").lower() for f in at_folders_root.Folders }
    except Exception as e:
        existing_names = set()
        print(f"  could not enumerate subfolders: {e}")
    for cat, fname in ACTION_FOLDERS.items():
        if not fname:
            continue
        status = "OK   " if fname.lower() in existing_names else "MISS "
        print(f"  [{status}] {fname}")
    missing = [n for n in (v for v in ACTION_FOLDERS.values() if v) if n.lower() not in existing_names]
    if missing:
        print(f"  WARN: {len(missing)} folder(s) missing after pre-create: {missing}")
        print(f"        retrying once...")
        for fname in missing:
            try:
                ensure_folder(at_folders_root, fname)
            except Exception as fe:
                print(f"  retry failed for '{fname}': {fe}")
    phase_summary("SETUP", f"{len(folder_objs_aux)} folder(s) ready under {at_folders_label}")

    # Pre-flight: resolve auto-move destination folders
    move_targets = {}  # sender_email -> Folder
    for sender, path_parts in AUTO_MOVE_RULES.items():
        f = resolve_folder_path(ns, path_parts)
        if f is None:
            print(f"WARNING: cannot resolve {'/'.join(path_parts)} for {sender} — moves skipped.")
            # Diagnostic: list top-level stores/folders so user can pick the right name
            try:
                print("  Available top-level stores/folders:")
                for tlf in ns.Folders:
                    print(f"    - {tlf.Name}")
            except Exception as de:
                print(f"  could not list top-level folders: {de}")
        else:
            print(f"Move target resolved: {sender} -> {'/'.join(path_parts)}")
            move_targets[sender.lower()] = f
    folders = {cat: ensure_folder(inbox, name) for cat, name in CATEGORY_FOLDERS.items()}
    msgs, mtg_resps, mtg_cancels = recent_messages(inbox, SINCE_HOURS, UNREAD_ONLY)
    print(f"Processing {len(msgs)} messages + {len(mtg_resps)} meeting responses "
          f"+ {len(mtg_cancels)} meeting cancellations (DRY_RUN={DRY_RUN})")

    # Auto-delete meeting responses (accept / decline / tentative)
    mtg_deleted = 0
    if _mode_at_least("clean"):
        phase_banner("1A", "Soft-delete meeting responses", f"{len(mtg_resps)} item(s)")
        for r in mtg_resps:
            try:
                subj = (getattr(r, "Subject", "") or "")[:70]
                if is_whitelisted(r):
                    print(f"[MTG-RESP] [SKIP-WHITELIST] {subj}")
                    continue
                mc = getattr(r, "MessageClass", "") or ""
                kind = mc.split(".")[-1]
                print(f"[MTG-{kind:<4}] [DEL] {subj}")
                if not DRY_RUN:
                    record_run_action("deleted", msg=r,
                                      detail="Deleted Items (meeting response)",
                                      category="MTG-RESP", phase="1A")
                    r.Delete()
                mtg_deleted += 1
            except Exception as e:
                print(f"  meeting-resp delete error: {e}")
        phase_summary("1A", f"deleted {mtg_deleted} meeting response(s)")
    else:
        print(f"[1A skipped — MENU_MODE={MENU_MODE}]")

    # Auto-process meeting cancellations: remove from calendar + delete notice
    mtg_canceled = 0
    if _mode_at_least("clean"):
        phase_banner("1B", "Process meeting cancellations", f"{len(mtg_cancels)} item(s)")
        for c in mtg_cancels:
            try:
                subj = (getattr(c, "Subject", "") or "")[:70]
                if is_whitelisted(c):
                    print(f"[MTG-CXL ] [SKIP-WHITELIST] {subj}")
                    continue
                print(f"[MTG-CXL ] [DEL] {subj}")
                if not DRY_RUN:
                    try:
                        appt = c.GetAssociatedAppointment(True)
                        if appt is not None:
                            appt.Delete()
                    except Exception as ae:
                        print(f"  appointment remove error: {ae}")
                    record_run_action("deleted", msg=c,
                                      detail="Deleted Items + removed from calendar (meeting cancellation)",
                                      category="MTG-CXL", phase="1B")
                    c.Delete()
                mtg_canceled += 1
            except Exception as e:
                print(f"  meeting-cancel error: {e}")
        phase_summary("1B", f"processed {mtg_canceled} meeting cancellation(s)")
    else:
        print(f"[1B skipped — MENU_MODE={MENU_MODE}]")

    # --- Phase 1Z: Safe deletes (no classifier needed) -------------------
    # Pre-1C pass that drops Teams "sent a message" notifications and
    # auto-replies / OOO purely by subject. Zero false-positive risk so it
    # runs in Clean tier. The same subject checks remain in 1C as defense-
    # in-depth (no-op once 1Z has filtered them out of `msgs`).
    teams_pre_deleted = 0
    autoreply_deleted = 0
    if _mode_at_least("clean"):
        phase_banner("1Z", "Safe deletes (Teams + auto-replies/OOO)",
                     f"{len(msgs)} item(s) to scan")
        survivors = []
        for msg in msgs:
            try:
                subj = (getattr(msg, "Subject", "") or "")
                subj_lc = subj.lower().strip()
                # Never delete a whitelisted sender even if subject matches.
                if is_whitelisted(msg):
                    survivors.append(msg)
                    continue
                # Teams notification ("X sent a message in Channel/Chat...")
                if "sent a message" in subj_lc:
                    teams_pre_deleted += 1
                    print(f"[TEAMS   ] [DEL] {subj[:70]}")
                    log_decision([
                        datetime.now().isoformat(),
                        sender_email(msg) or "", subj, "TEAMS-DEL",
                        "teams notification auto-delete (Clean tier)", 1.0,
                    ])
                    record_run_action("deleted", sender=sender_email(msg) or "", subject=subj,
                                      detail="Deleted Items (Teams notification)",
                                      category="TEAMS-DEL", phase="1Z")
                    if not DRY_RUN:
                        try:
                            msg.Delete()
                        except Exception as de:
                            print(f"  delete error: {de}")
                    continue
                # Auto-reply / OOO
                if (subj_lc.startswith("automatic reply:")
                        or subj_lc.startswith("auto-reply:")
                        or subj_lc.startswith("out of office")
                        or subj_lc.startswith("out of the office")):
                    autoreply_deleted += 1
                    print(f"[AUTORPLY] [DEL] {subj[:70]}")
                    log_decision([
                        datetime.now().isoformat(),
                        sender_email(msg) or "", subj, "AUTORPLY-DEL",
                        "auto-reply / OOO auto-delete (Clean tier)", 1.0,
                    ])
                    record_run_action("deleted", sender=sender_email(msg) or "", subject=subj,
                                      detail="Deleted Items (auto-reply / OOO)",
                                      category="AUTORPLY-DEL", phase="1Z")
                    if not DRY_RUN:
                        try:
                            msg.Delete()
                        except Exception as de:
                            print(f"  delete error: {de}")
                    continue
                survivors.append(msg)
            except Exception as e:
                print(f"  safe-delete error: {e}")
                survivors.append(msg)
        msgs = survivors
        phase_summary("1Z",
                      f"deleted {teams_pre_deleted} Teams + {autoreply_deleted} auto-reply/OOO  "
                      f"|  {len(msgs)} message(s) remain")
    else:
        print(f"[1Z skipped — MENU_MODE={MENU_MODE}]")

    external_count = 0
    external_domains = {}
    deleted_count = 0
    category_counts = {}
    category_counts_ext = {}
    error_count = 0
    attachments_saved = 0
    att_stats = {}
    moves_done = 0

    # #13 Build Sent-folder ConversationID index for REPLY-IN detection
    # PRE is only needed for Phase 1C — skip when running clean-only.
    if REPLY_IN_DETECT and _mode_at_least("route"):
        phase_banner("PRE", "Build Sent-folder index", f"lookback {SENT_LOOKBACK_DAYS}d")
        sent_conv_index = build_sent_conv_index(ns, SENT_LOOKBACK_DAYS)
        phase_summary("PRE", f"indexed {len(sent_conv_index)} conversation thread(s)")
    else:
        sent_conv_index = {}

    # #16 Scan Sent Items for outbound asks ("Actions" / "Help" / "Request" in subject)
    # and move them into @ACTIONS_FOR_TEAM in Inbox so you have a single tracker
    # of things you've asked your team to do.
    if SENT_ACTIONS_ENABLED and _mode_at_least("clean"):
        phase_banner("0B", "Scan Sent for team asks",
                     f"subject ~ 'Action Needed|Action Requested|Help Needed|Please Review' (RE/FW ok) | "
                     f"lookback {SENT_ACTIONS_LOOKBACK_DAYS}d")
        afot_folder = folder_objs_aux.get(ACTIONS_FOR_TEAM_FOLDER)
        if afot_folder is None:
            phase_step(f"target folder {ACTIONS_FOR_TEAM_FOLDER} not available — skipping")
            sent_moved = 0
        else:
            sent_moved = scan_sent_for_actions(ns, afot_folder, SENT_ACTIONS_LOOKBACK_DAYS)
        phase_summary("0B", f"moved {sent_moved} sent message(s) to {ACTIONS_FOR_TEAM_FOLDER}")

        # #16c — Sync xlsx tracker with current @ACTIONS_FOR_TEAM contents.
        # Catches items moved manually + reconciles filed items to Status=FILED.
        appended, marked = sync_actions_for_team_to_xlsx(folder_objs_aux)
        phase_summary("0B", f"xlsx sync: appended={appended}, marked FILED={marked}")

    # --- Phase 0: Download attachments from ALL in-window messages FIRST ---
    # (Before any deletions so external attachments aren't lost.)
    if SAVE_ATTACHMENTS and _mode_at_least("clean"):
        phase_banner("0", "Download attachments", f"{len(msgs)} messages to scan")
        try:
            ATTACHMENT_DIR.mkdir(parents=True, exist_ok=True)
            test_file = ATTACHMENT_DIR / ".write_test"
            test_file.write_text("ok")
            test_file.unlink()
            phase_step(f"attachment folder OK: {ATTACHMENT_DIR}")
        except Exception as e:
            phase_step(f"WARNING: cannot write to {ATTACHMENT_DIR}: {e}  — attachments will be skipped.")
        phase_step(f"manifest CSV: {ATTACHMENT_MANIFEST}")
        for i, msg in enumerate(msgs, 1):
            try:
                n = save_attachments(msg, debug=False, stats=att_stats)
                if n:
                    attachments_saved += n
                    subj = (getattr(msg, "Subject", "") or "")[:60]
                    print(f"    [{i:>4}/{len(msgs)}] [+{n} att] {subj}")
            except Exception as e:
                print(f"    att phase error: {e}")
        phase_summary("0", f"saved {attachments_saved} attachment(s)  |  stats={att_stats}")

    # --- Tier stop: CLEAN ---------------------------------------------------
    if MENU_MODE == "clean":
        print(f"\n[CLEAN tier complete] phases 0B/0/1A/1B done — stopping before Routing.")
        return

    # --- Phase 1C: Per-message routing (VIP / whitelist / Teams / newsletter / customer / external / internal) ---
    phase_banner("1C", "Per-message routing", f"{len(msgs)} mail item(s)")
    # Sort by sender so per-sender groups are visible in console
    try:
        msgs = sorted(msgs, key=lambda m: (sender_email(m), getattr(m, "Subject", "") or ""))
    except Exception as e:
        print(f"  sender-sort warning: {e}")
    internal_batch = []  # tuples (msg, sender, subject) for LLM
    teams_deleted = 0
    last_sender_seen = None
    processed_ids = load_processed_ids()
    initial_processed = len(processed_ids)
    skipped_already = 0
    print(f"\nProcessed-ids file has {initial_processed} entries — will skip those.")
    for msg in msgs:
        try:
            # Skip if previously processed
            entry_id = None
            try:
                entry_id = msg.EntryID
            except Exception:
                entry_id = None
            if entry_id and entry_id in processed_ids:
                skipped_already += 1
                continue
            sender  = msg.SenderName or "(unknown)"
            subject = msg.Subject or "(no subject)"
            s_email = sender_email(msg)

            # Per-sender section header
            if s_email != last_sender_seen:
                print(f"\n--- Sender: {sender} <{s_email or 'unknown'}> ---")
                last_sender_seen = s_email

            # Auto-move rules: runs before whitelist (move is safe / non-destructive)
            if s_email in move_targets:
                target_folder = move_targets[s_email]
                target_path = "/".join(AUTO_MOVE_RULES[s_email])
                if moves_done >= MAX_MOVES:
                    print(f"[MOVE-CAP] [SKIP] {subject[:70]}  (MAX_MOVES={MAX_MOVES} reached)")
                    continue
                if DRY_RUN:
                    print(f"[MOVE-DRY] {subject[:70]} -> {target_path}")
                else:
                    try:
                        msg.Move(target_folder)
                        print(f"[MOVE    ] {subject[:70]} -> {target_path}")
                    except Exception as me:
                        print(f"  move error: {me}")
                        continue
                moves_done += 1
                record_run_action("moved", sender=sender, subject=subject,
                                  detail=f"-> {target_path}", category="AUTO-MOVE",
                                  phase="1C")
                ROUTED_THIS_RUN.add(id(msg))
                if entry_id:
                    processed_ids.add(entry_id)
                continue

            # #1 VIP tier override (above whitelist): keep + tag, route to @VIP folder.
            tier_key, tier_label = vip_tier_of(msg)
            if tier_key:
                vip_target = folder_objs_aux.get(VIP_FOLDER)
                if vip_target is not None and not DRY_RUN:
                    try:
                        msg.Move(vip_target)
                        print(f"[VIP-{tier_label:<4}] [MOVE] {subject[:65]}")
                        record_run_action("moved", sender=sender, subject=subject,
                                          detail=f"-> {VIP_FOLDER} ({tier_label})",
                                          category="VIP", phase="1C")
                        ROUTED_THIS_RUN.add(id(msg))   # don't re-route in Phase 2.5
                    except Exception as me:
                        print(f"  vip-move error: {me} — leaving in inbox")
                        print(f"[VIP-{tier_label:<4}] [KEEP] {subject[:65]}")
                else:
                    print(f"[VIP-{tier_label:<4}] [KEEP] {subject[:65]}")
                # Add to internal_batch so the LLM still extracts actions
                internal_batch.append((msg, sender, subject))
                if entry_id:
                    processed_ids.add(entry_id)
                continue

            # Whitelisted senders are never touched — leave in inbox
            if is_whitelisted(msg):
                print(f"[KEEP    ] [WHITELIST] {subject[:70]}")
                if entry_id:
                    processed_ids.add(entry_id)
                continue

            # Teams "sent a message" notification — auto-delete
            if "sent a message" in subject.lower():
                teams_deleted += 1
                print(f"[TEAMS   ] [DEL] {subject[:70]}")
                log_decision([
                    datetime.now().isoformat(),
                    sender, subject, "TEAMS-DEL", "teams notification auto-delete", 1.0,
                ])
                record_run_action("deleted", sender=sender, subject=subject,
                                  detail="Deleted Items (Teams notification)",
                                  category="TEAMS-DEL", phase="1C")
                if not DRY_RUN:
                    try:
                        msg.Delete()
                    except Exception as de:
                        print(f"  delete error: {de}")
                if entry_id:
                    processed_ids.add(entry_id)
                continue

            # OOO / auto-reply — Outlook's "Automatic reply:" prefix. Pure noise.
            subj_lc = subject.lower().strip()
            if subj_lc.startswith("automatic reply:") or subj_lc.startswith("auto-reply:") \
               or subj_lc.startswith("out of office") or subj_lc.startswith("out of the office"):
                print(f"[AUTORPLY] [DEL] {subject[:70]}")
                log_decision([
                    datetime.now().isoformat(),
                    sender, subject, "AUTORPLY-DEL", "auto-reply / OOO auto-delete", 1.0,
                ])
                record_run_action("deleted", sender=sender, subject=subject,
                                  detail="Deleted Items (auto-reply / OOO)",
                                  category="AUTORPLY-DEL", phase="1C")
                if not DRY_RUN:
                    try:
                        msg.Delete()
                    except Exception as de:
                        print(f"  delete error: {de}")
                if entry_id:
                    processed_ids.add(entry_id)
                continue

            # #15 Newsletter routing — move to @NEWSLETTERS, skip everything else
            if is_newsletter(msg):
                target = folder_objs_aux.get(NEWSLETTER_FOLDER)
                if target is not None and not DRY_RUN:
                    try:
                        msg.Move(target)
                        print(f"[NEWS    ] [MOVE] {subject[:65]}")
                        record_run_action("moved", sender=sender, subject=subject,
                                          detail=f"-> {NEWSLETTER_FOLDER}",
                                          category="NEWSLETTER", phase="1C")
                        ROUTED_THIS_RUN.add(id(msg))
                    except Exception as me:
                        print(f"  newsletter-move error: {me}")
                else:
                    print(f"[NEWS    ] [TAG ] {subject[:65]}")
                if entry_id:
                    processed_ids.add(entry_id)
                continue

            # #6 Customer-domain carve-out — never auto-delete, route to @CUSTOMER
            if is_customer_domain(msg):
                target = folder_objs_aux.get(CUSTOMER_FOLDER)
                if target is not None and not DRY_RUN:
                    try:
                        msg.Move(target)
                        print(f"[CUST    ] [MOVE] {sender_domain(msg):<22} | {subject[:55]}")
                        record_run_action("moved", sender=sender, subject=subject,
                                          detail=f"-> {CUSTOMER_FOLDER}",
                                          category="CUSTOMER", phase="1C")
                        ROUTED_THIS_RUN.add(id(msg))   # don't re-route in Phase 2.5
                    except Exception as me:
                        print(f"  customer-move error: {me}")
                else:
                    print(f"[CUST    ] [KEEP] {sender_domain(msg):<22} | {subject[:55]}")
                # Customer messages also need action extraction
                internal_batch.append((msg, sender, subject))
                if entry_id:
                    processed_ids.add(entry_id)
                continue

            ext = is_external(msg)
            if ext:
                external_count += 1
                d = sender_domain(msg)
                external_domains[d] = external_domains.get(d, 0) + 1
                deleted_count += 1
                print(f"[EXT-DEL ] {subject[:70]}")
                log_decision([
                    datetime.now().isoformat(),
                    sender, subject, "EXT-DEL", "external auto-delete", 1.0,
                ])
                record_run_action("deleted", sender=sender, subject=subject,
                                  detail="Deleted Items (external auto-delete)",
                                  category="EXT-DEL", phase="1C")
                if not DRY_RUN:
                    try:
                        msg.Delete()
                    except Exception as de:
                        print(f"  delete error: {de}")
            else:
                internal_batch.append((msg, sender, subject))
            # Mark as processed (works for any branch except early-skip above)
            if entry_id:
                processed_ids.add(entry_id)
        except Exception as e:
            print(f"Error on '{getattr(msg, 'Subject', '?')}': {e}")

    phase_summary("1C",
                  f"externals deleted={deleted_count}, Teams deleted={teams_deleted}, "
                  f"moves={moves_done}, internal kept={len(internal_batch)}, "
                  f"already-processed skipped={skipped_already}")

    # --- Phase 2: Internals are left in inbox ---
    phase_banner("2", "Log internal mail as KEEP", f"{len(internal_batch)} message(s)")
    total_int = len(internal_batch)
    for _msg, sender, subject in internal_batch:
        log_decision([
            datetime.now().isoformat(),
            sender, subject, "KEEP", "internal, kept in inbox", 1.0,
        ])
        print(f"[KEEP    ] [INT] {subject[:70]}")
        category_counts["KEEP"] = category_counts.get("KEEP", 0) + 1

    phase_summary("2", f"logged {len(internal_batch)} internal message(s) as KEEP")

    # --- Tier stop: ROUTE ---------------------------------------------------
    if MENU_MODE == "route":
        print(f"\n[ROUTE tier complete] phases 0B/0/1A/1B + PRE/1C/2 done — "
              f"stopping before Analyze (2.x/3).")
        return

    # --- Phase 2.1: Stale escalation scan of @ACTION_REQUIRED ---
    phase_banner("2.1", "Stale scan of @ACTION_REQUIRED",
                 f"thresholds: STALE>={STALE_DAYS_WARN}d, CRITICAL>={STALE_DAYS_CRITICAL}d")
    stale_items = []         # [{subject, sender, age_days, level, msg}, ...]
    try:
        ar_folder = folder_objs_aux.get(ACTION_FOLDERS["ACTION_REQUIRED"])
        if ar_folder is not None:
            scanned = 0
            tagged = 0
            for am in ar_folder.Items:
                scanned += 1
                if scanned > 2000:
                    break
                try:
                    ad = age_days(am)
                except Exception:
                    continue
                lvl = stale_prefix(ad)
                if not lvl:
                    continue
                try:
                    cur_subj = (am.Subject or "")
                    s_addr = sender_email(am) or ""
                except Exception:
                    cur_subj = ""
                    s_addr = ""
                # Apply tag in subject only if not already there
                if lvl not in cur_subj:
                    new_subj = f"{lvl} {cur_subj}".strip()
                    try:
                        if not DRY_RUN:
                            am.Subject = new_subj
                            am.Save()
                        tagged += 1
                    except Exception as se:
                        print(f"  stale-tag error: {se}")
                stale_items.append({
                    "subject": cur_subj, "sender": s_addr,
                    "age_days": ad, "level": lvl, "msg": am,
                })
            if stale_items:
                stale_items.sort(key=lambda x: (-x["age_days"]))
                phase_step(f"{len(stale_items)} item(s) past stale threshold (tagged {tagged}):")
                for s in stale_items[:20]:
                    print(f"    {s['level']:<11} {s['age_days']:>3}d  {s['sender']:<40}  {s['subject'][:55]}")
            else:
                phase_step("no stale items in @ACTION_REQUIRED")
        else:
            phase_step("@ACTION_REQUIRED folder not available — skipping stale scan")
    except Exception as e:
        phase_step(f"stale scan error: {e}")
    phase_summary("2.1", f"{len(stale_items)} stale item(s) flagged")

    # --- Phase 2.5: Extract actions for report ---
    phase_banner("2.5", "LLM action extraction",
                 f"two-pass={TWO_PASS_ENABLED}, deep_model={DEEP_MODEL}")
    actions_by_cat = {}
    thread_extras = {}
    if ACTION_REPORT_ENABLED and internal_batch:
        # Thread dedup
        if THREAD_DEDUP_ENABLED:
            before = len(internal_batch)
            internal_batch, thread_extras = dedup_by_thread(internal_batch)
            after = len(internal_batch)
            extras_count = sum(len(v) for v in thread_extras.values())
            print(f"\nThread dedup: {before} messages -> {after} unique threads "
                  f"({extras_count} thread-extras will follow the winner's category)")
            total_int = after

        # TEST MODE: restrict extraction to selected senders
        if TEST_ONLY_SENDERS:
            patterns = [p.strip().lower() for p in TEST_ONLY_SENDERS if p.strip()]
            before_test = len(internal_batch)
            filtered = []
            for tup in internal_batch:
                msg_obj, _s, _subj = tup
                s_addr = (sender_email(msg_obj) or "").lower()
                if any(p in s_addr for p in patterns):
                    filtered.append(tup)
            internal_batch = filtered
            total_int = len(internal_batch)
            print(f"\n*** TEST MODE *** restricting to senders matching: {patterns}")
            print(f"  filtered: {before_test} -> {total_int} email(s)")
            if total_int == 0:
                print("  no matches — skipping extraction. Clear TEST_ONLY_SENDERS to run normally.")

        # Cache lookup — EntryID first, then Internet-Message-ID, then content
        # fingerprint. EntryID changes when Outlook moves an item, so fingerprint
        # fallback prevents re-LLM'ing the same message after a folder move.
        cache = load_action_cache()
        cache_by_fp   = {}
        cache_by_imid = {}
        for _eid, _rec in cache.items():
            if not isinstance(_rec, dict):
                continue
            _fp = _rec.get("fp") or ""
            if _fp:
                cache_by_fp[_fp] = _rec
            _imid = _rec.get("internet_message_id") or ""
            if _imid:
                cache_by_imid[_imid] = _rec
        to_extract = []                 # (msg, sender, subject)
        cached_results = []             # (sender, subject, msg, action_dict)
        hits_eid = hits_imid = hits_fp = 0
        for msg_obj, sender, subject in internal_batch:
            entry_id = None
            try:
                entry_id = msg_obj.EntryID
            except Exception:
                entry_id = None
            hit = None
            if entry_id and entry_id in cache:
                hit = cache[entry_id]; hits_eid += 1
            if hit is None:
                try:
                    imid = getattr(msg_obj, "InternetMessageID", "") or ""
                except Exception:
                    imid = ""
                if imid and imid in cache_by_imid:
                    hit = cache_by_imid[imid]; hits_imid += 1
            if hit is None:
                try:
                    fp = _msg_fingerprint_from_outlook(msg_obj)
                except Exception:
                    fp = ""
                if fp and fp in cache_by_fp:
                    hit = cache_by_fp[fp]; hits_fp += 1
            if hit is not None:
                cached_results.append((sender, subject, msg_obj, hit))
            else:
                to_extract.append((msg_obj, sender, subject))
        print(f"Cache: {len(cached_results)} hits "
              f"(eid={hits_eid}, imid={hits_imid}, fp={hits_fp}), "
              f"{len(to_extract)} to extract from LLM")
        # Reset progress total to just the LLM work
        total_int = len(to_extract)

        # --- Phase 2.3 — #5 TWO-PASS TRIAGE ---
        # Fast 1B-model first pass to filter NONE/FYI before invoking the deep model.
        # Items classified as FYI/NONE skip deep extraction and get a stub record.
        triage_stubs = []   # (sender, subject, msg_obj, action_dict)
        if TWO_PASS_ENABLED and to_extract:
            phase_banner("2.3", "Fast triage (1st pass)",
                         f"{len(to_extract)} candidates  |  model={TRIAGE_MODEL}")
            triage_t0 = time.time()
            # Build (subj, body) bundles (body capped tight for speed)
            bundles_for_triage = []
            for msg_obj, _s, _subj in to_extract:
                try:
                    body = msg_obj.Body or ""
                except Exception:
                    body = ""
                bundles_for_triage.append((_subj, body))
            # Split into chunks and run them in parallel
            CHUNK = TRIAGE_CHUNK_SIZE
            chunks = [bundles_for_triage[i:i+CHUNK] for i in range(0, len(bundles_for_triage), CHUNK)]
            total_chunks = len(chunks)
            triage_cats = [None] * len(bundles_for_triage)   # preserve order
            done_chunks = [0]
            triage_progress_lock = threading.Lock()

            def _do_chunk(idx_chunk):
                idx, chunk_items = idx_chunk
                cats_chunk = triage_batch(chunk_items)
                with triage_progress_lock:
                    done_chunks[0] += 1
                    print(f"  triage chunk {done_chunks[0]:>3}/{total_chunks}: "
                          f"classified {len(cats_chunk):>2}  (idx {idx*CHUNK+1}-{idx*CHUNK+len(chunk_items)})")
                return (idx, cats_chunk)

            with ThreadPoolExecutor(max_workers=TRIAGE_PARALLEL_WORKERS) as ex:
                for idx, cats_chunk in ex.map(_do_chunk, list(enumerate(chunks))):
                    start = idx * CHUNK
                    for j, c in enumerate(cats_chunk):
                        triage_cats[start + j] = c
            # Replace any None (shouldn't happen but be defensive) with ACTION_REQUIRED
            triage_cats = [c if c is not None else "ACTION_REQUIRED" for c in triage_cats]
            # Partition: keep escalated for deep, stub the rest
            deep_set = []
            for (msg_obj, _s, _subj), c in zip(to_extract, triage_cats):
                if c in TRIAGE_ESCALATE_CATS:
                    deep_set.append((msg_obj, _s, _subj))
                else:
                    triage_stubs.append((_s, _subj, msg_obj, _sanitize({
                        "category": c,
                        "summary": "(triage-stub) " + (_subj[:60] if _subj else ""),
                        "due": "",
                        "priority": "low",
                        "project": match_project_tag(_subj, "", None),
                        "confidence": 0.85,       # high enough to bypass @REVIEW routing
                        "delegatable": False,
                    })))
            triage_dt = time.time() - triage_t0
            to_extract = deep_set
            total_int = len(to_extract)
            phase_summary("2.3", f"triage done in {triage_dt:.1f}s  |  "
                                 f"deep={len(deep_set)}, stub={len(triage_stubs)}, "
                                 f"saved ~{len(triage_stubs)} deep calls")

        print(f"\nExtracting action items from {total_int} internal messages "
              f"using {PARALLEL_LLM} parallel workers...")
        print(f"  Model:        {MODEL}")
        print(f"  Ollama URL:   {OLLAMA_URL}")
        print(f"  Body chars:   {ACTION_BODY_CHARS} per email")
        print(f"  Context size: {len(CONTEXT_CACHE)} chars (loaded from CONTEXT.md)")
        print(f"  Cache file:   {CACHE_FILE} ({len(cache)} entries)")
        print(f"  Report to:    {ACTION_REPORT_TO} ({'send' if SEND_REPORT else 'draft'})")
        print(f"  Action folders enabled: "
              f"{[k for k,v in ACTION_FOLDERS.items() if v]}")
        print(f"  Start time:   {datetime.now().strftime('%H:%M:%S')}")
        print(f"  NOTE: moves to action folders happen AFTER all extractions complete.")
        print(f"  TIP:  if ETA is high, restart Ollama with OLLAMA_NUM_PARALLEL={PARALLEL_LLM} "
              f"(see start_ollama.bat).")
        print()
        progress_lock = threading.Lock()
        progress_counter = [0]
        senders_done = [0]
        total_senders = [0]   # set once groups are built
        start_t = time.time()

        def _extract_one(item):
            msg_obj, _sender, _subject = item
            body = ""
            try:
                body = msg_obj.Body or ""
            except Exception:
                body = ""
            try:
                a = extract_actions(_sender, _subject, body)
                a["_error"] = False
            except Exception as ce:
                a = {"category": "NONE", "summary": f"err: {ce}", "due": "", "priority": "low",
                     "_error": True}
            with progress_lock:
                progress_counter[0] += 1
                done = progress_counter[0]
                elapsed = time.time() - start_t
                eta = (total_int - done) * (elapsed / done) if done > 0 else 0
                print(f"  [{done:>3}/{total_int}] [{a.get('category','?'):<15}] "
                      f"ETA={eta:5.0f}s | {_subject[:55]}")
            return (_sender, _subject, msg_obj, a)

        def _extract_group(group):
            """Run one batched LLM call for a sender group, yield per-msg results."""
            s_email, items = group
            with progress_lock:
                print(f"  [SENDER START] {s_email}  ({len(items)} email{'s' if len(items)!=1 else ''})")
            grp_t0 = time.time()
            bundles = []
            for msg_obj, _sender, _subject in items:
                try:
                    body = msg_obj.Body or ""
                except Exception:
                    body = ""
                bundles.append((_subject, body))
            err_msg = ""
            try:
                results = extract_actions_batch(s_email, bundles)
                err_flag = False
            except Exception as ce:
                err_msg = f"{type(ce).__name__}: {ce}"
                results = [{"category": "NONE", "summary": f"err: {ce}",
                            "due": "", "priority": "low"} for _ in items]
                err_flag = True
            # All items in a batch complete at the same moment (single LLM call),
            # so bump the global counter once and assemble per-email lines together.
            with progress_lock:
                progress_counter[0] += len(items)
                done = progress_counter[0]
                elapsed = time.time() - start_t
                eta = (total_int - done) * (elapsed / done) if done > 0 else 0

            out_rows = []
            cat_tally = {}
            buffered_lines = []
            for idx, ((msg_obj, _sender, _subject), a) in enumerate(zip(items, results)):
                a["_error"] = err_flag or a.get("_error", False)
                cat = a.get("category", "?")
                cat_tally[cat] = cat_tally.get(cat, 0) + 1
                pos = done - len(items) + idx + 1
                buffered_lines.append(
                    f"    [{pos:>3}/{total_int}] [{cat:<15}] {_subject[:55]}"
                )
                out_rows.append((_sender, _subject, msg_obj, a))

            # Per-sender block: header + email lines printed atomically so output
            # for one sender never interleaves with another's.
            grp_dt = time.time() - grp_t0
            per_email = grp_dt / max(len(items), 1)
            stat_cats = ("ACTION_REQUIRED", "DEADLINE", "NONE", "OWE_REPLY")
            tally_str = " ".join(f"{k}={cat_tally.get(k, 0)}" for k in stat_cats)
            status = "ERR" if err_flag else "DONE"
            with progress_lock:
                senders_done[0] += 1
                sd = senders_done[0]
                ts = total_senders[0] or 1
                emails_remaining = max(total_int - done, 0)
                senders_remaining = max(ts - sd, 0)
                print(f"  [SENDER {status}] {s_email}  "
                      f"({len(items)} email{'s' if len(items)!=1 else ''} in {grp_dt:5.1f}s, "
                      f"{per_email:.1f}s/email, ETA={eta:.0f}s)  -> {tally_str}")
                if err_flag and err_msg:
                    print(f"    !! ERROR: {err_msg}")
                for line in buffered_lines:
                    print(line)
                print(f"  [PROGRESS]  senders: {sd}/{ts} done ({senders_remaining} left)  ·  "
                      f"emails: {done}/{total_int} done ({emails_remaining} left)")
            return out_rows

        # Pre-create / resolve action folders under at_folders_root (0_AVS by default,
        # Inbox as fallback if AT_FOLDERS_PARENT_PATH didn't resolve). Routing in
        # _apply_rows uses this dict, so action moves now land under 0_AVS.
        action_folder_objs = {}
        for cat, fname in ACTION_FOLDERS.items():
            if fname:
                try:
                    action_folder_objs[cat] = ensure_folder(at_folders_root, fname)
                except Exception as fe:
                    print(f"  could not ensure folder '{fname}': {fe}")

        moved_to_action = {}

        def _apply_rows(rows, label=""):
            """Aggregate rows into actions_by_cat and move msgs to action folders.
            Runs in main thread (Outlook COM is happiest there). Prints a one-line
            summary per sender batch.

            Routing precedence:
              1. confidence < CONFIDENCE_REVIEW_THRESHOLD  -> @REVIEW
              2. delegatable                              -> @DELEGATABLE
              3. category folder                          -> @ACTION_REQUIRED etc.
            """
            if not rows:
                return
            local_moved = {}        # for the tally print line
            tasks_created = 0
            review_folder = action_folder_objs.get("_REVIEW")
            deleg_folder  = action_folder_objs.get("_DELEGATABLE")
            override_count = {"DEADLINE": 0, "ACTION_REQUIRED": 0}
            for sender, subject, msg_obj, a in rows:
                cat = a.get("category", "NONE")
                # Pull body once (cheap on already-loaded msgs)
                try:
                    body = msg_obj.Body or ""
                except Exception:
                    body = ""
                # Post-LLM override: bump category when question / deadline signals
                # are present (DEADLINE > ACTION_REQUIRED > LLM result)
                new_cat, reason = detect_category_overrides(subject, body, cat)
                if new_cat != cat and reason:
                    override_count[new_cat] = override_count.get(new_cat, 0) + 1
                    a["category"] = new_cat
                    cat = new_cat
                if cat == "NONE":
                    # Route to @NONE bucket so inbox top-level stays clean.
                    if ROUTE_NONE_TO_FOLDER:
                        none_target = action_folder_objs.get("_NONE")
                        if id(msg_obj) in ROUTED_THIS_RUN:
                            # Already routed earlier this run (e.g., VIP/CUSTOMER in 1C).
                            # Don't move again — log the skip for the run report.
                            record_run_action("skip-duplicate-route",
                                              sender=sender, subject=subject,
                                              detail="already routed in Phase 1C — not re-routing to @NONE",
                                              category="NONE", phase="2.5 Route")
                        elif none_target is not None and not DRY_RUN:
                            try:
                                msg_obj.Move(none_target)
                                local_moved["_NONE"] = local_moved.get("_NONE", 0) + 1
                                moved_to_action["_NONE"] = moved_to_action.get("_NONE", 0) + 1
                                record_run_action("moved", sender=sender, subject=subject,
                                                  detail="-> @NONE", category="NONE",
                                                  phase="2.5 Route")
                                ROUTED_THIS_RUN.add(id(msg_obj))
                            except Exception as me:
                                print(f"  none-move error: {me}")
                    continue
                # #2 Project tag: prefer LLM, fall back to regex
                proj = match_project_tag(subject, body, a.get("project"))
                # #14 Delegate: prefer LLM, fall back to regex
                deleg = bool(a.get("delegatable")) or is_delegate_able(body)
                # #3 Confidence
                conf = float(a.get("confidence", 0.0))
                # #13 REPLY-IN — has Rishi replied on this thread before?
                conv_id_str = ""
                try:
                    conv_id_str = getattr(msg_obj, "ConversationID", "") or ""
                except Exception:
                    conv_id_str = ""
                reply_in = bool(conv_id_str and conv_id_str in sent_conv_index)
                # Age (for stale flag in record)
                ad = age_days(msg_obj)
                stale = stale_prefix(ad)

                received_str = ""
                try:
                    received_str = _to_utc_naive(msg_obj.ReceivedTime).isoformat()
                except Exception:
                    pass
                # Decide target folder FIRST so we can stamp it into the record
                override = None
                if conf < CONFIDENCE_REVIEW_THRESHOLD and review_folder is not None:
                    target = review_folder
                    override = "_REVIEW"
                elif deleg and deleg_folder is not None:
                    target = deleg_folder
                    override = "_DELEGATABLE"
                else:
                    target = action_folder_objs.get(cat)

                # Human-readable location string for the report
                if override == "_REVIEW":
                    location_str = "@REVIEW"
                elif override == "_DELEGATABLE":
                    location_str = "@DELEGATABLE"
                else:
                    location_str = ACTION_FOLDERS.get(cat) or "Inbox"

                rec = {
                    "sender_name": sender,
                    "subject":     subject,
                    "summary":     a.get("summary", ""),
                    "due":         a.get("due", ""),
                    "priority":    a.get("priority", "low"),
                    "received":    received_str,
                    "project":     proj,
                    "confidence":  conf,
                    "delegatable": deleg,
                    "reply_in":    reply_in,
                    "age_days":    ad,
                    "stale":       stale,
                    "location":    location_str,
                }
                actions_by_cat.setdefault(cat, []).append(rec)

                # Persist report-ready record to cache (rehydrates old-schema entries too).
                # NOTE: EntryID changes when Outlook moves a message. We capture both
                # Internet Message-ID (stable within store, but often empty for internal
                # Exchange items) AND a content fingerprint (sender_smtp + subject +
                # received) so the store-backed report can rejoin moved messages.
                try:
                    eid = msg_obj.EntryID
                    imid = ""
                    try:
                        imid = msg_obj.PropertyAccessor.GetProperty(
                            "http://schemas.microsoft.com/mapi/proptag/0x1035001F"
                        ) or ""
                    except Exception:
                        imid = ""
                    smtp = sender_email(msg_obj)
                    fp   = msg_fingerprint(smtp, subject, received_str)
                    if eid and not a.get("_error"):
                        cache[eid] = {
                            "category":     cat,
                            "summary":      a.get("summary", ""),
                            "due":          a.get("due", ""),
                            "priority":     a.get("priority", "low"),
                            "sender_name":  sender,
                            "sender_smtp":  smtp,
                            "subject":      subject,
                            "location":     location_str,
                            "received":     received_str,
                            "project":      proj,
                            "internet_message_id": imid,
                            "fp":           fp,
                            "extracted_at": datetime.now().isoformat(),
                        }
                except Exception:
                    pass

                if target is None:
                    continue

                thread_msgs = [msg_obj]
                if conv_id_str and conv_id_str in thread_extras:
                    thread_msgs.extend(m for m, _, _ in thread_extras[conv_id_str])
                for tm in thread_msgs:
                    if id(tm) in ROUTED_THIS_RUN:
                        # Already routed earlier this run — either by Phase 1C
                        # (VIP/CUSTOMER/NEWSLETTER/AUTO-MOVE) or by an earlier
                        # row in this loop reaching it via thread_extras.
                        # Skip the move so the item doesn't traverse multiple
                        # @folders in one run.
                        record_run_action("skip-duplicate-route", sender=sender,
                                          subject=(getattr(tm, "Subject", "") or subject),
                                          detail=f"already routed earlier this run — not re-routing to {override or cat}",
                                          category=(override or cat), phase="2.5 Route")
                        continue
                    if DRY_RUN:
                        print(f"  [MOVE-DRY] [{override or cat}] {getattr(tm,'Subject','')[:60]}")
                    else:
                        try:
                            tm.Move(target)
                            key = override or cat
                            local_moved[key] = local_moved.get(key, 0) + 1
                            moved_to_action[key] = moved_to_action.get(key, 0) + 1
                            record_run_action("moved", sender=sender, subject=subject,
                                              detail=f"-> {key}", category=key,
                                              phase="2.5 Route")
                            ROUTED_THIS_RUN.add(id(tm))
                        except Exception as me:
                            print(f"  action-move error: {me}")

                # #8 DEADLINE -> Outlook task (only on first / winner of thread)
                if DEADLINE_AUTO_TASK and cat == "DEADLINE" and not DRY_RUN:
                    body_task = (
                        f"From: {sender}\n"
                        f"Subject: {subject}\n"
                        f"Due: {a.get('due','')}\n"
                        f"Project: {proj}\n"
                        f"Summary: {a.get('summary','')}\n"
                    )
                    if create_outlook_task(outlook, subject, body_task, a.get("due", "")):
                        tasks_created += 1

            if label:
                # MOVED line: include override folders so they're visible
                stat_cats = ("ACTION_REQUIRED", "DEADLINE", "OWE_REPLY", "FYI",
                             "_REVIEW", "_DELEGATABLE")
                tally = " ".join(f"{k.lstrip('_')}={local_moved.get(k, 0)}" for k in stat_cats)
                extra = f"  tasks={tasks_created}" if tasks_created else ""
                ovr = ""
                if override_count.get("DEADLINE") or override_count.get("ACTION_REQUIRED"):
                    ovr = (f"  overrides: DEADLINE+{override_count.get('DEADLINE',0)} "
                           f"ACTION_REQUIRED+{override_count.get('ACTION_REQUIRED',0)}")
                print(f"  [MOVED  {label}]  {tally}{extra}{ovr}")

        # Apply previously-cached results first (no LLM, immediate moves)
        if cached_results:
            print(f"\nApplying {len(cached_results)} cached results (moving to folders)...")
            _apply_rows(cached_results, label="cache")

        # Apply triage-only stubs (no deep LLM call needed for these)
        if triage_stubs:
            print(f"\nApplying {len(triage_stubs)} triage stubs (FYI/NONE) without deep extract...")
            _apply_rows(triage_stubs, label="triage-stubs")

        fresh_results = []
        if to_extract:
            if BATCH_PER_SENDER:
                # Group by sender SMTP, split oversized groups into chunks
                from collections import defaultdict
                by_sender = defaultdict(list)
                for item in to_extract:
                    msg_obj, _sender, _subject = item
                    s = sender_email(msg_obj) or _sender or "unknown"
                    by_sender[s].append(item)
                groups = []
                for s, items in by_sender.items():
                    for i in range(0, len(items), BATCH_MAX_PER_SENDER):
                        groups.append((s, items[i:i + BATCH_MAX_PER_SENDER]))
                print(f"  Batched: {len(to_extract)} emails -> {len(groups)} sender-group(s) "
                      f"(unique senders: {len(by_sender)}, max per call: {BATCH_MAX_PER_SENDER})")
                total_senders[0] = len(groups)
                # Stream completions so each sender's moves happen as soon as their batch is done
                with ThreadPoolExecutor(max_workers=PARALLEL_LLM) as ex:
                    futures = {ex.submit(_extract_group, g): g for g in groups}
                    for fut in as_completed(futures):
                        s_email, _items = futures[fut]
                        try:
                            rows = fut.result()
                        except Exception as fe:
                            print(f"  group error for {s_email}: {fe}")
                            continue
                        fresh_results.extend(rows)
                        _apply_rows(rows, label=s_email)
            else:
                with ThreadPoolExecutor(max_workers=PARALLEL_LLM) as ex:
                    fresh_results = list(ex.map(_extract_one, to_extract))
                _apply_rows(fresh_results, label="batch")

        # Cache writes happen inside _apply_rows now (richer schema, also rehydrates
        # old sparse entries on each pass). Just persist to disk here.
        save_action_cache(cache)
        print(f"  cache now has {len(cache)} total entries")

        total_actions = sum(len(v) for v in actions_by_cat.values())
        phase_summary("2.5", f"extracted {total_actions} action item(s) across "
                             f"{len(actions_by_cat)} categor(ies)")

        # --- Phase 2.6 — Exec-summary + perf-review signal capture.
        # Inbound: reuses internal_batch (already loaded for action extraction).
        # Outbound: pulls Sent Items in the same window so Rishi's outbound
        # recognition, decisions, and asks become evidence too.
        # Tier-gated to ALL: 'analyze' runs the digest email (2.7) but skips
        # signals capture, rollups (2.8), and archive (3).
        if MENU_MODE == "all" and SIGNALS_ENABLED and (internal_batch or SIGNALS_INCLUDE_SENT):
            outbound_batch = []
            if SIGNALS_INCLUDE_SENT:
                try:
                    outbound_batch = collect_sent_for_signals(ns, SIGNALS_SENT_LOOKBACK_H)
                except Exception as ce:
                    print(f"  signals: sent collect error: {ce}")
                    outbound_batch = []
            phase_banner("2.6", "Capture exec-summary + perf-review signals",
                         f"inbound={len(internal_batch)}  outbound={len(outbound_batch)}  "
                         f"file={SIGNALS_FILE.name}")
            try:
                run_ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                sig_stats = capture_signals(internal_batch, outbound_batch, run_ts)
                bb = sig_stats.get("by_bucket", {})
                bb_str = " ".join(f"{k}={v}" for k, v in sorted(bb.items(), key=lambda x: -x[1]))
                phase_summary("2.6",
                              f"wrote {sig_stats['written']} signal(s) "
                              f"(in={sig_stats.get('inbound',0)} out={sig_stats.get('outbound',0)} "
                              f"skipped seen={sig_stats['skipped_seen']} none={sig_stats['skipped_none']})  "
                              f"-> {bb_str}")
            except Exception as se:
                phase_summary("2.6", f"signal capture error: {se}")
        if moved_to_action:
            phase_step(f"moves into action folders (total): {moved_to_action}")
        if UNKNOWN_CATS:
            print(f"  WARN: LLM emitted {sum(UNKNOWN_CATS.values())} unrecognized category value(s) "
                  f"(coerced to NONE):")
            for raw_c, n in sorted(UNKNOWN_CATS.items(), key=lambda x: -x[1])[:10]:
                print(f"    {n:>4}  {raw_c!r}")

        # Compose + send email
        phase_banner("2.7", "Monthly digest + send action report")
        try:
            phase_step("composing HTML body from live @folder contents only...")
            # Report mirrors exactly what's sitting in the current @folders (0_AVS).
            # Legacy Inbox @-folders are intentionally NOT scanned: Rishi cleans the
            # current @folders as he works them, so the report should equal their
            # live contents and nothing else (no history, no legacy pile-up).
            full_actions = build_actions_by_cat_from_store(
                cache, action_folder_objs,
            )
            full_total   = sum(len(v) for v in full_actions.values())
            phase_step(f"store-backed report: {full_total} open item(s) "
                       f"across {len(full_actions)} categor(ies)")
            body_html = build_report_html(full_actions, full_total,
                                          datetime.now().strftime("%Y-%m-%d %H:%M"))
            # #10 monthly digest append — uses this-run's actions_by_cat so the
            # daily digest still reflects what changed today, not the full store.
            try:
                phase_step("appending monthly markdown digest...")
                write_monthly_digest(actions_by_cat, stale_items=stale_items)
            except Exception as de:
                phase_step(f"digest error: {de}")
            if DRY_RUN:
                phase_step(f"[DRY_RUN] would send action report to {ACTION_REPORT_TO}")
            else:
                phase_step(f"sending report to {ACTION_REPORT_TO}...")
                state = send_report(outlook, body_html)
                phase_step(f"action report {state} to {ACTION_REPORT_TO}")
        except Exception as se:
            phase_step(f"report send error: {se}")
        phase_summary("2.7", "report + digest written")

        # --- Phase 2.8 — auto-emit markdown rollups for the rolling window.
        # Shells out to the rollup scripts so they stay independently runnable.
        # Silent on errors so triage doesn't fail if a rollup script has a bug.
        # Tier-gated to ALL — analyze stops after the digest email (2.7).
        any_emit = (AUTO_EMIT_MONTHLY_SUMMARY or AUTO_EMIT_PERF_REVIEW or AUTO_EMIT_PERSONAL_REVIEW)
        if MENU_MODE == "all" and any_emit and SIGNALS_FILE.exists():
            phase_banner("2.8", "Auto-emit markdown rollups",
                         f"window={AUTO_EMIT_WINDOW_DAYS}d  -> {DIGEST_DIR.name}\\")
            here = Path(__file__).resolve().parent
            python_exe = sys.executable or "python"
            def _run(label, argv):
                try:
                    phase_step(f"emitting {label}...")
                    rc = subprocess.run(
                        [python_exe] + argv, cwd=str(here),
                        timeout=300, capture_output=True, text=True
                    )
                    if rc.returncode == 0:
                        # surface the script's own "Wrote markdown:" line for traceability
                        for ln in (rc.stdout or "").splitlines():
                            if "Wrote markdown" in ln or "Wrote docx" in ln:
                                phase_step("  " + ln.strip())
                    else:
                        phase_step(f"{label} exited {rc.returncode}: {(rc.stderr or '').splitlines()[-1] if rc.stderr else ''}")
                except Exception as ee:
                    phase_step(f"{label} error: {ee}")
            if AUTO_EMIT_MONTHLY_SUMMARY:
                _run("monthly_summary", ["monthly_summary.py", "--last", f"{AUTO_EMIT_WINDOW_DAYS}d"])
            if AUTO_EMIT_PERF_REVIEW:
                _run("perf_review",     ["perf_review.py", "--all-directs", "--year", str(datetime.now().year)])
            if AUTO_EMIT_PERSONAL_REVIEW:
                _run("personal_review", ["personal_review.py", "--year", str(datetime.now().year)])
            phase_summary("2.8", "rollups emitted")

    # --- Tier stop: ANALYZE -------------------------------------------------
    # analyze runs LLM extract + the digest email (2.7); it skips signals (2.6),
    # rollups (2.8), and archive (3). Also serves as a backstop when the
    # ACTION_REPORT block was skipped entirely.
    if MENU_MODE == "analyze":
        print(f"\n[ANALYZE tier complete] action extract + digest email done — "
              f"stopping before signals/rollups/archive (2.6/2.8/3).")
        return

    # --- Phase 3: Archive aged items into 0_AVS tree ----------------------------
    archive_moved_total = 0
    archive_by_dest = {}
    unmatched_archive_items = []   # list of (sender, subject) for Phase 4 analysis
    if ARCHIVE_PHASE_ENABLED and ARCHIVE_ROUTING_AVAILABLE:
        phase_banner("3", "Archive aged items into 0_AVS tree",
                     f"min_age={ARCHIVE_MIN_AGE_DAYS}d, cap={ARCHIVE_MAX_MOVES_PER_RUN}, "
                     f"dry_run={ARCHIVE_PHASE_DRY_RUN}")
        try:
            archive_targets = build_archive_targets(ns)
            phase_step(f"resolved {len(archive_targets)} archive subfolder(s)")
        except SystemExit:
            phase_step("FATAL: archive root not resolvable — skipping Phase 3")
            archive_targets = {}
        if archive_targets:
            archive_by_source = {}
            for sf_name in ARCHIVE_SOURCE_FOLDERS:
                try:
                    src = at_folders_root.Folders[sf_name]
                except Exception:
                    # Self-heal: try to create the missing source folder once,
                    # because it should exist if SETUP ran successfully.
                    src = None
                    try:
                        src = ensure_folder(at_folders_root, sf_name)
                    except Exception as ce:
                        phase_step(f"[SKIP] source folder missing and create failed: "
                                   f"{at_folders_label}/{sf_name} :: {ce}")
                    if src is None:
                        phase_step(f"[SKIP] source folder missing: {at_folders_label}/{sf_name}")
                        continue
                    else:
                        phase_step(f"[CREATED] missing source folder: {at_folders_label}/{sf_name}")
                scanned = 0
                moved   = 0
                try:
                    items_snap = list(src.Items)
                except Exception as e:
                    phase_step(f"  could not list items in {sf_name}: {e}")
                    continue
                # Newest first so we exit on age check sooner
                try:
                    items_snap.sort(
                        key=lambda m: archive_to_utc_naive(m.ReceivedTime) or datetime.now(timezone.utc),
                        reverse=True,
                    )
                except Exception:
                    pass
                phase_step(f"scanning Inbox/{sf_name} ({len(items_snap)} items)...")
                for msg_obj in items_snap:
                    if archive_moved_total >= ARCHIVE_MAX_MOVES_PER_RUN:
                        phase_step(f"  [CAP] reached MAX_MOVES_PER_RUN={ARCHIVE_MAX_MOVES_PER_RUN}, stopping")
                        break
                    scanned += 1
                    ad = archive_age_days(msg_obj)
                    # Source-specific age thresholds (override default)
                    if sf_name == "@NONE":
                        min_age = NONE_ARCHIVE_AGE_DAYS
                    elif sf_name == "@NEWSLETTERS":
                        min_age = NEWSLETTER_DELETE_AGE_DAYS
                    else:
                        min_age = ARCHIVE_MIN_AGE_DAYS
                    if ad < min_age:
                        continue

                    # --- Source-specific override actions ---
                    # @NEWSLETTERS aged >30d: soft-delete instead of archive
                    if sf_name == "@NEWSLETTERS":
                        subj = (getattr(msg_obj, "Subject", "") or "")[:60]
                        if ARCHIVE_PHASE_DRY_RUN:
                            print(f"    [DRY-DEL] [@NEWSLETTERS aged {ad}d] {subj}")
                        else:
                            try:
                                record_run_action("deleted", subject=subj,
                                                  detail=f"Deleted Items (@NEWSLETTERS aged {ad}d)",
                                                  category="NEWSLETTER-AGED", phase="3 Archive")
                                msg_obj.Delete()
                                print(f"    [DEL]     [@NEWSLETTERS aged {ad}d] {subj}")
                                moved += 1
                                archive_moved_total += 1
                                archive_by_dest["DELETED (newsletter)"] = (
                                    archive_by_dest.get("DELETED (newsletter)", 0) + 1
                                )
                            except Exception as me:
                                print(f"    [ERR] newsletter delete failed: {me}")
                        continue

                    target, label = archive_route(msg_obj, archive_targets)
                    # @NONE fallback: if no route matched, send to 6-Reference/Noise-Archive
                    if target is None and sf_name == "@NONE":
                        noise = archive_targets.get(("6-Reference", "Noise-Archive"))
                        if noise is not None:
                            target = noise
                            label = "6-Reference/Noise-Archive (NONE-fallback)"
                    # Attachment fallback: if no route AND email has attachments,
                    # save to 6-Reference/Docs so the file is preserved + searchable.
                    if target is None:
                        try:
                            n_att = msg_obj.Attachments.Count
                        except Exception:
                            n_att = 0
                        if n_att > 0:
                            docs = archive_targets.get(("6-Reference", "Docs"))
                            if docs is not None:
                                target = docs
                                label = f"6-Reference/Docs (attach-fallback, {n_att} file(s))"
                    if target is None:
                        # Capture for Phase 4 analysis
                        try:
                            unmatched_archive_items.append(
                                (sender_email(msg_obj) or "unknown",
                                 (msg_obj.Subject or "")[:80])
                            )
                        except Exception:
                            pass
                        continue
                    try:
                        subj = (msg_obj.Subject or "")[:60]
                    except Exception:
                        subj = "(no subject)"
                    if ARCHIVE_PHASE_DRY_RUN:
                        print(f"    [DRY] [{label:<30}] {ad:>3}d  {subj}")
                    else:
                        try:
                            msg_obj.Move(target)
                            print(f"    [MOV] [{label:<30}] {ad:>3}d  {subj}")
                            moved += 1
                            archive_moved_total += 1
                            archive_by_dest[label] = archive_by_dest.get(label, 0) + 1
                            record_run_action("filed", subject=subj,
                                              detail=f"-> {label}", category="ARCHIVE",
                                              phase="3 Archive")
                        except Exception as me:
                            print(f"    [ERR] {me} | {subj}")
                archive_by_source[sf_name] = {"scanned": scanned, "moved": moved}
                phase_step(f"  {sf_name}: scanned={scanned}, moved={moved}")
                if archive_moved_total >= ARCHIVE_MAX_MOVES_PER_RUN:
                    break
            if archive_by_dest:
                phase_step("destination tally:")
                for k, n in sorted(archive_by_dest.items(), key=lambda x: -x[1]):
                    print(f"    {n:>4}  {k}")
        phase_summary("3", f"archived {archive_moved_total} aged item(s) "
                           f"into {len(archive_by_dest)} archive folder(s)")
    elif ARCHIVE_PHASE_ENABLED and not ARCHIVE_ROUTING_AVAILABLE:
        phase_banner("3", "Archive aged items — DISABLED")
        phase_step("file_to_archive.py import failed at startup — skipping")

    # Phase 4 (weekly folder recommendations) is now in a separate script:
    #   python recommend_folders.py
    # Run it weekly (Monday mornings recommended) for clustering patterns.

    # === Final summary ==========================================================
    phase_banner("FINAL", "Run totals")
    action = "Would delete" if DRY_RUN else "Deleted"
    print(f"{action} external (soft, to Deleted Items): {deleted_count}")
    print(f"{action} meeting responses (soft, to Deleted Items): {mtg_deleted}")
    print(f"{action} meeting cancellations (removed from calendar + inbox): {mtg_canceled}")
    print(f"{action} Teams notifications (soft, to Deleted Items): {teams_deleted}")
    move_action = "Would move" if DRY_RUN else "Moved"
    print(f"{move_action}: {moves_done} message(s) via AUTO_MOVE_RULES (cap={MAX_MOVES})")
    print(f"Total external emails: {external_count} / {len(msgs)}")
    print(f"Classifier errors:     {error_count}")
    print(f"Attachments saved:     {attachments_saved} -> {ATTACHMENT_DIR}")
    if SAVE_ATTACHMENTS:
        print(f"  attachment stats: {att_stats}")
    print("\nCategory breakdown (all):")
    for c in ("ACTION", "WAITING", "READ", "REFERENCE", "ARCHIVE"):
        print(f"  {c:<10} {category_counts.get(c, 0)}")
    print("Category breakdown (external only):")
    for c in ("ACTION", "WAITING", "READ", "REFERENCE", "ARCHIVE"):
        print(f"  {c:<10} {category_counts_ext.get(c, 0)}")
    if external_domains:
        print("By domain:")
        for d, n in sorted(external_domains.items(), key=lambda x: -x[1]):
            print(f"  {n:>4}  {d}")

    # Persist processed-ids for next run
    save_processed_ids(processed_ids)
    print(f"\nProcessed-ids: skipped {skipped_already} already-seen; "
          f"file now has {len(processed_ids)} entries.")

    # Per-run action log (.xlsx) — keeps the last RUN_LOG_KEEP runs for review
    write_run_log()

if __name__ == "__main__":
    main()
