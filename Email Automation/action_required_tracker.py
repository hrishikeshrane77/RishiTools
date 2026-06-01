"""
action_required_tracker.py

Scan Sent Items, move outbound action asks into @ACTIONS_FOR_TEAM,
then build/refresh actions_for_team_tracker.xlsx.

Row schema:
    Subject | Date Sent | Action | Target Date | Status |
    Action Owners | Notes | EntryID | Outlook Link

- Subject     : email subject line
- Date Sent   : date the email was sent (SentOn, YYYY-MM-DD)
- Action      : LLM-generated 2-3 line summary of the whole email
- Target Date : extracted from subject/body (LLM + regex fallback)
- Status      : USER-MANAGED. Script writes 'OPEN' on first insert only,
                NEVER overwrites afterwards.
- Action Owners: recipients (To + CC SMTP)
- Notes       : key details / links pulled from the body

Setup:
    pip install pywin32 openpyxl requests
    ollama serve   (optional — used for LLM summaries; heuristic fallback otherwise)

Run:
    python action_required_tracker.py
"""

import json
import os
import re
import sys
from datetime import datetime, date, timedelta, timezone
from pathlib import Path

# ---------- Config ----------
ACTION_REQUIRED_FOLDER = "@ACTIONS_FOR_TEAM"
AT_FOLDERS_PARENT_PATH = (
    "Online Archive - Rishi.Rane@gehealthcare.com",
    "Archive",
    "0_AVS",
)
TEAM_SUMMARY_CACHE = Path(r"C:\Hrishi\RishiTools\Email Automation\team_actions_cache.json")
OUTPUT_XLSX        = Path(r"C:\Hrishi\RishiTools\Email Automation\actions_for_team_tracker.xlsx")
SHEET_NAME         = "Actions"

# LLM (Ollama)
OLLAMA_URL         = "http://localhost:11434/api/generate"
OLLAMA_MODEL       = "llama3.2:3b"
OLLAMA_TIMEOUT_S   = 90
SUMMARY_BODY_CHARS = 3000  # whole-email context for summary

# Sent-Items scan
SENT_LOOKBACK_DAYS = 14
SENT_SCAN_CAP      = 10000
DRY_RUN            = False
SENT_ACTIONS_SUBJECT_RX = re.compile(
    r"^(?:(?:re|fw|fwd)\s*:\s*)*(?:action\s+(?:needed|requested)|help\s+needed|please\s+review)\b",
    re.IGNORECASE,
)

HEADERS = [
    "Subject", "Date Sent", "Action", "Target Date", "Status",
    "Action Owners", "Notes", "EntryID", "Outlook Link",
]

# Notes extraction
NOTES_BODY_CHARS  = 4000
NOTES_MAX_LINKS   = 5
NOTES_MAX_BULLETS = 4
NOTES_MAX_LEN     = 800
URL_RX    = re.compile(r"https?://[^\s<>\"')\]]+", re.IGNORECASE)
BULLET_RX = re.compile(r"^\s*(?:[-*•●▪■◦–—]|\d+[.)])\s+(.+?)\s*$")
ACTION_VERB_RX = re.compile(
    r"\b(please|kindly|need|require[ds]?|action|review|approve|sign[- ]?off|"
    r"decision|deadline|due|by\s+\w+|send|share|provide|confirm|respond|reply|"
    r"complete|deliver|attend|join|prepare|update|escalate)\b",
    re.IGNORECASE,
)

# Target-date regex patterns (subject + body, ordered by reliability)
MONTHS = r"(?:jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|jun(?:e)?|jul(?:y)?|aug(?:ust)?|sep(?:t)?(?:ember)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)"
DATE_PATTERNS = [
    re.compile(r"\b(?:by|due|deadline|complete by|finish by|need.*?by|target(?:ed)? for)\s*[:\-]?\s*(20\d{2}-\d{2}-\d{2})\b", re.IGNORECASE),
    re.compile(r"\b(?:by|due|deadline|complete by|finish by|target(?:ed)? for)\s*[:\-]?\s*(\d{1,2}/\d{1,2}/(?:20)?\d{2})\b", re.IGNORECASE),
    re.compile(rf"\b(?:by|due|deadline|complete by|finish by|target(?:ed)? for)\s*[:\-]?\s*({MONTHS}\s+\d{{1,2}}(?:,?\s*20\d{{2}})?)\b", re.IGNORECASE),
    re.compile(rf"\b({MONTHS}\s+\d{{1,2}}(?:,?\s*20\d{{2}})?)\b", re.IGNORECASE),
    re.compile(r"\b(20\d{2}-\d{2}-\d{2})\b"),
    re.compile(r"\b(\d{1,2}/\d{1,2}/20\d{2})\b"),
]


# ---------- Outlook helpers ----------

def _connect_outlook():
    import win32com.client
    outlook = win32com.client.Dispatch("Outlook.Application")
    ns = outlook.GetNamespace("MAPI")
    inbox = ns.GetDefaultFolder(6)
    return outlook, ns, inbox

def _find_subfolder(parent, name):
    if parent is None:
        return None
    target = name.strip().lower()
    try:
        for f in parent.Folders:
            try:
                if f.Name.strip().lower() == target:
                    return f
            except Exception:
                continue
    except Exception:
        return None
    return None

def _resolve_folder_path(ns, path_parts):
    if not path_parts:
        return None
    try:
        current = ns.Folders[path_parts[0]]
        for p in path_parts[1:]:
            current = current.Folders[p]
        return current
    except Exception:
        return None

def _locate_action_required(ns):
    parent = _resolve_folder_path(ns, AT_FOLDERS_PARENT_PATH)
    if parent is None:
        return None, ""
    f = _find_subfolder(parent, ACTION_REQUIRED_FOLDER)
    if f is None:
        return None, ""
    return f, "/".join(AT_FOLDERS_PARENT_PATH) + "/" + ACTION_REQUIRED_FOLDER

def _to_utc_naive(dt):
    """Convert any datetime to tz-aware UTC. Name kept for back-compat — now AWARE."""
    if dt is None:
        return None
    try:
        if hasattr(dt, "tzinfo") and dt.tzinfo is not None:
            return dt.astimezone(timezone.utc)
        # naive assumed local
        return dt.astimezone(timezone.utc)
    except Exception:
        return None


# ---------- Phase 1: scan Sent and move ----------

def scan_sent_and_move(ns, target_folder, lookback_days=SENT_LOOKBACK_DAYS, dry_run=DRY_RUN):
    moved = scanned = matched = 0
    if target_folder is None:
        print("  target folder missing - skipping sent scan")
        return 0
    try:
        sent = ns.GetDefaultFolder(5)
    except Exception as e:
        print(f"  Sent folder not accessible: {e}")
        return 0
    cutoff = datetime.now(timezone.utc) - timedelta(days=lookback_days)
    try:
        items = sent.Items
        items.Sort("[SentOn]", True)
    except Exception:
        items = sent.Items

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

    seen_conv_ids = set()
    for m in items:
        scanned += 1
        if scanned > SENT_SCAN_CAP:
            print(f"  scan cap reached at {scanned} items - stopping")
            break
        try:
            so = _to_utc_naive(getattr(m, "SentOn", None))
        except Exception:
            so = None
        if so and so < cutoff:
            break
        try:
            subj = getattr(m, "Subject", "") or ""
        except Exception:
            continue
        if not SENT_ACTIONS_SUBJECT_RX.match(subj):
            continue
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
        if dry_run:
            print(f"  [SENT-MOVE-DRY] {subj[:80]}")
            continue
        try:
            m.Move(target_folder)
            moved += 1
            print(f"  [SENT-MOVE   ] {subj[:80]}")
        except Exception as e:
            print(f"  sent-move error: {e} | subj={subj[:60]}")
    print(f"  scanned={scanned}  matched={matched}  moved={moved}")
    return moved


# ---------- Cache ----------

def _load_team_cache():
    if not TEAM_SUMMARY_CACHE.exists():
        return {}
    try:
        with open(TEAM_SUMMARY_CACHE, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception as e:
        print(f"  WARN: could not read team_actions_cache.json: {e}")
        return {}

def _save_team_cache(cache):
    try:
        with open(TEAM_SUMMARY_CACHE, "w", encoding="utf-8") as f:
            json.dump(cache, f, indent=2, default=str)
    except Exception as e:
        print(f"  WARN: could not save team_actions_cache.json: {e}")


# ---------- LLM ----------

def _ollama_available():
    try:
        import requests
        r = requests.get("http://localhost:11434/api/tags", timeout=3)
        return r.status_code == 200
    except Exception:
        return False

def _summarize_with_llm(subject, body):
    """Return dict with 'summary' (2-3 lines) and 'target_date' (YYYY-MM-DD or '').
    Empty dict on failure."""
    try:
        import requests
    except ImportError:
        return {}
    body = (body or "")[:SUMMARY_BODY_CHARS]
    prompt = (
        "You are reading an action item Rishi sent to his team. Read the WHOLE email "
        "(subject + body) and respond with STRICT JSON only - no preamble, no backticks.\n\n"
        "Required fields:\n"
        '  "summary": 2-3 sentence summary in plain English describing the full ask - '
        "what needs to be done, by whom (if named), context. Imperative voice. "
        "60-120 words. No bullet points, just sentences.\n"
        '  "target_date": deadline mentioned in the email as YYYY-MM-DD, or "" if none. '
        "Look for phrases like 'by X', 'due X', 'deadline X', explicit dates.\n\n"
        f"SUBJECT: {subject}\n\nBODY:\n{body}\n\nJSON:"
    )
    payload = {
        "model": OLLAMA_MODEL,
        "prompt": prompt,
        "stream": False,
        "format": "json",
        "options": {"temperature": 0.2, "num_predict": 300},
    }
    try:
        r = requests.post(OLLAMA_URL, json=payload, timeout=OLLAMA_TIMEOUT_S)
        if r.status_code != 200:
            return {}
        raw = (r.json().get("response") or "").strip()
        try:
            parsed = json.loads(raw)
        except Exception:
            # Try to find a JSON object in the response
            m = re.search(r"\{.*\}", raw, re.DOTALL)
            if not m:
                return {}
            try:
                parsed = json.loads(m.group(0))
            except Exception:
                return {}
        summary = (parsed.get("summary") or "").strip()
        target  = (parsed.get("target_date") or "").strip()
        # Normalize date
        target_iso = _normalize_date(target)
        return {"summary": summary[:600], "target_date": target_iso}
    except Exception:
        return {}

def _heuristic_summary(subject, body):
    body_clean = (body or "").replace("\r", " ").replace("\n", " ")
    sentences = re.split(r"(?<=[.!?])\s+", body_clean)
    picked = []
    for s in sentences:
        s = s.strip()
        if 15 < len(s) < 280 and ACTION_VERB_RX.search(s):
            picked.append(s)
        if len(picked) >= 3:
            break
    if not picked:
        return subject.strip()
    return " ".join(picked)


# ---------- Date helpers ----------

def _normalize_date(s):
    """Coerce any input string to YYYY-MM-DD or ''."""
    if not s:
        return ""
    s = str(s).strip()
    if not s:
        return ""
    # Strip ordinals (1st -> 1, 2nd -> 2)
    s_clean = re.sub(r"(\d+)(?:st|nd|rd|th)\b", r"\1", s, flags=re.IGNORECASE)
    for fmt in ("%Y-%m-%d", "%m/%d/%Y", "%m/%d/%y", "%d-%b-%Y",
                "%B %d, %Y", "%b %d, %Y", "%B %d %Y", "%b %d %Y",
                "%B %d", "%b %d"):
        try:
            dt = datetime.strptime(s_clean, fmt)
            # If year missing, assume current year (or next if month already passed)
            if dt.year == 1900:
                today = date.today()
                yr = today.year
                if dt.month < today.month or (dt.month == today.month and dt.day < today.day):
                    yr = today.year + 1
                dt = dt.replace(year=yr)
            return dt.strftime("%Y-%m-%d")
        except Exception:
            continue
    m = re.search(r"(20\d{2}-\d{2}-\d{2})", s_clean)
    if m:
        return m.group(1)
    return ""

def _extract_target_date_regex(subject, body):
    """Fallback target-date extraction from subject + body."""
    haystack = f"{subject}\n{body or ''}"
    for pat in DATE_PATTERNS:
        m = pat.search(haystack)
        if m:
            iso = _normalize_date(m.group(1))
            if iso:
                return iso
    return ""


# ---------- Misc helpers ----------

def _to_dt(v):
    if v is None or v == "":
        return None
    if isinstance(v, datetime):
        return v.replace(tzinfo=None) if v.tzinfo else v
    if isinstance(v, str):
        for fmt in ("%Y-%m-%dT%H:%M:%S", "%Y-%m-%d %H:%M:%S", "%Y-%m-%d", "%m/%d/%Y", "%m/%d/%y"):
            try:
                return datetime.strptime(v.strip()[:19], fmt)
            except Exception:
                continue
    return None

def _recipients(msg):
    out = []
    try:
        for r in msg.Recipients:
            addr = ""
            try:
                ae = r.AddressEntry
                if ae:
                    try:
                        exu = ae.GetExchangeUser()
                        if exu and exu.PrimarySmtpAddress:
                            addr = exu.PrimarySmtpAddress
                    except Exception:
                        pass
                    if not addr:
                        try:
                            addr = r.PropertyAccessor.GetProperty(
                                "http://schemas.microsoft.com/mapi/proptag/0x39FE001E"
                            )
                        except Exception:
                            pass
                    if not addr:
                        addr = getattr(ae, "Address", "") or ""
            except Exception:
                addr = ""
            if not addr:
                addr = getattr(r, "Name", "") or ""
            if addr:
                out.append(addr)
    except Exception:
        pass
    return "; ".join(out)

def _get_body(msg):
    body = ""
    try:
        body = getattr(msg, "Body", "") or ""
    except Exception:
        body = ""
    if not body:
        try:
            html = getattr(msg, "HTMLBody", "") or ""
            body = re.sub(r"<[^>]+>", " ", html)
        except Exception:
            pass
    return body

def _build_notes(msg):
    parts = []
    body = _get_body(msg)[:NOTES_BODY_CHARS]
    body_norm = re.sub(r"\r\n?", "\n", body)

    bullets = []
    for line in body_norm.splitlines():
        m = BULLET_RX.match(line)
        if m:
            txt = m.group(1).strip()
            if 4 < len(txt) < 200:
                bullets.append("- " + txt)
        if len(bullets) >= NOTES_MAX_BULLETS:
            break

    action_lines = []
    if not bullets:
        sentences = re.split(r"(?<=[.!?])\s+", body_norm.replace("\n", " "))
        for s in sentences:
            s = s.strip()
            if 15 < len(s) < 220 and ACTION_VERB_RX.search(s):
                action_lines.append("- " + s)
            if len(action_lines) >= NOTES_MAX_BULLETS:
                break

    if bullets:
        parts.append("\n".join(bullets))
    elif action_lines:
        parts.append("\n".join(action_lines))

    urls = []
    seen = set()
    for u in URL_RX.findall(body_norm):
        u = u.rstrip(".,);:]")
        if u in seen:
            continue
        seen.add(u)
        urls.append(u)
        if len(urls) >= NOTES_MAX_LINKS:
            break
    if urls:
        parts.append("Links:\n" + "\n".join(urls))

    notes = "\n\n".join(p for p in parts if p)
    if len(notes) > NOTES_MAX_LEN:
        notes = notes[: NOTES_MAX_LEN - 3].rstrip() + "..."
    return notes


# ---------- Workbook ----------

def _ensure_workbook():
    from openpyxl import Workbook, load_workbook
    if OUTPUT_XLSX.exists():
        wb = load_workbook(OUTPUT_XLSX)
        ws = wb[SHEET_NAME] if SHEET_NAME in wb.sheetnames else wb.active
        ws.title = SHEET_NAME
        current = [c.value for c in ws[1]] if ws.max_row >= 1 else []
        if current != HEADERS:
            for i, h in enumerate(HEADERS, start=1):
                ws.cell(row=1, column=i, value=h)
        return wb, ws
    OUTPUT_XLSX.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    ws = wb.active
    ws.title = SHEET_NAME
    ws.append(HEADERS)
    return wb, ws

def _existing_rows(ws):
    """EntryID -> row index. EntryID is column H (index 7 zero-based)."""
    out = {}
    for row in ws.iter_rows(min_row=2):
        eid = row[7].value if len(row) > 7 else None
        if eid:
            out[eid] = row[0].row
    return out


# ---------- Main ----------

def main():
    try:
        from openpyxl.styles import Font, Alignment, PatternFill
    except ImportError:
        print("ERROR: openpyxl not installed. Run: pip install openpyxl")
        sys.exit(1)
    GREEN_FILL = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")

    print(f"[{datetime.now():%Y-%m-%d %H:%M:%S}] action_required_tracker starting")

    try:
        _, ns, _inbox = _connect_outlook()
    except Exception as e:
        print(f"ERROR: cannot connect to Outlook: {e}")
        sys.exit(1)

    folder, found_path = _locate_action_required(ns)
    if folder is None:
        expected = "/".join(AT_FOLDERS_PARENT_PATH) + "/" + ACTION_REQUIRED_FOLDER
        print(f"ERROR: '{ACTION_REQUIRED_FOLDER}' not found at: {expected}")
        sys.exit(1)
    print(f"  target folder: {found_path}")

    # Phase 1: scan Sent, move matches into @ACTIONS_FOR_TEAM
    print(f"  [phase 1] scanning Sent Items (last {SENT_LOOKBACK_DAYS}d) for outbound asks")
    scan_sent_and_move(ns, folder)

    # Phase 2: build/refresh XLS
    print(f"  [phase 2] building XLS from {ACTION_REQUIRED_FOLDER}")
    team_cache = _load_team_cache()
    use_llm = _ollama_available()
    print(f"  team_actions_cache: {len(team_cache)} cached summaries")
    print(f"  LLM: {'Ollama llama3.2:3b' if use_llm else 'NOT AVAILABLE - heuristic fallback'}")

    items = []
    try:
        for m in folder.Items:
            try:
                eid = getattr(m, "EntryID", "") or ""
                if not eid:
                    continue
                items.append(m)
            except Exception:
                continue
    except Exception as e:
        print(f"ERROR: could not enumerate folder items: {e}")
        sys.exit(1)
    print(f"  found {len(items)} items in {ACTION_REQUIRED_FOLDER}")

    wb, ws = _ensure_workbook()
    existing = _existing_rows(ws)

    appended = 0
    updated = 0
    live_ids = set()

    for msg in items:
        try:
            eid = getattr(msg, "EntryID", "") or ""
            subj = getattr(msg, "Subject", "") or ""
            sent_on = _to_dt(getattr(msg, "SentOn", None)) or _to_dt(getattr(msg, "ReceivedTime", None))
            owners = _recipients(msg)
        except Exception:
            continue
        live_ids.add(eid)

        date_sent_str = sent_on.strftime("%Y-%m-%d") if sent_on else ""

        # Action + target date: cache first, else LLM, else heuristic
        cached = team_cache.get(eid) if isinstance(team_cache.get(eid), dict) else None
        if cached and cached.get("summary"):
            action_text  = cached.get("summary", "")
            target_date  = cached.get("target_date", "") or ""
        else:
            body_txt = _get_body(msg)
            action_text = ""
            target_date = ""
            if use_llm:
                res = _summarize_with_llm(subj, body_txt)
                action_text = res.get("summary", "")
                target_date = res.get("target_date", "")
            if not action_text:
                action_text = _heuristic_summary(subj, body_txt)
            if not target_date:
                target_date = _extract_target_date_regex(subj, body_txt)
            team_cache[eid] = {
                "summary": action_text,
                "target_date": target_date,
                "subject": subj,
                "summarized_at": datetime.now().isoformat(timespec="seconds"),
                "method": "llm" if use_llm else "heuristic",
            }

        notes = _build_notes(msg)
        link  = f"outlook:{eid}" if eid else ""

        if eid in existing:
            r = existing[eid]
            # Refresh everything EXCEPT Status (user-managed) and Date Sent (immutable)
            ws.cell(row=r, column=1, value=subj or ws.cell(row=r, column=1).value)
            ws.cell(row=r, column=3, value=action_text or ws.cell(row=r, column=3).value)
            if target_date:
                ws.cell(row=r, column=4, value=target_date)
            # column 5 (Status) intentionally NOT touched
            ws.cell(row=r, column=6, value=owners or ws.cell(row=r, column=6).value)
            if notes:
                ws.cell(row=r, column=7, value=notes)
            updated += 1
        else:
            ws.append([
                subj,                # 1 Subject
                date_sent_str,       # 2 Date Sent
                action_text,         # 3 Action
                target_date,         # 4 Target Date
                "OPEN",              # 5 Status - initial only, never overwritten
                owners,              # 6 Action Owners
                notes,               eid,                 # 8 EntryID
                link,                # 9 Outlook Link
            ])
            last_row = ws.max_row
            if link:
                cell = ws.cell(row=last_row, column=9)
                cell.hyperlink = link
                cell.style = "Hyperlink"
            appended += 1

    # Reconcile: items removed from folder -> Status = "Done" + green fill
    marked_done = 0
    for eid, r in existing.items():
        if eid not in live_ids:
            current_status = ws.cell(row=r, column=5).value
            if current_status != "Done":
                ws.cell(row=r, column=5, value="Done")
                marked_done += 1
            # Paint the row green (cols 1..9)
            for col in range(1, len(HEADERS) + 1):
                ws.cell(row=r, column=col).fill = GREEN_FILL

    # Style
    try:
        for c in ws[1]:
            c.font = Font(bold=True)
        ws.freeze_panes = "A2"
        widths = {1: 50, 2: 12, 3: 70, 4: 14, 5: 12, 6: 40, 7: 70, 8: 60, 9: 30}
        wrap = Alignment(wrap_text=True, vertical="top")
        for row in ws.iter_rows(min_row=2):
            row[2].alignment = wrap  # Action
            row[6].alignment = wrap  # Notes
        for col, w in widths.items():
            ws.column_dimensions[ws.cell(row=1, column=col).column_letter].width = w
    except Exception:
        pass

    wb.save(OUTPUT_XLSX)
    wb.close()
    _save_team_cache(team_cache)

    print(f"  appended  : {appended}")
    print(f"  updated   : {updated}  (Status not touched for live items)")
    print(f"  done      : {marked_done}  (removed from folder -> Status=Done, row green)")
    print(f"  output    : {OUTPUT_XLSX}")
    print(f"[{datetime.now():%Y-%m-%d %H:%M:%S}] done")


if __name__ == "__main__":
    main()
-> Status=Done, row green)")
    print(f"  output    : {OUTPUT_XLSX}")
    print(f"[{datetime.now():%Y-%m-%d %H:%M:%S}] done")


if __name__ == "__main__":
    main()
