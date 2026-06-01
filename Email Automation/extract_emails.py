"""
extract_emails.py
Dumps internal mail from the Inbox to emails_export.json for Claude to analyze.

Skips: externals, Teams "sent a message" notifications, meeting items.
Doesn't modify your mailbox — read-only.

Run:
    python extract_emails.py
"""

import win32com.client
import json
from datetime import datetime, timedelta, timezone
from pathlib import Path

SINCE_HOURS = 2160                                   # 90-day window
INTERNAL_DOMAINS = {"gehealthcare.com", "ge.com"}
BODY_CHARS = 1500                                    # cap per message
OUTPUT = Path(r"C:\Hrishi\RishiTools\Email Automation\emails_export.json")

def _to_utc_naive(dt):
    if dt is None:
        return None
    if dt.tzinfo is not None:
        return dt.astimezone(timezone.utc).replace(tzinfo=None)
    return dt.astimezone().astimezone(timezone.utc).replace(tzinfo=None)

def sender_email(msg):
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

def sender_domain(email_addr):
    return email_addr.split("@")[-1].lower() if "@" in email_addr else ""

def main():
    outlook = win32com.client.Dispatch("Outlook.Application")
    ns = outlook.GetNamespace("MAPI")
    inbox = ns.GetDefaultFolder(6)

    cutoff_utc = datetime.now(timezone.utc) - timedelta(hours=SINCE_HOURS)
    cutoff_iso = cutoff_utc.strftime("%Y-%m-%dT%H:%M:%SZ")
    filter_dasl = "@SQL=\"urn:schemas:httpmail:datereceived\" >= '" + cutoff_iso + "'"

    items_all = inbox.Items
    try:
        items_all.Sort("[ReceivedTime]", True)
    except Exception:
        pass
    try:
        items = items_all.Restrict(filter_dasl)
    except Exception:
        items = items_all

    out = []
    cutoff_naive = cutoff_utc.replace(tzinfo=None)
    for msg in items:
        try:
            mc = getattr(msg, "MessageClass", "") or ""
            if not (mc.startswith("IPM.Note") or getattr(msg, "Class", None) == 43):
                continue
            rt = _to_utc_naive(msg.ReceivedTime)
            if rt < cutoff_naive:
                continue
            email = sender_email(msg)
            domain = sender_domain(email)
            if domain and domain not in INTERNAL_DOMAINS:
                continue                              # skip externals
            subject = msg.Subject or "(no subject)"
            if "sent a message" in subject.lower():
                continue                              # skip Teams notifications
            body = (msg.Body or "")[:BODY_CHARS]
            out.append({
                "received": rt.isoformat() + "Z",
                "sender_name": msg.SenderName or "",
                "sender_email": email,
                "subject": subject,
                "body": body,
                "unread": bool(msg.UnRead),
            })
        except Exception as e:
            print(f"  skip error: {e}")

    OUTPUT.parent.mkdir(parents=True, exist_ok=True)
    OUTPUT.write_text(json.dumps(out, indent=2, ensure_ascii=False), encoding="utf-8")
    print(f"Exported {len(out)} internal messages to {OUTPUT}")

if __name__ == "__main__":
    main()
