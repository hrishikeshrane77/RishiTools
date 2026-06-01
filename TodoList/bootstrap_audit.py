"""
One-shot: seed tasks-audit.csv from the current tasks.json so chat has
historical context for items already completed before audit logging started.

- ADDED rows use each task's real createdAt.
- COMPLETED rows are written for any task currently flagged done, using its real completedAt.
- If tasks-audit.csv already exists, this script will skip task IDs that are already logged
  so it's safe to re-run.

Usage:
    cd C:\Hrishi\RishiTools\TodoList
    python bootstrap_audit.py
"""
import json, csv, os, datetime, sys

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
TASKS_FILE = os.path.join(BASE_DIR, "tasks.json")
AUDIT_FILE = os.path.join(BASE_DIR, "tasks-audit.csv")
HEADER = ["LoggedAt", "Event", "TaskID", "Text", "Category", "AddedAt", "CompletedAt"]


def is_done(t):
    return (str(t.get("status", "")).lower() == "done") or (str(t.get("category", "")).lower() == "done")


def load_existing_keys():
    added, completed = set(), set()
    if not os.path.exists(AUDIT_FILE):
        return added, completed
    with open(AUDIT_FILE, "r", encoding="utf-8", newline="") as f:
        for row in csv.DictReader(f):
            evt = (row.get("Event") or "").lower()
            tid = row.get("TaskID") or ""
            if evt == "added" and tid:
                added.add(tid)
            elif evt == "completed" and tid:
                completed.add((tid, row.get("CompletedAt") or ""))
    return added, completed


def main():
    if not os.path.exists(TASKS_FILE):
        print(f"ERROR: {TASKS_FILE} not found")
        sys.exit(1)

    with open(TASKS_FILE, "r", encoding="utf-8") as f:
        data = json.load(f)
    items = data.get("tasks", data) if isinstance(data, dict) else data
    if not isinstance(items, list):
        print("ERROR: tasks.json has unexpected shape")
        sys.exit(1)

    added_seen, completed_seen = load_existing_keys()
    now = datetime.datetime.now().isoformat(timespec="seconds")

    rows = []
    n_added = n_completed = 0
    for t in items:
        if not isinstance(t, dict) or not t.get("id"):
            continue
        tid = t["id"]
        text = t.get("text", "")
        category = t.get("category", "")
        created = t.get("createdAt", "")
        completed = t.get("completedAt", "")

        if tid not in added_seen:
            rows.append([now, "added", tid, text, category, created, ""])
            added_seen.add(tid)
            n_added += 1

        if is_done(t):
            key = (tid, completed)
            if key not in completed_seen:
                rows.append([now, "completed", tid, text, category, created, completed])
                completed_seen.add(key)
                n_completed += 1

    if not rows:
        print("Nothing to backfill — audit already in sync with tasks.json")
        return

    new_file = not os.path.exists(AUDIT_FILE)
    with open(AUDIT_FILE, "a", encoding="utf-8", newline="") as f:
        w = csv.writer(f)
        if new_file:
            w.writerow(HEADER)
        for r in rows:
            w.writerow(r)

    print(f"Backfilled: {n_added} added + {n_completed} completed rows")
    print(f"Audit file: {AUDIT_FILE}")


if __name__ == "__main__":
    main()
