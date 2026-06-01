r"""
migrate_at_folders.py

One-shot migration. Moves emails from the OLD Inbox @-folders to the NEW
@-folders living under 0_AVS in the Online Archive.

Run order:
  1. setup_archive_folders.py     (ensures new @-folders exist under 0_AVS)
  2. migrate_at_folders.py        (this script — moves contents over)
  3. inbox_triage.py              (resume normal daily run)

Default is DRY_RUN=True. Set DRY_RUN=False to actually move.

What gets touched:
  - For each name in AT_FOLDERS below: looks for Inbox/<name>, moves every
    item it finds into 0_AVS/<name>.
  - Does NOT delete the old Inbox folder after emptying it (do that manually
    once you've verified, or set DELETE_EMPTY_OLD = True).

Usage:
  python migrate_at_folders.py
"""

import sys
import win32com.client

DRY_RUN              = False       # set False to actually move
DELETE_EMPTY_OLD     = False      # after move, delete the now-empty Inbox @-folder
MAX_MOVES_PER_FOLDER = 5000       # safety cap per source folder

# Destination root for the new @-folders
ARCHIVE_STORE = "Online Archive - Rishi.Rane@gehealthcare.com"
ARCHIVE_PATH  = ("Archive", "0_AVS")

# Every @-folder that may exist in the old Inbox location
AT_FOLDERS = [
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
    "@NONE",
    "@ACTIONS_CLOSED",
]


def resolve(ns, path_parts):
    try:
        cur = ns.Folders[path_parts[0]]
        for p in path_parts[1:]:
            cur = cur.Folders[p]
        return cur
    except Exception:
        return None


def find_child_ci(parent, name):
    """Case-insensitive subfolder lookup."""
    if parent is None:
        return None
    lc = name.lower()
    try:
        for f in parent.Folders:
            try:
                if (f.Name or "").lower() == lc:
                    return f
            except Exception:
                continue
    except Exception:
        return None
    return None


def main():
    print("=" * 78)
    mode = "DRY-RUN (no moves)" if DRY_RUN else "LIVE (will move)"
    print(f"  migrate_at_folders.py — {mode}")
    print("=" * 78)
    print(f"  destination root: {ARCHIVE_STORE}/{'/'.join(ARCHIVE_PATH)}/")
    print(f"  @-folders:        {len(AT_FOLDERS)}")
    print(f"  delete empty old: {DELETE_EMPTY_OLD}")
    print()

    outlook = win32com.client.Dispatch("Outlook.Application")
    ns = outlook.GetNamespace("MAPI")
    inbox = ns.GetDefaultFolder(6)

    dest_root = resolve(ns, (ARCHIVE_STORE,) + ARCHIVE_PATH)
    if dest_root is None:
        print(f"FATAL: cannot resolve {ARCHIVE_STORE}/{'/'.join(ARCHIVE_PATH)}")
        print("Run setup_archive_folders.py first.")
        sys.exit(1)

    grand_moved = 0
    grand_scanned = 0
    summary = []

    for name in AT_FOLDERS:
        src = find_child_ci(inbox, name)
        dst = find_child_ci(dest_root, name)
        if src is None:
            print(f"[{name}] no old Inbox folder found — nothing to migrate")
            summary.append((name, 0, 0, "no source"))
            continue
        if dst is None:
            print(f"[{name}] NEW destination missing under 0_AVS — skipping. "
                  f"Run setup_archive_folders.py.")
            summary.append((name, 0, 0, "no destination"))
            continue
        try:
            n_items = src.Items.Count
        except Exception:
            n_items = 0
        print(f"\n[{name}] Inbox/{src.Name}  ({n_items} items)  ->  "
              f"0_AVS/{dst.Name}")
        if n_items == 0:
            summary.append((name, 0, 0, "empty"))
            continue

        # Snapshot the items because moving from a live collection
        # mutates the iterator.
        try:
            items_snap = list(src.Items)
        except Exception as e:
            print(f"  could not enumerate items: {e}")
            summary.append((name, 0, 0, f"err: {e}"))
            continue

        scanned = 0
        moved   = 0
        for m in items_snap:
            scanned += 1
            grand_scanned += 1
            if moved >= MAX_MOVES_PER_FOLDER:
                print(f"  [CAP] stopped at {MAX_MOVES_PER_FOLDER} per source")
                break
            try:
                subj = (m.Subject or "")[:60]
            except Exception:
                subj = "(no subject)"
            if DRY_RUN:
                print(f"  [DRY] {subj}")
            else:
                try:
                    m.Move(dst)
                    moved += 1
                    grand_moved += 1
                    if moved % 25 == 0:
                        print(f"  [MOVED {moved}] ...")
                except Exception as e:
                    print(f"  [ERR] move failed: {e} | {subj}")
        print(f"  [{name}] scanned={scanned}, moved={moved}")
        summary.append((name, scanned, moved, "ok"))

        # Optionally clean up the empty source folder
        if DELETE_EMPTY_OLD and not DRY_RUN:
            try:
                still = src.Items.Count
            except Exception:
                still = 1
            if still == 0:
                try:
                    src.Delete()
                    print(f"  [DEL] removed empty Inbox/{name}")
                except Exception as e:
                    print(f"  [WARN] could not delete Inbox/{name}: {e}")

    print()
    print("=" * 78)
    print("  SUMMARY")
    print("=" * 78)
    print(f"  total scanned: {grand_scanned}")
    print(f"  total moved:   {grand_moved}  ({'DRY-RUN' if DRY_RUN else 'LIVE'})")
    print()
    print(f"  {'folder':<24}  {'scanned':>8}  {'moved':>8}  status")
    for name, scanned, moved, status in summary:
        print(f"  {name:<24}  {scanned:>8}  {moved:>8}  {status}")


if __name__ == "__main__":
    main()
