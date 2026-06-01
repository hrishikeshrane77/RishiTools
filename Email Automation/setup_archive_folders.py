r"""
setup_archive_folders.py

One-shot creation of the AVS archive folder structure under:
    \\Online Archive - Rishi.Rane@gehealthcare.com\Archive\AVS\

Idempotent — folders that already exist are skipped (case-insensitive).
Run once. Re-run anytime — it only creates what is missing.

Usage:
    python setup_archive_folders.py
"""

import win32com.client
import sys

ROOT_STORE  = "Online Archive - Rishi.Rane@gehealthcare.com"
ROOT_PATH   = ("Archive", "0_AVS")    # under the store above

# Tree to build (relative to ROOT_PATH).
# A trailing dict means subfolders; an empty dict / list means leaf.
# This mirrors what's actually under 0_AVS today + fills in the missing
# per-person VIP / Team subfolders that the inbox script will route into.
TREE = {
    # Inbox-style working @-folders, now living under 0_AVS to keep
    # the live Inbox truly minimal. Kept first so they sort to the top.
    "@TO_FILE":          {},   # manual queue — move items here for next-run filing
    "@ACTION_REQUIRED":  {},
    "@DEADLINE":         {},
    "@OWE_REPLY":        {},
    "@FYI":              {},
    "@REVIEW":           {},
    "@DELEGATABLE":      {},
    "@NEWSLETTERS":      {},
    "@CUSTOMER":         {},
    "@VIP":              {},
    "@ACTIONS_FOR_TEAM": {},
    "@NONE":             {},
    "@ACTIONS_CLOSED":   {},

    "0- To Read":  {},
    "0_Team": {
        "Fred":      {},   # Frederic Frugier (existing)
        "Sten":      {},   # Sten Roar Snare (existing)
        "Francois":  {},   # Francois Kotian — NEW
        "Bard":      {},   # Bard Moseng — NEW
        "Vivek":     {},   # Vivek Sachdev — NEW
        "Dan":       {},   # Dan Schneidewend — NEW
        "Erik":      {},   # Erik Steen — NEW
        "Rishi":     {},   # self / notes (existing)
    },
    "0_VIP": {
        "Jyoti":         {},   # existing
        "Philip R":      {},   # existing
        "Sylvain":       {},   # existing
        "Luke":          {},   # Lucas Delaney (existing)
        "Jeff":          {},   # existing
        "Matt Graybill": {},   # existing
        "Karley":        {},   # Karley Yoder — NEW
        "Akel":          {},   # Akel Akel — NEW
        "Roshy":         {},   # Roshy Francis — NEW
        "Marc":          {},   # Marc Schaepkens — NEW
        "Mayank":        {},   # Mayank Vijayvergia — NEW
        "Dagfinn":       {},   # Dagfinn Saetre — NEW
    },
    "1-CVIS": {
        "ICAR": {"Programs": {}, "IB": {}, "Future": {}},
        "IGS":  {"Programs": {}, "IB": {}},
        "CVUS": {"Programs": {}, "IB": {}},
        "CCP":  {"Programs": {}, "IB": {}},
    },
    "2-AVS-Cross": {
        "WWPP":                     {},
        "WWTP":                     {},
        "SII":                      {},
        "LTS":                      {},
        "AI in R&D Productivity":   {},
    },
    "3-People": {
        "Hiring":        {},
        "People-Review": {},
        "Team-Topics":   {},
    },
    "4-Budget": {},
    "5-BD": {
        "Project_Swan": {},
        "DCAR":         {},
    },
    "6-Reference": {
        "Decisions":           {},
        "Contracts-Strategic": {},
        "Key-Threads":         {},
        "Best Practices":      {},
        "Docs":                {},
        "Noise-Archive":       {},   # NONE-category items aged out of inbox
    },
    "7-Comp Intel": {},
    "8_Travel":     {},
}


def resolve(ns, path_parts):
    """Walk a folder path tuple from a top-level store. Returns folder or None."""
    try:
        cur = ns.Folders[path_parts[0]]
        for p in path_parts[1:]:
            cur = cur.Folders[p]
        return cur
    except Exception as e:
        print(f"  resolve failed for {'/'.join(path_parts)}: {e}")
        return None


def ensure(parent, name):
    """Find or create a subfolder under `parent`. Case-insensitive match."""
    if not name:
        return None
    name_lc = name.lower()
    for f in parent.Folders:
        try:
            if (f.Name or "").lower() == name_lc:
                print(f"    OK    : {parent.Name}/{f.Name}")
                return f
        except Exception:
            continue
    print(f"    CREATE: {parent.Name}/{name}")
    try:
        return parent.Folders.Add(name)
    except Exception as e:
        print(f"    ERROR : {parent.Name}/{name}  :: {e}")
        return None


def walk(parent, tree, depth=0):
    indent = "  " * depth
    for name, sub in tree.items():
        print(f"{indent}- {name}")
        child = ensure(parent, name)
        if child is None:
            continue
        if isinstance(sub, dict) and sub:
            walk(child, sub, depth + 1)


def main():
    print("=" * 70)
    print(" Creating AVS archive folder structure")
    print(f"   Store: {ROOT_STORE}")
    print(f"   Path : {'/'.join(ROOT_PATH)}/")
    print("=" * 70)

    outlook = win32com.client.Dispatch("Outlook.Application")
    ns = outlook.GetNamespace("MAPI")

    # Resolve / create the root path first (Archive, then AVS)
    try:
        store_root = ns.Folders[ROOT_STORE]
    except Exception as e:
        print(f"FATAL: cannot open store '{ROOT_STORE}': {e}")
        print("Available top-level stores:")
        try:
            for s in ns.Folders:
                print(f"  - {s.Name}")
        except Exception as de:
            print(f"  could not list stores: {de}")
        sys.exit(1)

    cur = store_root
    for p in ROOT_PATH:
        cur = ensure(cur, p)
        if cur is None:
            print(f"FATAL: cannot create/locate '{p}' under {store_root.Name}")
            sys.exit(1)

    print(f"\nRoot resolved: {ROOT_STORE}/{'/'.join(ROOT_PATH)}\n")
    walk(cur, TREE, depth=0)

    print("\n" + "=" * 70)
    print(" Done.")
    print("=" * 70)


if __name__ == "__main__":
    main()
