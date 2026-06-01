r"""
list_archive_folders.py

Read-only walker of the AVS archive tree. Dumps the folder structure
(with item counts) to a text file Claude can read.

Usage:
    python list_archive_folders.py

Output:
    C:\Hrishi\RishiTools\Email Automation\archive_structure.txt
"""

import win32com.client
from datetime import datetime
from pathlib import Path

ROOT_STORE = "Online Archive - Rishi.Rane@gehealthcare.com"
ROOT_PATH  = ("Archive", "0_AVS")
OUTPUT     = Path(r"C:\Hrishi\RishiTools\Email Automation\archive_structure.txt")
MAX_DEPTH  = 10


def resolve(ns, path_parts):
    try:
        cur = ns.Folders[path_parts[0]]
        for p in path_parts[1:]:
            cur = cur.Folders[p]
        return cur
    except Exception as e:
        print(f"resolve failed for {'/'.join(path_parts)}: {e}")
        return None


def walk(folder, lines, depth=0, prefix=""):
    if depth > MAX_DEPTH:
        return
    try:
        items_count = folder.Items.Count
    except Exception:
        items_count = "?"
    try:
        subs = list(folder.Folders)
    except Exception:
        subs = []
    indent = "  " * depth
    lines.append(f"{indent}- {folder.Name}/   ({items_count} items, {len(subs)} subfolder(s))")
    for sf in sorted(subs, key=lambda x: x.Name.lower()):
        walk(sf, lines, depth + 1)


def main():
    print(f"Connecting to Outlook MAPI ...")
    outlook = win32com.client.Dispatch("Outlook.Application")
    ns = outlook.GetNamespace("MAPI")

    # Try the requested nested path first
    print(f"Resolving {ROOT_STORE}/{'/'.join(ROOT_PATH)} ...")
    root = resolve(ns, (ROOT_STORE,) + ROOT_PATH)

    lines = []
    lines.append("=" * 78)
    lines.append(f" Generated: {datetime.now().isoformat()}")
    lines.append("=" * 78)

    if root is None:
        # Fall back: walk from store root with deeper recursion so we see what's there.
        print(f"Could not resolve {'/'.join(ROOT_PATH)} — falling back to full store walk.")
        try:
            store = ns.Folders[ROOT_STORE]
        except Exception as e:
            print(f"FATAL: store not openable either: {e}")
            return
        lines.append(f" FALLBACK: full walk of store '{ROOT_STORE}'")
        lines.append(f" (requested path '{'/'.join(ROOT_PATH)}' was not found — see structure below)")
        lines.append("=" * 78)
        walk(store, lines, depth=0)
    else:
        lines.insert(1, f" Archive tree under: {ROOT_STORE}/{'/'.join(ROOT_PATH)}")
        walk(root, lines, depth=0)

    OUTPUT.parent.mkdir(parents=True, exist_ok=True)
    OUTPUT.write_text("\n".join(lines), encoding="utf-8")
    print(f"\nWritten {len(lines)} lines to: {OUTPUT}")


if __name__ == "__main__":
    main()
