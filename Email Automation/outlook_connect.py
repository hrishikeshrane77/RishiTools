"""
outlook_connect.py
Connects to Outlook via COM and prints basic inbox info to confirm the connection works.

Setup:
    pip install pywin32

Run:
    python outlook_connect.py
"""

import win32com.client

def connect_outlook():
    outlook = win32com.client.Dispatch("Outlook.Application")
    ns = outlook.GetNamespace("MAPI")
    inbox = ns.GetDefaultFolder(6)  # 6 = olFolderInbox
    return outlook, ns, inbox

def main():
    try:
        outlook, ns, inbox = connect_outlook()
        print("Connected to Outlook.")
        print(f"Default account: {ns.CurrentUser.Name}")
        print(f"Inbox folder:    {inbox.Name}")
        print(f"Total items:     {inbox.Items.Count}")
        print(f"Unread items:    {inbox.UnReadItemCount}")
    except Exception as e:
        print(f"Connection failed: {e}")

if __name__ == "__main__":
    main()
