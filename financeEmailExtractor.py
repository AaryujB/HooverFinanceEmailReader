"""
Hoover Institution Finance Mailbox → Excel Extractor
------------------------------------------------------
Connects to a shared Outlook/Microsoft 365 mailbox you have access to,
reads emails, sorts them into categories, and writes everything to an
Excel workbook with one tab per category.

HOW AUTH WORKS (read this first):
This uses "device code flow" - when you run the script, it prints a
URL and a code. You open the URL in a browser, enter the code, and log
in with YOUR OWN Hoover Microsoft 365 account (the one that already has
access to the shared finance mailbox). No password is ever typed into
or stored by this script - Microsoft handles the login on their site.

It uses Microsoft's own pre-registered "Graph PowerShell" app ID, so in
most organizations you do NOT need IT to register a new Azure app or
grant admin approval - your own consent is enough for read-only mail
access. If your organization has locked this down, you'll get a clear
"admin consent required" error, and you'll need to ask IT to approve
the Mail.Read permission for your account (or register a proper app -
ask me and I'll walk you through it).

SETUP:
    pip install msal openpyxl python-dateutil

CONFIGURE (edit the values right below):
    SHARED_MAILBOX  = the email address of the shared finance mailbox
    DAYS_BACK       = how many days of email history to pull
"""

import re
import sys
from datetime import datetime, timedelta, timezone

import requests
from msal import PublicClientApplication

# ============ CONFIGURE THESE ============
SHARED_MAILBOX = "hooverfinance@stanford.edu"   # <-- change to the real shared mailbox address
DAYS_BACK = 90                           # <-- how far back to pull emails
OUTPUT_FILE = "hoover_finance_emails.xlsx"
# ===========================================

# Microsoft's own public "Graph PowerShell" client ID - pre-registered
# in every Microsoft 365 tenant, so no custom app registration needed
# for basic read-only mail access.
CLIENT_ID = "14d82eec-204b-4c2f-b7e8-296a70dab67e"
AUTHORITY = "https://login.microsoftonline.com/common"
SCOPES = ["Mail.Read"]

GRAPH_URL = "https://graph.microsoft.com/v1.0"


def get_access_token():
    app = PublicClientApplication(CLIENT_ID, authority=AUTHORITY)

    # Try silent login from a cached token first
    accounts = app.get_accounts()
    result = None
    if accounts:
        result = app.acquire_token_silent(SCOPES, account=accounts[0])

    if not result:
        flow = app.initiate_device_flow(scopes=SCOPES)
        if "user_code" not in flow:
            raise RuntimeError(f"Could not start device login: {flow}")
        print("\n" + "=" * 60)
        print(flow["message"])
        print("=" * 60 + "\n")
        result = app.acquire_token_by_device_flow(flow)

    if "access_token" not in result:
        raise RuntimeError(
            f"Login failed: {result.get('error')}: {result.get('error_description')}"
        )
    return result["access_token"]


def fetch_emails(token, mailbox, days_back):
    """Pull messages from the shared mailbox's Inbox, paging through results."""
    since = (datetime.now(timezone.utc) - timedelta(days=days_back)).strftime(
        "%Y-%m-%dT%H:%M:%SZ"
    )
    url = (
        f"{GRAPH_URL}/users/{mailbox}/mailFolders/inbox/messages"
        f"?$filter=receivedDateTime ge {since}"
        f"&$select=subject,from,receivedDateTime,bodyPreview,hasAttachments"
        f"&$top=50"
    )
    headers = {"Authorization": f"Bearer {token}"}

    messages = []
    while url:
        resp = requests.get(url, headers=headers)
        if resp.status_code == 403:
            raise RuntimeError(
                "Access denied (403). This usually means the account you logged "
                "in with doesn't have delegated 'Full Access' permission on "
                f"{mailbox} in Exchange, or your org requires admin consent for "
                "Mail.Read. Ask IT to check either of those."
            )
        resp.raise_for_status()
        data = resp.json()
        messages.extend(data.get("value", []))
        url = data.get("@odata.nextLink")  # Graph API pagination
        print(f"  fetched {len(messages)} messages so far...")

    return messages


# ---------- Categorization ----------
CATEGORY_RULES = [
    ("Invoices/Receipts", [
        r"\binvoice\b", r"\breceipt\b", r"\bbill(ed|ing)?\b", r"\border confirmation\b",
    ]),
    ("Expenses/Reimbursements", [
        r"\bexpense report\b", r"\breimburs", r"\bper diem\b", r"\btravel expense\b",
    ]),
    ("Payments/Wire Transfers", [
        r"\bwire transfer\b", r"\bpayment (sent|received|confirmation)\b",
        r"\bach\b", r"\bdeposit\b", r"\bcheck (request|#)\b",
    ]),
    ("Questions", [
        r"\?\s*$", r"\bcould you\b", r"\bcan you\b", r"\bplease advise\b",
        r"\bwondering if\b", r"\bquestion about\b",
    ]),
]


def categorize(subject, body_preview):
    text = f"{subject} {body_preview}".lower()
    for category, patterns in CATEGORY_RULES:
        for pat in patterns:
            if re.search(pat, text):
                return category
    return "General"


AMOUNT_PATTERN = re.compile(r"\$\s?[\d,]+(?:\.\d{2})?")


def extract_amounts(text):
    found = AMOUNT_PATTERN.findall(text or "")
    return ", ".join(found) if found else ""


def build_rows(messages):
    rows = []
    for m in messages:
        subject = m.get("subject") or "(no subject)"
        sender = (m.get("from") or {}).get("emailAddress", {}).get("address", "")
        sender_name = (m.get("from") or {}).get("emailAddress", {}).get("name", "")
        received = m.get("receivedDateTime", "")
        preview = m.get("bodyPreview", "")
        has_attach = m.get("hasAttachments", False)

        category = categorize(subject, preview)
        amounts = extract_amounts(f"{subject} {preview}")

        rows.append({
            "Category": category,
            "Date": received,
            "From Name": sender_name,
            "From Email": sender,
            "Subject": subject,
            "Amount(s) Found": amounts,
            "Has Attachment": "Yes" if has_attach else "No",
            "Preview": preview[:200],
        })
    return rows


def write_excel(rows, output_file):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    wb.remove(wb.active)  # remove default blank sheet

    categories = ["Invoices/Receipts", "Expenses/Reimbursements",
                  "Payments/Wire Transfers", "Questions", "General"]

    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True)
    columns = ["Date", "From Name", "From Email", "Subject",
               "Amount(s) Found", "Has Attachment", "Preview"]

    for cat in categories:
        cat_rows = [r for r in rows if r["Category"] == cat]
        ws = wb.create_sheet(title=cat[:31])  # Excel sheet name limit
        ws.append(columns)
        for col_idx in range(1, len(columns) + 1):
            cell = ws.cell(row=1, column=col_idx)
            cell.fill = header_fill
            cell.font = header_font
        for r in cat_rows:
            ws.append([r[c] for c in columns])
        for col_idx, col_name in enumerate(columns, start=1):
            width = max(14, min(50, len(col_name) + 4))
            ws.column_dimensions[get_column_letter(col_idx)].width = width
        ws.freeze_panes = "A2"

    # Summary sheet up front
    summary = wb.create_sheet(title="Summary", index=0)
    summary.append(["Category", "Count"])
    for cell in summary[1]:
        cell.fill = header_fill
        cell.font = header_font
    for cat in categories:
        summary.append([cat, sum(1 for r in rows if r["Category"] == cat)])
    summary.column_dimensions["A"].width = 30
    summary.column_dimensions["B"].width = 12

    wb.save(output_file)
    print(f"\nSaved {len(rows)} emails to {output_file}")


def main():
    print(f"Logging in (you'll need to authorize in your browser)...")
    token = get_access_token()

    print(f"Fetching emails from {SHARED_MAILBOX} (last {DAYS_BACK} days)...")
    messages = fetch_emails(token, SHARED_MAILBOX, DAYS_BACK)

    print(f"Categorizing {len(messages)} emails...")
    rows = build_rows(messages)

    write_excel(rows, OUTPUT_FILE)


if __name__ == "__main__":
    try:
        main()
    except Exception as e:
        print(f"\nERROR: {e}", file=sys.stderr)
        sys.exit(1)