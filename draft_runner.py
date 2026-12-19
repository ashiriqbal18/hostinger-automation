import email.utils
import imaplib
import json
import os
import re
from email.message import EmailMessage
import gspread
from google.oauth2.service_account import Credentials

SCOPES = ["https://www.googleapis.com/auth/spreadsheets"]


def get_gspread_client():
    raw_json = os.environ["GOOGLE_CREDENTIALS_JSON"]
    creds_dict = json.loads(raw_json)
    creds = Credentials.from_service_account_info(creds_dict, scopes=SCOPES)
    return gspread.authorize(creds)


def render_template(text: str, row: dict) -> str:
    def repl(match):
        key = match.group(1).strip()
        return str(row.get(key, ""))
    return re.sub(r"\{\{\s*(.*?)\s*\}\}", repl, text)


def find_drafts_mailbox(imap: imaplib.IMAP4_SSL) -> str:
    status, mailboxes = imap.list()
    if status != "OK" or not mailboxes:
        return "Drafts"
    candidates = []
    for raw in mailboxes:
        line = raw.decode(errors="ignore")
        if "draft" in line.lower():
            m = re.search(r'"([^"]+)"\s*$', line)
            name = m.group(1) if m else line.split()[-1].strip('"')
            candidates.append(name)
    for preferred in ("Drafts", "INBOX.Drafts", "Draft"):
        for c in candidates:
            if c.lower() == preferred.lower():
                return c
    return candidates[0] if candidates else "Drafts"


def save_draft_imap(imap_host, imap_port, imap_user, imap_pass, to_addr, subject, body):
    msg = EmailMessage()
    msg["From"] = imap_user
    msg["To"] = to_addr
    msg["Subject"] = subject
    msg["Date"] = email.utils.formatdate(localtime=True)
    plain = re.sub(r"<[^>]+>", " ", body)
    plain = re.sub(r"\s+", " ", plain).strip()
    msg.set_content(plain or " ")
    if "<" in body and ">" in body:
        msg.add_alternative(body, subtype="html")

    with imaplib.IMAP4_SSL(imap_host, int(imap_port)) as imap:
        imap.login(imap_user, imap_pass)
        drafts_box = find_drafts_mailbox(imap)
        status, _ = imap.append(
            f'"{drafts_box}"',
            "\\Draft",
            imaplib.Time2Internaldate(email.utils.localtime()),
            msg.as_bytes(),
        )
        if status != "OK":
            raise RuntimeError(f"IMAP APPEND failed for {to_addr} in {drafts_box}")


def get_email_send_flag(row: dict) -> str:
    for key, value in row.items():
        if re.sub(r"[\s_-]+", "", str(key)).lower() == "emailsend":
            return str(value).strip().upper()
    return ""


def get_email_address(row: dict) -> str:
    for key, value in row.items():
        norm = re.sub(r"[\s_-]+", "", str(key)).lower()
        if norm in ("primaryemails", "primaryemail"):
            raw = str(value).strip()
            if raw:
                parts = re.split(r"[,;\n]+", raw)
                for p in parts:
                    candidate = p.strip()
                    if "@" in candidate:
                        return candidate
    return ""


def main():
    gc = get_gspread_client()

    source_ws = gc.open_by_key(os.environ["SOURCE_SHEET_ID"]).sheet1
    template_ws = gc.open_by_key(os.environ["TEMPLATE_SHEET_ID"]).sheet1

    template_rows = template_ws.get_all_records()
    if not template_rows:
        raise RuntimeError("Template sheet is empty.")
    tpl = template_rows[0]
    subject_tpl = str(tpl.get("Subject") or tpl.get("subject") or "")
    body_tpl = str(tpl.get("Body") or tpl.get("body") or "")

    headers = source_ws.row_values(1)
    print("Headers:", headers)

    email_send_col_idx = None
    for i, h in enumerate(headers, start=1):
        if re.sub(r"[\s_-]+", "", str(h)).lower() == "emailsend":
            email_send_col_idx = i
            break
    if email_send_col_idx is None:
        raise RuntimeError("Column 'Email Send' not found in source sheet headers.")

    rows = source_ws.get_all_records()
    print("Total rows:", len(rows))
    if rows:
        print("First row keys:", list(rows[0].keys()))

    imap_host = os.environ["IMAP_HOST"]
    imap_port = os.environ.get("IMAP_PORT", "993")
    imap_user = os.environ["IMAP_USER"]
    imap_pass = os.environ["IMAP_PASS"]

    created = 0
    skipped_not_no = 0
    skipped_no_email = 0

    for idx, row in enumerate(rows, start=2):
        flag = get_email_send_flag(row)
        if flag != "NO":
            skipped_not_no += 1
            continue

        to_addr = get_email_address(row)
        if not to_addr:
            skipped_no_email += 1
            print(f"Row {idx}: Email Send is NO, but no email address found.")
            continue

        subject = render_template(subject_tpl, row)
        body = render_template(body_tpl, row)

        save_draft_imap(imap_host, imap_port, imap_user, imap_pass, to_addr, subject, body)
        source_ws.update_cell(idx, email_send_col_idx, "DRAFTED")
        created += 1

    print(
        f"Drafts created: {created} | "
        f"Skipped (not NO): {skipped_not_no} | "
        f"Skipped (missing email): {skipped_no_email}"
    )


if __name__ == "__main__":
    main()
