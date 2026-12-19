import email.utils
import imaplib
import json
import os
import re
from email.message import EmailMessage
import gspread
from google.oauth2.service_account import Credentials

SCOPES = ["https://www.googleapis.com/auth/spreadsheets"]


def norm_key(k: str) -> str:
    return re.sub(r"[\s_-]+", "", str(k)).lower()


def get_gspread_client():
    raw_json = os.environ["GOOGLE_CREDENTIALS_JSON"]
    creds_dict = json.loads(raw_json)
    creds = Credentials.from_service_account_info(creds_dict, scopes=SCOPES)
    return gspread.authorize(creds)


def build_normalized_lookup(row: dict) -> dict:
    lookup = {}
    for k, v in row.items():
        nk = norm_key(k)
        if nk and nk not in lookup:
            lookup[nk] = v
    return lookup


def render_template(text: str, row: dict) -> str:
    lookup = build_normalized_lookup(row)
    aliases = {
        "primaryemail": "primaryemails",
        "email": "primaryemails",
    }

    def repl(match):
        raw_key = match.group(1).strip()
        nk = norm_key(raw_key)
        if nk in lookup:
            return str(lookup[nk])
        alias = aliases.get(nk)
        if alias and alias in lookup:
            return str(lookup[alias])
        return ""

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

    has_html = "<" in body and ">" in body
    if has_html:
        plain = re.sub(r"<[^>]+>", " ", body)
        plain = re.sub(r"\s+", " ", plain).strip()
        msg.set_content(plain or " ")
        msg.add_alternative(body, subtype="html")
    else:
        msg.set_content(body or " ")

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
        if norm_key(key) == "emailsend":
            return str(value).strip().upper()
    return ""


def get_email_address(row: dict) -> str:
    for key, value in row.items():
        if norm_key(key) in ("primaryemails", "primaryemail"):
            raw = str(value).strip()
            if raw:
                for part in re.split(r"[,;\n]+", raw):
                    candidate = part.strip()
                    if "@" in candidate:
                        return candidate
    return ""


def extract_template(tpl: dict):
    lookup = build_normalized_lookup(tpl)
    subject_tpl = str(lookup.get("subject") or "").strip()
    body_tpl = str(
        lookup.get("email")
        or lookup.get("body")
        or lookup.get("template")
        or ""
    )
    return subject_tpl, body_tpl


def find_matching_template(template_rows: list, lead_row: dict) -> dict:
    lead_lookup = build_normalized_lookup(lead_row)
    lead_email = str(lead_lookup.get("primaryemails") or "").strip().lower()
    lead_company = str(lead_lookup.get("company") or "").strip().lower()

    if lead_email:
        for tpl in template_rows:
            tpl_lookup = build_normalized_lookup(tpl)
            tpl_email = str(
                tpl_lookup.get("primaryemail") or tpl_lookup.get("primaryemails") or ""
            ).strip().lower()
            if tpl_email and tpl_email == lead_email:
                return tpl

    if lead_company:
        for tpl in template_rows:
            tpl_lookup = build_normalized_lookup(tpl)
            tpl_company = str(tpl_lookup.get("company") or "").strip().lower()
            if tpl_company and tpl_company == lead_company:
                return tpl

    return template_rows[0]


def main():
    gc = get_gspread_client()

    source_ws = gc.open_by_key(os.environ["SOURCE_SHEET_ID"]).sheet1
    template_ws = gc.open_by_key(os.environ["TEMPLATE_SHEET_ID"]).sheet1

    template_rows = template_ws.get_all_records()
    if not template_rows:
        raise RuntimeError("Template sheet is empty.")

    sample_subject, sample_body = extract_template(template_rows[0])
    print("Template keys:", list(template_rows[0].keys()))
    print("Sample template subject:", sample_subject)
    print("Sample template body length:", len(sample_body))

    headers = source_ws.row_values(1)
    email_send_col_idx = None
    for i, h in enumerate(headers, start=1):
        if norm_key(h) == "emailsend":
            email_send_col_idx = i
            break
    if email_send_col_idx is None:
        raise RuntimeError("Column 'Email Send' not found in source sheet headers.")

    rows = source_ws.get_all_records()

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
            print(f"Row {idx}: Email Send is NO, but no Primary Emails found.")
            continue

        matched_tpl = find_matching_template(template_rows, row)
        subject_tpl, body_tpl = extract_template(matched_tpl)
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
