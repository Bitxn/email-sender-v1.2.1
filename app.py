#!/usr/bin/env python3
"""Send personalised emails one by one from a contacts file.

Run:   python app.py

It asks you for:
  1. the path to your contacts file (CSV with columns: email, name, company)
  2. your sender email and Gmail app password
  3. a final 'yes' before anything is sent

In the subject and body (from email_template.txt), [name] becomes the person's
name and [company name] becomes their company.
"""

import csv
import getpass
import random
import re
import smtplib
import ssl
import sys
import time
from datetime import datetime
from email.message import EmailMessage
from email.utils import formataddr, formatdate, make_msgid
from pathlib import Path

HERE = Path(__file__).resolve().parent
TEMPLATE_FILE = HERE / "email_template.txt"
LOG_FILE = HERE / "sent_log.csv"
SMTP_HOST = "smtp.gmail.com"
SMTP_PORT = 587
MIN_DELAY = 30   # seconds between emails (random between MIN and MAX)
MAX_DELAY = 90
MAX_CONSECUTIVE_FAILURES = 5

PLACEHOLDER_RE = re.compile(r"\[(name|company[ _]name)\]", re.IGNORECASE)
EMAIL_RE = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]+$")
LOG_FIELDS = ["timestamp", "email", "name", "company", "status", "detail"]
NAME_FALLBACK = "sir/maam"        # used when the name cell is empty
COMPANY_FALLBACK = "your company"  # used when the company cell is empty


def fill(text, contact):
    values = {
        "name": contact["name"] or NAME_FALLBACK,
        "company name": contact["company"] or COMPANY_FALLBACK,
    }
    # [company_name] and [company name] both work
    return PLACEHOLDER_RE.sub(
        lambda m: values[m.group(1).lower().replace("_", " ")], text)


def load_template():
    if not TEMPLATE_FILE.exists():
        sys.exit(f"Missing {TEMPLATE_FILE.name} next to app.py")
    lines = TEMPLATE_FILE.read_text(encoding="utf-8").splitlines()
    if not lines or not lines[0].lower().startswith("subject:"):
        sys.exit(f"{TEMPLATE_FILE.name}: first line must be 'Subject: ...'")
    subject = lines[0].split(":", 1)[1].strip()
    body = "\n".join(lines[1:]).strip("\n")
    return subject, body


def ask_contacts_path():
    """Accepts a typed path or a path dragged into the terminal (quotes/escapes handled)."""
    while True:
        raw = input("Path to your contacts file (CSV): ").strip()
        raw = raw.strip("'\"").replace("\\ ", " ")
        path = Path(raw).expanduser()
        if path.is_file():
            return path
        print(f"  File not found: {raw}  -- try again.")


def read_rows(path):
    """Returns (headers, rows) for a .csv or .xlsx file (first sheet for Excel)."""
    if path.suffix.lower() in (".xlsx", ".xlsm"):
        try:
            from openpyxl import load_workbook
        except ImportError:
            sys.exit("To read Excel files run:  pip3 install openpyxl\n"
                     "Or save the sheet as CSV and use that instead.")
        sheet = load_workbook(path, read_only=True, data_only=True).worksheets[0]
        all_rows = list(sheet.iter_rows(values_only=True))
        if not all_rows:
            sys.exit(f"{path.name}: the first sheet is empty")
        headers = [str(h or "").strip().lower() for h in all_rows[0]]
        rows = [dict(zip(headers, ["" if v is None else str(v) for v in r]))
                for r in all_rows[1:]]
        return headers, rows
    with path.open(newline="", encoding="utf-8-sig") as f:
        reader = csv.DictReader(f)
        headers = [h.strip().lower() for h in (reader.fieldnames or [])]
        return headers, list(reader)


def load_contacts(path):
    headers, raw_rows = read_rows(path)
    missing = {"email", "name", "company"} - set(headers)
    if missing:
        sys.exit(f"{path.name} is missing column(s): {', '.join(sorted(missing))}")
    contacts, seen = [], set()
    for line_no, raw in enumerate(raw_rows, start=2):
        row = {(k or "").strip().lower(): (v or "").strip() for k, v in raw.items()}
        email = row.get("email", "")
        if not EMAIL_RE.match(email):
            print(f"  skip row {line_no}: invalid email '{email}'")
            continue
        if email.lower() in seen:
            print(f"  skip row {line_no}: duplicate {email}")
            continue
        seen.add(email.lower())
        contacts.append(row)
    return contacts


def load_already_sent():
    if not LOG_FILE.exists():
        return set()
    with LOG_FILE.open(newline="", encoding="utf-8") as f:
        return {r["email"].lower() for r in csv.DictReader(f) if r.get("status") == "sent"}


class SendLog:
    def __init__(self):
        new = not LOG_FILE.exists()
        self.f = LOG_FILE.open("a", newline="", encoding="utf-8")
        self.writer = csv.DictWriter(self.f, fieldnames=LOG_FIELDS)
        if new:
            self.writer.writeheader()

    def write(self, contact, status, detail=""):
        self.writer.writerow({
            "timestamp": datetime.now().isoformat(timespec="seconds"),
            "email": contact["email"], "name": contact["name"],
            "company": contact["company"], "status": status, "detail": detail,
        })
        self.f.flush()

    def close(self):
        self.f.close()


def connect(user, password):
    context = ssl.create_default_context()
    server = smtplib.SMTP(SMTP_HOST, SMTP_PORT, timeout=30)
    server.ehlo()
    server.starttls(context=context)
    server.ehlo()
    server.login(user, password)
    return server


def build_message(sender_name, sender_email, to_email, subject, body):
    msg = EmailMessage()
    msg["From"] = formataddr((sender_name, sender_email)) if sender_name else sender_email
    msg["To"] = to_email
    msg["Subject"] = subject
    msg["Date"] = formatdate(localtime=True)
    msg["Message-ID"] = make_msgid(domain=sender_email.split("@", 1)[1])
    msg.set_content(body)
    return msg


def main():
    subject_t, body_t = load_template()

    contacts_path = ask_contacts_path()
    contacts = load_contacts(contacts_path)
    already = load_already_sent()
    todo = [c for c in contacts if c["email"].lower() not in already]
    print(f"\n{len(contacts)} valid contacts, {len(contacts) - len(todo)} already sent before, "
          f"{len(todo)} to send.")
    if not todo:
        print("Nothing to send.")
        return

    print("\nPreview of the first email:")
    print(f"  To:      {todo[0]['email']}")
    print(f"  Subject: {fill(subject_t, todo[0])}\n")
    print(fill(body_t, todo[0]))
    print()

    sender_email = input("Your sender email address: ").strip()
    if not EMAIL_RE.match(sender_email):
        sys.exit("That does not look like an email address.")
    sender_name = input("Your name shown to recipients (optional, Enter to skip): ").strip()
    password = getpass.getpass("Gmail app password (input hidden): ")

    answer = input(f"\nSend {len(todo)} emails from {sender_email}? Type 'yes' to start: ")
    if answer.strip().lower() != "yes":
        print("Cancelled. Nothing was sent.")
        return

    try:
        server = connect(sender_email, password)
    except smtplib.SMTPAuthenticationError:
        sys.exit("Login failed. Check the email address and app password.")

    log = SendLog()
    ok = failed = consecutive = 0
    try:
        for i, c in enumerate(todo, 1):
            msg = build_message(sender_name, sender_email, c["email"],
                                fill(subject_t, c), fill(body_t, c))
            try:
                try:
                    server.send_message(msg)
                except smtplib.SMTPServerDisconnected:
                    server = connect(sender_email, password)
                    server.send_message(msg)
                log.write(c, "sent")
                ok += 1
                consecutive = 0
                print(f"[{i}/{len(todo)}] sent to {c['email']}")
            except (smtplib.SMTPException, OSError) as e:
                log.write(c, "failed", str(e))
                failed += 1
                consecutive += 1
                print(f"[{i}/{len(todo)}] FAILED {c['email']}: {e}")
                if consecutive >= MAX_CONSECUTIVE_FAILURES:
                    print("Too many failures in a row (daily limit or account problem?). Stopping.")
                    break

            if i < len(todo):
                wait = random.uniform(MIN_DELAY, MAX_DELAY)
                print(f"    waiting {wait:.0f}s before the next one...")
                time.sleep(wait)
    except KeyboardInterrupt:
        print("\nStopped by you. Progress is saved; run python app.py again to continue.")
    finally:
        log.close()
        try:
            server.quit()
        except Exception:
            pass

    print(f"\nDone. sent={ok} failed={failed}. Log: {LOG_FILE}")


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        print("\nCancelled.")
