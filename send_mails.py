#!/usr/bin/env python3
"""
Cold email automation via Apple Mail (macOS).

Reads recipients from contacts.xlsx, personalizes template.txt,
and sends through Apple Mail using AppleScript.
"""

from __future__ import annotations

import argparse
import random
import re
import subprocess
import sys
import time
from datetime import datetime
from pathlib import Path
from typing import Any

import pandas as pd

import config


def log(message: str) -> None:
    """Print a timestamped log line to the terminal."""
    timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    print(f"[{timestamp}] {message}", flush=True)


def escape_applescript_literal(value: str) -> str:
    """Escape a single line for AppleScript double-quoted literals."""
    return (
        value.replace("\\", "\\\\")
        .replace('"', '\\"')
        .replace("\r\n", "\n")
        .replace("\r", "\n")
    )


def applescript_string(value: str) -> str:
    """
    Build an AppleScript string expression that preserves newlines.
    Multi-line text is joined with `return` so Mail renders paragraphs correctly.
    """
    normalized = escape_applescript_literal(value)
    lines = normalized.split("\n")
    if len(lines) == 1:
        return f'"{lines[0]}"'
    return " & return & ".join(f'"{line}"' for line in lines)


def personalize(text: str, name: str, company: str) -> str:
    """Replace {name} and {company} placeholders in text."""
    return (
        text.replace("{name}", name)
        .replace("{company}", company)
        .replace("{Name}", name)
        .replace("{Company}", company)
    )


def is_valid_email(email: str) -> bool:
    """Basic email format validation."""
    pattern = r"^[a-zA-Z0-9._%+\-]+@[a-zA-Z0-9.\-]+\.[a-zA-Z]{2,}$"
    return bool(re.match(pattern, email.strip()))


# Known brand names for proper casing when derived from email domains.
DOMAIN_COMPANY_MAP = {
    "wipro": "Wipro",
    "tcs": "TCS",
    "ey": "EY",
    "deloitte": "Deloitte",
    "kpmg": "KPMG",
    "accenture": "Accenture",
    "infosys": "Infosys",
    "cognizant": "Cognizant",
    "capgemini": "Capgemini",
    "ibm": "IBM",
    "microsoft": "Microsoft",
    "google": "Google",
    "amazon": "Amazon",
    "meta": "Meta",
    "apple": "Apple",
}

# Consumer / free email domains where company cannot be inferred.
GENERIC_EMAIL_DOMAINS = {
    "gmail.com",
    "googlemail.com",
    "yahoo.com",
    "outlook.com",
    "hotmail.com",
    "icloud.com",
    "me.com",
    "proton.me",
    "protonmail.com",
}


def company_from_email(email: str) -> str | None:
    """
    Derive a company display name from the email domain.
    Examples: user@wipro.com -> Wipro, user@in.ey.com -> EY
    """
    domain = email.strip().lower().split("@")[-1]
    if not domain or domain in GENERIC_EMAIL_DOMAINS:
        return None

    parts = domain.split(".")
    # Prefer second-level label: wipro.com -> wipro, in.ey.com -> ey
    brand = parts[-2] if len(parts) >= 2 else parts[0]
    return DOMAIN_COMPANY_MAP.get(brand, brand.capitalize())


def load_mail_list(path: Path) -> list[str]:
    """Read one email address per line from a plain-text/markdown list."""
    if not path.exists():
        raise FileNotFoundError(f"Mail list not found: {path}")

    emails: list[str] = []
    for line_num, raw in enumerate(path.read_text(encoding="utf-8").splitlines(), start=1):
        email = raw.strip()
        if not email or email.startswith("#"):
            continue
        if not is_valid_email(email):
            log(f"WARNING: mail list line {line_num}: invalid email '{email}'. Skipping.")
            continue
        emails.append(email.lower())

    # Preserve order while removing duplicates
    seen: set[str] = set()
    unique: list[str] = []
    for email in emails:
        if email not in seen:
            seen.add(email)
            unique.append(email)
    return unique


def load_existing_sent_map(contacts_path: Path) -> dict[str, str]:
    """Load email -> Sent status from an existing contacts spreadsheet."""
    existing: dict[str, str] = {}
    if not contacts_path.exists():
        return existing

    old = pd.read_excel(contacts_path, engine="openpyxl")
    old = normalize_columns(old)
    if config.COL_EMAIL not in old.columns:
        return existing

    for _, row in old.iterrows():
        email = str(row.get(config.COL_EMAIL, "")).strip().lower()
        sent = str(row.get(config.COL_SENT, "")).strip()
        if email and email not in ("nan", "none"):
            existing[email] = sent
    return existing


def format_person_name(first: str, last: str) -> str:
    """
    Build a greeting-friendly name.
    Prefers first name for a natural cold email greeting.
    """
    first = first.strip()
    last = last.strip()
    if first and first.lower() not in ("nan", "none"):
        return first.title() if first.islower() or first.isupper() else first
    if last and last.lower() not in ("nan", "none"):
        return last.title() if last.islower() or last.isupper() else last
    return config.DEFAULT_NAME


def sync_contacts_from_apollo(apollo_path: Path, contacts_path: Path) -> pd.DataFrame:
    """
    Build/update contacts from an Apollo CSV export.
    Uses First Name, Last Name, Company Name, and Email.
    Preserves existing Sent status for the same email addresses.
    """
    if not apollo_path.exists():
        raise FileNotFoundError(f"Apollo CSV not found: {apollo_path}")

    raw = pd.read_csv(apollo_path)
    existing = load_existing_sent_map(contacts_path)

    required = {"Email"}
    missing_cols = required - set(raw.columns)
    if missing_cols:
        raise ValueError(
            f"Apollo CSV missing required columns: {', '.join(sorted(missing_cols))}"
        )

    rows = []
    skipped = 0
    seen_emails: set[str] = set()

    for idx, row in raw.iterrows():
        email = str(row.get("Email", "")).strip()
        if not email or email.lower() in ("nan", "none"):
            skipped += 1
            continue
        if not is_valid_email(email):
            log(f"WARNING: Apollo row {idx + 2}: invalid email '{email}'. Skipping.")
            skipped += 1
            continue

        email_key = email.lower()
        if email_key in seen_emails:
            continue
        seen_emails.add(email_key)

        first = str(row.get("First Name", "") or "").strip()
        last = str(row.get("Last Name", "") or "").strip()
        name = format_person_name(first, last)

        company = str(row.get("Company Name", "") or "").strip()
        if not company or company.lower() in ("nan", "none"):
            company = str(row.get("Company Name for Emails", "") or "").strip()
        if not company or company.lower() in ("nan", "none"):
            company = company_from_email(email) or ""
        if not company:
            log(f"WARNING: Apollo row {idx + 2}: no company for '{email}'. Skipping.")
            skipped += 1
            continue

        rows.append(
            {
                config.COL_NAME: name,
                config.COL_COMPANY: company,
                config.COL_EMAIL: email,
                config.COL_SENT: existing.get(email_key, ""),
            }
        )

    if skipped:
        log(f"Skipped {skipped} Apollo row(s) with missing/invalid data.")

    if not rows:
        raise ValueError(f"No sendable contacts found in {apollo_path}")

    df = pd.DataFrame(rows)
    save_contacts(df, contacts_path)
    log(f"Synced {len(df)} contact(s) from {apollo_path.name} -> {contacts_path.name}")
    return df


def sync_contacts_from_mail_list(mail_list_path: Path, contacts_path: Path) -> pd.DataFrame:
    """
    Build/update a contacts spreadsheet from a plain email list.
    Preserves existing Sent status when re-running for the same addresses.
    """
    emails = load_mail_list(mail_list_path)
    if not emails:
        raise ValueError(f"No valid emails found in {mail_list_path}")

    existing = load_existing_sent_map(contacts_path)

    rows = []
    skipped_generic = 0
    for email in emails:
        company = company_from_email(email)
        if company is None:
            skipped_generic += 1
            log(
                f"WARNING: Cannot derive company from '{email}' "
                "(personal/generic domain). Skipping."
            )
            continue
        rows.append(
            {
                config.COL_NAME: config.DEFAULT_NAME,
                config.COL_COMPANY: company,
                config.COL_EMAIL: email,
                config.COL_SENT: existing.get(email, ""),
            }
        )

    if skipped_generic:
        log(f"Skipped {skipped_generic} address(es) on personal/generic domains.")

    if not rows:
        raise ValueError("No sendable contacts after filtering personal/generic domains.")

    df = pd.DataFrame(rows)
    save_contacts(df, contacts_path)
    log(f"Synced {len(df)} contact(s) from {mail_list_path.name} -> {contacts_path.name}")
    return df


def normalize_columns(df: pd.DataFrame) -> pd.DataFrame:
    """
    Rename common Excel/CSV column variants to the configured standard names.
    Handles exports where headers differ (e.g. 'Emails', 'Company Name').
    """
    aliases = {
        config.COL_NAME: {"name", "full name", "contact name", "first name"},
        config.COL_COMPANY: {
            "company",
            "company name",
            "company name for emails",
            "organization",
            "org",
            "employer",
        },
        config.COL_EMAIL: {
            "email",
            "emails",
            "e-mail",
            "e mail",
            "email address",
            "mail",
        },
        config.COL_SENT: {"sent", "status", "sent?", "done", "email sent"},
    }
    lower_map = {str(col).strip().lower(): col for col in df.columns}
    renames: dict[str, str] = {}

    for standard, variants in aliases.items():
        if standard in df.columns:
            continue
        for variant in variants:
            if variant in lower_map:
                renames[lower_map[variant]] = standard
                break

    if renames:
        log(
            "Mapped Excel columns: "
            + ", ".join(f"{old!r} -> {new!r}" for old, new in renames.items())
        )
        df = df.rename(columns=renames)

    return df


def load_contacts(path: Path) -> pd.DataFrame:
    """Load contacts from Excel and ensure required columns exist."""
    if not path.exists():
        raise FileNotFoundError(f"Contacts file not found: {path}")

    df = pd.read_excel(path, engine="openpyxl")
    df = normalize_columns(df)

    if config.COL_EMAIL not in df.columns:
        raise ValueError(
            f"No email column found. Expected '{config.COL_EMAIL}' (or aliases like "
            "'Emails'). Columns found: "
            + ", ".join(str(c) for c in df.columns)
        )

    if config.COL_SENT not in df.columns:
        df[config.COL_SENT] = ""
        log(f"Added missing '{config.COL_SENT}' column to contacts file.")

    if config.COL_NAME not in df.columns:
        df[config.COL_NAME] = config.DEFAULT_NAME
        log(f"Added missing '{config.COL_NAME}' column (default: {config.DEFAULT_NAME}).")

    if config.COL_COMPANY not in df.columns:
        df[config.COL_COMPANY] = ""
        log(f"Added missing '{config.COL_COMPANY}' column.")

    # Fill missing companies from email domains where possible
    for idx, row in df.iterrows():
        company = str(row.get(config.COL_COMPANY, "")).strip()
        email = str(row.get(config.COL_EMAIL, "")).strip()
        if (not company or company.lower() in ("nan", "none")) and is_valid_email(email):
            derived = company_from_email(email)
            if derived:
                df.at[idx, config.COL_COMPANY] = derived

    return df


def save_contacts(df: pd.DataFrame, path: Path) -> None:
    """Persist contacts DataFrame back to Excel."""
    df.to_excel(path, index=False, engine="openpyxl")


def load_template(path: Path) -> str:
    """Read the email body template from disk."""
    if not path.exists():
        raise FileNotFoundError(f"Template file not found: {path}")
    return path.read_text(encoding="utf-8")


def validate_row(
    row: pd.Series,
    row_index: int,
    *,
    quiet: bool = False,
) -> tuple[str, str, str] | None:
    """
    Extract and validate name, company, and email from a row.
    Name is optional and falls back to DEFAULT_NAME.
    Company can be derived from the email domain when missing.
    Returns None if the row should be skipped.
    """
    name = str(row.get(config.COL_NAME, "")).strip()
    company = str(row.get(config.COL_COMPANY, "")).strip()
    email = str(row.get(config.COL_EMAIL, "")).strip()
    sent = str(row.get(config.COL_SENT, "")).strip().lower()

    if sent in ("yes", "y", "true", "1"):
        return None

    if not email or email.lower() in ("nan", "none"):
        if not quiet:
            log(f"WARNING: Row {row_index + 2}: missing Email. Skipping.")
        return None

    if not is_valid_email(email):
        if not quiet:
            log(f"WARNING: Row {row_index + 2}: invalid email '{email}'. Skipping.")
        return None

    if not name or name.lower() in ("nan", "none"):
        name = config.DEFAULT_NAME

    if not company or company.lower() in ("nan", "none"):
        company = company_from_email(email) or ""

    if not company:
        if not quiet:
            log(
                f"WARNING: Row {row_index + 2}: could not determine company for "
                f"'{email}'. Skipping."
            )
        return None

    return name, company, email


def build_applescript(
    recipient_email: str,
    subject: str,
    body: str,
    attachment_path: Path,
    sender_account: str | None,
) -> str:
    """
    Build AppleScript that creates and sends a Mail message with an attachment.
    """
    email_expr = applescript_string(recipient_email)
    subject_expr = applescript_string(subject)
    body_expr = applescript_string(body)
    attachment_posix = (
        str(attachment_path.resolve()).replace("\\", "\\\\").replace('"', '\\"')
    )

    sender_block = ""
    if sender_account:
        sender_expr = applescript_string(sender_account)
        sender_block = f"\n        set sender to {sender_expr}"

    return f"""
tell application "Mail"
    set newMessage to make new outgoing message with properties {{subject:{subject_expr}, visible:false, content:{body_expr}}}
    tell newMessage
        make new to recipient at end of to recipients with properties {{address:{email_expr}}}{sender_block}
        tell content
            make new attachment with properties {{file name:POSIX file "{attachment_posix}"}} at after the last paragraph
        end tell
        send
    end tell
end tell
""".strip()


def send_via_apple_mail(
    recipient_email: str,
    subject: str,
    body: str,
    attachment_path: Path,
    sender_account: str | None,
) -> tuple[bool, str]:
    """
    Send an email through Apple Mail using osascript.
    Returns (success, message).
    """
    if not attachment_path.exists():
        return False, f"Attachment not found: {attachment_path}"

    script = build_applescript(
        recipient_email=recipient_email,
        subject=subject,
        body=body,
        attachment_path=attachment_path,
        sender_account=sender_account,
    )

    try:
        result = subprocess.run(
            ["osascript", "-e", script],
            capture_output=True,
            text=True,
            check=False,
        )
    except FileNotFoundError:
        return False, "osascript not found. This script requires macOS."

    if result.returncode != 0:
        error = (result.stderr or result.stdout or "Unknown AppleScript error").strip()
        return False, error

    return True, "Sent successfully"


def get_unsent_indices(df: pd.DataFrame) -> list[int]:
    """Return DataFrame indices for rows that have not been marked as sent."""
    indices: list[int] = []
    already_sent = 0
    invalid = 0

    for idx, row in df.iterrows():
        sent = str(row.get(config.COL_SENT, "")).strip().lower()
        if sent in ("yes", "y", "true", "1"):
            already_sent += 1
            continue

        if validate_row(row, idx, quiet=True) is not None:
            indices.append(idx)
        else:
            invalid += 1

    if already_sent:
        log(f"Skipping {already_sent} row(s) already marked as sent.")
    if invalid:
        log(f"Skipping {invalid} row(s) with missing or invalid data.")

    return indices


def run_mailer(dry_run: bool = False, limit: int | None = None) -> int:
    """
    Main mailer loop. Returns exit code (0 = success, 1 = error).
    """
    contacts_path = Path(config.CONTACTS_PATH)
    template_path = Path(config.TEMPLATE_PATH)
    attachment_path = Path(config.ATTACHMENT_PATH)

    apollo_raw = getattr(config, "APOLLO_CSV_PATH", None)
    apollo_path = Path(apollo_raw) if apollo_raw else None
    mail_raw = getattr(config, "MAIL_LIST_PATH", None)
    mail_list_path = Path(mail_raw) if mail_raw else None

    try:
        if apollo_path and apollo_path.exists():
            df = sync_contacts_from_apollo(apollo_path, contacts_path)
        elif mail_list_path and mail_list_path.exists():
            df = sync_contacts_from_mail_list(mail_list_path, contacts_path)
        else:
            df = load_contacts(contacts_path)
        template = load_template(template_path)
    except (FileNotFoundError, ValueError) as exc:
        log(f"ERROR: {exc}")
        return 1

    unsent_indices = get_unsent_indices(df)
    total_unsent = len(unsent_indices)

    if total_unsent == 0:
        log("No unsent contacts found. Nothing to do.")
        return 0

    if limit is not None:
        unsent_indices = unsent_indices[:limit]

    batch_size = len(unsent_indices)
    log(
        f"Starting {'dry run' if dry_run else 'send'}: "
        f"{batch_size} recipient(s) (of {total_unsent} unsent)."
    )

    if dry_run:
        log("DRY RUN MODE — no emails will be sent.")

    sent_count = 0
    failed_count = 0

    for progress_num, idx in enumerate(unsent_indices, start=1):
        row = df.loc[idx]
        validated = validate_row(row, idx)
        if validated is None:
            continue

        name, company, email = validated
        body = personalize(template, name, company)
        subject = personalize(config.SUBJECT, name, company)

        progress = f"[{progress_num}/{batch_size}]"
        log(f"{progress} Sending to {name} ({company}) — {email}")

        if dry_run:
            log("--- DRY RUN PREVIEW ---")
            log(f"To: {email}")
            log(f"Subject: {subject}")
            log(f"Attachment: {attachment_path}")
            log("Body:")
            print(body, flush=True)
            log("--- END PREVIEW ---")
            sent_count += 1
            continue

        success, message = send_via_apple_mail(
            recipient_email=email,
            subject=subject,
            body=body,
            attachment_path=attachment_path,
            sender_account=config.SENDER_ACCOUNT,
        )

        if success:
            df.at[idx, config.COL_SENT] = "Yes"
            save_contacts(df, contacts_path)
            sent_count += 1
            log(f"SUCCESS: {name} <{email}> — {message}")
        else:
            failed_count += 1
            log(f"FAILED: {name} <{email}> — {message}")

        # Random delay between sends (skip after last email)
        if progress_num < batch_size and not dry_run:
            delay = random.uniform(config.MIN_DELAY_SECONDS, config.MAX_DELAY_SECONDS)
            log(f"Waiting {delay:.1f}s before next email...")
            time.sleep(delay)

    log(
        f"Done. Sent: {sent_count}, Failed: {failed_count}, "
        f"Skipped (already sent/invalid): {len(df) - total_unsent}"
    )
    return 0 if failed_count == 0 else 1


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    """Parse command-line arguments."""
    parser = argparse.ArgumentParser(
        description="Send personalized cold emails via Apple Mail on macOS."
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="Preview personalized emails without sending them.",
    )
    parser.add_argument(
        "--limit",
        type=int,
        default=None,
        metavar="N",
        help="Send only the first N unsent emails (useful for testing).",
    )
    return parser.parse_args(argv)


def main(argv: list[str] | None = None) -> None:
    """Entry point."""
    if sys.platform != "darwin":
        log("WARNING: This script is designed for macOS and Apple Mail.")

    args = parse_args(argv)
    if args.limit is not None and args.limit < 1:
        log("ERROR: --limit must be a positive integer.")
        sys.exit(1)

    exit_code = run_mailer(dry_run=args.dry_run, limit=args.limit)
    sys.exit(exit_code)


if __name__ == "__main__":
    main()
