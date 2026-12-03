# Cold Mailer

Send personalized cold emails from your Mac using **Apple Mail** and AppleScript. No SMTP credentials, Gmail API, or third-party email services required.

## Project layout

```
cold-mailer/
├── send_mails.py      # Main script
├── config.py          # Subject, delays, paths, sender account
├── contacts.xlsx      # Recipient list
├── template.txt       # Email body with {name} and {company} placeholders
├── resume.pdf         # Attached to every email
├── requirements.txt
└── README.md
```

## Prerequisites

- macOS with **Apple Mail** installed
- Python 3.9 or newer
- Your `riddhidhawan.work` account already configured in Apple Mail

## Install dependencies

```bash
cd cold-mailer
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
```

## Enable Apple Mail automation permissions

macOS does **not** list “Mail” as a top-level item in Automation. Mail appears **under the app that runs the script** (Cursor, Terminal, iTerm, etc.), and only **after** that app has tried to control Mail at least once.

### Step 1: Trigger the permission prompt

Open **Terminal** or the **Cursor integrated terminal** and run:

```bash
osascript -e 'tell application "Mail" to get name'
```

- If macOS shows **“Terminal” (or “Cursor”) would like to control Mail”**, click **OK**.
- If nothing appears, open the **Mail** app once, then run the command again.

### Step 2: Enable it in System Settings

1. Open **System Settings → Privacy & Security → Automation**
2. Scroll to the app you used (**Cursor**, **Terminal**, or **iTerm**)
3. Turn on the toggle for **Mail** under that app

Example layout:

```
Automation
├── Cursor
│   └── Mail          ← enable this
├── Terminal
│   └── Mail          ← or this, if you ran the script in Terminal
```

### If Mail still does not appear

1. Run the `osascript` command above again (this registers the request).
2. Quit and reopen **System Settings**.
3. Make sure you are looking under **Cursor** or **Terminal**, not searching for a standalone “Mail” entry.
4. If you use the project venv, also check whether **Python** appears in Automation after running `send_mails.py`.
5. As a fallback: **Privacy & Security → Accessibility** → add **Cursor** or **Terminal** and try again.

You may also need to allow the script under **Accessibility** if Mail opens but does not send.

## Excel format (`contacts.xlsx`)

| Name       | Company | Email              | Sent |
|------------|---------|--------------------|------|
| Jane Smith | Amazon  | jane@amazon.com    |      |
| John Doe   | Google  | john@google.com    | Yes  |

Column names are flexible. These also work:

- **Email**: `Emails`, `E-mail`, `Email Address`
- **Name**: `Full Name`, `Contact Name`
- **Company**: `Organization`, `Org`

- **Name**, **Company**, and **Email** are required for each row.
- **Sent** is optional. The script creates it if missing.
- Rows with `Sent = Yes` are skipped.
- After a successful send, the script writes `Yes` and saves the file immediately.

Replace the sample rows with your real contacts. You can maintain the sheet in Excel, Numbers, or Google Sheets and export/download as `.xlsx`.

## Email template (`template.txt`)

Use placeholders that are replaced per recipient:

- `{name}` — contact name
- `{company}` — company name

Edit the subject in `config.py` (`SUBJECT`). It supports the same placeholders.

## Configuration (`config.py`)

| Setting              | Description                                      |
|----------------------|--------------------------------------------------|
| `SUBJECT`            | Email subject line                               |
| `ATTACHMENT_PATH`    | Path to resume PDF                               |
| `MIN_DELAY_SECONDS`  | Minimum wait between sends (default: 10)         |
| `MAX_DELAY_SECONDS`  | Maximum wait between sends (default: 25)         |
| `SENDER_ACCOUNT`     | Apple Mail account name or email (`riddhidhawan.work`) |

Replace `resume.pdf` with your actual resume before sending.

## Usage

**Dry run** (preview without sending):

```bash
python send_mails.py --dry-run
```

**Send to first 3 unsent contacts** (testing):

```bash
python send_mails.py --limit 3
```

**Send to all unsent contacts**:

```bash
python send_mails.py
```

### Example output

```
[2026-06-27 11:30:01] Starting send: 57 recipient(s) (of 57 unsent).
[2026-06-27 11:30:01] [1/57] Sending to Jane Smith (Amazon) — jane@amazon.com
[2026-06-27 11:30:03] SUCCESS: Jane Smith <jane@amazon.com> — Sent successfully
[2026-06-27 11:30:03] Waiting 18.4s before next email...
```

## Troubleshooting

| Issue | Fix |
|-------|-----|
| `osascript` permission denied | Grant Automation access for Mail (see above) |
| Wrong sender account | Set `SENDER_ACCOUNT` in `config.py` to your full email or Mail account name |
| Attachment not found | Ensure `resume.pdf` exists at the path in `config.py` |
| Invalid email skipped | Check the Email column for typos |
| Mail does not send | Open Mail manually once; confirm the account is online |

## Safety notes

- Always run `--dry-run` first to verify personalization.
- Use `--limit 1` for a single live test before a full batch.
- The script saves progress after each successful send so you can stop and resume safely.
