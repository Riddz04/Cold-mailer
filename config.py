"""
Configuration for the cold email mailer.
Edit these values before running send_mails.py.
"""

from pathlib import Path

# Project root directory (where this file lives)
BASE_DIR = Path(__file__).resolve().parent

# Email subject line. Supports {name} and {company} placeholders.
SUBJECT = "{name}, I would like to work at Zomato after my internship"

# Path to the resume attachment (relative to BASE_DIR or absolute)
ATTACHMENT_PATH = BASE_DIR / "Riddhi_Dhawan_NSUT_Resume.pdf"

# Path to contacts spreadsheet (built from Apollo export for this batch)
CONTACTS_PATH = BASE_DIR / "contacts_zomato.xlsx"

# Apollo CSV export (preferred when present). Used to build CONTACTS_PATH.
APOLLO_CSV_PATH = BASE_DIR / "apollo-contacts-export (1).csv"

# Optional plain-text email list. Set to None when using Apollo CSV.
MAIL_LIST_PATH = None

# Path to email body template
TEMPLATE_PATH = BASE_DIR / "template.txt"

# Greeting used when a recipient name is not available
DEFAULT_NAME = "Respected Sir/Ma'am"

# Profile links included in the email signature / body
PORTFOLIO_URL = "https://riddhidevwork.vercel.app/"
LINKEDIN_URL = "https://www.linkedin.com/in/riddhidhawancodes/"
GITHUB_URL = "https://github.com/Riddz04"

# Random delay range between sends (seconds)
MIN_DELAY_SECONDS = 10
MAX_DELAY_SECONDS = 25

# Apple Mail account to send from (email address or account name).
# Set to None to use Apple Mail's default outgoing account.
SENDER_ACCOUNT = "riddhidhawan.work@gmail.com"

# Excel column names (case-sensitive)
COL_NAME = "Name"
COL_COMPANY = "Company"
COL_EMAIL = "Email"
COL_SENT = "Sent"
