#!/usr/bin/env python3
"""
Google Sheets CRM updater.
Reads "Loros sąrašas siuntimo " and "Leads" sheets, checks website status,
generates personalized Hebrew outreach messages, and writes results back.
"""

import csv
import time
import logging
import datetime
import requests
import gspread
from google.oauth2.service_account import Credentials

# ── Configuration ──────────────────────────────────────────────────────────────
SHEET_ID = "19-FV5-kGP16N_oki-Sguf3Wk8VMWGXb19jk8BOKip8A"
KEY_FILE = "/opt/mission-control/google-calendar-key.json"
TARGET_SHEET = "Loros sąrašas siuntimo "   # trailing space is intentional
LEADS_SHEET = "Leads"

SCOPES = [
    "https://spreadsheets.google.com/feeds",
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive",
]

HTTP_TIMEOUT = 5          # seconds per website check
REQUEST_DELAY = 0.5       # seconds between HTTP requests
LOG_EVERY = 50            # log progress every N rows

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/120.0.0.0 Safari/537.36"
    )
}

# Keywords that indicate a domain-parking / expired page
PARKING_KEYWORDS = [
    "domain for sale",
    "this domain is for sale",
    "buy this domain",
    "domain expired",
    "parked domain",
    "parking",
    "godaddy.com",
    "sedoparking",
    "dan.com",
    "hugedomains",
    "afternic",
    "namecheap parking",
    "sedo.com",
    "this domain may be for sale",
]

# ── Logging ────────────────────────────────────────────────────────────────────
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%H:%M:%S",
)
log = logging.getLogger(__name__)


# ── Website-status check ───────────────────────────────────────────────────────
def check_website(url: str) -> str:
    """Return 'פעיל', 'לא פעיל', or 'אין אתר'."""
    if not url or str(url).strip() in ("", "nan", "NaN", "None"):
        return "אין אתר"

    url = url.strip()
    if not url.startswith(("http://", "https://")):
        url = "https://" + url

    try:
        resp = requests.get(
            url,
            timeout=HTTP_TIMEOUT,
            headers=HEADERS,
            allow_redirects=True,
        )
        if resp.status_code != 200:
            return "לא פעיל"
        if len(resp.content) < 500:
            return "לא פעיל"
        content_lower = resp.text.lower()
        if any(kw in content_lower for kw in PARKING_KEYWORDS):
            return "לא פעיל"
        return "פעיל"
    except Exception as exc:
        log.warning("  HTTP check failed for %s: %s", url, exc)
        return "לא פעיל"


# ── Message generation ─────────────────────────────────────────────────────────
LINKS_SECTION = (
    "\n"
    "🔗 petruskevich.com/portfolio\n"
    "📅 https://cal.com/petruskevich/30min\n"
    "\n"
    "לורה | Petruskevich Web & AI Solutions\n"
    "להסרה מרשימת התפוצה: https://wa.me/972533304556?text=הסר"
)


def _msg_no_website(business: str) -> str:
    body = (
        f"שלום {business}! 👋\n"
        "אני לורה מ-Petruskevich Web & AI Solutions.\n"
        "\n"
        "אנחנו מתמחים ב:\n"
        "🌐 בניית אתרים מקצועיים לעסקים\n"
        "🤖 מזכירה AI שעונה לשיחות 24/7\n"
        "⚙️ אוטומציה עסקית (בוטים, CRM)\n"
        "\n"
        "ראיתי שאין לכם אתר — אשמח להראות איך אתר מקצועי + מזכירה AI "
        "יכולים להביא לכם יותר לקוחות.\n"
        "\n"
        "הדגמה בחינם, בלי התחייבות."
    )
    return body


def _msg_inactive(business: str, url: str) -> str:
    body = (
        f"שלום {business}! 👋\n"
        "אני לורה מ-Petruskevich Web & AI Solutions.\n"
        "\n"
        f"שמתי לב שהאתר שלכם ({url}) לא נגיש כרגע.\n"
        "\n"
        "אנחנו מתמחים ב:\n"
        "🌐 בניית אתרים מקצועיים לעסקים\n"
        "🤖 מזכירה AI שעונה לשיחות 24/7\n"
        "⚙️ אוטומציה עסקית (בוטים, CRM)\n"
        "\n"
        "אשמח לעזור לכם עם אתר חדש ומקצועי שיביא לכם לקוחות.\n"
        "\n"
        "הדגמה בחינם, בלי התחייבות."
    )
    return body


def _msg_active(business: str) -> str:
    body = (
        f"שלום {business}! 👋\n"
        "אני לורה מ-Petruskevich Web & AI Solutions.\n"
        "\n"
        "ראיתי את האתר שלכם — נראה מצוין!\n"
        "\n"
        "אנחנו מתמחים ב:\n"
        "🤖 מזכירה AI שעונה לשיחות 24/7 — בלי להחמיץ אף שיחה\n"
        "⚙️ אוטומציה עסקית (בוטים, CRM, תזמון פגישות)\n"
        "\n"
        "אשמח להראות איך מזכירה AI יכולה להביא לכם יותר לקוחות.\n"
        "\n"
        "הדגמה בחינם, בלי התחייבות."
    )
    return body


def generate_messages(business: str, url: str, status: str):
    """Return (personal_msg_no_links, full_msg_with_links)."""
    url_clean = (url or "").strip()

    if status == "אין אתר":
        body = _msg_no_website(business)
    elif status == "לא פעיל":
        body = _msg_inactive(business, url_clean)
    else:  # פעיל
        body = _msg_active(business)

    personal = body           # E column — no links
    full = body + LINKS_SECTION  # F column — with links

    return personal, full


# ── Backup ─────────────────────────────────────────────────────────────────────
def backup_f_column(rows: list, filename: str) -> None:
    with open(filename, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(["row_index", "business_name", "old_F_value"])
        for i, row in enumerate(rows, start=2):  # data starts at row 2
            business = row[0] if len(row) > 0 else ""
            old_f = row[5] if len(row) > 5 else ""
            writer.writerow([i, business, old_f])
    log.info("Backup saved → %s", filename)


# ── Main ───────────────────────────────────────────────────────────────────────
def main():
    log.info("Authenticating with Google Sheets …")
    creds = Credentials.from_service_account_file(KEY_FILE, scopes=SCOPES)
    gc = gspread.authorize(creds)
    spreadsheet = gc.open_by_key(SHEET_ID)

    # Open sheets
    target_ws = spreadsheet.worksheet(TARGET_SHEET)
    leads_ws = spreadsheet.worksheet(LEADS_SHEET)

    # ── Read data ──────────────────────────────────────────────────────────────
    log.info("Reading '%s' …", TARGET_SHEET)
    target_rows = target_ws.get_all_values()
    header = target_rows[0]
    data_rows = target_rows[1:]   # skip header row
    total = len(data_rows)
    log.info("  %d data rows found.", total)

    log.info("Reading '%s' …", LEADS_SHEET)
    leads_rows = leads_ws.get_all_values()
    # Build dict: {business_name: website_url}  (A col = 0, E col = 4)
    leads_map: dict[str, str] = {}
    for r in leads_rows[1:]:
        name = r[0].strip() if len(r) > 0 else ""
        url = r[4].strip() if len(r) > 4 else ""
        if name:
            leads_map[name] = url
    log.info("  %d leads indexed.", len(leads_map))

    # ── Backup F column ────────────────────────────────────────────────────────
    ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    backup_file = f"backup_F_column_{ts}.csv"
    backup_f_column(data_rows, backup_file)

    # ── Process each row ───────────────────────────────────────────────────────
    # Columns to write (0-indexed): E=4, F=5, H=7, I=8
    # We'll build batch updates as a list of (row_number, col_e, col_f, col_h, col_i)
    # gspread batch_update expects ValueRange objects.

    updates_e = []   # הודעה אישית
    updates_f = []   # הודעה מלאה
    updates_h = []   # website status
    updates_i = []   # website URL

    for idx, row in enumerate(data_rows):
        sheet_row = idx + 2  # 1-based, plus header

        business = row[0].strip() if len(row) > 0 else ""
        if not business:
            log.debug("Row %d: empty business name, skipping.", sheet_row)
            continue

        url = leads_map.get(business, "")
        log.debug("Row %d: business=%r url=%r", sheet_row, business, url)

        # Check website
        status = check_website(url)

        # Generate messages
        personal, full = generate_messages(business, url, status)

        updates_e.append({"range": f"E{sheet_row}", "values": [[personal]]})
        updates_f.append({"range": f"F{sheet_row}", "values": [[full]]})
        updates_h.append({"range": f"H{sheet_row}", "values": [[status]]})
        updates_i.append({"range": f"I{sheet_row}", "values": [[url]]})

        if (idx + 1) % LOG_EVERY == 0:
            log.info("Processed %d/%d …", idx + 1, total)

        time.sleep(REQUEST_DELAY)

    log.info("All %d rows processed. Writing to Google Sheets …", total)

    # ── Batch write ────────────────────────────────────────────────────────────
    # Combine all updates into one batch call to minimise API quota usage.
    all_updates = updates_e + updates_f + updates_h + updates_i

    # gspread's batch_update takes a list of ValueRange dicts.
    # Split into chunks of 1000 to stay within API limits.
    CHUNK = 1000
    chunks = [all_updates[i:i + CHUNK] for i in range(0, len(all_updates), CHUNK)]
    for ci, chunk in enumerate(chunks, 1):
        log.info("  Writing batch %d/%d …", ci, len(chunks))
        target_ws.batch_update(chunk, value_input_option="RAW")
        if ci < len(chunks):
            time.sleep(1)   # small pause between batches

    # ── Write column headers for H and I (if they're empty) ───────────────────
    existing_header_h = target_ws.cell(1, 8).value
    if not existing_header_h:
        target_ws.update_cell(1, 8, "סטטוס אתר")
    existing_header_i = target_ws.cell(1, 9).value
    if not existing_header_i:
        target_ws.update_cell(1, 9, "כתובת אתר")

    log.info("Done! Google Sheets updated successfully.")
    log.info("Backup file: %s", backup_file)


if __name__ == "__main__":
    main()
