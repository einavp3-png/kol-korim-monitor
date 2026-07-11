"""
מערכת ניטור מיילים דחופים — לשכת ראש המועצה
סורקת את תיבות המייל של 5 עובדי הלשכה ושולחת דוח יומי.
"""

import os
import json
import logging
from datetime import datetime, timedelta, timezone
import requests

# ── הגדרות ──────────────────────────────────────────────────────────────────
TENANT_ID     = os.environ["AZURE_TENANT_ID"]
CLIENT_ID     = os.environ["AZURE_CLIENT_ID"]
CLIENT_SECRET = os.environ["AZURE_CLIENT_SECRET"]

MAILBOXES = [
    {"name": "יונתן קוצ'מיי",  "role": "ראש המועצה",               "email": "yonatan@kshomron.co.il"},
    {"name": "שגיא הדרי",       "role": "סגן ראש המועצה",            "email": "sagi@kshomron.co.il"},
    {"name": "עידו מאוסר",      "role": 'מנכ"ל המועצה',              "email": "ido@kshomron.co.il"},
    {"name": "עינב ישראלי",     "role": "מנהלת לשכת ראש המועצה",    "email": "einav@kshomron.co.il"},
    {"name": "יונתן יצחקי",    "role": "עוזר ראש המועצה",           "email": "yonatani@kshomron.co.il"},
]

REPORT_RECIPIENTS = [
    "einav@kshomron.co.il",
    "ido@kshomron.co.il",
]

SENDER_MAILBOX = "einav@kshomron.co.il"

URGENT_KEYWORDS = [
    "דחוף", "דחופה", "דחופים", "דחופות", "דחיפות", "בדחיפות",
    "urgent", "URGENT",
]

GRAPH_BASE = "https://graph.microsoft.com/v1.0"

logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s")
log = logging.getLogger(__name__)


# ── אימות ───────────────────────────────────────────────────────────────────
def get_access_token() -> str:
    url = f"https://login.microsoftonline.com/{TENANT_ID}/oauth2/v2.0/token"
    resp = requests.post(url, data={
        "grant_type":    "client_credentials",
        "client_id":     CLIENT_ID,
        "client_secret": CLIENT_SECRET,
        "scope":         "https://graph.microsoft.com/.default",
    }, timeout=30)
    if not resp.ok:
        raise Exception(f"שגיאת HTTP {resp.status_code} בקבלת טוקן:\n{resp.text}")
    return resp.json()["access_token"]


# ── סריקת תיבה ──────────────────────────────────────────────────────────────
def get_yesterday_range() -> tuple[str, str]:
    today = datetime.now(timezone.utc).replace(hour=0, minute=0, second=0, microsecond=0)
    return (today - timedelta(days=1)).isoformat(), (today - timedelta(seconds=1)).isoformat()


def search_mailbox(token: str, mailbox_email: str) -> list[dict]:
    """מחזירה את כל המיילים שהתקבלו אתמול בתיבה הנתונה."""
    start, end = get_yesterday_range()
    headers = {"Authorization": f"Bearer {token}", "ConsistencyLevel": "eventual"}
    date_filter = f"receivedDateTime ge {start} and receivedDateTime le {end}"
    url = (
        f"{GRAPH_BASE}/users/{mailbox_email}/mailFolders/inbox/messages"
        f"?$filter={requests.utils.quote(date_filter)}"
        f"&$select=subject,from,receivedDateTime,bodyPreview"
        f"&$top=100"
    )
    messages = []
    while url:
        resp = requests.get(url, headers=headers, timeout=30)
        if resp.status_code == 403:
            log.warning("אין הרשאת גישה לתיבה %s", mailbox_email)
            return []
        if not resp.ok:
            raise Exception(f"שגיאת HTTP {resp.status_code} בסריקת {mailbox_email}:\n{resp.text}")
        data = resp.json()
        messages.extend(data.get("value", []))
        url = data.get("@odata.nextLink")
    return messages


def is_urgent(message: dict) -> bool:
    subject  = (message.get("subject") or "").lower()
    body     = (message.get("bodyPreview") or "").lower()
    combined = subject + " " + body
    return any(kw.lower() in combined for kw in URGENT_KEYWORDS)


def scan_all_mailboxes(token: str) -> list[dict]:
    """סורקת את כל התיבות ומחזירה רשימת מיילים דחופים."""
    urgent_emails = []
    for mb in MAILBOXES:
        log.info("סורק את תיבת %s (%s)…", mb["name"], mb["email"])
        try:
            messages = search_mailbox(token, mb["email"])
        except Exception as exc:
            log.error("שגיאה בסריקת %s: %s", mb["email"], exc)
            continue
        for msg in messages:
            if is_urgent(msg):
                urgent_emails.append({
                    "mailbox_name":  mb["name"],
                    "mailbox_role":  mb["role"],
                    "mailbox_email": mb["email"],
                    "from":          msg.get("from", {}).get("emailAddress", {}).get("address", ""),
                    "from_name":     msg.get("from", {}).get("emailAddress", {}).get("name", ""),
                    "subject":       msg.get("subject", "(ללא נושא)"),
                    "received":      msg.get("receivedDateTime", ""),
                })
    return urgent_emails


# ── בניית דוח ───────────────────────────────────────────────────────────────
def format_received(iso: str) -> str:
    try:
        dt = datetime.fromisoformat(iso.replace("Z", "+00:00"))
        return (dt + timedelta(hours=3)).strftime("%d/%m/%Y %H:%M")
    except Exception:
        return iso


def build_report_html(urgent_emails: list[dict], report_date: str) -> str:
    if not urgent_emails:
        body = "<p style='font-size:16px'>✅ לא נמצאו מיילים דחופים ביום האחרון.</p>"
    else:
        rows = ""
        for e in urgent_emails:
            rows += f"""
            <tr>
              <td style="padding:6px 10px">{e['mailbox_name']}<br><small style="color:#666">{e['mailbox_role']}</small></td>
              <td style="padding:6px 10px">{e['from_name']}<br><small style="color:#666">{e['from']}</small></td>
              <td style="padding:6px 10px"><strong>{e['subject']}</strong></td>
              <td style="padding:6px 10px;white-space:nowrap">{format_received(e['received'])}</td>
            </tr>"""

        body = f"""
        <p>נמצאו <strong style="color:#c0392b">{len(urgent_emails)}</strong> מיילים דחופים:</p>
        <table border="1" cellpadding="0" cellspacing="0" dir="rtl"
               style="border-collapse:collapse;font-family:Arial;font-size:13px;width:100%">
          <thead style="background:#d9534f;color:white">
            <tr>
              <th style="padding:8px 10px;text-align:right">תיבה</th>
              <th style="padding:8px 10px;text-align:right">שולח</th>
              <th style="padding:8px 10px;text-align:right">נושא</th>
              <th style="padding:8px 10px;text-align:right">שעת קבלה</th>
            </tr>
          </thead>
          <tbody>{rows}</tbody>
        </table>"""

    return f"""
    <html><head><meta charset="utf-8"></head>
    <body dir="rtl" style="font-family:Arial;font-size:14px;max-width:750px;margin:auto;padding:20px">
      <div style="background:#2c5f8a;color:#fff;padding:16px 20px;border-radius:8px 8px 0 0">
        <h2 style="margin:0">דוח מיילים דחופים — {report_date}</h2>
        <p style="margin:4px 0 0;opacity:.8;font-size:13px">מועצה אזורית קרני שומרון</p>
      </div>
      <div style="border:1px solid #ddd;border-top:none;padding:20px;border-radius:0 0 8px 8px">
        {body}
        <hr style="margin:20px 0;border:none;border-top:1px solid #eee">
        <small style="color:#999">הופק אוטומטית על ידי מערכת ניטור מיילים דחופים — לשכת ראש המועצה</small>
      </div>
    </body></html>"""


# ── שליחת הדוח ──────────────────────────────────────────────────────────────
def send_report(token: str, html_body: str, subject: str) -> None:
    payload = {
        "message": {
            "subject": subject,
            "body": {"contentType": "HTML", "content": html_body},
            "toRecipients": [{"emailAddress": {"address": r}} for r in REPORT_RECIPIENTS],
        },
        "saveToSentItems": True,
    }
    resp = requests.post(
        f"{GRAPH_BASE}/users/{SENDER_MAILBOX}/sendMail",
        headers={
            "Authorization": f"Bearer {token}",
            "Content-Type": "application/json",
        },
        data=json.dumps(payload, ensure_ascii=False).encode("utf-8"),
        timeout=30,
    )
    if not resp.ok:
        raise Exception(f"שגיאת HTTP {resp.status_code} בשליחת הדוח:\n{resp.text}")
    log.info("הדוח נשלח בהצלחה.")


# ── נקודת כניסה ─────────────────────────────────────────────────────────────
def main() -> None:
    log.info("מתחיל סריקה…")
    token = get_access_token()

    yesterday_str = (datetime.now() - timedelta(days=1)).strftime("%d/%m/%Y")
    urgent_emails = scan_all_mailboxes(token)

    log.info("נמצאו %d מיילים דחופים.", len(urgent_emails))

    html    = build_report_html(urgent_emails, yesterday_str)
    status  = "לא נמצאו מיילים דחופים" if not urgent_emails else f"{len(urgent_emails)} מיילים דחופים"
    subject = f"דוח מיילים דחופים — {yesterday_str} | {status}"

    send_report(token, html, subject)


if __name__ == "__main__":
    main()
