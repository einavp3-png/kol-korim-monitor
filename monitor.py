import os, json, re, time, logging, datetime, argparse
from pathlib import Path

# ============================================================
# הגדרות
# ============================================================
DATA_FILE = Path(__file__).parent / 'data' / 'kol_korim.json'
LOG_FILE = Path(__file__).parent / 'data' / 'monitor.log'
SENDER_EMAIL = 'info@kolmagen.co.il'
SCAN_INTERVAL_MINUTES = 15
CHECK_DAYS_BACK = 30
ALERT_EMAIL = 'office@kshomron.co.il'
URGENT_DAYS_THRESHOLD = 7  # מועד הגשה תוך כמה ימים נחשב דחוף

URGENT_KEYWORDS = [
    'דחוף', 'urgent', 'URGENT', 'הארכה', 'מועד אחרון', 'תזכורת', 'reminder',
    'last chance', 'הזדמנות אחרונה', 'בהקדם', 'מיידי', 'לאלתר',
]

# ============================================================
# טעינת פרטי חיבור — מ-Environment Variables (GitHub Secrets)
# ============================================================
def load_env():
    env = {
        'CLIENT_ID': os.environ.get('CLIENT_ID', ''),
        'CLIENT_SECRET': os.environ.get('CLIENT_SECRET', ''),
        'TENANT_ID': os.environ.get('TENANT_ID', ''),
    }
    missing = [k for k, v in env.items() if not v]
    if missing:
        raise ValueError(f'חסרים משתני סביבה: {missing}')
    return env

# ============================================================
# חיבור ל-Microsoft Graph API
# ============================================================
def get_access_token(env):
    import urllib.request, urllib.parse
    tenant_id = env['TENANT_ID']
    url = f'https://login.microsoftonline.com/{tenant_id}/oauth2/v2.0/token'
    data = urllib.parse.urlencode({
        'client_id': env['CLIENT_ID'],
        'client_secret': env['CLIENT_SECRET'],
        'scope': 'https://graph.microsoft.com/.default',
        'grant_type': 'client_credentials'
    }).encode()
    req = urllib.request.Request(url, data=data, method='POST')
    with urllib.request.urlopen(req) as resp:
        result = json.loads(resp.read())
    if 'access_token' not in result:
        raise Exception(f'שגיאה בקבלת טוקן: {result}')
    return result['access_token']

def graph_get(token, url):
    import urllib.request
    req = urllib.request.Request(url, headers={
        'Authorization': f'Bearer {token}',
        'Content-Type': 'application/json'
    })
    with urllib.request.urlopen(req) as resp:
        return json.loads(resp.read())

def graph_post(token, url, body):
    import urllib.request
    data = json.dumps(body, ensure_ascii=False).encode('utf-8')
    req = urllib.request.Request(url, data=data, headers={
        'Authorization': f'Bearer {token}',
        'Content-Type': 'application/json'
    }, method='POST')
    with urllib.request.urlopen(req) as resp:
        return resp.read()

# ============================================================
# זיהוי דחיפות
# ============================================================
def is_urgent(text, deadline_str):
    # זיהוי לפי מילות מפתח
    for kw in URGENT_KEYWORDS:
        if kw in text:
            return True, f'מילת מפתח: "{kw}"'

    # זיהוי לפי קרבת מועד הגשה
    if deadline_str:
        try:
            deadline = datetime.date.fromisoformat(deadline_str)
            days_left = (deadline - datetime.date.today()).days
            if 0 <= days_left <= URGENT_DAYS_THRESHOLD:
                return True, f'מועד הגשה בעוד {days_left} ימים'
        except ValueError:
            pass

    return False, ''

# ============================================================
# שליחת התראה במייל
# ============================================================
def send_urgent_alert(token, urgent_items, logger):
    if not urgent_items:
        return

    user_email = 'ido@kshomron.co.il'
    url = f'https://graph.microsoft.com/v1.0/users/{user_email}/sendMail'

    rows = ''
    for item in urgent_items:
        deadline_display = item.get('deadline') or 'לא צוין'
        reason = item.get('urgent_reason', '')
        rows += (
            f'<tr style="background:#fff8f0">'
            f'<td style="padding:8px;border:1px solid #ddd">{item["name"]}</td>'
            f'<td style="padding:8px;border:1px solid #ddd">{item["ministry"]}</td>'
            f'<td style="padding:8px;border:1px solid #ddd;color:#c00;font-weight:bold">{deadline_display}</td>'
            f'<td style="padding:8px;border:1px solid #ddd">{reason}</td>'
            f'</tr>'
        )

    html_body = f"""
<div dir="rtl" style="font-family:Arial,sans-serif;font-size:14px">
  <h2 style="color:#c00">&#x26A0; התראה: קולות קוראים דחופים</h2>
  <p>נמצאו <strong>{len(urgent_items)}</strong> קולות קוראים דחופים הדורשים תשומת לב:</p>
  <table style="border-collapse:collapse;width:100%;direction:rtl">
    <tr style="background:#c00;color:#fff">
      <th style="padding:8px;border:1px solid #ddd">שם</th>
      <th style="padding:8px;border:1px solid #ddd">משרד</th>
      <th style="padding:8px;border:1px solid #ddd">מועד הגשה</th>
      <th style="padding:8px;border:1px solid #ddd">סיבת דחיפות</th>
    </tr>
    {rows}
  </table>
  <p style="margin-top:16px;color:#666;font-size:12px">
    נשלח אוטומטית ע"י מערכת ניטור קולות קוראים — קרני שומרון
  </p>
</div>
"""

    body = {
        'message': {
            'subject': f'⚠️ התראה דחופה: {len(urgent_items)} קולות קוראים מחכים לטיפול',
            'body': {'contentType': 'HTML', 'content': html_body},
            'toRecipients': [{'emailAddress': {'address': ALERT_EMAIL}}],
        },
        'saveToSentItems': False,
    }

    try:
        graph_post(token, url, body)
        logger.info(f'נשלחה התראה ל-{ALERT_EMAIL} על {len(urgent_items)} פריטים דחופים')
    except Exception as e:
        logger.error(f'שגיאה בשליחת התראה: {e}')

# ============================================================
# חילוץ תאריכים מטקסט
# ============================================================
def extract_dates(text):
    dates = {}
    MONTH_MAP = {
        'ינואר':'01','פברואר':'02','מרץ':'03','אפריל':'04',
        'מאי':'05','יוני':'06','יולי':'07','אוגוסט':'08',
        'ספטמבר':'09','אוקטובר':'10','נובמבר':'11','דצמבר':'12'
    }
    date_patterns = [
        r'(\d{1,2})[/.](\d{1,2})[/.](\d{4})',
        r'(\d{1,2})\s+ב?(ינואר|פברואר|מרץ|אפריל|מאי|יוני|יולי|אוגוסט|ספטמבר|אוקטובר|נובמבר|דצמבר)\s+(\d{4})',
    ]
    keywords_deadline  = ['מועד הגשה','תאריך הגשה','הגשה עד','הגשה:','להגיש עד']
    keywords_questions = ['מועד שאלות','שאלות עד','שאלות הבהרה','הגשת שאלות']
    keywords_webinar   = ['וובינר','webinar','כנס הסבר','הרצאה']

    for line in text.split('\n'):
        found_date = None
        for pat in date_patterns:
            m = re.search(pat, line, re.IGNORECASE)
            if m:
                g = m.groups()
                if len(g) == 3 and g[1].isdigit():
                    found_date = f'{g[2]}-{g[1].zfill(2)}-{g[0].zfill(2)}'
                elif len(g) == 3:
                    month = MONTH_MAP.get(g[1], '01')
                    found_date = f'{g[2]}-{month}-{g[0].zfill(2)}'
                break
        if found_date:
            if any(k in line for k in keywords_deadline):
                dates['deadline'] = found_date
            elif any(k in line for k in keywords_questions):
                dates['questions_date'] = found_date
            elif any(k in line for k in keywords_webinar):
                dates['webinar_date'] = found_date
    return dates

def extract_budget(text):
    for pat in [r'([\d,]+)\s*(?:ש"ח|שקל|₪)', r'(?:תקציב|סכום|מענק)[^\d]*([\d,]+)']:
        m = re.search(pat, text)
        if m:
            return m.group(1).replace(',', '')
    return ''

def extract_ministry(text):
    for m in ['חינוך','רווחה','תרבות','ספורט','בריאות','תשתיות','פנים','אוצר','תחבורה','חקלאות','סביבה','מדע','כלכלה']:
        if m in text:
            return f'משרד ה{m}'
    if 'מל"מ' in text:
        return 'מל"מ'
    return 'לא זוהה'

# ============================================================
# קריאת/שמירת נתונים
# ============================================================
def load_data():
    DATA_FILE.parent.mkdir(parents=True, exist_ok=True)
    if DATA_FILE.exists():
        return json.loads(DATA_FILE.read_text(encoding='utf-8'))
    return {'kol_korim': [], 'last_scan': None, 'processed_email_ids': [], 'alerted_ids': []}

def save_data(data):
    DATA_FILE.parent.mkdir(parents=True, exist_ok=True)
    DATA_FILE.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding='utf-8')

# ============================================================
# סריקת תיבת המייל
# ============================================================
def scan_once(env, logger):
    logger.info('מתחיל סריקת תיבת מייל...')
    token = get_access_token(env)
    user_email = 'ido@kshomron.co.il'
    since_date = (datetime.datetime.utcnow() - datetime.timedelta(days=CHECK_DAYS_BACK)).strftime('%Y-%m-%dT00:00:00Z')

    url = (
        f"https://graph.microsoft.com/v1.0/users/{user_email}/messages"
        f"?$filter=from/emailAddress/address eq '{SENDER_EMAIL}' and receivedDateTime ge {since_date}"
        f"&$select=id,subject,body,receivedDateTime,from,toRecipients,ccRecipients"
        f"&$top=50&$orderby=receivedDateTime desc"
    )

    result = graph_get(token, url)
    messages = result.get('value', [])
    logger.info(f'נמצאו {len(messages)} מיילים מ-{SENDER_EMAIL}')

    data = load_data()
    processed_ids = set(data.get('processed_email_ids', []))
    alerted_ids = set(data.get('alerted_ids', []))
    new_count = 0
    newly_urgent = []

    for msg in messages:
        if msg['id'] in processed_ids:
            continue
        subject = msg.get('subject', '')
        body_content = msg.get('body', {}).get('content', '')
        body_text = re.sub(r'<[^>]+>', ' ', body_content)
        body_text = re.sub(r'\s+', ' ', body_text).strip()
        full_text = subject + '\n' + body_text
        dates = extract_dates(full_text)
        budget = extract_budget(full_text)
        cc_list = [r['emailAddress']['address'] for r in msg.get('ccRecipients', [])]
        to_list = [r['emailAddress']['address'] for r in msg.get('toRecipients', [])]

        urgent_flag, urgent_reason = is_urgent(full_text, dates.get('deadline', ''))

        kk = {
            'id': msg['id'],
            'name': subject[:80] if subject else 'קול קורא ללא נושא',
            'ministry': extract_ministry(full_text),
            'deadline': dates.get('deadline', ''),
            'questions_date': dates.get('questions_date', ''),
            'webinar_date': dates.get('webinar_date', ''),
            'budget': int(budget) if budget.isdigit() else 0,
            'status': 'חדש',
            'urgent': urgent_flag,
            'urgent_reason': urgent_reason,
            'owner': '',
            'reason': '',
            'source': 'אוטומטי — kolmagen',
            'received_date': msg.get('receivedDateTime', '')[:10],
            'forwarded_to': to_list + cc_list,
            'email_subject': subject,
            'email_body_preview': body_text[:300],
            'created_at': datetime.datetime.now().isoformat(),
        }
        data['kol_korim'].append(kk)
        processed_ids.add(msg['id'])
        new_count += 1
        logger.info(f'קול קורא חדש: {kk["name"]} | מועד: {kk["deadline"]} | משרד: {kk["ministry"]} | דחוף: {urgent_flag}')

        if urgent_flag and msg['id'] not in alerted_ids:
            newly_urgent.append(kk)

    # בדיקת פריטים קיימים שמועד ההגשה שלהם מתקרב
    for kk in data['kol_korim']:
        if kk['id'] in alerted_ids:
            continue
        if kk.get('urgent'):
            continue
        urgent_flag, urgent_reason = is_urgent('', kk.get('deadline', ''))
        if urgent_flag:
            kk['urgent'] = True
            kk['urgent_reason'] = urgent_reason
            newly_urgent.append(kk)
            logger.info(f'פריט הפך לדחוף: {kk["name"]} — {urgent_reason}')

    if newly_urgent:
        send_urgent_alert(token, newly_urgent, logger)
        for item in newly_urgent:
            alerted_ids.add(item['id'])

    data['processed_email_ids'] = list(processed_ids)
    data['alerted_ids'] = list(alerted_ids)
    data['last_scan'] = datetime.datetime.now().isoformat()
    save_data(data)

    if new_count > 0:
        logger.info(f'נוספו {new_count} קולות קוראים חדשים ({len(newly_urgent)} דחופים)')
    else:
        logger.info(f'אין קולות קוראים חדשים | דחופים שנמצאו: {len(newly_urgent)}')

# ============================================================
# לולאה ראשית
# ============================================================
def main():
    parser = argparse.ArgumentParser()
    parser.add_argument('--once', action='store_true', help='הרץ פעם אחת בלבד')
    args = parser.parse_args()

    logging.basicConfig(
        level=logging.INFO,
        format='%(asctime)s [%(levelname)s] %(message)s',
        handlers=[logging.StreamHandler()]
    )
    logger = logging.getLogger('monitor')
    logger.info('=== מערכת ניטור קולות קוראים — קרני שומרון ===')

    env = load_env()
    logger.info('פרטי חיבור נטענו בהצלחה')

    if args.once:
        scan_once(env, logger)
    else:
        while True:
            try:
                scan_once(env, logger)
            except Exception as e:
                logger.error(f'שגיאה: {e}')
            logger.info(f'ממתין {SCAN_INTERVAL_MINUTES} דקות...')
            time.sleep(SCAN_INTERVAL_MINUTES * 60)

if __name__ == '__main__':
    main()
