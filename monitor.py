import os, json, re, time, logging, datetime, argparse
from pathlib import Path

# ============================================================
# הגדרות
# ============================================================
DATA_FILE = Path(__file__).parent / 'data' / 'kol_korim.json'
SENDER_EMAIL = 'info@kolmagen.co.il'
SCAN_INTERVAL_MINUTES = 15
CHECK_DAYS_BACK = 30

REPORT_FROM    = 'einav@kshomron.co.il'
REPORT_TO      = ['einav@kshomron.co.il', 'ido@kshomron.co.il']

# ============================================================
# טעינת פרטי חיבור — מ-Environment Variables (GitHub Secrets)
# ============================================================
def load_env():
    env = {
        'CLIENT_ID':     os.environ.get('CLIENT_ID', ''),
        'CLIENT_SECRET': os.environ.get('CLIENT_SECRET', ''),
        'TENANT_ID':     os.environ.get('TENANT_ID', ''),
    }
    missing = [k for k, v in env.items() if not v]
    if missing:
        raise ValueError(f'חסרים משתני סביבה: {missing}')
    return env

# ============================================================
# חיבור ל-Microsoft Graph API
# ============================================================
def get_access_token(env):
    import urllib.request, urllib.parse, urllib.error
    url = f'https://login.microsoftonline.com/{env["TENANT_ID"]}/oauth2/v2.0/token'
    data = urllib.parse.urlencode({
        'client_id':     env['CLIENT_ID'],
        'client_secret': env['CLIENT_SECRET'],
        'scope':         'https://graph.microsoft.com/.default',
        'grant_type':    'client_credentials',
    }).encode()
    req = urllib.request.Request(url, data=data, method='POST')
    try:
        with urllib.request.urlopen(req) as resp:
            result = json.loads(resp.read())
    except urllib.error.HTTPError as e:
        error_body = e.read().decode('utf-8', errors='replace')
        raise Exception(f'שגיאת HTTP {e.code} בקבלת טוקן מ-Azure:\n{error_body}')
    if 'access_token' not in result:
        raise Exception(f'שגיאה בקבלת טוקן: {result}')
    return result['access_token']

def graph_get(token, url):
    import urllib.request
    req = urllib.request.Request(url, headers={
        'Authorization': f'Bearer {token}',
        'Content-Type':  'application/json',
    })
    with urllib.request.urlopen(req) as resp:
        return json.loads(resp.read())

def graph_post(token, url, payload):
    import urllib.request
    body = json.dumps(payload, ensure_ascii=False).encode('utf-8')
    req = urllib.request.Request(url, data=body, method='POST', headers={
        'Authorization': f'Bearer {token}',
        'Content-Type':  'application/json; charset=utf-8',
    })
    with urllib.request.urlopen(req) as resp:
        return resp.status

# ============================================================
# חילוץ תאריכים מטקסט
# ============================================================
def extract_dates(text):
    dates = {}
    MONTH_MAP = {
        'ינואר':'01','פברואר':'02','מרץ':'03','אפריל':'04',
        'מאי':'05','יוני':'06','יולי':'07','אוגוסט':'08',
        'ספטמבר':'09','אוקטובר':'10','נובמבר':'11','דצמבר':'12',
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
    return {'kol_korim': [], 'last_scan': None, 'processed_email_ids': []}

def save_data(data):
    DATA_FILE.parent.mkdir(parents=True, exist_ok=True)
    DATA_FILE.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding='utf-8')

# ============================================================
# בניית דוח יומי HTML
# ============================================================
def build_report_html(new_items, all_items):
    today = datetime.date.today().strftime('%d/%m/%Y')
    today_iso = datetime.date.today().isoformat()

    # קולות קוראים שמועד הגשתם בשבועיים הקרובים
    upcoming = [
        k for k in all_items
        if k.get('deadline') and today_iso <= k['deadline'] <= (datetime.date.today() + datetime.timedelta(days=14)).isoformat()
    ]
    upcoming.sort(key=lambda x: x['deadline'])

    def row(k, highlight=False):
        bg = ' style="background:#fffbe6"' if highlight else ''
        deadline = k.get('deadline') or '—'
        budget = f'{k["budget"]:,} ₪' if k.get('budget') else '—'
        return (
            f'<tr{bg}>'
            f'<td style="padding:6px 10px;border:1px solid #ddd">{k.get("name","")[:70]}</td>'
            f'<td style="padding:6px 10px;border:1px solid #ddd;white-space:nowrap">{k.get("ministry","")}</td>'
            f'<td style="padding:6px 10px;border:1px solid #ddd;white-space:nowrap">{deadline}</td>'
            f'<td style="padding:6px 10px;border:1px solid #ddd;white-space:nowrap">{budget}</td>'
            f'<td style="padding:6px 10px;border:1px solid #ddd">{k.get("status","")}</td>'
            f'</tr>'
        )

    table_header = (
        '<table dir="rtl" style="border-collapse:collapse;width:100%;font-size:14px">'
        '<tr style="background:#2c5f8a;color:#fff">'
        '<th style="padding:8px 10px;text-align:right">שם קול קורא</th>'
        '<th style="padding:8px 10px;text-align:right">משרד</th>'
        '<th style="padding:8px 10px;text-align:right">מועד הגשה</th>'
        '<th style="padding:8px 10px;text-align:right">תקציב</th>'
        '<th style="padding:8px 10px;text-align:right">סטטוס</th>'
        '</tr>'
    )

    new_section = ''
    if new_items:
        rows = ''.join(row(k, highlight=True) for k in new_items)
        new_section = f'''
        <h2 style="color:#c0392b;margin-top:30px">📬 קולות קוראים חדשים ביממה החולפת ({len(new_items)})</h2>
        {table_header}{rows}</table>
        '''
    else:
        new_section = '''
        <div style="background:#eaf7ea;border:1px solid #a8d8a8;border-radius:6px;padding:14px 18px;margin:20px 0;color:#2d7a2d;font-size:15px">
            ✅ לא התקבלו קולות קוראים חדשים ביממה החולפת.
        </div>
        '''

    upcoming_section = ''
    if upcoming:
        rows = ''.join(row(k) for k in upcoming)
        upcoming_section = f'''
        <h2 style="color:#8a6200;margin-top:30px">⏰ מועדי הגשה קרובים (14 יום הקרובים) ({len(upcoming)})</h2>
        {table_header}{rows}</table>
        '''

    return f'''
    <html><head><meta charset="utf-8"></head>
    <body dir="rtl" style="font-family:Arial,sans-serif;max-width:800px;margin:auto;padding:20px;color:#333">
        <div style="background:#2c5f8a;color:#fff;padding:18px 24px;border-radius:8px 8px 0 0">
            <h1 style="margin:0;font-size:20px">📋 דוח יומי — ניטור קולות קוראים</h1>
            <p style="margin:6px 0 0;opacity:.85">מועצה אזורית קרני שומרון | {today}</p>
        </div>
        <div style="border:1px solid #ddd;border-top:none;padding:20px;border-radius:0 0 8px 8px">
            {new_section}
            {upcoming_section}
            <hr style="margin:30px 0;border:none;border-top:1px solid #eee">
            <p style="font-size:12px;color:#999">
                דוח זה נשלח אוטומטית מדי יום בשעה 09:00 ממערכת ניטור קולות קוראים.
                סה"כ קולות קוראים במעקב: {len(all_items)}.
            </p>
        </div>
    </body></html>
    '''

# ============================================================
# שליחת דוח במייל דרך Graph API
# ============================================================
def send_daily_report(token, new_items, all_items, logger):
    today = datetime.date.today().strftime('%d/%m/%Y')
    subject = f'דוח יומי קולות קוראים — {today}'
    if new_items:
        subject = f'📬 {len(new_items)} קולות קוראים חדשים | {subject}'

    html_body = build_report_html(new_items, all_items)

    payload = {
        'message': {
            'subject': subject,
            'body': {'contentType': 'HTML', 'content': html_body},
            'toRecipients': [
                {'emailAddress': {'address': addr}} for addr in REPORT_TO
            ],
        },
        'saveToSentItems': 'false',
    }

    url = f'https://graph.microsoft.com/v1.0/users/{REPORT_FROM}/sendMail'
    status = graph_post(token, url, payload)
    logger.info(f'דוח נשלח ל-{", ".join(REPORT_TO)} (HTTP {status})')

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
    new_items = []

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

        kk = {
            'id': msg['id'],
            'name': subject[:80] if subject else 'קול קורא ללא נושא',
            'ministry': extract_ministry(full_text),
            'deadline': dates.get('deadline', ''),
            'questions_date': dates.get('questions_date', ''),
            'webinar_date': dates.get('webinar_date', ''),
            'budget': int(budget) if budget.isdigit() else 0,
            'status': 'חדש',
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
        new_items.append(kk)
        logger.info(f'קול קורא חדש: {kk["name"]} | מועד: {kk["deadline"]} | משרד: {kk["ministry"]}')

    data['processed_email_ids'] = list(processed_ids)
    data['last_scan'] = datetime.datetime.now().isoformat()
    save_data(data)

    logger.info(f'נוספו {len(new_items)} קולות קוראים חדשים' if new_items else 'אין קולות קוראים חדשים')
    return new_items, data['kol_korim']

# ============================================================
# לולאה ראשית
# ============================================================
def main():
    parser = argparse.ArgumentParser()
    parser.add_argument('--once', action='store_true', help='סרוק פעם אחת')
    parser.add_argument('--daily-report', action='store_true', help='סרוק ושלח דוח יומי במייל')
    args = parser.parse_args()

    logging.basicConfig(
        level=logging.INFO,
        format='%(asctime)s [%(levelname)s] %(message)s',
        handlers=[logging.StreamHandler()],
    )
    logger = logging.getLogger('monitor')
    logger.info('=== מערכת ניטור קולות קוראים — קרני שומרון ===')

    env = load_env()
    logger.info('פרטי חיבור נטענו בהצלחה')

    if args.daily_report:
        token = get_access_token(env)
        new_items, all_items = scan_once(env, logger)
        send_daily_report(token, new_items, all_items, logger)
    elif args.once:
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
