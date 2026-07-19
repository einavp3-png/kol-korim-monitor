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

# ============================================================
# טעינת פרטי חיבור — מ-Environment Variables (GitHub Secrets)
# ============================================================
def load_env():
    env = {
        'CLIENT_ID': os.environ.get('CLIENT_ID', ''),
        'TENANT_ID': os.environ.get('TENANT_ID', ''),
    }
    missing = [k for k, v in env.items() if not v]
    if missing:
        raise ValueError(f'חסרים משתני סביבה: {missing}')
    return env

# ============================================================
# חיבור ל-Microsoft Graph API
# ============================================================
def get_github_oidc_token(audience='api://AzureADTokenExchange'):
    """מבקש מ-GitHub Actions טוקן זיהוי חתום (OIDC) — תחליף ל-Client Secret."""
    import urllib.request, urllib.parse
    request_url = os.environ['ACTIONS_ID_TOKEN_REQUEST_URL']
    request_token = os.environ['ACTIONS_ID_TOKEN_REQUEST_TOKEN']
    url = f'{request_url}&audience={urllib.parse.quote(audience)}'
    req = urllib.request.Request(url, headers={'Authorization': f'Bearer {request_token}'})
    with urllib.request.urlopen(req) as resp:
        return json.loads(resp.read())['value']


def get_access_token(env):
    import urllib.request, urllib.parse, urllib.error
    github_token = get_github_oidc_token()
    tenant_id = env['TENANT_ID']
    url = f'https://login.microsoftonline.com/{tenant_id}/oauth2/v2.0/token'
    data = urllib.parse.urlencode({
        'client_id': env['CLIENT_ID'],
        'scope': 'https://graph.microsoft.com/.default',
        'client_assertion_type': 'urn:ietf:params:oauth:client-assertion-type:jwt-bearer',
        'client_assertion': github_token,
        'grant_type': 'client_credentials'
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
        'Content-Type': 'application/json'
    })
    with urllib.request.urlopen(req) as resp:
        return json.loads(resp.read())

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
    return {'kol_korim': [], 'last_scan': None, 'processed_email_ids': []}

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
    new_count = 0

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
        new_count += 1
        logger.info(f'קול קורא חדש: {kk["name"]} | מועד: {kk["deadline"]} | משרד: {kk["ministry"]}')

    data['processed_email_ids'] = list(processed_ids)
    data['last_scan'] = datetime.datetime.now().isoformat()
    save_data(data)

    if new_count > 0:
        logger.info(f'נוספו {new_count} קולות קוראים חדשים')
    else:
        logger.info('אין קולות קוראים חדשים')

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
