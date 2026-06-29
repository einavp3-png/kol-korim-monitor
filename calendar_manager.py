"""
מנהל יומנים — לשכת ראש המועצה, קרני שומרון
מנהל יומנים של: יהונתן קוזניץ, שגיא הדרי, עידו מאושר
"""

import os, json, logging, datetime, argparse
import urllib.request, urllib.parse
from pathlib import Path

# ============================================================
# משתמשים מנוהלים
# ============================================================
MANAGED_USERS = {
    'yehonatan': 'yehonatan@kshomron.co.il',   # ראש המועצה
    'sagi':      'sagi@kshomron.co.il',          # סגן
    'ido':       'ido@kshomron.co.il',            # מנכ"ל
}

# ============================================================
# 7 קטגוריות — שמות, צבעים, מילות מפתח לסיווג אוטומטי
# ============================================================
CATEGORIES = [
    {
        'id':    'cat_internal',
        'name':  'פגישות עבודה — מנהלי אגפים',
        'color': 'preset7',   # כחול
        'keywords': [
            'מנהל אגף', 'מנהלת אגף', 'ישיבת צוות', 'ישיבת הנהלה',
            'ישיבת מנהלים', 'עובדים', 'אגף חינוך', 'אגף רווחה',
            'אגף הנדסה', 'אגף כספים', 'גזבר', 'מהנדס',
        ],
    },
    {
        'id':    'cat_residents',
        'name':  'פגישות עם תושבים',
        'color': 'preset4',   # ירוק
        'keywords': [
            'תושב', 'תושבת', 'תושבים', 'פגישה עם', 'קבלת קהל',
            'פניית תושב', 'בקשת תושב',
        ],
    },
    {
        'id':    'cat_external_here',
        'name':  'חיצוני — אצלנו',
        'color': 'preset1',   # כתום
        'keywords': [
            'ביקור', 'משלחת', 'אורחים', 'נציג משרד', 'מנכ"ל משרד',
            'שר', 'ח"כ', 'ראש עיר', 'ראש מועצה', 'גורם חיצוני',
            'בניין המועצה', 'באולם', 'בחדר ישיבות',
        ],
    },
    {
        'id':    'cat_public_out',
        'name':  'אירוע ציבורי — בחוץ',
        'color': 'preset0',   # אדום
        'keywords': [
            'טקס', 'אירוע', 'חגיגה', 'כנס', 'ועידה', 'פורום',
            'הרצאה', 'אירוע ציבורי', 'הזמנה', 'השתתפות',
        ],
    },
    {
        'id':    'cat_external_out',
        'name':  'חיצוני — בחוץ',
        'color': 'preset8',   # סגול
        'keywords': [
            'פגישה ב', 'משרד הפנים', 'משרד הממשלה', 'ירושלים',
            'תל אביב', 'רמת גן', 'בנייני האומה', 'נסיעה',
            'פגישה מחוץ',
        ],
    },
    {
        'id':    'cat_public_local',
        'name':  'אירוע ציבורי — ברחבי המועצה',
        'color': 'preset5',   # טורקיז
        'keywords': [
            'שכונה', 'רחוב', 'פארק', 'מגרש', 'בית ספר',
            'גן ילדים', 'מרכז קהילתי', 'ספרייה', 'ברחבי המועצה',
            'בקרני שומרון',
        ],
    },
    {
        'id':    'cat_agreement',
        'name':  'הסכם גג',
        'color': 'preset3',   # צהוב
        'keywords': [
            'הסכם גג', 'משרד הפנים', 'הסכם', 'מימון ממשלתי',
            'תוכנית חומש', 'תמיכה ממשלתית',
        ],
    },
]

DATA_FILE = Path(__file__).parent / 'data' / 'calendar_data.json'

# ============================================================
# חיבור ל-Graph API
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


def get_token(env):
    url = f"https://login.microsoftonline.com/{env['TENANT_ID']}/oauth2/v2.0/token"
    data = urllib.parse.urlencode({
        'client_id':     env['CLIENT_ID'],
        'client_secret': env['CLIENT_SECRET'],
        'scope':         'https://graph.microsoft.com/.default',
        'grant_type':    'client_credentials',
    }).encode()
    req = urllib.request.Request(url, data=data, method='POST')
    with urllib.request.urlopen(req) as resp:
        result = json.loads(resp.read())
    if 'access_token' not in result:
        raise Exception(f'שגיאת טוקן: {result}')
    return result['access_token']


def graph_request(token, method, path, body=None):
    url = f'https://graph.microsoft.com/v1.0{path}'
    data = json.dumps(body).encode() if body else None
    req = urllib.request.Request(url, data=data, method=method, headers={
        'Authorization': f'Bearer {token}',
        'Content-Type':  'application/json',
    })
    try:
        with urllib.request.urlopen(req) as resp:
            content = resp.read()
            return json.loads(content) if content else {}
    except urllib.error.HTTPError as e:
        raise Exception(f'Graph API {method} {path} → {e.code}: {e.read().decode()}')


# ============================================================
# הגדרת קטגוריות ב-Outlook של כל משתמש
# ============================================================
def setup_categories_for_user(token, email, logger):
    """יוצר/מעדכן את 7 הקטגוריות ב-masterCategories של המשתמש."""
    existing_raw = graph_request(token, 'GET', f'/users/{email}/outlook/masterCategories')
    existing = {c['displayName']: c for c in existing_raw.get('value', [])}
    logger.info(f'  {email}: {len(existing)} קטגוריות קיימות')

    for cat in CATEGORIES:
        name = cat['name']
        if name in existing:
            # עדכן צבע אם שונה
            if existing[name].get('color') != cat['color']:
                cat_id = existing[name]['id']
                graph_request(token, 'PATCH',
                              f'/users/{email}/outlook/masterCategories/{cat_id}',
                              {'color': cat['color']})
                logger.info(f'    עדכון קטגוריה: {name} → {cat["color"]}')
        else:
            graph_request(token, 'POST',
                          f'/users/{email}/outlook/masterCategories',
                          {'displayName': name, 'color': cat['color']})
            logger.info(f'    יצירת קטגוריה: {name} ({cat["color"]})')


def setup_all_categories(token, logger):
    for role, email in MANAGED_USERS.items():
        logger.info(f'מגדיר קטגוריות עבור {role} ({email})')
        setup_categories_for_user(token, email, logger)


# ============================================================
# סיווג אוטומטי של פגישה לפי מילות מפתח
# ============================================================
def classify_event(event_title: str, event_body: str = '') -> list[str]:
    """מחזיר רשימת שמות קטגוריות מתאימות לפגישה."""
    text = (event_title + ' ' + event_body).lower()
    matched = []
    for cat in CATEGORIES:
        if any(kw.lower() in text for kw in cat['keywords']):
            matched.append(cat['name'])
    return matched


# ============================================================
# סריקת יומן + סיווג רטרואקטיבי
# ============================================================
def fetch_events(token, email, start_date, end_date, logger):
    """מחזיר אירועים מהיומן הראשי של המשתמש בטווח תאריכים."""
    path = (
        f'/users/{email}/calendarView'
        f'?startDateTime={start_date}T00:00:00Z'
        f'&endDateTime={end_date}T23:59:59Z'
        f'&$select=id,subject,start,end,categories,bodyPreview,location'
        f'&$top=500'
    )
    result = graph_request(token, 'GET', path)
    events = result.get('value', [])
    logger.info(f'  {email}: {len(events)} אירועים בין {start_date} ל-{end_date}')
    return events


def categorize_event(token, email, event, logger):
    """מסווג אירוע ומעדכן ב-Outlook אם נמצאה קטגוריה חדשה."""
    title    = event.get('subject', '')
    body     = event.get('bodyPreview', '')
    existing = event.get('categories', [])
    new_cats = classify_event(title, body)

    to_add = [c for c in new_cats if c not in existing]
    if not to_add:
        return False

    updated = list(set(existing + to_add))
    graph_request(token, 'PATCH',
                  f'/users/{email}/events/{event["id"]}',
                  {'categories': updated})
    logger.info(f'    [{title[:50]}] ← {to_add}')
    return True


def retroactive_categorize(token, logger, start_year=2026):
    """מסווג רטרואקטיבית את כל האירועים מתחילת start_year."""
    start_date = f'{start_year}-01-01'
    end_date   = datetime.datetime.utcnow().strftime('%Y-%m-%d')
    total = 0
    for role, email in MANAGED_USERS.items():
        logger.info(f'סיווג רטרואקטיבי: {role} ({email})')
        events = fetch_events(token, email, start_date, end_date, logger)
        count = sum(1 for e in events if categorize_event(token, email, e, logger))
        logger.info(f'  סווגו {count} אירועים')
        total += count
    logger.info(f'סה"כ סווגו {total} אירועים')


# ============================================================
# זיהוי התנגשויות
# ============================================================
def find_conflicts(token, logger, days_ahead=14):
    """מדפיס התנגשויות בין יומני 3 בעלי תפקידים."""
    start_date = datetime.datetime.utcnow().strftime('%Y-%m-%d')
    end_date   = (datetime.datetime.utcnow() + datetime.timedelta(days=days_ahead)).strftime('%Y-%m-%d')

    all_events = {}
    for role, email in MANAGED_USERS.items():
        events = fetch_events(token, email, start_date, end_date, logger)
        all_events[role] = events

    conflicts = []
    roles = list(MANAGED_USERS.keys())
    for i in range(len(roles)):
        for j in range(i + 1, len(roles)):
            r1, r2 = roles[i], roles[j]
            for e1 in all_events[r1]:
                s1 = e1['start'].get('dateTime', '')
                en1 = e1['end'].get('dateTime', '')
                if not s1:
                    continue
                for e2 in all_events[r2]:
                    s2 = e2['start'].get('dateTime', '')
                    en2 = e2['end'].get('dateTime', '')
                    if not s2:
                        continue
                    if s1 < en2 and s2 < en1:
                        conflicts.append({
                            'user1': r1, 'event1': e1.get('subject', ''), 'start1': s1, 'end1': en1,
                            'user2': r2, 'event2': e2.get('subject', ''), 'start2': s2, 'end2': en2,
                        })

    if conflicts:
        logger.warning(f'נמצאו {len(conflicts)} התנגשויות:')
        for c in conflicts:
            logger.warning(
                f'  [{c["start1"][:16]}] '
                f'{c["user1"]}: {c["event1"][:40]}  ×  '
                f'{c["user2"]}: {c["event2"][:40]}'
            )
    else:
        logger.info(f'אין התנגשויות ב-{days_ahead} הימים הקרובים')

    return conflicts


# ============================================================
# שמירת/טעינת נתונים מקומיים
# ============================================================
def load_data():
    DATA_FILE.parent.mkdir(parents=True, exist_ok=True)
    if DATA_FILE.exists():
        return json.loads(DATA_FILE.read_text(encoding='utf-8'))
    return {'last_run': None, 'conflicts': []}


def save_data(data):
    DATA_FILE.parent.mkdir(parents=True, exist_ok=True)
    DATA_FILE.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding='utf-8')


# ============================================================
# נקודת כניסה
# ============================================================
def main():
    parser = argparse.ArgumentParser(description='מנהל יומנים — לשכת ראש המועצה')
    parser.add_argument('--setup-categories',   action='store_true', help='הגדר קטגוריות ב-Outlook')
    parser.add_argument('--retroactive',        action='store_true', help='סיווג רטרואקטיבי מ-2026')
    parser.add_argument('--conflicts',          action='store_true', help='זהה התנגשויות 14 ימים קדימה')
    parser.add_argument('--days',  type=int, default=14, help='ימים קדימה לבדיקת התנגשויות')
    parser.add_argument('--all',                action='store_true', help='הרץ את כל הפעולות')
    args = parser.parse_args()

    logging.basicConfig(
        level=logging.INFO,
        format='%(asctime)s [%(levelname)s] %(message)s',
        handlers=[logging.StreamHandler()]
    )
    logger = logging.getLogger('calendar_manager')
    logger.info('=== מנהל יומנים — לשכת ראש המועצה קרני שומרון ===')

    env   = load_env()
    token = get_token(env)
    data  = load_data()

    if args.setup_categories or args.all:
        logger.info('--- הגדרת קטגוריות ---')
        setup_all_categories(token, logger)

    if args.retroactive or args.all:
        logger.info('--- סיווג רטרואקטיבי ---')
        retroactive_categorize(token, logger)

    if args.conflicts or args.all:
        logger.info('--- בדיקת התנגשויות ---')
        conflicts = find_conflicts(token, logger, days_ahead=args.days)
        data['conflicts'] = conflicts

    data['last_run'] = datetime.datetime.now().isoformat()
    save_data(data)
    logger.info('סיום')


if __name__ == '__main__':
    main()
