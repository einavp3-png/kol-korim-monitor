"""
מוניטור דירות להשכרה — יד2
סורק כל שעה ושולח מייל + הודעת טלגרם על מודעות חדשות שמתאימות לקריטריונים.
"""

import os
import json
import time
import logging
import datetime
import smtplib
import re
import urllib.request
import urllib.parse
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from pathlib import Path

# ============================================================
# הגדרות חיפוש
# ============================================================
TARGET_EMAIL     = 'einavp3@gmail.com'
ROOMS_MIN        = 3
ROOMS_MAX        = 3
PRICE_MAX        = 5300          # ש"ח לחודש
ENTRY_NOT_BEFORE = datetime.date(2026, 8, 1)

# קודי ערים ביד2
CITIES = {
    'כפר סבא':   '8400',
    'רעננה':     '8300',
    'הוד השרון': '7900',
}

# מושבים — חיפוש לפי שם (יד2 מאפשר חיפוש חופשי לאזורים קטנים)
MOSHAVIM_KEYWORDS = ['נווה ימין', 'אלישמע', 'נווה ירק']

# כותרות שמוסיפות ניקוד (nice-to-have)
BONUS_KEYWORDS = {
    'מרפסת': 5, 'גינה': 5, 'חצר': 5,
    'מזגן': 4, 'מיזוג': 4,
    'חניה': 3, 'חנייה': 3,
    'ממ"ד': 4, 'ממד': 3,
    'משופצת': 3, 'משופץ': 3,
    'יחידת דיור': 6, 'יחידה': 3,
    'מדיח': 1, 'ארונות קיר': 1,
}

DATA_FILE     = Path(__file__).parent / 'data' / 'housing_listings.json'  # מודעות מלאות
SEEN_IDS_FILE = Path(__file__).parent / 'data' / 'housing_seen.json'        # IDs בלבד

# ============================================================
# גישה ל-API של יד2
# ============================================================
YAD2_HEADERS = {
    'User-Agent': (
        'Mozilla/5.0 (Windows NT 10.0; Win64; x64) '
        'AppleWebKit/537.36 (KHTML, like Gecko) '
        'Chrome/126.0.0.0 Safari/537.36'
    ),
    'Accept': 'application/json, text/plain, */*',
    'Accept-Language': 'he-IL,he;q=0.9,en-US;q=0.8,en;q=0.7',
    'Accept-Encoding': 'gzip, deflate, br',
    'Referer': 'https://www.yad2.co.il/realestate/rent',
    'Origin': 'https://www.yad2.co.il',
    'Connection': 'keep-alive',
    'sec-ch-ua': '"Not/A)Brand";v="8", "Chromium";v="126"',
    'sec-ch-ua-mobile': '?0',
    'sec-ch-ua-platform': '"Windows"',
    'Sec-Fetch-Dest': 'empty',
    'Sec-Fetch-Mode': 'cors',
    'Sec-Fetch-Site': 'same-site',
}

def yad2_fetch(params: dict) -> list:
    import random, gzip as _gzip
    time.sleep(random.uniform(2, 4))

    # ה-endpoint הנוכחי של יד2
    base = 'https://gw.yad2.co.il/feed-search-legacy/realestate/rent'
    url = base + '?' + urllib.parse.urlencode(params)
    req = urllib.request.Request(url, headers=YAD2_HEADERS)
    try:
        with urllib.request.urlopen(req, timeout=25) as resp:
            raw = resp.read()
            try:
                raw = _gzip.decompress(raw)
            except Exception:
                pass
            text = raw.decode('utf-8')
            if not text.strip():
                logging.warning('יד2 החזיר תגובה ריקה')
                return []
            data = json.loads(text)
        return (
            data.get('data', {}).get('feed', {}).get('feed_items') or
            data.get('feed_items') or []
        )
    except Exception as e:
        logging.warning(f'שגיאה ביד2: {e}')
        return []


def yad2_search_page(city_id: str) -> list:
    """גיבוי: סריקת דף HTML של תוצאות חיפוש ביד2."""
    import random, gzip as _gzip
    time.sleep(random.uniform(2, 4))
    url = (
        f'https://www.yad2.co.il/realestate/rent'
        f'?city={city_id}&rooms={ROOMS_MIN}-{ROOMS_MAX}&price=0-{PRICE_MAX}'
        f'&property=1,3,4,6,7,25'
    )
    html_headers = dict(YAD2_HEADERS)
    html_headers['Accept'] = 'text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8'
    req = urllib.request.Request(url, headers=html_headers)
    try:
        with urllib.request.urlopen(req, timeout=25) as resp:
            raw = resp.read()
            try:
                raw = _gzip.decompress(raw)
            except Exception:
                pass
            html = raw.decode('utf-8')
        # חילוץ __NEXT_DATA__ JSON שמוטמע בדף
        m = re.search(r'<script id="__NEXT_DATA__"[^>]*>(.*?)</script>', html, re.DOTALL)
        if not m:
            logging.warning('לא נמצא __NEXT_DATA__ בדף יד2')
            return []
        page_data = json.loads(m.group(1))
        # ניווט בעץ JSON
        props = page_data.get('props', {}).get('pageProps', {})
        items = (
            props.get('dehydratedState', {}).get('queries', [{}])[0]
            .get('state', {}).get('data', {}).get('feed_items') or
            props.get('feed', {}).get('feed_items') or []
        )
        return items
    except Exception as e:
        logging.warning(f'שגיאה בסריקת דף יד2: {e}')
        return []

def fetch_city(city_id: str) -> list:
    items = yad2_fetch({
        'city':        city_id,
        'property':    '1,3,4,6,7,25',
        'rooms':       f'{ROOMS_MIN}-{ROOMS_MAX}',
        'price':       f'0-{PRICE_MAX}',
        'forceLdLoad': 'true',
    })
    if not items:
        # גיבוי: סריקת דף HTML
        items = yad2_search_page(city_id)
    return items

def fetch_moshav(name: str) -> list:
    """חיפוש לפי שם יישוב חופשי — לא תמיד מחזיר תוצאות."""
    return yad2_fetch({
        'topArea':  '2',        # השרון
        'text':     name,
        'property': '1,3,4,6,7,25',
        'rooms':    f'{ROOMS_MIN}-{ROOMS_MAX}',
        'price':    f'0-{PRICE_MAX}',
    })

# ============================================================
# עיבוד מודעה
# ============================================================
def parse_date(s: str):
    """מנסה לחלץ תאריך מחרוזת."""
    if not s:
        return None
    s = s.strip()
    # DD/MM/YYYY or DD.MM.YYYY
    m = re.search(r'(\d{1,2})[/.](\d{1,2})[/.](\d{4})', s)
    if m:
        try:
            return datetime.date(int(m.group(3)), int(m.group(2)), int(m.group(1)))
        except ValueError:
            pass
    # timestamp (epoch)
    if s.isdigit():
        try:
            return datetime.date.fromtimestamp(int(s))
        except Exception:
            pass
    # MM/YYYY
    m = re.search(r'(\d{1,2})[/.](\d{4})', s)
    if m:
        try:
            return datetime.date(int(m.group(2)), int(m.group(1)), 1)
        except ValueError:
            pass
    return None

FLEXIBLE_WORDS = ['גמיש', 'מיידי', 'מיד', 'לפי הסכמה', 'לפי סיכום', 'ניתן לסיכום', 'נגוציאבילי']

def entry_date_ok(item: dict) -> bool:
    """True אם תאריך הכניסה תואם את הדרישה (לא לפני 1/8) או גמיש."""
    # שדות אפשריים ביד2
    raw = (
        item.get('date_of_entry', '') or
        item.get('entrance_date', '') or
        item.get('row3', {}).get('date_of_entry', '') if isinstance(item.get('row3'), dict) else ''
    )
    if not raw:
        return True  # לא מצוין — נציג (גמיש מניח)

    raw_lower = str(raw).lower()
    if any(w in raw_lower for w in FLEXIBLE_WORDS):
        return True

    d = parse_date(str(raw))
    if d is None:
        return True  # לא הצלחנו לפרסר — נציג
    return d >= ENTRY_NOT_BEFORE

def score_item(item: dict) -> int:
    """ניקוד לפי nice-to-have. ציון גבוה יותר = מתאים יותר."""
    text = json.dumps(item, ensure_ascii=False).lower()
    score = 0
    for kw, pts in BONUS_KEYWORDS.items():
        if kw.lower() in text:
            score += pts
    return score

def normalize_item(item: dict, source_city: str) -> dict | None:
    """ממיר feed_item למבנה אחיד. מחזיר None אם לא עובר סינון."""
    if item.get('type') in ('ad_seo', 'pagination', 'search_alert'):
        return None

    price_raw = item.get('price', '')
    try:
        price = int(str(price_raw).replace(',', '').replace('₪', '').replace(' ', ''))
    except (ValueError, TypeError):
        price = 0

    if price and price > PRICE_MAX:
        return None

    if not entry_date_ok(item):
        return None

    title    = item.get('title', '') or item.get('row1', '')
    address  = item.get('row2', '') or item.get('address', '')
    item_id  = str(item.get('id', item.get('link_token', '')))
    link     = f"https://www.yad2.co.il/item/{item_id}" if item_id else ''
    desc     = item.get('info_text', '') or item.get('row4', '')
    rooms    = item.get('rooms', '') or item.get('row3', {}).get('rooms', '') if isinstance(item.get('row3'), dict) else ''
    date_entry = (
        item.get('date_of_entry', '') or
        item.get('entrance_date', '') or
        ''
    )

    return {
        'id':         item_id,
        'title':      title,
        'address':    address,
        'price':      price,
        'rooms':      rooms,
        'entry_date': date_entry,
        'desc':       str(desc)[:300],
        'link':       link,
        'city':       source_city,
        'score':      score_item(item),
        'seen_at':    datetime.datetime.now().isoformat(),
    }

# ============================================================
# מסד נתונים מקומי (JSON)
# ============================================================
def load_seen() -> set:
    SEEN_IDS_FILE.parent.mkdir(parents=True, exist_ok=True)
    if SEEN_IDS_FILE.exists():
        return set(json.loads(SEEN_IDS_FILE.read_text(encoding='utf-8')))
    return set()

def save_seen(seen: set):
    SEEN_IDS_FILE.parent.mkdir(parents=True, exist_ok=True)
    SEEN_IDS_FILE.write_text(json.dumps(list(seen), ensure_ascii=False), encoding='utf-8')

def load_all_listings() -> list:
    DATA_FILE.parent.mkdir(parents=True, exist_ok=True)
    if DATA_FILE.exists():
        return json.loads(DATA_FILE.read_text(encoding='utf-8'))
    return []

def save_listings(listings: list):
    DATA_FILE.parent.mkdir(parents=True, exist_ok=True)
    DATA_FILE.write_text(json.dumps(listings, ensure_ascii=False, indent=2), encoding='utf-8')

# ============================================================
# שליחת מייל
# ============================================================
def send_email(new_listings: list):
    smtp_host   = os.environ.get('SMTP_HOST', 'smtp.gmail.com')
    smtp_port   = int(os.environ.get('SMTP_PORT', '587'))
    smtp_user   = os.environ.get('SMTP_USER', '')
    smtp_pass   = os.environ.get('SMTP_PASS', '')

    if not smtp_user or not smtp_pass:
        logging.error('חסרים SMTP_USER / SMTP_PASS')
        return

    subject = f'[סיכום יומי] דירות להשכרה — {len(new_listings)} מודעות | {datetime.date.today()}'

    # מיון לפי ניקוד יורד
    listings = sorted(new_listings, key=lambda x: x['score'], reverse=True)

    html_parts = []
    for l in listings:
        bonus_tags = []
        text = json.dumps(l, ensure_ascii=False).lower()
        for kw in ['מרפסת','גינה','חצר','מזגן','חניה','ממ"ד','משופצ','יחידת דיור']:
            if kw.lower() in text:
                bonus_tags.append(f'<span style="background:#d4edda;padding:2px 6px;border-radius:4px;font-size:12px;margin-left:4px">{kw}</span>')

        price_str = f'{l["price"]:,} ₪/חודש' if l['price'] else 'מחיר לא צוין'
        entry_str = l['entry_date'] if l['entry_date'] else 'לא צוין / גמיש'
        link_str  = (
            f'<a href="{l["link"]}" style="display:inline-block;background:#0066cc;color:#fff;'
            f'padding:8px 18px;border-radius:6px;text-decoration:none;font-size:14px;font-weight:bold">'
            f'לצפייה במודעה ביד2 ←</a>'
        ) if l['link'] else ''

        html_parts.append(f"""
        <div style="border:1px solid #ddd;border-radius:8px;padding:16px;margin-bottom:16px;font-family:Arial,sans-serif;direction:rtl">
            <div style="font-size:16px;font-weight:bold;margin-bottom:4px">{l['title'] or l['address']}</div>
            <div style="color:#555;margin-bottom:8px">{l['address']} &nbsp;|&nbsp; {l['city']}</div>
            <div style="font-size:18px;color:#2a7a2a;font-weight:bold;margin-bottom:6px">{price_str}</div>
            <div style="margin-bottom:6px">
                <span>חדרים: <b>{l['rooms'] or '3'}</b></span>
                &nbsp;&nbsp;
                <span>כניסה: <b>{entry_str}</b></span>
            </div>
            {''.join(bonus_tags)}
            <div style="color:#444;margin-top:8px;font-size:13px">{l['desc']}</div>
            <div style="margin-top:10px">{link_str}</div>
        </div>
        """)

    body_html = f"""
    <html><body style="direction:rtl;font-family:Arial,sans-serif;padding:20px">
        <h2 style="color:#333">🏠 סיכום יומי — דירות להשכרה באזור השרון</h2>
        <p style="color:#666">
            חיפוש: 3 חד' | עד {PRICE_MAX:,} ₪ | כניסה לא לפני 01/08/2026<br>
            אזורים: כפר סבא, רעננה, הוד השרון, נווה ימין, אלישמע, נווה ירק
        </p>
        {''.join(html_parts)}
        <hr style="margin-top:30px">
        <p style="color:#999;font-size:12px">נשלח אוטומטית ממוניטור דירות | יד2</p>
    </body></html>
    """

    msg = MIMEMultipart('alternative')
    msg['Subject'] = subject
    msg['From']    = smtp_user
    msg['To']      = TARGET_EMAIL
    msg.attach(MIMEText(body_html, 'html', 'utf-8'))

    with smtplib.SMTP(smtp_host, smtp_port) as server:
        server.ehlo()
        server.starttls()
        server.login(smtp_user, smtp_pass)
        server.sendmail(smtp_user, [TARGET_EMAIL], msg.as_bytes())

    logging.info(f'מייל נשלח ל-{TARGET_EMAIL} עם {len(listings)} מודעות')


# ============================================================
# שליחת הודעת טלגרם
# ============================================================
def send_telegram(new_listings: list, daily_summary: bool = False):
    bot_token = os.environ.get('TELEGRAM_BOT_TOKEN', '')
    chat_id   = os.environ.get('TELEGRAM_CHAT_ID', '')

    if not bot_token or not chat_id:
        logging.warning('TELEGRAM_BOT_TOKEN / TELEGRAM_CHAT_ID לא מוגדרים — מדלג על טלגרם')
        return

    listings = sorted(new_listings, key=lambda x: x['score'], reverse=True)

    header = (
        f"🏠 *{'סיכום יומי — ' if daily_summary else ''}דירות להשכרה — אזור השרון*\n"
        f"{len(listings)} מודעות {'חדשות' if not daily_summary else ''} | {datetime.date.today()}\n\n"
    )

    messages = [header]
    current = header

    for l in listings:
        price_str = f"{l['price']:,} ₪/חודש" if l['price'] else 'מחיר לא צוין'
        entry_str = l['entry_date'] if l['entry_date'] else 'גמיש'
        link_str  = f"\n[לצפייה במודעה]({l['link']})" if l['link'] else ''

        # תגיות nice-to-have
        tags = []
        text = json.dumps(l, ensure_ascii=False).lower()
        for kw, emoji in [('מרפסת','🌿'),('גינה','🌳'),('חצר','🌳'),
                           ('מזגן','❄️'),('חניה','🅿️'),('ממ"ד','🛡️'),
                           ('משופצ','✨'),('יחידת דיור','🏡')]:
            if kw.lower() in text:
                tags.append(f'{emoji}{kw}')
        tags_str = '  '.join(tags) + '\n' if tags else ''

        block = (
            f"📍 *{l['title'] or l['address']}*\n"
            f"{l['address']} — {l['city']}\n"
            f"💰 {price_str}  |  🚪 {l['rooms'] or '3'} חד'  |  📅 כניסה: {entry_str}\n"
            f"{tags_str}"
            f"{l['desc'][:150] + '...' if len(l['desc']) > 150 else l['desc']}"
            f"{link_str}\n"
            f"{'─' * 30}\n"
        )

        # טלגרם מגביל הודעה ל-4096 תווים
        if len(current) + len(block) > 3800:
            messages.append(current)
            current = block
        else:
            current += block

    if current and current != header:
        messages.append(current)

    api_base = f'https://api.telegram.org/bot{bot_token}/sendMessage'
    for msg_text in messages:
        payload = json.dumps({
            'chat_id':    chat_id,
            'text':       msg_text,
            'parse_mode': 'Markdown',
            'disable_web_page_preview': True,
        }).encode('utf-8')
        req = urllib.request.Request(
            api_base,
            data=payload,
            headers={'Content-Type': 'application/json'},
            method='POST'
        )
        try:
            with urllib.request.urlopen(req, timeout=15) as resp:
                result = json.loads(resp.read())
            if not result.get('ok'):
                logging.error(f'שגיאת טלגרם: {result}')
            else:
                logging.info('הודעת טלגרם נשלחה')
        except Exception as e:
            logging.error(f'שגיאה בשליחת טלגרם: {e}')
        time.sleep(0.5)


# ============================================================
# לולאה ראשית
# ============================================================
def run(daily_summary: bool = False):
    logging.basicConfig(
        level=logging.INFO,
        format='%(asctime)s [%(levelname)s] %(message)s'
    )
    logger = logging.getLogger('housing')
    logger.info('=== סריקת דירות להשכרה ===')

    seen     = load_seen()
    all_data = {l['id']: l for l in load_all_listings()}  # dict לחיפוש מהיר
    new_count = 0

    for city_name, city_id in CITIES.items():
        logger.info(f'סורק {city_name}...')
        items = fetch_city(city_id)
        logger.info(f'  נמצאו {len(items)} תוצאות גולמיות')
        for raw in items:
            norm = normalize_item(raw, city_name)
            if norm and norm['id'] and norm['id'] not in seen:
                all_data[norm['id']] = norm
                seen.add(norm['id'])
                new_count += 1
        time.sleep(2)

    for moshav in MOSHAVIM_KEYWORDS:
        logger.info(f'סורק {moshav}...')
        items = fetch_moshav(moshav)
        logger.info(f'  נמצאו {len(items)} תוצאות גולמיות')
        for raw in items:
            norm = normalize_item(raw, moshav)
            if norm and norm['id'] and norm['id'] not in seen:
                all_data[norm['id']] = norm
                seen.add(norm['id'])
                new_count += 1
        time.sleep(2)

    save_seen(seen)
    save_listings(list(all_data.values()))
    logger.info(f'מודעות חדשות שנוספו: {new_count} | סה"כ בבסיס: {len(all_data)}')

    if daily_summary:
        all_listings = list(all_data.values())
        if all_listings:
            logger.info(f'שולח סיכום יומי עם {len(all_listings)} מודעות')
            send_email(all_listings)
        else:
            logger.info('סיכום יומי — אין מודעות בכלל, לא שולחים')
    else:
        logger.info('סריקה הסתיימה — הסיכום יישלח ב-20:00')


if __name__ == '__main__':
    import argparse
    parser = argparse.ArgumentParser()
    parser.add_argument('--daily', action='store_true', help='שלח סיכום יומי גם ללא מודעות חדשות')
    args = parser.parse_args()
    run(daily_summary=args.daily)
