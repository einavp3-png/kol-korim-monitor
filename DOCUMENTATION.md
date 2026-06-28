# תיעוד מערכת ניטור קולות קוראים — קרני שומרון

## תיאור כללי

המערכת סורקת אוטומטית את תיבת המייל של עידו (`ido@kshomron.co.il`) לאיתור קולות קוראים ומכרזים שמגיעים מהשולח `info@kolmagen.co.il`, מחלצת מהם מידע מובנה (תאריכים, תקציב, משרד), ושומרת את הנתונים בקובץ JSON במאגר GitHub.

---

## ארכיטקטורה

```
GitHub Repository (einavp3-png/kol-korim-monitor)
│
├── monitor.py              — סקריפט Python ראשי
├── .github/workflows/
│   └── main.yml            — GitHub Actions — מפעיל כל 15 דקות
└── data/
    └── kol_korim.json      — מסד הנתונים (נוצר אוטומטית)
```

**כל הרצה:** GitHub Actions מפעיל את `monitor.py --once`, הסקריפט מתחבר ל-Microsoft Graph API, סורק מיילים, ומעדכן את `data/kol_korim.json` ב-commit אוטומטי.

---

## קבצים

### `monitor.py`

הסקריפט הראשי. כולל:

| פונקציה | תפקיד |
|----------|--------|
| `load_env()` | טוען `CLIENT_ID`, `CLIENT_SECRET`, `TENANT_ID` ממשתני סביבה |
| `get_access_token(env)` | מקבל Bearer token מ-Microsoft Identity (OAuth2 client credentials) |
| `graph_get(token, url)` | קריאת GET ל-Microsoft Graph API |
| `extract_dates(text)` | חילוץ תאריכי הגשה / שאלות / וובינר מטקסט בעברית ובמספרים |
| `extract_budget(text)` | חילוץ סכום כספי מטקסט (ש"ח / שקל / ₪) |
| `extract_ministry(text)` | זיהוי משרד ממשלתי מהטקסט |
| `load_data()` / `save_data()` | קריאה/כתיבה של `data/kol_korim.json` |
| `scan_once(env, logger)` | לולאת סריקה בודדת — שולפת מיילים ומעדכנת נתונים |
| `main()` | נקודת כניסה — תומך ב-`--once` להרצה חד-פעמית |

#### הגדרות קבועות בסקריפט

```python
DATA_FILE         = data/kol_korim.json
SENDER_EMAIL      = 'info@kolmagen.co.il'   # מי שולח קולות קוראים
SCAN_INTERVAL_MINUTES = 15                   # ריווח בין סריקות (מצב רציף)
CHECK_DAYS_BACK   = 30                       # כמה ימים אחורה לסרוק
```

#### מה הסקריפט סורק

- תיבת המייל: `ido@kshomron.co.il`
- מסנן: מיילים מ-`info@kolmagen.co.il` ב-30 הימים האחרונים
- מניעת כפילויות: שומר `processed_email_ids` בקובץ הנתונים

#### מבנה רשומה ב-JSON

```json
{
  "id": "<graph message id>",
  "name": "<נושא המייל עד 80 תווים>",
  "ministry": "משרד החינוך",
  "deadline": "2025-03-15",
  "questions_date": "2025-02-20",
  "webinar_date": "",
  "budget": 500000,
  "status": "חדש",
  "owner": "",
  "reason": "",
  "source": "אוטומטי — kolmagen",
  "received_date": "2025-01-10",
  "forwarded_to": ["someone@example.com"],
  "email_subject": "קול קורא להגשת בקשות...",
  "email_body_preview": "200 התווים הראשונים של גוף המייל",
  "created_at": "2025-01-10T09:15:00"
}
```

---

### `.github/workflows/main.yml`

```yaml
on:
  schedule:
    - cron: '*/15 * * * *'   # כל 15 דקות, 24/7
  workflow_dispatch:           # גם הפעלה ידנית
```

השלבים:
1. `checkout` — מוריד את קוד המאגר
2. `setup-python 3.12`
3. `pip install requests`
4. `python monitor.py --once` — עם משתני הסביבה מה-Secrets
5. commit אוטומטי של `data/` אם היה שינוי, ו-push חזרה למאגר

---

## GitHub Secrets — הגדרה נדרשת

ב-GitHub → Settings → Secrets and variables → Actions, צריכים להיות:

| שם הסוד | תיאור |
|---------|-------|
| `CLIENT_ID` | מזהה אפליקציה ב-Azure Active Directory |
| `CLIENT_SECRET` | סיסמת האפליקציה ב-Azure |
| `TENANT_ID` | מזהה ה-Tenant של Microsoft 365 |

---

## הרשאות Azure App Registration

האפליקציה ב-Azure צריכה את ההרשאות הבאות (Application permissions, לא Delegated):

| הרשאה | סיבה |
|--------|------|
| `Mail.Read` | קריאת מיילים בתיבות המייל |
| `User.Read.All` | גישה לתיבות דואר של משתמשים |

---

## תחזוקה שגרתית

### הוספת תיבת מייל לסריקה

בפונקציה `scan_once` ב-`monitor.py`, שנה את:
```python
user_email = 'ido@kshomron.co.il'
```
לסריקה של מספר תיבות, הוסף לולאה:
```python
mailboxes = ['ido@kshomron.co.il', 'einav@kshomron.co.il']
for user_email in mailboxes:
    # ... אותו קוד סריקה
```

### שינוי שולח המקור

שנה את `SENDER_EMAIL` בתחילת `monitor.py`.

### שינוי תדירות הסריקה

שנה את `cron` ב-`main.yml`. לדוגמה:
- כל שעה: `'0 * * * *'`
- פעם ביום ב-09:00: `'0 6 * * *'` (UTC = 09:00 ישראל בחורף)

### הרצה ידנית

ב-GitHub → Actions → Kol Korim Monitor → Run workflow.

---

## מבנה `data/kol_korim.json`

```json
{
  "kol_korim": [ /* רשימת קולות קוראים */ ],
  "last_scan": "2025-01-10T09:15:00",
  "processed_email_ids": [ /* רשימת ID-ים שכבר עובדו */ ]
}
```

---

## פתרון בעיות נפוצות

| תסמין | סיבה אפשרית | פתרון |
|--------|-------------|--------|
| שגיאה `חסרים משתני סביבה` | Secrets לא הוגדרו | הגדר ב-GitHub Secrets |
| שגיאה `שגיאה בקבלת טוקן` | CLIENT_SECRET פג תוקף | חדש את הסוד ב-Azure + ב-GitHub Secrets |
| לא מוצא מיילים | `CHECK_DAYS_BACK` קצר מדי | הגדל ל-60 או 90 |
| קול קורא לא מזוהה | שולח שונה | בדוק `SENDER_EMAIL` |
| Workflow לא רץ | GitHub Actions מושבת | הפעל ב-Settings → Actions |

---

## קשרים

- **עינב** (`einav@kshomron.co.il`) — מנהלת לשכת ראש המועצה
- **עידו** (`ido@kshomron.co.il`) — תיבת המייל הנסרקת
- **kolmagen** (`info@kolmagen.co.il`) — השולח של קולות הקוראים
