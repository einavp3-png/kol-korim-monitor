# הקשר לסשן חדש — ניטור מיילים דחופים

## מה המערכת עושה
סקריפט Python שרץ על המחשב של עינב (user117) כל יום ב-09:00.
סורק 5 תיבות מייל דרך Microsoft Graph API, מזהה מיילים דחופים ושולח דוח יומי.

---

## פרטים טכניים

### קבצים
- מיקום: `C:\Users\user117\Downloads\urgent_mail_monitor\`
- `monitor.py` — הסקריפט הראשי
- `run_with_env.bat` — מריץ את הסקריפט עם ה-credentials
- `.env.txt` — מכיל את ה-credentials (AZURE_TENANT_ID, AZURE_CLIENT_ID, AZURE_CLIENT_SECRET)
- `monitor.log` — לוג של כל הרצה

### Scheduled Task
- שם: `UrgentMailMonitor`
- שעה: 09:00 כל יום
- פקודה: `cmd /c cd /d C:\Users\user117\Downloads\urgent_mail_monitor && run_with_env.bat`

### Azure App Registration
- שם: `UrgentMailMonitor`
- הרשאות: `Mail.Read` + `Mail.Send` (שתיהן עם Admin Consent)
- ה-Client Secret יפוג בעוד כ-2 שנים — כשיפוג צריך לחדש ב-Azure AD ולעדכן ב-.env.txt

---

## כתובות מייל

### תיבות שנסרקות
(5 תיבות — יש לבדוק בקוד monitor.py)

### שליחה
- `einav@kshomron.co.il` — עינב ישראלי (מנהלת לשכה)
- `ido@kshomron.co.il` — עידו מאושר (מנכ"ל)

### כתובות חברי הלשכה
- `yonatan@kshomron.co.il` — יהונתן קוזניץ (ראש המועצה)
- `sagi@kshomron.co.il` — שגיא הדרי (סגן ראש המועצה)
- `ido@kshomron.co.il` — עידו מאושר (מנכ"ל)
- `einav@kshomron.co.il` — עינב ישראלי (מנהלת לשכה)
- `yonatani@kshomron.co.il` — יהונתן יצחקי (עוזר ראש המועצה)

---

## סטטוס — מה עבד בסוף הסשן
- סריקת 5 תיבות מייל: ✅
- זיהוי מיילים דחופים: ✅
- שליחת דוח יומי לעינב ולעידו: ✅
- הרצה אוטומטית כל יום ב-09:00: ✅
- הדוח האחרון שנבדק יצא "מצוין"

---

## נושאים פתוחים / המשך אפשרי
- לא היו נושאים פתוחים — המערכת עבדה מלאה בסוף הסשן
- אם יש בעיה כרגע: לפתוח `monitor.log` ולראות את ההרצה האחרונה
- אם ה-Scheduled Task לא רץ — לבדוק שהמחשב היה דלוק ב-09:00

---

## איך להתחיל את הסשן החדש
העתק/הדבק את הטקסט הבא בתחילת הצ'אט:

> "אני מנהלת לשכת ראש המועצה של קרני שומרון. יצרנו מערכת ניטור מיילים דחופים שרצה על המחשב שלי. הקבצים נמצאים ב C:\Users\user117\Downloads\urgent_mail_monitor\ והמערכת רצה כל יום ב-09:00 דרך Scheduled Task. רוצה לבדוק / לשפר / לתקן את המערכת. [פרט את הבעיה או הבקשה]"
