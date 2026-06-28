# הקשר לסשן חדש — תקציר מיילים יומי (Power Automate)

## מה המערכת עושה
Flow ב-Power Automate שרץ כל יום ב-08:00.
שולח תקציר HTML של כל המיילים שהתקבלו ב-24 השעות הקודמות ליהונתן ולעינב.

---

## מבנה ה-Flow

### טריגר
- כל יום ב-08:00 אוטומטית

### מה ה-Flow עושה
1. שולף מיילים מ-24 השעות האחרונות
2. מסווג כל מייל לפי מילות מפתח בנושא:
   - 🔴 **דחוף** — דחוף / URGENT / חירום / ערר / תלונה
   - 🟡 **החלטה** — אישור / החלטה / תקציב / מכרז / הסכם
   - 🟠 **העברה** — פנייה / בקשה / טיפול
   - ⚪ **לידיעה** — כל השאר
3. בונה טבלת HTML עם: שולח (לפני @), תאריך/שעה, נושא, תקציר
4. מנקה "רעש" מה-bodyPreview: מוריד שורות From/To/Sent בעברית ואנגלית
5. מסיר כתובות מייל פנימיות שלמות (כולל שם לפני @)
6. שולח מייל מסוכם

### פעולות ה-Flow
- **Select, Select 1, Select 2, Select 3** — בונות שורות HTML לפי 4 הקטגוריות
- **Compose** — מרכיב את כל ה-HTML של המייל
- הלוגיקה מבוססת על `Select` + `Join` (לא `Append to string` שהיה באגי)

---

## הביטוי הנוכחי (בכל 4 ה-Select)
```
concat('<tr><td style="padding:8px;border-bottom:1px solid #ddd;">',first(split(item()?['from'],'@')),'</td><td style="padding:8px;border-bottom:1px solid #ddd;white-space:nowrap;">',formatDateTime(item()?['receivedDateTime'],'dd/MM HH:mm'),'</td><td style="padding:8px;border-bottom:1px solid #ddd;">',item()?['subject'],'</td><td style="padding:8px;border-bottom:1px solid #ddd;">',trim(replace(replace(replace(replace(replace(replace(replace(replace(replace(replace(replace(replace(replace(first(split(first(split(first(split(first(split(first(split(first(split(replace(replace(coalesce(item()?['bodyPreview'],''),'\r\n',' '),'\n',' '),'From:')),'מאת:')),'Sent:')),'נשלח:')),'To:')),'אל:')),'yonatan@kshomron.co.il',''),'office@kshomron.co.il',''),'einav@kshomron.co.il',''),'sagi@kshomron.co.il',''),'ido@kshomron.co.il',''),'pini@kshomron.co.il',''),'liran@kshomron.co.il',''),'avinoam@kshomron.co.il',''),'einat@kshomron.co.il',''),'kabat@kshomron.co.il',''),'rani@kshomron.co.il',''),'tamir@kshomron.co.il',''),'@kshomron.co.il','')),'</td></tr>')
```

---

## כתובות מייל

### נמענים של התקציר היומי
- `yonatan@kshomron.co.il` — יהונתן (ראש המועצה) — מקבל את התקציר
- `einav@kshomron.co.il` — עינב (מנהלת לשכה) — מקבלת את התקציר

### כתובות שמוסרות מה-bodyPreview
yonatan, office, einav, sagi, ido, pini, liran, avinoam, einat, kabat, rani, tamir, ehi (ועוד @kshomron.co.il כ-fallback)

---

## רישיון Microsoft
- **Standard בלבד** (לא Premium)
- כלול ב-Microsoft 365 Business
- HTTP Connector אינו זמין → קישור עמוק למיילים בודדים לא ניתן לממש ללא Premium

---

## נושאים פתוחים

### 1. קישור עמוק למייל המקורי ❌
- **מה רצינו:** לחיצה על שורה בתקציר → פותח את המייל ב-Outlook Desktop
- **למה לא אפשרי:** דורש HTTP Connector (Premium) + Graph API לשליפת webLink
- **עקיפה חלקית:** ב-Classic Outlook עם Premium זה אפשרי, אך אין Premium
- **משימה מתוזמנת:** `powerautomate-deeplink-research` — רצה ב-1 לכל חודש ב-09:00, שולחת עדכון ל-`einav@kshomron.co.il` אם נמצא פתרון חדש

### 2. הסרת כתובות לא מוכרות ⚠️
- כתובות לא ידועות מראש: יוסר רק הדומיין (@kshomron.co.il), לא השם לפניו
- פתרון מלא דורש Regex שאינו נתמך ב-Power Automate Standard

### 3. סיווג לפי תוכן (לא רק נושא) — נדחה
- כרגע הסיווג מבוסס על מילות מפתח בנושא בלבד
- שילוב body יצריך לוגיקה מורכבת יותר

---

## סטטוס — מה עבד בסוף הסשן
- Flow רץ ושולח תקציר יומי: ✅
- סיווג ל-4 קטגוריות: ✅
- ניקוי רעש וכתובות מייל: ✅ (הושלם בסוף הסשן — "יצא מצוין")
- קישור למייל: ❌ (לא ניתן ללא Premium)

---

## איך להתחיל את הסשן החדש
העתק/הדבק את הטקסט הבא בתחילת הצ'אט:

> "אני מנהלת לשכת ראש המועצה של קרני שומרון. יש לנו Flow ב-Power Automate שרץ כל יום ב-08:00 ושולח תקציר מיילים יומי לראש המועצה יהונתן (yonatan@kshomron.co.il) ולעינב (einav@kshomron.co.il). ה-Flow מסווג מיילים ל-4 קטגוריות (דחוף/החלטה/העברה/לידיעה) ומנקה כתובות מייל מה-bodyPreview. הרישיון הוא Standard (לא Premium). [פרט את הבעיה או הבקשה]"
