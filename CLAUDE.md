# הוראות לסשן הבא — מעקב משימות לשכת ראש המועצה

## כיצד לעדכן קוד בגיליון

אחרי כל שינוי ב-`LishkaTracker.gs`, יש להריץ:
```
cd /home/user/kol-korim-monitor && clasp push --force
```

ה-credentials נשמרים ב-`~/.clasprc.json` (מוגדר בתחילת הסשן).
הקובץ `.clasp.json` מצביע ל-scriptId הנכון.

**GitHub Actions לא עובד על חשבון זה — אל תנסי שוב.**

## חוקים חשובים

1. **אחרי כל עדכון קוד — להריץ `clasp push --force` מיידית**, כך שהמשתמשת לא צריכה לעשות שום דבר.

2. **אין לקרוא `setColumnWidth` בפונקציית setup** — גורם ל-timeout (חריגה מ-6 דקות של Google Apps Script).

3. **אין לשים שורת דוגמה (demo row) ב-setup** — מיותר ומאריך זמן ריצה.

4. **אין לפצל את `setupSpreadsheet` לכמה חלקים** — לא פתרון, מסבך את הקוד.

## פרטי הפרויקט

- Google Sheet: `einav@kshomron.co.il`
- Script ID: `1x-CNZHEDz10PGR4Z7x4pp2nhlW_WZJHs5Z5mlvYgr8tLyVbMwE2h3Ynw`
- Branch: `claude/task-project-tracking-sheets-l50789`
- Sender email (שליחת סיכום שבועי): `maarav.lishka.ksh@gmail.com`
