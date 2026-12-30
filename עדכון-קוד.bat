@echo off
cd /d "%~dp0"
echo מושך עדכונים מגיטהאב...
git pull
echo.
echo שולח קוד לגיליון...
echo y | clasp push
echo.
echo הקוד עודכן בהצלחה!
pause
