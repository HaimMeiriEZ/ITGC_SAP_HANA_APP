# Deployment — אריזת EXE ומתקין (Windows)

שני ערוצי מסירה מקבילים: **תיקיית onedir** ו־**מתקין Setup**.

## דרישות במכונת הבנייה

- Python ≥ 3.10 + `.venv` עם `requirements.txt`
- `requirements-build.txt` (PyInstaller) — מותקן אוטומטית בסקריפטים
- למתקין: **Inno Setup 6** מ־[jrsoftware.org](https://jrsoftware.org/isinfo.php) (`ISCC.exe`)

## מסלול א — תיקיית onedir

```powershell
.\scripts\build_exe.ps1
```

תוצאה: `dist/ITGC_SAP_APP/` (~150MB) — להעתיק ללקוח ולהריץ `ITGC_SAP_APP.exe`.

## מסלול ב — מתקין Inno Setup

```powershell
.\scripts\build_installer.ps1
```

הסקריפט מריץ קודם את `build_exe.ps1`, ואז מקמפל את [`scripts/ITGC_SAP_APP.iss`](../scripts/ITGC_SAP_APP.iss).

תוצאה: `dist/ITGC_SAP_APP_Setup.exe`

- התקנה ל־`%LOCALAPPDATA%\ITGC_SAP_APP` (בלי Admin)
- קיצור בתפריט התחלה; קיצור Desktop אופציונלי
- בעדכון: לא דורס `data/knowledge_base` ו־`system_settings.json` אם כבר קיימים אצל הלקוח

## מה נכלל בחבילה

- קוד האפליקציה + PySide6
- `data/knowledge_base/` (קטלוג בקרות + תוויות שדות)
- `data/output/system_settings.json` **אם קיים** בפרויקט בעת ה־build (הגדרות ביקורת ללקוח)

## מה לא נכלל

- `data/evidence/` (IPE)
- `data/compensating_controls/`
- ממצאים, ניירות עבודה, מצב סקירת משתמשים, לוגים, `file_dialog_state.json`

בהרצה ראשונה הכלי יוצר תיקיות `data/` ריקות לפי הצורך ומשכפל את ה־knowledge_base אם חסר.

## לוגים תפעוליים (תמיכה)

בכל סשן אפליקציה נוצר קובץ לוג לפי מדיניות המתודולוגיה:

- `data/logs/{process_name}_{YYYYMMDD_HHMMSS}.txt` — לוג הריצה (Run)
- `data/job_history/job_history_YYYY-MM.csv` — היסטוריית ריצות
- `data/config/logging_config.json` — קונפיג (seed מהחבילה; לא נדרס אם כבר קיים)

בעת פנייה לתמיכה: צרפו את קובץ הלוג העדכני מ־`data/logs/` (ואם רלוונטי את שורת ה־`job_history` של אותו `run_id`).

אופציונלי לעתיד (לא בגרסה זו): Lock למניעת ריצה כפולה, Watcher Timeout חיצוני.

## דרישות במחשב הלקוח

- Windows (x64)
- להטמעת OLE בנייר עבודה: Microsoft Excel
- לטיוטות מייל: Microsoft Outlook
- הרשאות כתיבה לתיקיית ההתקנה (תת־תיקיית `data/` — מובטח תחת Local AppData)

## עדכון גרסה / הסרה

- **תיקייה:** העתיקו `dist/ITGC_SAP_APP` החדשה; שמרו את `data/output` ותיעוד מהגרסה הקודמת.
- **מתקין:** הריצו Setup חדש (שדרוג על אותה תיקייה); seed לא דורס הגדרות קיימות.
- לפני **Uninstall** מלא: גבו את `%LOCALAPPDATA%\ITGC_SAP_APP\data` (הסרת התקנה מוחקת את תיקיית האפליקציה כולל `data`).
