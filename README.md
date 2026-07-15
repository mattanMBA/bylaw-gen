# מחולל תקנון חברה - שאלון ליצירת תקנון מותאם אישית

מערכת שמפיקה תקנון חברה פרטית (בע"מ) מותאם אישית, בהתבסס על שאלון ותבנית תקנון מודולרית. ראו `docs/architecture.md` לפירוט הארכיטקטורה המלאה ו-`docs/recon_report.md` למיפוי המקורי של נקודות ההתאמה בתקנון.

## מבנה הפרויקט

```
schema/          # מקור האמת לשאלון: YAML לכל פרק (schema/source/) -> schema.json מהודר
template/        # תבנית ה-Word עם תגיות docxtpl (build_template.py בונה אותה מהמסמך המקורי)
backend/         # שירות HTTP בפייתון (Flask) שמייצר את המסמך הסופי
frontend/        # אשף PHP גנרי שמריץ שאלון לפי schema.json ומציג טופס דינמי
docs/            # תיעוד רקע וארכיטקטורה
```

## הרצה מקומית (פיתוח/בדיקה)

### 1. התקנת תלויות פייתון

```
pip install flask docxtpl python-docx pyyaml
```

### 2. הרצת שירות ה-HTTP (הבק-אנד)

```powershell
cd backend
$env:BYLAWS_SHARED_SECRET="<סוד-משותף>"; $env:BYLAWS_PORT="8877"; python app.py
```

השירות מאזין על `127.0.0.1` בלבד. אין לחשוף אותו לרשת הציבורית.

### 3. הגדרת הפרונט-אנד

```
cp frontend/config.example.php frontend/config.php
```

לערוך את `frontend/config.php` ולוודא ש-`BYLAWS_SHARED_SECRET` זהה לסוד שהוגדר לשירות הפייתון, ושכתובת `BYLAWS_SERVICE_URL` תואמת לפורט שבו השירות רץ.

### 4. הרצת השרת (לבדיקה מקומית)

```
cd frontend/public
php -S 127.0.0.1:8899
```

לפתוח דפדפן בכתובת `http://127.0.0.1:8899/index.php`.

## פריסה (deployment)

- שירות ה-Python (`backend/app.py`) צריך לרוץ באופן קבוע בשרת (למשל דרך `gunicorn`/`waitress` מאחורי systemd/supervisor), ולהאזין על `127.0.0.1` בלבד.
- קבצי `frontend/` ניתנים לשילוב בכל שרת PHP קיים - יש להעתיק את התיקייה (או להצביע אליה) ולוודא ש-`config.php` מוגדר נכון.
- אין קבצים זמניים בדיסק: המסמך המופק מוחזר ישירות בתגובת ה-HTTP (בזיכרון), הן בצד הפייתון והן בצד ה-PHP - אין צורך בניקוי קבצים.

## עדכון התבנית או השאלון

אם עורך הדין מעדכן את מסמך המקור (`מישל אוחיון - התקנון המודולרי - יוני 2026.docx`), או אם נדרש לשנות/להוסיף שאלות:

1. עדכנו את קובצי המקור המתאימים (`schema/source/*.yaml` לשאלות, `template/build_template.py` לתגיות בתבנית).
2. הריצו מחדש:
   ```
   python schema/build_schema.py
   python template/build_template.py
   ```
3. הריצו את בדיקת הרגרסיה (מוודאת שאין דלף של סוגריים מרובעים או תגיות שלא עובדו):
   ```
   cd backend && python tests/test_generate.py
   ```
