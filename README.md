# MedSort AI

מערכת AI אוטומטית למילוי טבלת סיכום מסמכים רפואיים לחוות דעת אורתופדית מול ביטוח לאומי.

מבוסס על העבודה של **ד"ר אמיר רובין** - מומחה בכירורגיה אורתופדית.

---

## מה זה עושה

מקבל ערימה של מסמכים רפואיים (PDF, סריקות, צילומי טלפון), מסנן את הרלוונטיים לפגיעה האורתופדית, ומפיק טבלת סיכום ב-Word עם 3 עמודות:

| תאריך | גורם | תוכן |
|-------|------|------|

הטבלה מוכנה לשילוב בחוות הדעת המשפטית.

## ארכיטקטורה

```
medsort/
├── master_prompt.md     ← ה-IP. חוקי הסינון, הכתיבה וה-anti-hallucination
├── main.py              ← Pipeline: dedupe → Claude vision → validation → Word
├── server.py            ← FastAPI + UI inline (drag-drop, Zero-Clutter)
├── requirements.txt
└── README.md

medsort-ui-preview.html  ← Mockup סטטי של ה-UI (לתצוגה ללא הרצה)
```

## עקרונות בטיחות

| עקרון | מימוש |
|-------|--------|
| **אפס המצאות** | חוק עליון בפרומפט: לא מאתר במסמך → לא כותב. כל שורה חייבת source_document + source_page |
| **Validation Pass כפול** | Claude מקבל את הפלט של עצמו + המסמכים שוב, מוודא שכל שורה ניתנת לאיתור. שורות שנכשלו מסומנות `unverified` |
| **זיהוי כפילויות** | MD5 hash לקבצים זהים בייטים-לבייטים + זיהוי סמנטי דרך הפרומפט |
| **זיהוי מסמכים לא קריאים** | מסמכים שלא ניתן לחלץ מהם → רשימה `skipped_documents` עם סיבה |
| **Source citation בטבלה** | כל תא תוכן מציג את שם המסמך + מספר עמוד באותיות אפורות קטנות |
| **Confidence Score** | כל שורה מקבלת ציון 1-5. שורות עם ≤2 מסומנות לביקורת ידנית |
| **Zero Data Retention** | קבצים נשמרים ב-TemporaryDirectory בלבד, נמחקים אוטומטית עם סיום העיבוד |

## התקנה מקומית

```bash
cd medsort
python -m venv .venv
source .venv/bin/activate          # Mac/Linux
# או: .venv\Scripts\activate       # Windows

pip install -r requirements.txt
export ANTHROPIC_API_KEY=sk-ant-...
```

## הפעלה - שתי דרכים

### א. UI בדפדפן

```bash
uvicorn server:app --port 8000
```
פתח `http://localhost:8000`.

### ב. CLI

```bash
python main.py "פגיעה אורתופדית בברכיים מתאונת דרכים 04/2024" doc1.pdf doc2.pdf
```

הפלט: `output.docx` בתיקייה הנוכחית.

## סטטוס הפיתוח

- [x] Master Prompt v1 - מכויל לפי דוגמה אמיתית של ד"ר רובין
- [x] Pipeline מלא עם Claude vision (PDFs + סריקות)
- [x] שכבת בטיחות: deduplication + validation pass + source citation + confidence
- [x] UI מקומי (FastAPI + HTML inline, RTL, פונט David)
- [ ] Few-shot examples מתוך 3-5 חוות דעת היסטוריות (המתנה לקלט)
- [ ] אימות end-to-end על תיק קלט אמיתי (המתנה לקלט)
- [ ] Deployment ל-VPS עם HTTPS

## רישיון

פרטי - לשימוש פנימי של ד"ר אמיר רובין.
