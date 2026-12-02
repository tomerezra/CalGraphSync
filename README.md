# CalGraphSync

אתר שמציג לארגון ולתתי־המסגרות שלו את כל המופעים – מה היה ומה מתוכנן – בלוח חודשי ובגרף שנתי.

האתר הוא קובץ סטטי אחד, `sharepoint/calendar.html`, שמעלים לתיקייה ב־SharePoint. אין שרת ואין התקנות: הנתונים נשמרים כקובצי טקסט באותה תיקייה, למשל:

- `calendar-settings.txt` – משתמשים, מסגרות, קטגוריות, שכבות והגדרות האתר.
- `calendar-events-<מזהה מסגרת>.txt` – קובץ לכל מסגרת עליונה, ולכל מסגרת שיש תחתיה מסגרות: המופעים שלה, ושל המסגרות שתחתיה שאין להן מסגרות משלהן.
- `calendar-layers.txt` – המופעים של השכבות.

הרשימה המלאה של הקבצים, ההעלאה וההגדרות ב־SharePoint – ב[מדריך SharePoint](docs/sharepoint.md).

- [מדריך למשתמש](docs/user-guide.md) – עמוד קצר; המדריך המלא נמצא בתוך האתר (הכפתור "?")
- [האתר כקבצים בתיקיית SharePoint, ללא שרת](docs/sharepoint.md)
- [החלטות ומה הלאה](docs/next-steps.md) – ההחלטות שבתוקף, הפריטים הפתוחים ויומן השינויים
- [הנחיות לביצוע](הנחיות-לביצוע.md) – התכנון המקורי ושלבי הביצוע

## הרצה במחשב פיתוח

נדרש Node.js 22.18 ומעלה (הבדיקות מריצות קובצי TypeScript ישירות ב־Node).

```bash
npm install
npm run build:sharepoint
npm run fake-sharepoint
```

`npm run build:sharepoint` בונה את `sharepoint/calendar.html`. `npm run fake-sharepoint` מפעיל ספריית SharePoint מדומה (`scripts/fakeSharePoint.js`) בכתובת `http://127.0.0.1:3300`; הקבצים שהאתר שומר נכתבים לתיקייה `sharepoint-demo`.

## פקודות

| פקודה | מה היא עושה |
|-------|--------------|
| `npm install` | מתקין את הכלים לפיתוח ולבנייה |
| `npm run build:sharepoint` | בונה את האתר לקובץ אחד, `sharepoint/calendar.html`, להעלאה ל־SharePoint |
| `npm run fake-sharepoint` | ספריית SharePoint מדומה במחשב, לניסיון האתר בלי הרשת של הארגון |
| `npm test` | הבדיקות האוטומטיות |
| `npm run typecheck:tests` | בדיקת טיפוסים של קובצי הבדיקות (`test/tsconfig.json`) |

## מבנה

- `client/` – האתר (React, TypeScript, FullCalendar). `client/src/files/` – השמירה בקבצים שבתיקיית SharePoint.
- `test/` – הבדיקות.
- `scripts/` – כלי עזר: בניית הקובץ ל־SharePoint, ספריית SharePoint מדומה, וגם הכלים של גרסת השרת.
- `sharepoint/` – הקבצים שנבנו, להעלאה.

## גרסת השרת (מוקפאת)

גרסה קודמת של האתר רצה על שרת Express, והנתונים שלה נשמרים בקובץ אקסל אחד (`data/calendar.xlsx`). היא נשמרת לעתיד ולא מפותחת עוד; יכולות חדשות נבנות רק בגרסת SharePoint, ונרשמות ב"Server version gaps" ב־[docs/next-steps.md](docs/next-steps.md).

- [מדריך התקנה בשרת](docs/install.md)
- [סביבת התנסות חינמית](docs/trial.md) – העלאה ל־Render עם נתוני הדגמה

הרצה עם נתוני הדגמה: `npm run build`, `npm run seed:demo`, `npm run start:demo` – האתר עולה ב־`http://localhost:3000`, ומשתמשי ההדגמה והסיסמה שלהם כתובים ב־`scripts/seedDemo.js`. הרצה מול הקובץ האמיתי: `npm run create-admin` ואז `npm start`.

| פקודה | מה היא עושה |
|-------|--------------|
| `npm start` | מפעיל את השרת |
| `npm run build` | בונה את האתר לתיקייה `dist` |
| `npm run dev` + `npm run dev:client` | פיתוח: שרת שמתעדכן לבד, ואתר ב־Vite |
| `npm run load-test` | בדיקת עומס: עורכים רבים ששומרים בו־זמנית |
| `npm run create-admin` | יוצר מנהל מערכת (כשהשרת כבוי) |
| `npm run package` | בונה חבילת התקנה לשרת ללא אינטרנט |

`server/` – שרת Express. `store/` קורא וכותב את קובץ האקסל, `routes/` הוא ה־API, ו־`auth/` ההתחברות וההרשאות.
