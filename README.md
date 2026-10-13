# לוח שנה ארגוני

אתר שמציג לארגון ולתתי־היחידות שלו את כל המופעים – מה היה ומה מתוכנן – בלוח חודשי ובגרף שנתי. הנתונים נשמרים בקובץ אקסל אחד.

- [מדריך למשתמש](docs/user-guide.md)
- [האתר כקבצים בתיקיית SharePoint, ללא שרת](docs/sharepoint.md) – הגרסה לרשת הארגון
- [מדריך התקנה בשרת](docs/install.md)
- [סביבת התנסות חינמית](docs/trial.md) – העלאה ל־Render עם נתוני הדגמה
- [הנחיות לביצוע](הנחיות-לביצוע.md) – התכנון המקורי ושלבי הביצוע

## הרצה במחשב פיתוח

נדרש Node.js 20 ומעלה.

```bash
npm install
npm run build
npm run seed:demo
npm run start:demo
```

האתר עולה ב־`http://localhost:3000` עם נתוני הדגמה. משתמשי ההדגמה והסיסמה שלהם כתובים ב־`scripts/seedDemo.js`.

להרצה מול הקובץ האמיתי (`data/calendar.xlsx`): `npm run create-admin` ואז `npm start`.

## פקודות

| פקודה | מה היא עושה |
|-------|--------------|
| `npm start` | מפעיל את השרת |
| `npm run build` | בונה את האתר לתיקייה `dist` |
| `npm run dev` + `npm run dev:client` | פיתוח: שרת שמתעדכן לבד, ואתר ב־Vite |
| `npm test` | הבדיקות האוטומטיות |
| `npm run load-test` | בדיקת עומס: עורכים רבים ששומרים בו־זמנית |
| `npm run create-admin` | יוצר מנהל מערכת (כשהשרת כבוי) |
| `npm run package` | בונה חבילת התקנה לשרת ללא אינטרנט |

## מבנה

- `server/` – שרת Express. `store/` קורא וכותב את קובץ האקסל, `routes/` הוא ה־API, ו־`auth/` ההתחברות וההרשאות.
- `client/` – האתר (React, TypeScript, FullCalendar).
- `test/` – בדיקות מול השרת.
- `scripts/` – כלי עזר: מנהל ראשון, נתוני הדגמה, בדיקת עומס ואריזה.
