/** The site's version, shown at the foot of the page and in the user guide. Kept equal to package.json. */
export const VERSION = '1.2';

/**
 * What changed in this version, for the "what's new" window that editors and administrators see
 * once after logging in. Written anew with every version.
 */
export const RELEASE_NOTES: { title: string; text: string }[] = [
  {
    title: 'סל מחזור',
    text: 'מופע שמחקת נשמר 30 יום. ב"שינויים אחרונים" יש לשונית "סל מחזור", ובה "שחזור" מחזיר את המופע בדיוק כמו שהיה. כל משתמש רואה שם רק את מה שהוא עצמו מחק, וגם מופע שביקש למחוק ומנהל אישר.',
  },
  {
    title: 'שמירה שנכשלה',
    text: 'אם שמירה ברקע נכשלה, בהודעה יש כפתור "פתיחה מחדש" שפותח שוב את הטופס עם מה שמילאת. התנתקות בזמן "שומר…" ממתינה עד שהשמירה מסתיימת.',
  },
  {
    title: 'חלונות לא נסגרים בטעות',
    text: 'לחיצה מחוץ לחלון או Esc כבר לא סוגרות אותו. סוגרים ב"ביטול" או ב־×, ואם שינית משהו בטופס האתר שואל "לסגור בלי לשמור?".',
  },
  {
    title: 'גרסה חדשה של האתר',
    text: 'אם הועלתה גרסה חדשה בזמן שהאתר פתוח אצלך, תופיע הודעה עם כפתור "רענון". עד הרענון אפשר רק לצפות.',
  },
  {
    title: 'שחזור מגיבוי (מנהל מערכת)',
    text: 'שחזור מגיבוי יומי מחזיר עכשיו גם את הסטטוסים, ומסגרת שמשויכים אליה משתמשים נשארת.',
  },
];
