/** The site's version, exactly as in package.json (major.minor.patch). */
export const VERSION = '1.2.0';

/** A version as users see it: a zero patch is dropped ('1.1.0' -> '1.1'), any other is kept ('1.1.1'). */
export const displayVersion = (version: string) => version.replace(/^(\d+\.\d+)\.0$/, '$1');

/**
 * The version shown in the page footer, the help window and the "what's new" window, and the value
 * the "what's new" window stores once seen (so a choice made under '1.1' still counts for '1.1.0').
 */
export const DISPLAY_VERSION = displayVersion(VERSION);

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
