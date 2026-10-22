/** The site's version, exactly as in package.json (major.minor.patch). */
export const VERSION = '1.2.0';

/** A version as users see it: a zero patch is dropped ('1.1.0' -> '1.1'), any other is kept ('1.1.1'). */
export const displayVersion = (version: string) => version.replace(/^(\d+\.\d+)\.0$/, '$1');

/**
 * The version shown in the page footer, the help window and the "what's new" window, and the value
 * the "what's new" window stores once seen (so a choice made under '1.1' still counts for '1.1.0').
 */
export const DISPLAY_VERSION = displayVersion(VERSION);

/** The headings of the "what's new" window, in the order they are shown. */
export const RELEASE_NOTE_GROUPS = ['ממשק משתמש', 'מערכת'] as const;

/**
 * What changed in this version, for the "what's new" window that editors and administrators see
 * once after logging in, shown under the heading of each note's group. Written anew with every version.
 */
export const RELEASE_NOTES: { group: (typeof RELEASE_NOTE_GROUPS)[number]; title: string; text: string }[] = [
  {
    group: 'ממשק משתמש',
    title: 'סל מחזור',
    text: 'מופע שמחקת נשמר 30 יום. ב"שינויים אחרונים" יש לשונית "סל מחזור", ובה "שחזור" מחזיר את המופע בדיוק כמו שהיה. כל משתמש רואה שם רק את מה שהוא עצמו מחק, וגם מופע שביקש למחוק ומנהל אישר.',
  },
  {
    group: 'ממשק משתמש',
    title: 'מה חדש מאז הביקור האחרון',
    text: 'המספר על הכפתור "שינויים אחרונים" סופר רק שינויים של אחרים מאז שפתחת את הרשימה בפעם האחרונה, ורשומות חדשות מסומנות "חדש". החלון עצמו רחב יותר, וכל הסינונים בשורה אחת.',
  },
  {
    group: 'ממשק משתמש',
    title: 'שמות מלאים',
    text: 'במקום שם המשתמש מופיע השם המלא: בפרטי המופע, בחלון הבקשות, בהודעה שהמופע עודכן בינתיים, וב"שינויים אחרונים" ("ישראל ישראלי (אישור בקשה של דנה כהן)"). בסינון "מי ביצע", שינוי שאושר בבקשה מופיע תחת מי שביקש.',
  },
  {
    group: 'ממשק משתמש',
    title: 'חלונות לא נסגרים בטעות',
    text: 'לחיצה מחוץ לחלון או Esc כבר לא סוגרות אותו. סוגרים ב"ביטול" או ב־×, ואם שינית משהו בטופס האתר שואל "לסגור בלי לשמור?".',
  },
  {
    group: 'מערכת',
    title: 'שמירה שנכשלה',
    text: 'אם שמירה ברקע נכשלה, בהודעה יש כפתור "פתיחה מחדש" שפותח שוב את הטופס עם מה שמילאת. התנתקות בזמן "שומר…" ממתינה עד שהשמירה מסתיימת.',
  },
  {
    group: 'מערכת',
    title: 'גרסה חדשה של האתר',
    text: 'אם הועלתה גרסה חדשה בזמן שהאתר פתוח אצלך, תופיע הודעה עם כפתור "רענון". עד הרענון אפשר רק לצפות.',
  },
  {
    group: 'מערכת',
    title: 'גיבוי ושחזור (מנהל מערכת)',
    text: 'ב"הגדרות > ייבוא וגיבוי" רשימת הגיבויים נלקחת מהתיקייה עצמה, ולכל גיבוי מתי נשמר. שחזור מגיבוי יומי מחזיר עכשיו גם את הסטטוסים, ומסגרת שמשויכים אליה משתמשים נשארת. היסטוריית השינויים נשמרת 90 יום (המסך עדיין מציג שבוע).',
  },
];
