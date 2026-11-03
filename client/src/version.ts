/** The site's version, exactly as in package.json (major.minor.patch). */
export const VERSION = '1.4.0';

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
    title: 'תאריכים אחידים',
    text: 'כל התאריכים באתר מוצגים באותה צורה, למשל "יום ב׳, 02/11/2026".',
  },
  {
    group: 'ממשק משתמש',
    title: 'שדות תאריך ושעה חדשים',
    text: 'מקלידים 02/11/2026 או בוחרים מלוח שנה (📅). התצוגה כבר לא תלויה בשפת המחשב.',
  },
  {
    group: 'ממשק משתמש',
    title: 'יותר מופעים בכל יום',
    text: 'הפסים בלוח החודשי צרים יותר, כך שנכנסים יותר מופעים לפני "\u200e+N".',
  },
  {
    group: 'ממשק משתמש',
    title: 'סינון קבוע',
    text: 'הכפתור "שמירה כברירת מחדל" בשורת הסינון שומר את הסינון שלך. הסינון יופעל בכל התחברות, מכל מחשב.',
  },
  {
    group: 'ממשק משתמש',
    title: 'הדפסה',
    text: 'הלוח החודשי מודפס תמיד בעמוד אחד. תאריך ההדפסה והשם מופיעים בתחתית העמוד הראשון.',
  },
  {
    group: 'ממשק משתמש',
    title: 'חגים',
    text: 'בחלון "\u200e+N" של יום חג מופיע שם החג, ואפשר ללחוץ עליו.',
  },
  {
    group: 'מערכת',
    title: 'חסימה ממופע של שכבה',
    text: 'מנהל מערכת יכול לקבוע במופע של שכבה חסימת תאריכים למסגרות.',
  },
  {
    group: 'מערכת',
    title: 'מופע כפול',
    text: 'גם בשחזור מסל המחזור נבדק אם קיים מופע זהה, וכשצריך נשלחת בקשה למנהל.',
  },
  {
    group: 'מערכת',
    title: 'שמירה',
    text: 'כשלא ברור אם שמירה עברה, מוצגת הודעה צהובה "ייתכן שהשמירה עברה".',
  },
  {
    group: 'מערכת',
    title: 'פס כתום',
    text: 'מופיע כשאין חיבור ל־SharePoint.',
  },
  {
    group: 'מערכת',
    title: 'בקשות',
    text: 'בקשות חסימה שרק מנהל מערכת יכול להחליט בהן נספרות אצלו במונה "בקשות".',
  },
];
