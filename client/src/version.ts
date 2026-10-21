/** The site's version, exactly as in package.json (major.minor.patch). */
export const VERSION = '1.1.0';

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
    title: 'מופע פנימי',
    text: 'בטופס המופע אפשר לסמן "מופע פנימי": הוא מוצג רק למשתמשי המסגרת ושל המסגרות שמתחתיה. אחרים יכולים להציג אותו בסימון "הצגת מופעים פנימיים" בשורת הסינון. במסגרות מהרמה השלישית ומטה, מופע חדש מסומן כפנימי מראש.',
  },
  {
    title: 'סינון: הכל מסומן',
    text: 'בתפריטי הסינון הכל מסומן בהתחלה, ומורידים סימון ממה שלא רוצים לראות. המספר ליד התפריט הוא כמה הוסתרו.',
  },
  {
    title: 'שינויים אחרונים',
    text: 'מוצג השם המלא של מי שביצע כל שינוי, ואפשר לסנן לפי מסגרת או שכבה, לפי סוג הפעולה ולפי מי שביצע.',
  },
  {
    title: 'מחיקה של מופעים רבים (מנהל מערכת)',
    text: 'לשונית "מחיקת מופעים" בהגדרות: מחיקה לפי מסגרת או שכבה, קטגוריה, סטטוס ותאריכים, עם רשימה לבדיקה לפני המחיקה. מסגרת או שכבה אפשר למחוק יחד עם המופעים שלה.',
  },
  {
    title: 'צבע וסמל של המסגרת שלך',
    text: 'עורך יכול לבקש לשנות את הצבע והסמל של המסגרת שלו ב"ניהול מסגרות". הבקשה נשלחת לאישור מנהל מערכת.',
  },
  {
    title: 'משתמשים (מנהל מערכת)',
    text: 'אפשר לשנות שם משתמש ולמחוק משתמשים. השמות מתעדכנים גם בהיסטוריה, ושני משתמשים לא יכולים לקבל אותו שם מלא. משתמש חדש מקבל את הסיסמה הראשונית 12345678, ובכניסה הראשונה בוחר סיסמה אישית.',
  },
];
