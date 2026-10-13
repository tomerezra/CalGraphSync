// Single source of truth for the workbook layout: sheet names, column headers
// (as they appear in the Excel file) and the field names used in code.

export const STATUSES = ['מתוכנן', 'מאושר', 'בוצע', 'בוטל'];
export const ROLES = ['עורך יחידה', 'מנהל מערכת'];

const col = (key, header, type = 'text', width = 18) => ({ key, header, type, width });

/** Unless chosen otherwise, an event of several days is drawn in the yearly graph and a one-day event is not. */
export const defaultShowInGraph = (event) => event.startDate !== event.endDate;

export const SHEETS = {
  events: {
    name: 'מופעים',
    // Large sheets are not copied for every change. Their rows are read-only in memory:
    // to change a row, put a new object in its place.
    large: true,
    columns: [
      col('id', 'מזהה', 'text', 14),
      col('title', 'כותרת', 'text', 32),
      col('startDate', 'תאריך התחלה', 'date', 14),
      col('endDate', 'תאריך סיום', 'date', 14),
      col('startTime', 'שעת התחלה', 'text', 12),
      col('endTime', 'שעת סיום', 'text', 12),
      col('unitId', 'מזהה יחידה', 'text', 14),
      col('categoryId', 'קטגוריה', 'text', 14),
      col('location', 'מיקום', 'text', 20),
      col('description', 'תיאור', 'text', 40),
      col('status', 'סטטוס', 'text', 12),
      // `whenBlank` fills the value for rows where the cell is empty or the column does not exist yet
      // (a workbook from before the column was added, or a row typed straight into Excel).
      { ...col('showInGraph', 'הצגה בגרף', 'bool', 12), whenBlank: defaultShowInGraph },
      // Ids of the units (comma-separated) whose editors cannot add events while this one lasts.
      { ...col('blockedUnits', 'יחידות חסומות', 'text', 24), whenBlank: () => '' },
      col('createdBy', 'נוצר ע״י'),
      col('createdAt', 'נוצר בתאריך', 'text', 24),
      col('updatedBy', 'עודכן ע״י'),
      col('updatedAt', 'עודכן בתאריך', 'text', 24),
      col('version', 'גרסה', 'number', 8),
    ],
  },
  units: {
    name: 'יחידות',
    columns: [
      col('id', 'מזהה', 'text', 14),
      col('name', 'שם', 'text', 28),
      col('parentId', 'מזהה יחידת אב', 'text', 16),
      col('color', 'צבע', 'text', 10),
      col('order', 'סדר תצוגה', 'number', 12),
    ],
  },
  categories: {
    name: 'קטגוריות',
    columns: [
      col('id', 'מזהה', 'text', 14),
      col('name', 'שם', 'text', 24),
      col('color', 'צבע', 'text', 10),
      // In the monthly calendar, show an event of this category only on its first and last day.
      { ...col('edgesOnly', 'רק תחילה וסיום', 'bool', 16), whenBlank: () => false },
    ],
  },
  // Site-wide settings, one per row. Absent from workbooks made before settings existed.
  settings: {
    name: 'הגדרות',
    optional: true,
    columns: [col('key', 'מפתח', 'text', 20), col('value', 'ערך', 'text', 20)],
  },
  users: {
    name: 'משתמשים',
    columns: [
      col('id', 'מזהה', 'text', 14),
      col('username', 'שם משתמש'),
      col('fullName', 'שם מלא', 'text', 24),
      col('passwordHash', 'סיסמה מגובבת', 'text', 64),
      col('role', 'תפקיד', 'text', 14),
      col('unitId', 'מזהה יחידה', 'text', 14),
      col('active', 'פעיל', 'bool', 8),
    ],
  },
  audit: {
    name: 'יומן שינויים',
    large: true,
    columns: [
      col('time', 'זמן', 'text', 24),
      col('user', 'משתמש'),
      col('action', 'פעולה', 'text', 10),
      col('eventId', 'מזהה מופע', 'text', 14),
      col('before', 'ערך קודם', 'text', 60),
      col('after', 'ערך חדש', 'text', 60),
    ],
  },
};

// Written into a newly created workbook so the site is usable out of the box.
export const SEED = {
  events: [],
  units: [{ id: 'U-ROOT', name: 'הארגון', parentId: '', color: '#1f6feb', order: 1 }],
  categories: [
    { id: 'C-EVENT', name: 'אירוע', color: '#1f6feb', edgesOnly: false },
    { id: 'C-TRAINING', name: 'הכשרה', color: '#2da44e', edgesOnly: true },
    { id: 'C-MEETING', name: 'ישיבה', color: '#bf8700', edgesOnly: false },
  ],
  settings: [],
  users: [],
  audit: [],
};
