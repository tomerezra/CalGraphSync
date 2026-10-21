// Single source of truth for the workbook layout: sheet names, column headers
// (as they appear in the Excel file) and the field names used in code.

// The statuses a new installation starts with. An administrator can change the list.
export const DEFAULT_STATUSES = [
  { id: 'S-PLANNED', name: 'מתוכנן', strike: false, order: 1 },
  { id: 'S-APPROVED', name: 'מאושר', strike: false, order: 2 },
  { id: 'S-DONE', name: 'בוצע', strike: false, order: 3 },
  { id: 'S-CANCELLED', name: 'בוטל', strike: true, order: 4 },
];

/** The statuses in display order; the first is the one a new event gets. */
export const statusesOf = (tables) =>
  [...(tables.statuses?.length ? tables.statuses : DEFAULT_STATUSES)].sort((a, b) => (a.order ?? 0) - (b.order ?? 0));
export const ROLES = ['עורך מסגרת', 'מנהל מערכת'];

// The kinds of layer. A holidays layer holds days that colour the calendar (holidays, memorial
// days); an events layer holds the events of a body outside the organisation.
export const HOLIDAYS = 'חגים';
export const LAYER_EVENTS = 'מופעים';
export const LAYER_KINDS = [HOLIDAYS, LAYER_EVENTS];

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
      col('unitId', 'מזהה מסגרת', 'text', 14),
      // An event of a layer belongs to the layer instead of a unit (its unit id is then empty).
      { ...col('layerId', 'מזהה שכבה', 'text', 14), whenBlank: () => '' },
      col('categoryId', 'קטגוריה', 'text', 14),
      col('location', 'מיקום', 'text', 20),
      col('description', 'תיאור', 'text', 40),
      col('status', 'סטטוס', 'text', 12),
      // `whenBlank` fills the value for rows where the cell is empty or the column does not exist yet
      // (a workbook from before the column was added, or a row typed straight into Excel).
      { ...col('showInGraph', 'הצגה בגרף', 'bool', 12), whenBlank: defaultShowInGraph },
      // Ids of the units (comma-separated) whose editors cannot add events while this one lasts.
      { ...col('blockedUnits', 'מסגרות חסומות', 'text', 24), whenBlank: () => '' },
      // Locked by an administrator: anyone else can only ask for a change (see the requests sheet).
      { ...col('locked', 'נעול', 'bool', 8), whenBlank: () => false },
      // Internal: shown by default only to the users of its unit and the units beneath; anyone
      // else sees it when choosing to in the filters.
      { ...col('internal', 'פנימי', 'bool', 8), whenBlank: () => false },
      col('createdBy', 'נוצר ע״י'),
      col('createdAt', 'נוצר בתאריך', 'text', 24),
      col('updatedBy', 'עודכן ע״י'),
      col('updatedAt', 'עודכן בתאריך', 'text', 24),
      col('version', 'גרסה', 'number', 8),
    ],
  },
  units: {
    name: 'מסגרות',
    columns: [
      col('id', 'מזהה', 'text', 14),
      col('name', 'שם', 'text', 28),
      col('parentId', 'מזהה מסגרת אב', 'text', 16),
      col('color', 'צבע', 'text', 10),
      col('order', 'סדר תצוגה', 'number', 12),
      // A small picture shown next to the unit's colour, kept as a data: address.
      { ...col('icon', 'סמל', 'text', 12), whenBlank: () => '' },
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
      // In the monthly calendar, a day with an event of this category is tinted in its colour.
      { ...col('colorsDay', 'צובע את היום', 'bool', 14), whenBlank: () => false },
    ],
  },
  // The statuses an event can have. Absent from workbooks made before the list could be edited.
  statuses: {
    name: 'סטטוסים',
    optional: true,
    columns: [
      col('id', 'מזהה', 'text', 14),
      col('name', 'שם', 'text', 20),
      // Events with this status are shown struck through (a cancelled event, for example).
      col('strike', 'קו חוצה', 'bool', 10),
      col('order', 'סדר תצוגה', 'number', 12),
    ],
  },
  // Layers: sets of events that are not the organisation's own - holidays, outside bodies. Absent
  // from workbooks made before layers existed.
  layers: {
    name: 'שכבות',
    optional: true,
    columns: [
      col('id', 'מזהה', 'text', 14),
      col('name', 'שם', 'text', 24),
      col('color', 'צבע', 'text', 10),
      col('kind', 'סוג', 'text', 10),
      // Ids of the users (comma-separated) who may edit the layer's events, besides administrators.
      col('editors', 'עורכים', 'text', 30),
      col('order', 'סדר תצוגה', 'number', 12),
    ],
  },
  // Requests waiting for a decision, or decided lately: to change or delete a locked event, an
  // editor's changes to the units beneath their own, and adding or moving an event into blocked dates.
  // Absent from workbooks made before events could be locked.
  requests: {
    name: 'בקשות',
    optional: true,
    columns: [
      col('id', 'מזהה', 'text', 14),
      // What the request is about: an event, or a unit (an editor's change to the units beneath them).
      col('subject', 'נושא', 'text', 10),
      // The event or unit; for a new unit, the id it will get.
      col('targetId', 'מזהה פריט', 'text', 14),
      col('action', 'פעולה', 'text', 10),
      // The requested values, and the values they replace, as JSON.
      col('changes', 'שינויים', 'text', 50),
      col('before', 'ערכים קודמים', 'text', 50),
      col('baseVersion', 'גרסת המופע', 'number', 10),
      col('note', 'הסבר', 'text', 30),
      col('user', 'משתמש'),
      col('userName', 'שם המבקש', 'text', 20),
      col('time', 'זמן', 'text', 24),
      col('status', 'מצב', 'text', 10),
      col('decidedBy', 'הוחלט ע״י'),
      col('decidedAt', 'הוחלט בתאריך', 'text', 24),
      col('reason', 'סיבה', 'text', 30),
      // A request to add (or move) an event in blocked dates: the unit whose editors decide on it
      // ("" when the blocks come from several units: then an administrator decides), and what blocks.
      { ...col('toUnit', 'מסגרת מחליטה', 'text', 14), whenBlank: () => '' },
      { ...col('blockedBy', 'חסום בגלל', 'text', 30), whenBlank: () => '' },
      { ...col('blockers', 'מופעים חוסמים', 'text', 20), whenBlank: () => '' },
      col('title', 'כותרת', 'text', 30),
      col('unitId', 'מזהה מסגרת', 'text', 14),
      col('layerId', 'מזהה שכבה', 'text', 14),
      col('startDate', 'תאריך התחלה', 'text', 12),
      col('endDate', 'תאריך סיום', 'text', 12),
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
      { ...col('role', 'תפקיד', 'text', 14), renamed: { 'עורך יחידה': 'עורך מסגרת' } },
      col('unitId', 'מזהה מסגרת', 'text', 14),
      col('active', 'פעיל', 'bool', 8),
      // Still on the initial password: must choose one before doing anything else.
      { ...col('mustChangePassword', 'נדרשת החלפת סיסמה', 'bool', 10), whenBlank: () => false },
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
      // The full name at the time, so it stays even after the user is deleted. Last, so workbooks
      // from before it read as they did.
      { ...col('userName', 'שם מלא', 'text', 24), whenBlank: () => '' },
    ],
  },
};

// Written into a newly created workbook so the site is usable out of the box.
export const SEED = {
  events: [],
  units: [{ id: 'U-ROOT', name: 'הארגון', parentId: '', color: '#1f6feb', order: 1, icon: '' }],
  categories: [
    { id: 'C-EVENT', name: 'אירוע', color: '#1f6feb', edgesOnly: false, colorsDay: false },
    { id: 'C-TRAINING', name: 'הכשרה', color: '#2da44e', edgesOnly: true, colorsDay: false },
    { id: 'C-MEETING', name: 'ישיבה', color: '#bf8700', edgesOnly: false, colorsDay: false },
    { id: 'C-HOLIDAY', name: 'חג/מועד', color: '#d4a72c', edgesOnly: false, colorsDay: true },
  ],
  statuses: DEFAULT_STATUSES,
  layers: [],
  requests: [],
  settings: [],
  users: [],
  audit: [],
};
