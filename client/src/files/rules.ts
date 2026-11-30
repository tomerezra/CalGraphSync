// The rules the server enforces in the hosted version, here applied in the browser: what a valid
// event, user, unit and category are, and who may change what.
import { type CalendarEvent, type Change, type EventLink, HOLIDAYS, type Layer, LAYER_EVENTS, type Status, type Unit } from '../types.ts';
import type { Data, StoredUser } from './database.ts';
import { byId } from '../helpers.ts';
import { DELETED_LAYER, DELETED_UNIT, ownerLabel } from '../orphans.ts';
import { applyColors, chooseColor, type ColorOwner, isTopUnit } from '../palette.ts';
import { validChoices } from '../unitColors.ts';
import { NEW_EVENT_LABEL } from '../units.ts';
import { linksOf, linksProblem, sameLinks } from '../links.ts';
import { CATEGORY_NOT_ALLOWED, categoryAllowed, categoryNeedsCheck } from '../categoryScope.ts';

export class ApiError extends Error {
  status: number;

  constructor(status: number, message: string) {
    super(message);
    this.status = status;
  }
}

/**
 * Why a save is reported as neither done nor failed: it was (or may have been) written, but could
 * not be made sure of (see Database.save). Shown in amber, not red (`errorClass` in api.ts).
 */
export const UNKNOWN_OUTCOME = 'ייתכן שהשמירה עברה. כדאי לרענן ולבדוק בלוח לפני ששומרים שוב.';

/** Part of OVERWRITTEN's text that marks it, for `errorClass` (amber too). */
export const OVERWRITTEN_MARK = 'נדרס בשמירה של מישהו אחר ולא ניתן היה להחזיר אותו.';
/**
 * A confirmed event change that someone else's save later replaced, and that could not be made
 * again (see the lost-save watch in Database). Shown in amber, until closed.
 */
export const OVERWRITTEN = (title: string) => `השינוי שלך במופע "${title}" ${OVERWRITTEN_MARK} כדאי לפתוח את המופע ולבדוק.`;
/** The same, for a colour chosen for a unit (see saveUnitColor). */
export const OVERWRITTEN_COLOR = (name: string) => `הצבע שבחרת למסגרת "${name}" ${OVERWRITTEN_MARK} כדאי לבדוק את הצבע שלה.`;

/**
 * Whose events an events file holds, in words that follow "של": the names of the units in it (see
 * namesOfFile in dataFiles.ts: the unit it is named for first), or null for the layers file.
 * None (a file named for a מסגרת deleted since): "מסגרת שנמחקה". One unit: "מסגרת X"; two or
 * three: "מסגרת X, מסגרת A ומסגרת B" (a plain list of names reads badly after "המסגרות", as most
 * names start with ה); more: "מסגרת X ושל N מסגרות שמתחתיה".
 */
export function filePhrase(names: string[] | null) {
  if (names === null) return 'השכבות';
  // A file named for a מסגרת deleted since (see namesOfFile).
  if (!names.length) return DELETED_UNIT;
  const [top, ...rest] = names;
  if (!rest.length) return `מסגרת ${top}`;
  if (names.length <= 3) return `${names.slice(0, -1).map((name) => `מסגרת ${name}`).join(', ')} ומסגרת ${names[names.length - 1]}`;
  return `מסגרת ${top} ושל ${rest.length} מסגרות שמתחתיה`;
}

/**
 * A damaged events file (see Database.loadFiles), told by the units in it (see filePhrase) - `null`
 * for the layers file. The notice shown to everyone while it cannot be read.
 */
export const DAMAGED_NOTICE = (names: string[] | null) =>
  `לא ניתן היה לקרוא את המופעים של ${filePhrase(names)}. יש לפנות למנהל המערכת.`;
/** A save that would write into a damaged events file (see DAMAGED_NOTICE), refused. */
export const DAMAGED_SAVE = (unitName: string | null) =>
  unitName === null
    ? 'לא ניתן לשמור כרגע מופעים בשכבות כי קובץ המופעים שלהן פגום. יש לפנות למנהל המערכת.'
    : `לא ניתן לשמור כרגע מופעים במסגרת ${unitName} כי קובץ המופעים שלה פגום. יש לפנות למנהל המערכת.`;
/** A save refused because it would write into a damaged events file (DAMAGED_SAVE) - not an edit conflict. */
export class DamagedSaveError extends ApiError {
  constructor(unitName: string | null) {
    super(409, DAMAGED_SAVE(unitName));
  }
}

/** A save that would write into a damaged calendar-spaces.txt (the stays of "תעסוקה"), refused. */
export const SPACES_DAMAGED_SAVE = 'לא ניתן לשמור כרגע שינויים בתעסוקה כי קובץ השיבוצים פגום. יש לפנות למנהל המערכת.';
/** A save refused because calendar-spaces.txt is damaged (SPACES_DAMAGED_SAVE) - not an edit conflict. */
export class SpacesDamagedError extends DamagedSaveError {
  constructor() {
    super(null);
    this.message = SPACES_DAMAGED_SAVE;
  }
}
/** Added to the label of a safety copy kept while calendar-spaces.txt is damaged: the copy lacks the stays. */
export const PARTIAL_SPACES_COPY = ' (חלקי: בלי השיבוצים של התעסוקה)';

/**
 * Whether a refused change to an existing event means someone else changed it meanwhile (a stale
 * version), rather than a duplicate or a damaged events file, which are 409 too.
 */
export const isEditConflict = (error: unknown) =>
  error instanceof ApiError && error.status === 409 && !(error instanceof DuplicateError) && !(error instanceof DamagedSaveError);

/** An administrator's change that must touch every events file (or the units tree), refused while one is damaged. */
export const DAMAGED_ACTION = 'לא ניתן לבצע את הפעולה כרגע כי קובץ מופעים פגום. יש לתקן אותו קודם (ייבוא וגיבוי).';
/**
 * The same refusal for an editor (SharePoint version; see Database.requireIntact): only an
 * administrator can repair the file, and an editor has no "ייבוא וגיבוי" tab.
 */
export const DAMAGED_ACTION_EDITOR = 'לא ניתן לבצע את הפעולה כרגע כי קובץ מופעים פגום. יש לפנות למנהל המערכת.';
/**
 * What the restore confirmation adds about events files (see Database.restore): `restored` - damaged
 * files the backup holds, written from it; `skipped` - damaged files it lacks (Backup.partial), left
 * as they are; `kept` - files it lacks that read fine now, which keep their events. Each by the units
 * in it (see filePhrase), null for the layers file. "" when there are none.
 */
export function restoreDamagedNote(restored: (string[] | null)[], skipped: (string[] | null)[], kept: (string[] | null)[] = []) {
  const keptNote = kept.map((names) => {
    const theirs = names === null || names.length > 1 ? 'שלהן' : 'שלה';
    return `המופעים של ${filePhrase(names)} יישארו כמו שהם עכשיו, כי הגיבוי הזה נשמר בלי המופעים ${theirs}.`;
  });
  return [damagedNote(restored, skipped), ...keptNote].filter(Boolean).join(' ');
}

function damagedNote(restored: (string[] | null)[], skipped: (string[] | null)[]) {
  const of = filePhrase;
  if (restored.length && skipped.length) {
    return [
      ...restored.map((unit) => `קובץ המופעים הפגום של ${of(unit)} ישוחזר מהגיבוי.`),
      ...skipped.map((unit) => `קובץ המופעים הפגום של ${of(unit)} לא ישוחזר, כי הגיבוי הזה נשמר בלי המופעים שלו.`),
    ].join(' ');
  }
  if (restored.length === 1) return 'גם קובץ המופעים הפגום ישוחזר מהגיבוי.';
  if (restored.length > 1) return 'גם קובצי המופעים הפגומים ישוחזרו מהגיבוי.';
  if (skipped.length === 1) return 'קובץ המופעים הפגום לא ישוחזר, כי הגיבוי הזה נשמר בלי המופעים שלו.';
  if (skipped.length > 1) return 'קובצי המופעים הפגומים לא ישוחזרו, כי הגיבוי הזה נשמר בלי המופעים שלהם.';
  return '';
}

/**
 * Restoring one damaged events file only from a backup (see Database.repairFile). Each takes the
 * units in the file (see filePhrase), null for the layers file.
 */
const repairOf = filePhrase;
/** The action's title, for the administrator, shown while the file is damaged. */
export const REPAIR_TITLE = (unitName: string[] | null) => `שחזור המופעים של ${repairOf(unitName)} בלבד מגיבוי`;
/** The chosen backup has no events for the file (or none that can come back): nothing to restore. */
export const REPAIR_EMPTY = (unitName: string[] | null) => `אין בגיבוי הזה מופעים של ${repairOf(unitName)}`;
/** The chosen backup was kept while the file was damaged (Backup.partial): it lacks its events. */
export const REPAIR_PARTIAL = (unitName: string[] | null) =>
  `הגיבוי הזה נשמר בלי המופעים של ${repairOf(unitName)}, ואי אפשר לשחזר אותם ממנו.`;
/** The file reads fine again (repaired meanwhile): nothing to restore. */
export const REPAIR_NOT_DAMAGED = 'קובץ המופעים הזה כבר אינו פגום, ואין צורך לשחזר אותו.';
/**
 * The confirmation in parts, shown as a short list: the question, what stays as it is, and what
 * does not come back (`count` events).
 */
export function repairConfirmParts(unitName: string[] | null, count: number) {
  const whose = filePhrase(unitName);
  const events = count === 1 ? 'מופע אחד' : `${count} מופעים`;
  const deleted = unitName === null ? 'שכבות' : 'מסגרות';
  return {
    question: `לשחזר מהגיבוי הזה את המופעים של ${whose} (${events})?`,
    kept: 'רק הם ייכתבו מחדש, וכל שאר הנתונים יישארו כמו שהם עכשיו.',
    notBack: ['שינויים בהם שנעשו אחרי הגיבוי', `מופעים של ${deleted} שנמחקו מאז`, `יומן השינויים, הבקשות וסל המחזור של ${whose}`],
  };
}
/** The confirmation as one sentence: what comes back (`count` events) and what does not. */
export function REPAIR_CONFIRM(unitName: string[] | null, count: number) {
  const { question, kept, notBack: [later, deleted, own] } = repairConfirmParts(unitName, count);
  return `${question} ${kept} לא יחזרו: ${later}, ${deleted}, ו${own}.`;
}
/** Said once the file is restored. */
export const REPAIR_DONE = (unitName: string[] | null, count: number) =>
  `המופעים של ${repairOf(unitName)} שוחזרו מהגיבוי (${count === 1 ? 'מופע אחד' : `${count} מופעים`}). המצב שלפני השחזור נשמר ברשימה.`;

/** Added to the label of a safety copy kept while an events file is damaged: the copy lacks its events. */
export const PARTIAL_COPY = (files: (string[] | null)[]) =>
  ` (חלקי: בלי ${files.map((names) => `המופעים של ${filePhrase(names)}`).join(' ובלי ')})`;

/** "בדיקת תקינות" (see health.ts) when nothing looks wrong. */
export const NO_PROBLEMS = 'לא נמצאו בעיות';
/** "בדיקת תקינות" without a listing of the folder (no REST): unused files could not be looked for. */
export const UNUSED_NOT_CHECKED =
  'בדיקת קבצים שאינם בשימוש לא בוצעה: בחיבור הזה ל-SharePoint אי אפשר לקבל את רשימת הקבצים שבתיקייה.';

// The statuses a new installation starts with. An administrator can change the list.
export const DEFAULT_STATUSES: Status[] = [
  { id: 'S-PLANNED', name: 'מתוכנן', strike: false, order: 1 },
  { id: 'S-APPROVED', name: 'מאושר', strike: false, order: 2 },
  { id: 'S-DONE', name: 'בוצע', strike: false, order: 3 },
  { id: 'S-CANCELLED', name: 'בוטל', strike: true, order: 4 },
];

/** The statuses in display order; the first is the one a new event gets. */
export const statusesOf = (data: { statuses?: Status[] }) =>
  [...(data.statuses?.length ? data.statuses : DEFAULT_STATUSES)].sort((a, b) => (a.order ?? 0) - (b.order ?? 0));
export const EDITOR = 'עורך מסגרת';
export const ADMIN = 'מנהל מערכת';
export const MIN_PASSWORD_LENGTH = 8;

/** The fields of an event a user fills in, with their names as shown to users (and in the change log). */
export const FIELD_LABELS: Record<string, string> = {
  title: 'כותרת',
  startDate: 'תאריך התחלה',
  endDate: 'תאריך סיום',
  startTime: 'שעת התחלה',
  endTime: 'שעת סיום',
  unitId: 'מזהה מסגרת',
  layerId: 'מזהה שכבה',
  categoryId: 'קטגוריה',
  location: 'מיקום',
  description: 'תיאור',
  status: 'סטטוס',
  showInGraph: 'הצגה בגרף',
  blockedUnits: 'מסגרות חסומות',
  locked: 'נעול',
  internal: 'פנימי',
  showInOccupancy: 'הצגה בתעסוקה',
  links: 'קישורים',
};
/**
 * The names of the changed fields in the change log ("שונו: ..."): as FIELD_LABELS (entries saved
 * earlier hold them, so they stay as they are), but the מסגרת and the layer
 * by plain name. Entries saved earlier say "מזהה מסגרת" / "מזהה שכבה"; see changedLabels. Who the
 * event is shown to ("פנימי" and the parent level, see audience.ts) is one field, "למי מוצג"
 * (entries saved earlier say "פנימי").
 */
export const CHANGE_LABELS: Record<string, string> = { ...FIELD_LABELS, unitId: 'מסגרת', layerId: 'שכבה', internal: 'למי מוצג' };
export const TEXT_FIELDS = Object.keys(FIELD_LABELS).filter((key) => !['showInGraph', 'blockedUnits', 'locked', 'internal', 'links', 'showInOccupancy'].includes(key));

export const LOCKED_MESSAGE = 'המופע נעול על ידי מנהל מערכת. לשינוי נדרש אישור מנהל מערכת.';

/** Only an administrator changes or deletes a locked event; anyone else sends a request instead. */
export function assertNotLocked(user: StoredUser, event: Pick<CalendarEvent, 'locked'>) {
  if (event.locked && user.role !== ADMIN) throw new ApiError(403, LOCKED_MESSAGE);
}

const DATE = /^\d{4}-\d{2}-\d{2}$/;
const TIME = /^([01]\d|2[0-3]):[0-5]\d$/;
const COLOR = /^#[0-9a-f]{6}$/i;
const USERNAME = /^[a-zA-Z0-9._-]{3,32}$/;
const ICON = /^data:image\/(png|jpeg|webp);base64,[A-Za-z0-9+/=]+$/;
const MAX_ICON_LENGTH = 30000;

const fail = (message: string): never => {
  throw new ApiError(400, message);
};

/**
 * A new id: 128 random bits, so that two browsers never choose the same one. Where the page is not
 * on https (randomUUID needs a secure page), the same randomness from getRandomValues.
 */
export function newId(prefix: string) {
  if (typeof crypto.randomUUID === 'function') {
    try {
      return `${prefix}-${crypto.randomUUID()}`;
    } catch {
      // Not allowed on this page: fall through.
    }
  }
  const bytes = crypto.getRandomValues(new Uint8Array(16));
  return `${prefix}-${Array.from(bytes, (byte) => byte.toString(16).padStart(2, '0')).join('')}`;
}

// Events saved before `internal` existed have none: absent and false are the same. Likewise links:
// absent and none are the same, and two lists are compared link by link.
// A place of the list (`locationId`): absent and "" are the same (a place typed in, or none).
// So for the parent level (`audience`): absent and "" are the same (none).
export const differs = (key: string, a: unknown, b: unknown) =>
  key === 'internal' || key === 'showInOccupancy' ? !!a !== !!b
    : key === 'links' ? !sameLinks(a as EventLink[] | undefined, b as EventLink[] | undefined)
      : key === 'locationId' || key === 'audience' ? (a ?? '') !== (b ?? '')
        : a !== b;

/**
 * The links sent with an event (see links.ts), trimmed, with empty rows (no name, no address) left
 * out; checked on saving (validateEvent).
 */
export function pickLinks(value: unknown): EventLink[] {
  if (!Array.isArray(value)) fail('רשימת הקישורים אינה תקינה');
  return (value as any[])
    .map((link) => ({ url: String(link?.url ?? '').trim(), name: String(link?.name ?? '').trim() }))
    .filter((link) => link.url || link.name);
}

/** Unless chosen otherwise, an event of several days is in the yearly graph and a one-day event is not. */
export const defaultShowInGraph = (event: { startDate: string; endDate: string }) => event.startDate !== event.endDate;

function isRealDate(value: string) {
  if (!DATE.test(value)) return false;
  const [y, m, d] = value.split('-').map(Number);
  const date = new Date(Date.UTC(y, m - 1, d));
  return date.getUTCMonth() === m - 1 && date.getUTCDate() === d;
}

/** The given unit ids together with every unit beneath them. */
export function withDescendants(units: Unit[], ids: string[]) {
  const selected = new Set(ids);
  let grew = true;
  while (grew) {
    grew = false;
    for (const unit of units) {
      if (selected.has(unit.parentId) && !selected.has(unit.id)) {
        selected.add(unit.id);
        grew = true;
      }
    }
  }
  return selected;
}

export const LAYER_KINDS: string[] = [HOLIDAYS, LAYER_EVENTS];

const layerOf = (data: Data, event: { layerId?: string }) =>
  event.layerId ? data.layers.find((layer) => layer.id === event.layerId) : undefined;

/** Whether the event belongs to a holidays layer (whose days never block). */
export const inHolidaysLayer = (data: Data, event: { layerId?: string }) => layerOf(data, event)?.kind === HOLIDAYS;

/** Whether the event belongs to an events layer (whose block only an administrator sets). */
export const inEventsLayer = (data: Data, event: { layerId?: string }) => layerOf(data, event)?.kind === LAYER_EVENTS;

/**
 * Brings an event of a layer into shape: it has no unit and is never internal, and a day of a
 * holidays layer is only a name and dates - no category, status, block or place in the graph's
 * rows. An event of an events layer may block units (set by an administrator, see
 * resolveBlockedUnits).
 */
export function shapeForLayer<T extends Partial<CalendarEvent>>(event: T, data: Data): T {
  const layer = layerOf(data, event);
  if (!layer) return event;
  event.unitId = '';
  event.internal = false;
  // Nor shown to a unit above: a layer's event is everyone's.
  delete event.audience;
  if (layer.kind === HOLIDAYS) {
    Object.assign(event, { categoryId: '', status: '', showInGraph: false, startTime: '', endTime: '', blockedUnits: '', links: [] });
    // Nor is it booked at a place of the list.
    delete event.locationId;
  }
  return event;
}

/** Whether the user may edit the events of a layer: administrators, and the users chosen for it. */
export function canEditLayer(user: StoredUser, layer: Layer | undefined) {
  return user.role === ADMIN || String(layer?.editors ?? '').split(',').includes(user.id);
}

/** An event of a layer is edited by the layer's editors; any other event by its unit's editors. */
export function assertCanEditEvent(user: StoredUser, data: Data, event: Pick<CalendarEvent, 'unitId' | 'layerId'>) {
  if (!event.layerId) return assertCanEditUnit(user, data.units, event.unitId);
  if (!canEditLayer(user, layerOf(data, event))) throw new ApiError(403, 'אין לך הרשאה לערוך מופעים של שכבה זו');
}

export function validateLayer(layer: Layer, data: Data) {
  validateNameAndColor(layer, data.layers);
  if (!LAYER_KINDS.includes(layer.kind)) fail('סוג השכבה אינו תקין');
  if (!Number.isFinite(layer.order)) fail('סדר התצוגה חייב להיות מספר');
  validateIcon(layer.icon);
}

export function validateEvent(event: Pick<CalendarEvent, keyof typeof FIELD_LABELS & keyof CalendarEvent>, data: Data) {
  if (!event.title) fail('חובה למלא כותרת');
  if (event.links !== undefined) {
    const problem = Array.isArray(event.links) ? linksProblem(linksOf(event)) : 'רשימת הקישורים אינה תקינה';
    if (problem) fail(problem);
  }
  if (!isRealDate(event.startDate)) fail('תאריך התחלה אינו תקין');
  if (!isRealDate(event.endDate)) fail('תאריך סיום אינו תקין');
  if (event.endDate < event.startDate) fail('תאריך הסיום לפני תאריך ההתחלה');
  for (const time of [event.startTime, event.endTime]) {
    if (time && !TIME.test(time)) fail('שעה אינה תקינה (נדרש HH:MM)');
  }
  if (event.endTime && !event.startTime) fail('שעת סיום דורשת שעת התחלה');
  if (event.startDate === event.endDate && event.startTime && event.endTime && event.endTime < event.startTime) {
    fail('שעת הסיום לפני שעת ההתחלה');
  }
  if (event.layerId) {
    const layer = layerOf(data, event);
    if (!layer) fail('השכבה אינה קיימת');
    if (layer!.kind === HOLIDAYS) return;
  } else if (!data.units.some((unit) => unit.id === event.unitId)) {
    fail('המסגרת אינה קיימת');
  }
  if (!data.categories.some((category) => category.id === event.categoryId)) fail('הקטגוריה אינה קיימת');
  if (!statusesOf(data).some((status) => status.name === event.status)) fail('הסטטוס אינו תקין');
}

/**
 * Refuses an event whose category belongs to another מסגרת (see categoryAllowed) - for everyone,
 * an administrator too. Checked on a new event, and on a change only when the event's category or
 * owner changed (see categoryNeedsCheck): an existing event keeps the category it has.
 */
export function assertCategoryAllowed(
  data: Pick<Data, 'categories' | 'units'>,
  event: Pick<CalendarEvent, 'categoryId' | 'unitId' | 'layerId'>,
  before?: Pick<CalendarEvent, 'categoryId' | 'unitId' | 'layerId'>,
) {
  if (!categoryNeedsCheck(event, before)) return;
  const category = data.categories.find((candidate) => candidate.id === event.categoryId);
  // No category (a day of a holidays layer), or one that does not exist (see validateEvent).
  if (category && !categoryAllowed(category, event.layerId ? '' : event.unitId, data.units)) {
    throw new ApiError(400, CATEGORY_NOT_ALLOWED);
  }
}

/** An editor may change events of their own unit and of every unit beneath it. */
export function assertCanEditUnit(user: StoredUser, units: Unit[], unitId: string) {
  if (user.role === ADMIN) return;
  if (!withDescendants(units, [user.unitId]).has(unitId)) {
    throw new ApiError(403, 'אין לך הרשאה לערוך מופעים של מסגרת זו');
  }
}

/** The units above the given one, nearest first. */
export function ancestorsOf(units: Unit[], id: string) {
  const unitsById = byId(units);
  const above: string[] = [];
  const seen = new Set([id]);
  for (let unit = unitsById.get(unitsById.get(id)?.parentId ?? ''); unit && !seen.has(unit.id); unit = unitsById.get(unit.parentId)) {
    seen.add(unit.id);
    above.push(unit.id);
  }
  return above;
}

const ids = (blockedUnits: string | undefined) => String(blockedUnits ?? '').split(',').filter(Boolean);

/**
 * An event can block chosen units: while it lasts, the editors of those units - and of every unit
 * beneath them - cannot add an event in its dates, or move one into them. The blocked units are
 * kept on the event as a comma-separated list of unit ids. An administrator is never blocked.
 */
/** The events that block this user from having `event` in its dates (none for an administrator). */
export function blockersOf(user: StoredUser, data: Data, event: Pick<CalendarEvent, 'id' | 'startDate' | 'endDate' | 'layerId'>) {
  // Layers stand apart from the organisation's units: their events are never blocked.
  if (user.role !== EDITOR || event.layerId) return [];
  return data.events.filter(
    (other) =>
      other.blockedUnits &&
      other.id !== event.id &&
      other.startDate <= event.endDate &&
      other.endDate >= event.startDate &&
      withDescendants(data.units, ids(other.blockedUnits)).has(user.unitId),
  );
}

/** `also`: a line added to the refusal (the same event in a unit above, say). */
export function assertNotBlocked(
  user: StoredUser, data: Data, event: Pick<CalendarEvent, 'id' | 'startDate' | 'endDate' | 'layerId'>, also = '',
) {
  const blockers = blockersOf(user, data, event);
  // A block from a layer is named first: its request goes to an administrator (see blockedRequest).
  const blocker = blockers.find((candidate) => candidate.layerId) ?? blockers[0];
  if (blocker) {
    throw new ApiError(403, `התאריכים חסומים להוספת מופעים בגלל "${blocker.title}" (${blockerPlace(data, blocker)}).${also ? ` ${also}` : ''}`);
  }
}

/**
 * Where a blocking event belongs, in words: its unit's name, or "שכבה <name>" for a layer's - and
 * "מסגרת שנמחקה" / "שכבה שנמחקה" when it is gone (the latter still reads as a layer's block).
 */
export function blockerPlace(data: Pick<Data, 'units' | 'layers'>, blocker: Pick<CalendarEvent, 'unitId' | 'layerId'>) {
  if (blocker.layerId) {
    const layer = data.layers.find((candidate) => candidate.id === blocker.layerId);
    return layer ? `שכבה ${layer.name}` : DELETED_LAYER;
  }
  return ownerLabel({ unitId: blocker.unitId }, byId(data.units), new Map(), true);
}

/**
 * The units an event is to block, checked and tidied. An administrator may block any unit; an
 * editor only units beneath their own - and may not add or remove a unit outside that scope, so
 * a block set from above stays as it is when an editor edits the event. `adminOnly` (an event
 * that is, or was, in an events layer): only an administrator may change the block at all; anyone
 * else keeps it as it is, by sending it unchanged or not at all.
 */
export function resolveBlockedUnits(user: StoredUser, units: Unit[], requested: unknown, current = '', adminOnly = false): string {
  if (requested === undefined) return current;
  // A מסגרת of the block deleted since blocks nobody: left out on both sides, so dropping it is no
  // change (an editor, or anyone in an events layer, may send the block without it) and keeping it
  // is no error. Any other מסגרת that does not exist is refused, as before.
  const exists = (id: string) => units.some((unit) => unit.id === id);
  const prior = ids(current);
  const deleted = (id: string) => prior.includes(id) && !exists(id);
  const wanted = [...new Set(Array.isArray(requested) ? requested.map(String) : ids(String(requested ?? '')))].filter((id) => !deleted(id));
  const before = prior.filter((id) => !deleted(id));
  const changed = [...wanted.filter((id) => !before.includes(id)), ...before.filter((id) => !wanted.includes(id))];
  if (adminOnly && user.role !== ADMIN) {
    if (changed.length) throw new ApiError(403, 'רק מנהל מערכת יכול לקבוע חסימה במופע של שכבה');
    // As it was, without a מסגרת deleted since.
    return before.join(',');
  }
  for (const id of wanted) {
    if (!exists(id)) throw new ApiError(400, 'אחת המסגרות שנבחרו לחסימה אינה קיימת');
  }
  if (user.role === EDITOR) {
    const scope = withDescendants(units, [user.unitId]);
    scope.delete(user.unitId);
    if (changed.some((id) => !scope.has(id))) throw new ApiError(403, 'אפשר לחסום רק מסגרות שמתחת למסגרת שלך');
  }
  // A unit beneath another chosen unit is blocked anyway; keep the list to what was really chosen.
  return wanted.filter((id) => !ancestorsOf(units, id).some((above) => wanted.includes(above))).join(',');
}

/**
 * The units a saved event is to block (`before`: the event as it was; none for a new one). A day
 * of a holidays layer blocks nothing. In an events layer only an administrator sets or changes the
 * block: anyone else keeps the block of an event already in an events layer (moved with it, into a
 * unit too), and an event they move in from a unit loses its block.
 */
export function blockOnSave(user: StoredUser, data: Data, event: Pick<CalendarEvent, 'layerId'>, requested: unknown, before?: CalendarEvent) {
  if (inHolidaysLayer(data, event)) return '';
  const wasInLayer = !!before && inEventsLayer(data, before);
  if (before && !wasInLayer && inEventsLayer(data, event) && user.role !== ADMIN) return '';
  return resolveBlockedUnits(user, data.units, requested, before?.blockedUnits ?? '', wasInLayer || inEventsLayer(data, event));
}

export function assertValidPassword(password: unknown): asserts password is string {
  if (typeof password !== 'string' || password.length < MIN_PASSWORD_LENGTH) {
    fail(`הסיסמה חייבת להכיל לפחות ${MIN_PASSWORD_LENGTH} תווים`);
  }
}

export function validateUser(user: StoredUser, data: Data) {
  if (!USERNAME.test(user.username)) fail('שם משתמש: 3–32 תווים, אותיות באנגלית, ספרות, נקודה, מקף או קו תחתון');
  const taken = data.users.some(
    (other) => other.id !== user.id && other.username.toLowerCase() === user.username.toLowerCase(),
  );
  if (taken) fail('שם המשתמש כבר קיים');
  if (!user.fullName) fail('חובה למלא שם מלא');
  // The history shows full names, so each one points at one person.
  const sameName = data.users.some((other) => other.id !== user.id && nameKey(other.fullName) === nameKey(user.fullName));
  if (sameName) fail('יש כבר משתמש עם השם המלא הזה');
  if (![EDITOR, ADMIN].includes(user.role)) fail('התפקיד אינו תקין');
  const unitExists = data.units.some((unit) => unit.id === user.unitId);
  if (user.role === EDITOR && !unitExists) fail('עורך מסגרת חייב להיות משויך למסגרת קיימת');
  if (user.unitId && !unitExists) fail('המסגרת אינה קיימת');
  if (!data.users.some((u) => u.active && u.role === ADMIN)) fail('חייב להישאר לפחות מנהל מערכת פעיל אחד');
}

/** A name as compared: without regard to case, to spaces at the ends, or to repeated spaces inside. */
export const nameKey = (name: string) => String(name ?? '').trim().replace(/\s+/g, ' ').toLowerCase();

export function validateNameAndColor(row: { id: string; name: string; color: string }, siblings: { id: string; name: string }[]) {
  if (!row.name) fail('חובה למלא שם');
  if (!COLOR.test(row.color)) fail('הצבע אינו תקין');
  if (siblings.some((other) => other.id !== row.id && other.name.toLowerCase() === row.name.toLowerCase())) {
    fail('השם כבר קיים');
  }
}

export function validateUnit(unit: Unit, data: Data) {
  validateNameAndColor(unit, data.units.filter((other) => other.parentId === unit.parentId));
  if (unit.parentId) {
    if (!data.units.some((other) => other.id === unit.parentId)) fail('מסגרת האב אינה קיימת');
    if (withDescendants(data.units, [unit.id]).has(unit.parentId)) {
      fail('אי אפשר להעביר מסגרת אל מתחת לעצמה או לאחת מתתי-המסגרות שלה');
    }
  }
  if (!Number.isFinite(unit.order)) fail('סדר התצוגה חייב להיות מספר');
  validateIcon(unit.icon);
  // "משותף" as a starting value (audienceDefault 'parent') only for a unit with a unit above, and
  // never together with "internal" (see unitFrom, which turns it into a top unit's "משותף" on a move).
  const badAudience = unit.audienceDefault !== undefined
    && (unit.audienceDefault !== 'parent' || unit.internalDefault === true || isTopUnit(data.units, unit));
  if ((unit.internalDefault !== undefined && typeof unit.internalDefault !== 'boolean') || badAudience) {
    fail(`הערך של "${NEW_EVENT_LABEL}" אינו תקין`);
  }
}

/**
 * Gives every layer and unit its colour by the colour table (see applyColors), and keeps only the
 * editors' colour choices that still count (see pruneChoices): called after any change to layers
 * or units, so that what is shown and saved is what every page works out.
 */
export function recolor(data: Data) {
  const { units, layers } = applyColors(data.units, data.layers);
  data.units = units;
  data.layers = layers;
  pruneChoices(data);
}

/**
 * Drops the editors' colour choices that no longer count (see validChoices in unitColors.ts): of a
 * unit deleted or no longer beneath the one that chose, and a colour a layer or top unit now holds
 * (user, 22.11: it goes back to "כמו המסגרת שמעל").
 */
export function pruneChoices(data: Data) {
  if (!data.settings.unitColorChoices) return;
  const valid = validChoices(data.units, data.layers, data.settings.unitColorChoices);
  if (Object.keys(valid).length) data.settings.unitColorChoices = valid;
  else delete data.settings.unitColorChoices;
}

/**
 * The colour a layer or a top unit is saved with, for the one asked for (see chooseColor). Refused
 * when no colour is free, when the one asked for is taken, or - `strict`, for an editor's request -
 * when it is not one of the table.
 */
export function colorFor(data: Data, owner: ColorOwner, id: string, wanted: string, strict = false, current?: string) {
  const chosen = chooseColor(data.units, data.layers, owner, id, wanted, strict, current);
  if ('error' in chosen) fail(chosen.error);
  return (chosen as { color: string }).color;
}

/** The small picture of a unit or a layer: "" for none. */
function validateIcon(icon: string) {
  if (icon && !ICON.test(icon)) fail('הסמל אינו תמונה תקינה');
  if (icon.length > MAX_ICON_LENGTH) fail('הסמל גדול מדי');
}

/**
 * An administrator manages every unit. An editor manages the units beneath their own: they may
 * add a unit under their own unit or under one beneath it, and change or delete those - but not
 * their own unit, and nothing in another branch.
 */
export function assertMayPlaceUnder(user: StoredUser, units: Unit[], parentId: string) {
  if (user.role === ADMIN) return;
  if (!withDescendants(units, [user.unitId]).has(parentId)) {
    throw new ApiError(403, 'אפשר להוסיף מסגרות רק מתחת למסגרת שלך');
  }
}

export function assertMayChangeUnit(user: StoredUser, units: Unit[], unitId: string) {
  if (user.role === ADMIN) return;
  if (unitId === user.unitId || !withDescendants(units, [user.unitId]).has(unitId)) {
    throw new ApiError(403, 'אפשר לשנות רק מסגרות שמתחת למסגרת שלך');
  }
}

export function validateStatus(status: Status, statuses: Status[]) {
  if (!status.name) fail('חובה למלא שם');
  if (statuses.some((other) => other.id !== status.id && other.name === status.name)) fail('השם כבר קיים');
  if (!Number.isFinite(status.order)) fail('סדר התצוגה חייב להיות מספר');
}

/** Who an event is shown to, as audienceOf in audience.ts (kept here, which audience.ts imports). */
const levelOf = (event: Pick<CalendarEvent, 'internal' | 'audience'>) =>
  event.internal ? 'internal' : event.audience === 'parent' ? 'parent' : 'all';

/** Adds an entry to the change log: what happened to an event, by whom, and what was different. */
export function recordChange(
  data: Data, user: string, action: string, before: CalendarEvent | null, after: CalendarEvent | null,
  /** Made by approving a request: who asked (username and full name). */
  approvedFor?: { user: string; userName: string },
) {
  const event = (after ?? before)!;
  const both = before && after;
  const changedKeys = both
    ? Object.keys(FIELD_LABELS).filter((key) => key === 'internal'
      // Who it is shown to: internal, the parent level or everyone (see audience.ts), as one field.
      ? levelOf(before) !== levelOf(after)
      : differs(key, (before as any)[key], (after as any)[key]))
    : [];
  // Another place of the list (or one typed in instead) under the same name is a change of place too.
  if (both && !changedKeys.includes('location') && differs('locationId', before.locationId, after.locationId)) changedKeys.push('location');
  const moved = both && (before.startDate !== after.startDate || before.endDate !== after.endDate);
  const entry: Change = {
    time: new Date().toISOString(),
    user,
    // The full name at the time, so it stays even after the user is deleted.
    userName: data.users.find((candidate) => candidate.username === user)?.fullName ?? '',
    action,
    eventId: event.id,
    title: event.title,
    unitId: event.unitId,
    layerId: event.layerId ?? '',
    startDate: event.startDate,
    endDate: event.endDate,
    changed: changedKeys.map((key) => CHANGE_LABELS[key]),
    previousDates: moved ? { startDate: before.startDate, endDate: before.endDate } : null,
    internal: !!event.internal,
    // The parent level (see audience.ts), so that its changes are shown as the event is.
    ...(levelOf(event) === 'parent' ? { audience: 'parent' as const } : {}),
    ...(approvedFor ? { approvedFor: approvedFor.user, approvedForName: approvedFor.userName } : {}),
    exists: true,
  };
  // Kept to its most recent entries file by file, when saved (see database.ts).
  data.changes.push(entry);
}

// ---------- the same event twice ----------
//
// Two events are the same when they have the same title (see nameKey), the same dates, and the
// same owner: the same unit, or the same layer. Times, category, status, place, description and
// the rest do not count. The same event twice in one unit or layer is refused; the same event in
// a unit above is allowed once the person confirms it (an editor's then goes to an administrator
// for approval, see requests.ts).

export type Keyed = Pick<CalendarEvent, 'id' | 'title' | 'startDate' | 'endDate' | 'unitId'> & { layerId?: string };

const sameKey = (a: Keyed, b: Keyed) => nameKey(a.title) === nameKey(b.title) && a.startDate === b.startDate && a.endDate === b.endDate;
const sameOwner = (a: Keyed, b: Keyed) => (a.layerId || '') === (b.layerId || '') && (!!a.layerId || a.unitId === b.unitId);

/** What makes two events the same, as one text: equal for the same event in the same unit or layer. */
export const twinKey = (event: Keyed) =>
  JSON.stringify([event.layerId ? `L:${event.layerId}` : `U:${event.unitId}`, nameKey(event.title), event.startDate, event.endDate]);

/** Whether a change touches what makes two events the same (title, dates or owner). */
export const keyChanged = (before: Keyed, after: Keyed) => !sameKey(before, after) || !sameOwner(before, after);

/** A save refused because the same event is already there. */
export class DuplicateError extends ApiError {
  /** Where the same event is, in words: "במסגרת '<name>'" or "בשכבה '<name>'". */
  place: string;
  /** In a unit above (may go ahead once confirmed), rather than in the same unit or layer (refused). */
  ancestor: boolean;

  constructor(place: string, ancestor: boolean) {
    super(409, `מופע זהה כבר קיים ${place}.`);
    this.place = place;
    this.ancestor = ancestor;
  }
}

/** Where an event is, in words, for the messages about the same event twice. */
export function placeOf(data: Data, event: Keyed) {
  if (event.layerId) return `בשכבה '${data.layers.find((layer) => layer.id === event.layerId)?.name ?? ''}'`;
  return `במסגרת '${data.units.find((unit) => unit.id === event.unitId)?.name ?? ''}'`;
}

/** Another event, the same as `event`, in the same unit or layer (never `event` itself, by id). */
export function findDuplicate(data: Data, event: Keyed) {
  return data.events.find((other) => other.id !== event.id && sameOwner(other, event) && sameKey(other, event));
}

export function assertNoDuplicate(data: Data, event: Keyed) {
  const duplicate = findDuplicate(data, event);
  if (duplicate) throw new DuplicateError(placeOf(data, duplicate), false);
}

/** The nearest unit above the event's unit that has the same event, if any. Events of a layer have none. */
export function ancestorDuplicate(data: Data, event: Keyed) {
  if (event.layerId) return undefined;
  return ancestorsOf(data.units, event.unitId).find((unitId) =>
    data.events.some((other) => other.id !== event.id && !other.layerId && other.unitId === unitId && sameKey(other, event)));
}

/** The same event in a unit above, in words ("מופע זהה כבר קיים במסגרת '<name>'."), or "". */
export function ancestorDuplicateText(data: Data, event: Keyed) {
  const unitId = ancestorDuplicate(data, event);
  return unitId ? `מופע זהה כבר קיים ${placeOf(data, { ...event, layerId: '', unitId })}.` : '';
}

/** Refuses an event whose twin is in a unit above, unless `confirmed`. */
export function assertNoAncestorDuplicate(data: Data, event: Keyed, confirmed = false) {
  const unitId = confirmed ? undefined : ancestorDuplicate(data, event);
  if (unitId) throw new DuplicateError(placeOf(data, { ...event, layerId: '', unitId }), true);
}
