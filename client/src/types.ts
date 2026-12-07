/** A link of an event: an http/https address, and the name shown for it ("" shows the address). */
export interface EventLink {
  url: string;
  name: string;
}

export interface CalendarEvent {
  id: string;
  title: string;
  /** YYYY-MM-DD */
  startDate: string;
  /** YYYY-MM-DD, inclusive */
  endDate: string;
  /** HH:MM, empty for an all-day event */
  startTime: string;
  endTime: string;
  /** "" for an event of a layer. */
  unitId: string;
  /** The layer the event belongs to instead of a unit; "" for the organisation's own events. */
  layerId: string;
  /** "" for a day of a holidays layer. */
  categoryId: string;
  /**
   * The place, as text: a place of the list (see `locationId`) by its name, or any other place
   * typed in ("אחר"). Kept as text so that the display, Excel and Outlook need nothing else.
   */
  location: string;
  /**
   * SharePoint version: the place of the list (see Location) the event is booked at; absent for
   * a place typed in, and in events saved before places existed. Never in Excel.
   */
  locationId?: string;
  description: string;
  status: string;
  /** Whether the event is drawn in the yearly graph. */
  showInGraph: boolean;
  /**
   * Ids of the units this event blocks, comma-separated ("" for none): while it lasts, editors of
   * those units and of the units beneath them cannot add events.
   */
  blockedUnits: string;
  /** Locked by an administrator: anyone else can only ask for a change. */
  locked: boolean;
  /**
   * SharePoint version, "תעסוקה": marked by an administrator ("הצגה בתעסוקה") - its title and dates are
   * a column of the occupancy graph, for everyone (user, "2"). Absent in events saved before it: not marked.
   */
  showInOccupancy?: boolean;
  /**
   * Shown by default only to the users of its unit and the units beneath it; anyone else sees it
   * when choosing to in the filters. Absent in events saved before this existed.
   */
  internal?: boolean;
  /**
   * SharePoint version: 'parent' - shown by default to the whole group of the event's מסגרת: its top
   * מסגרת and every מסגרת beneath it ("למי מוצג", see audience.ts); only when `internal` is false. Absent
   * (or "") - by `internal` alone, as in events saved before this existed.
   * 'seniors' - "ציבורי – בכירים": shown to everyone like any public event, a public event's
   * sub-kind that the filter "סיווג" shows or hides apart from the usual public ones; only when
   * `internal` is false, never on a layer's event. Absent: "ציבורי רגיל" (every older event too).
   */
  audience?: 'parent' | 'seniors' | '';
  /**
   * Up to 5 links (SharePoint version), each an http/https address with an optional name. Absent in
   * events saved before this existed: the same as none (see linksOf in links.ts).
   */
  links?: EventLink[];
  createdBy: string;
  /** ISO timestamp */
  createdAt: string;
  updatedBy: string;
  updatedAt: string;
  version: number;
  /**
   * The full name of `updatedBy`, added when events are read (SharePoint version) - never saved.
   * Absent from the server version: then the username is shown.
   */
  updatedByName?: string;
  /** The full name of `createdBy`, added when events are read like `updatedByName` - never saved. */
  createdByName?: string;
}

/**
 * A deleted event, kept for a while in the recycle bin of whoever deleted it, who may restore it.
 * Each user sees only the events they deleted themselves (a choice of the site's owner).
 */
export interface DeletedEvent {
  /** The event as it was when deleted. */
  event: CalendarEvent;
  /** Username of whoever deleted it. */
  deletedBy: string;
  /** ISO timestamp */
  deletedAt: string;
}

/** One entry of the recent-changes list. */
export interface Change {
  time: string;
  user: string;
  /** The full name at the time ("" in entries from before it was kept). */
  userName?: string;
  /** Whether the event was internal (see CalendarEvent). */
  internal?: boolean;
  /**
   * The event's parent level, or "ציבורי – בכירים", at the time (see CalendarEvent); absent
   * otherwise and in older entries.
   */
  audience?: 'parent' | 'seniors';
  /**
   * Made by approving a request (`user` is then the approver): the username of who asked, and their
   * full name. Absent otherwise, and in entries from before it was kept apart (see splitApproval).
   */
  approvedFor?: string;
  approvedForName?: string;
  /** יצירה / עדכון / מחיקה / שחזור */
  action: string;
  eventId: string;
  title: string;
  unitId: string;
  layerId: string;
  startDate: string;
  endDate: string;
  /** For an update: the names of the fields that changed. */
  changed: string[];
  /** For an update that moved the event: its dates before the change. */
  previousDates: { startDate: string; endDate: string } | null;
  /** False once the event was deleted. */
  exists: boolean;
}

export const PENDING = 'ממתינה';
export const APPROVED = 'אושרה';
export const REJECTED = 'נדחתה';

/**
 * A request for an administrator to decide: to change or delete a locked event, or an editor's
 * change to the units beneath their own.
 */
export interface ChangeRequest {
  id: string;
  /**
   * A locked event, a unit, an event in dates blocked for the one who asks, or an event whose twin
   * is in a unit above ("כפילות", SharePoint version only), or an event of a מסגרת that needs
   * approval ("אישור", SharePoint version only; decided step by step, see `steps`).
   */
  subject: 'מופע' | 'מסגרת' | 'חסימה' | 'כפילות' | 'אישור';
  /** The event or unit; for a new unit, the id it will get. */
  targetId: string;
  /** 'שחזור': an event put back from the asker's recycle bin (SharePoint version only). */
  action: 'הוספה' | 'עדכון' | 'מחיקה' | 'שחזור';
  /** The requested values of the fields that change, and the values they replace. */
  changes: Record<string, unknown>;
  before: Record<string, unknown>;
  /** The version of the event the request was made on (0 for a unit). */
  baseVersion: number;
  note: string;
  /** Who asked: username and full name. */
  user: string;
  userName: string;
  /** ISO timestamp */
  time: string;
  status: string;
  decidedBy: string;
  decidedAt: string;
  /** Why it was rejected, if a reason was given. */
  reason: string;
  /** The event (or unit) as it was when asked about, to show the request even after it is gone. */
  title: string;
  unitId: string;
  layerId: string;
  startDate: string;
  endDate: string;
  /**
   * For an event in blocked dates: the unit whose editors decide ("" when the blocks come from
   * several units: then an administrator), the blocking events' ids, and what blocks, in words.
   */
  toUnit: string;
  blockers: string;
  blockedBy: string;
  /**
   * SharePoint version, an "אישור" request: who approves, in order (see approvalSteps in
   * files/approval.ts), and the index of the step waiting now (the last one, once decided).
   * Absent in every other request, and in requests from before it existed.
   */
  steps?: ApprovalStep[];
  step?: number;
  /**
   * For a pending "אישור" request: where it stands, in words ("ממתין לאישור מסגרת X (שלב 1 מתוך 2)");
   * for a pending "חסימה", "כפילות" or "מופע" request that would book a place of the list (SharePoint
   * version): who it waits for ("ממתין לאישור מסגרת X" / "ממתין לאישור מנהל מערכת"). Added when
   * requests are read - never saved.
   */
  stepNote?: string;
  /** For a pending request: why it needs a closer look (the event changed or was deleted), or "". */
  warning?: string;
  /**
   * Only an administrator can decide it now (SharePoint version only; worked out on each look, not
   * stored): a block request for the editors of a blocking unit is not, unless a twin is above.
   */
  adminOnly?: boolean;
  /** Whether the current user may approve or reject it. */
  canDecide?: boolean;
  /** The full name of `decidedBy`, added when requests are read (SharePoint version) - never saved. */
  decidedByName?: string;
}

/**
 * One step of an "אישור" request (SharePoint version): the מסגרת whose editors decide it ('' - an
 * administrator; also an administrator, worked out on each look, when it has no active editor),
 * and what it is about: 'block' - dates blocked for the asker, 'unit' - the event's מסגרת needs
 * approval, 'location' - a place of the list the event is (or was) at. Several things for the same מסגרת are one step.
 */
export interface ApprovalStep {
  unitId: string;
  kinds: ApprovalKind[];
  /** Once approved: who approved it (username), and when. */
  approvedBy?: string;
  approvedAt?: string;
}

export type ApprovalKind = 'block' | 'unit' | 'location';

/** A status an event can have. The list is edited by an administrator. */
export interface Status {
  id: string;
  name: string;
  /** Events with this status are shown struck through (a cancelled event, for example). */
  strike: boolean;
  order: number | null;
}

/** The fields a user fills in. */
export type EventFields = Omit<
  CalendarEvent,
  'id' | 'version' | 'createdBy' | 'createdAt' | 'updatedBy' | 'updatedAt'
>;

/** What the event form opens with: a new event, or an existing one (with id and version). */
export type EventDraft = EventFields & { id?: string; version?: number };

export interface Unit {
  id: string;
  name: string;
  parentId: string;
  color: string;
  order: number | null;
  /** A small picture shown next to the unit's colour, as a data: address; "" for none. */
  icon: string;
  /**
   * SharePoint version: whether a new event of this unit starts out internal (an administrator's
   * choice). Absent in the server version and in data from before it: then the level rule applies
   * (see internalByDefault in units.ts).
   */
  internalDefault?: boolean;
  /**
   * SharePoint version, a unit with a unit above: 'parent' when a new event of the unit starts out
   * "משותף" (shown to the whole group: its top unit and below, see audience.ts) - only with `internalDefault` false. Absent
   * otherwise, and in data from before it: then `internalDefault` alone decides (see
   * audienceByDefault in units.ts).
   */
  audienceDefault?: 'parent';
  /**
   * SharePoint version: every add, change and delete of an event of this מסגרת by someone outside
   * the reach of the מסגרת above it needs approval (see approvalSteps in files/approval.ts). Only
   * this מסגרת, not those beneath it. Absent in data from before it: no approval.
   */
  needsApproval?: boolean;
  /**
   * SharePoint version, "תעסוקה": the מסגרת can be placed in a space ("ניתן לשיבוץ", set by an
   * administrator). A מסגרת and one above or beneath it may both be. Absent in data from before it: no.
   */
  schedulable?: boolean;
  /**
   * SharePoint version, "תעסוקה": the colour of the מסגרת in the occupancy graph, as an
   * administrator chose it (a colour of the table). Absent: the automatic one (see occupancyColorOf
   * in occupancyRules.ts) - every מסגרת has one.
   */
  occupancyColor?: string;
}

/** SharePoint version, "תעסוקה": the approved plan and the three drafts (see Stay). */
export type Plan = 'approved' | 'A' | 'B' | 'C';
export type Draft = Exclude<Plan, 'approved'>;

/**
 * SharePoint version, "תעסוקה": a space (מרחב) - a row of the occupancy graph that מסגרות are placed
 * in. Separate from the places of the list (Location). Kept in the settings file.
 */
export interface Space {
  id: string;
  name: string;
  /** The מסגרת responsible for it. */
  unitId: string;
  /** Which מסגרות may be placed in it, checked against the placed מסגרת (as Location.classification). */
  classification: LocationClassification;
  /** An inactive space keeps its row and its stays, but nothing new is placed in it. */
  active: boolean;
  /**
   * Its place among the rows (1, 2, 3...), set when an administrator reorders the spaces. Absent in
   * spaces from before it existed and in one added since: they come after, in the file's order
   * (see orderedSpaces).
   */
  order?: number;
}

/**
 * SharePoint version, "תעסוקה": one stay (שיבוץ) - a מסגרת in a space for whole days, in one plan.
 * Kept in calendar-spaces.txt, all plans together.
 */
export interface Stay {
  id: string;
  plan: Plan;
  spaceId: string;
  unitId: string;
  /** YYYY-MM-DD, both days included; the end is required. */
  start: string;
  end: string;
  /** A draft's stay: the approved stay it is a copy of (absent for one new in the draft). */
  originId?: string;
  /** The name of the מסגרת when it was deleted (the stays it leaves keep it). */
  unitName?: string;
  /**
   * A draft's stay copied from another draft's part (the stays of that draft's owner and the מסגרות
   * beneath it): that draft - "שילוב מטיוטה ב'/ג'" into draft A, "העתקה מטיוטה ג'" into B and back.
   * In drafts B and C it is read only (changes are made in its draft, then copied again); in draft A
   * it may be changed, and the next merge from that draft replaces it. Absent: not such a copy - and
   * in every stay saved before it existed. Never in the approved plan.
   */
  copiedFrom?: 'B' | 'C';
  /** With copiedFrom: when it was copied (ISO time). */
  copiedAt?: string;
  version: number;
  /** ISO time and username of the last change. */
  updatedAt: string;
  updatedBy: string;
}

export interface Category {
  id: string;
  name: string;
  color: string;
  /** In the monthly calendar, an event of this category is shown only on its first and last day. */
  edgesOnly: boolean;
  /** In the monthly calendar, a day with an event of this category is tinted in its colour. */
  colorsDay: boolean;
  /**
   * SharePoint version: the מסגרת the category belongs to - only its events may use it ('' or absent:
   * every event, as before). Set by an administrator; see categoryAllowed in categoryScope.ts.
   */
  ownerUnit?: string;
  /** With an owner: 'self' - that מסגרת only; 'tree' - it and every מסגרת beneath it. */
  ownerScope?: CategoryScope;
  /**
   * SharePoint version: an event of this category must have a place - one of the list (with start
   * and end times) or another typed in. Set by an administrator; absent: no place needed.
   */
  needsLocation?: boolean;
}

/**
 * Who may choose a place of the list in an event (SharePoint version, see mayChooseLocation):
 * "מקומי" - events of its responsible מסגרת and the מסגרות beneath it; "משותף" - the whole group
 * (the responsible מסגרת's top מסגרת and everything beneath it); "ציבורי" - every event.
 */
export type LocationClassification = 'מקומי' | 'משותף' | 'ציבורי';
export const LOCAL_PLACE = 'מקומי' as const;
export const SHARED_PLACE = 'משותף' as const;
export const PUBLIC_PLACE = 'ציבורי' as const;

/**
 * SharePoint version: a place of the list (a hall, a room) events can be booked at. Who may choose
 * it: see `classification`; adding, changing or deleting an event there needs the approval of the
 * מסגרת responsible for it (see approvalSteps in files/approval.ts). Kept in the settings file.
 */
export interface Location {
  id: string;
  name: string;
  /** The מסגרת responsible for the place: its editors approve bookings. */
  unitId: string;
  order: number | null;
  /**
   * Who may choose it in an event. Missing (places saved before it existed): "ציבורי". A "מקומי"
   * place whose responsible מסגרת is a top one counts as "משותף" (see classificationOf).
   */
  classification?: LocationClassification;
}

export type CategoryScope = 'self' | 'tree';

export const HOLIDAYS = 'חגים';
export const LAYER_EVENTS = 'מופעים';
export type LayerKind = typeof HOLIDAYS | typeof LAYER_EVENTS;

/**
 * A set of events that are not the organisation's own. A holidays layer holds days that colour the
 * calendar; an events layer holds the events of a body outside the organisation.
 */
export interface Layer {
  id: string;
  name: string;
  color: string;
  kind: LayerKind;
  /** Ids of the users (comma-separated) who may edit its events, besides administrators. */
  editors: string;
  order: number | null;
  /**
   * A small picture shown in the legend and on the layer's events, as a data: address; "" for none.
   * Absent from what the server version answers.
   */
  icon: string;
}

/** Settings of the whole site, set by an administrator. */
export interface SiteSettings {
  /** The site's name, at the top of the page and in the browser's tab; "" for the usual name. */
  siteName: string;
  /** A picture shown beside the name, as a data: address; "" for none. */
  siteLogo: string;
  /**
   * SharePoint version: 2 once the data was moved to the colour table (see colorMigration.ts).
   * Absent in data saved before it - and never in DEFAULT_SETTINGS or a blank site's settings,
   * or old data would read as already moved.
   */
  colorModel?: 2;
  /**
   * SharePoint version: the colours editors chose for the units beneath their own - by the unit
   * the choosing editors edit, then by the unit coloured - each a colour of the table, or "above"
   * ("כמו המסגרת שמעל" on purpose, over a choice made higher up; see SAME_AS_ABOVE_CHOICE).
   */
  unitColorChoices?: { [editorUnitId: string]: { [unitId: string]: string } };
  /**
   * SharePoint version, "תעסוקה": the top מסגרות that own drafts B and C (draft A is always the
   * administrator's). Absent, or a מסגרת deleted since: an administrator's draft only.
   */
  draftOwners?: { B?: string; C?: string };
  /**
   * SharePoint version, "תעסוקה": the colour of the stays in the monthly and weekly calendar (the
   * fixed category "תעסוקה", chosen by an administrator in the categories tab). Absent: the default
   * (OCCUPANCY_COLOR in stayEvents.ts).
   */
  occupancyColor?: string;
}

export const DEFAULT_SITE_NAME = 'לוח שנה ארגוני';
export const DEFAULT_SETTINGS: SiteSettings = { siteName: '', siteLogo: '' };

export type ColorBy = 'unit' | 'category';

export const EDITOR = 'עורך מסגרת';
export const ADMIN = 'מנהל מערכת';

export interface User {
  id: string;
  username: string;
  fullName: string;
  role: string;
  unitId: string;
  active: boolean;
  /** Still on the initial password: must choose one before doing anything else. */
  mustChangePassword?: boolean;
  /**
   * SharePoint version only: the filter applied at each sign-in (see defaultFilter.ts). Sent only
   * to the user themselves (sign-in, "me"), never in the users list. Missing: no default.
   */
  defaultFilter?: DefaultFilter;
  /**
   * SharePoint version only: when the user last logged in with their password (ISO time). Shown
   * to administrators in the users list; not sent to the user themselves. Missing: never logged in
   * since it was first kept.
   */
  lastLoginAt?: string;
}

/** A user's saved filter: only what is hidden, so units, layers and the like added later are shown. */
export interface DefaultFilter {
  /** As in Filters: a hidden unit hides everything beneath it, units added later too. */
  hideUnits: string[];
  /** As in Filters: units of which only their own events are hidden. Missing from defaults saved before it. */
  hideOwn?: string[];
  /**
   * Only in defaults saved before `hideOwn`: their hidden units hid their own events only. Read
   * (turned into `hideOwn`, see cleanDefaultFilter), never saved again.
   */
  unitsExact?: boolean;
  hideLayers: string[];
  hideCategories: string[];
  /** By status name, like the events; renamed together with the status. */
  hideStatuses: string[];
  /**
   * The "סיווג" filter, kept only when it differs from the start (see Filters): other מסגרות'
   * "מקומי" / "משותף" events shown, "ציבורי – בכירים" / "ציבורי רגיל" hidden. Missing (and in
   * defaults saved before it): as at the start.
   */
  local?: true;
  shared?: true;
  hideSeniors?: true;
  hidePublic?: true;
}

/** Every new user starts with this password, and must replace it when first logging in. */
export const INITIAL_PASSWORD = '12345678';

export interface UserInput {
  username: string;
  fullName: string;
  role: string;
  unitId: string;
  active: boolean;
  /** Empty when editing means "leave the password as it is". */
  password: string;
}
