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
  location: string;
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
  createdBy: string;
  /** ISO timestamp */
  createdAt: string;
  updatedBy: string;
  updatedAt: string;
  version: number;
}

/** One entry of the recent-changes list. */
export interface Change {
  time: string;
  user: string;
  /** יצירה / עדכון / מחיקה */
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
export const HANDLED = 'טופלה';

/** A request to change or delete a locked event, for an administrator to decide. */
export interface ChangeRequest {
  id: string;
  eventId: string;
  action: 'עדכון' | 'מחיקה';
  /** The requested values of the fields that change, and the values they replace. */
  changes: Record<string, unknown>;
  before: Record<string, unknown>;
  /** The version of the event the request was made on. */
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
  /** The event as it was when asked about, to show the request even after the event is gone. */
  title: string;
  unitId: string;
  layerId: string;
  startDate: string;
  endDate: string;
  /** For a pending request: why it needs a closer look (the event changed or was deleted), or "". */
  warning?: string;
}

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
}

export interface Category {
  id: string;
  name: string;
  color: string;
  /** In the monthly calendar, an event of this category is shown only on its first and last day. */
  edgesOnly: boolean;
  /** In the monthly calendar, a day with an event of this category is tinted in its colour. */
  colorsDay: boolean;
}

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
}

/** Settings of the whole site, set by an administrator. */
export interface SiteSettings {
  /** In the yearly graph, keep the rows of the top units (those with no parent) in view while scrolling. */
  pinTopUnits: boolean;
}

export const DEFAULT_SETTINGS: SiteSettings = { pinTopUnits: false };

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
}

export interface UserInput {
  username: string;
  fullName: string;
  role: string;
  unitId: string;
  active: boolean;
  /** Empty when editing means "leave the password as it is". */
  password: string;
}
