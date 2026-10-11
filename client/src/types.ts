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
  unitId: string;
  categoryId: string;
  location: string;
  description: string;
  status: string;
  /** Whether the event is drawn in the yearly graph. */
  showInGraph: boolean;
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
  startDate: string;
  endDate: string;
  /** For an update: the names of the fields that changed. */
  changed: string[];
  /** For an update that moved the event: its dates before the change. */
  previousDates: { startDate: string; endDate: string } | null;
  /** False once the event was deleted. */
  exists: boolean;
}

export const STATUSES = ['מתוכנן', 'מאושר', 'בוצע', 'בוטל'];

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
}

export interface Category {
  id: string;
  name: string;
  color: string;
}

export type ColorBy = 'unit' | 'category';

export const EDITOR = 'עורך יחידה';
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
