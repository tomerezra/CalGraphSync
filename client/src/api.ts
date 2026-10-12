import { type Filters, filterParams } from './filters';
import type { CalendarEvent, Category, Change, EventFields, Unit, User, UserInput } from './types';

export class ApiError extends Error {
  constructor(
    public status: number,
    message: string,
  ) {
    super(message);
  }
}

async function request<T>(method: string, url: string, body?: unknown): Promise<T> {
  return send<T>(url, {
    method,
    headers: body === undefined ? undefined : { 'content-type': 'application/json' },
    body: body === undefined ? undefined : JSON.stringify(body),
  });
}

async function send<T>(url: string, init: RequestInit): Promise<T> {
  const response = await fetch(url, init);
  if (!response.ok) {
    const payload = await response.json().catch(() => null);
    throw new ApiError(response.status, payload?.error ?? 'שגיאת שרת');
  }
  return response.status === 204 ? (undefined as T) : response.json();
}

export const fetchUnits = () => request<Unit[]>('GET', '/api/units');
export const fetchCategories = () => request<Category[]>('GET', '/api/categories');

/** Events that overlap the given period and pass the filters. */
export function fetchEvents(from: string, to: string, filters: Filters, graphOnly = false) {
  const params = filterParams(filters);
  // The yearly graph shows only the events marked for it.
  if (graphOnly) params.set('graph', '1');
  // The period on screen, narrowed by the date filter when there is one.
  params.set('from', filters.from > from ? filters.from : from);
  params.set('to', filters.to && filters.to < to ? filters.to : to);
  return request<CalendarEvent[]>('GET', `/api/events?${params}`);
}

export const fetchChanges = () => request<Change[]>('GET', '/api/changes');

export const fetchEvent = (id: string) => request<CalendarEvent>('GET', `/api/events/${id}`);
export const createEvent = (fields: EventFields) =>
  request<CalendarEvent>('POST', '/api/events', fields);
/** `version` is the version the change is based on; the server refuses a stale one (409). */
export const updateEvent = (id: string, changes: Partial<EventFields> & { version: number }) =>
  request<CalendarEvent>('PUT', `/api/events/${id}`, changes);
export const deleteEvent = (id: string) => request<void>('DELETE', `/api/events/${id}`);

export const fetchCurrentUser = () =>
  request<{ user: User | null }>('GET', '/api/auth/me').then((result) => result.user);

export const login = (username: string, password: string) =>
  request<{ user: User }>('POST', '/api/auth/login', { username, password }).then((r) => r.user);

export const logout = () => request<void>('POST', '/api/auth/logout');

export const changePassword = (currentPassword: string, newPassword: string) =>
  request<void>('POST', '/api/auth/password', { currentPassword, newPassword });

export const fetchUsers = () => request<User[]>('GET', '/api/users');
export const createUser = (input: UserInput) => request<User>('POST', '/api/users', input);
export const updateUser = (id: string, input: Partial<UserInput>) =>
  request<User>('PUT', `/api/users/${id}`, input);

type UnitInput = { name: string; parentId: string; color: string; order: string | number };
type CategoryInput = { name: string; color: string };

export const createUnit = (input: UnitInput) => request<Unit>('POST', '/api/units', input);
export const updateUnit = (id: string, input: UnitInput) =>
  request<Unit>('PUT', `/api/units/${id}`, input);
export const deleteUnit = (id: string) => request<void>('DELETE', `/api/units/${id}`);

export const createCategory = (input: CategoryInput) =>
  request<Category>('POST', '/api/categories', input);
export const updateCategory = (id: string, input: CategoryInput) =>
  request<Category>('PUT', `/api/categories/${id}`, input);
export const deleteCategory = (id: string) => request<void>('DELETE', `/api/categories/${id}`);

/** The address that downloads the events passing the filters as an Excel file. */
export const exportUrl = (filters: Filters) => `/api/export?${filterParams(filters)}`;

export interface ImportReport {
  added: number;
  updated: number;
  unchanged: number;
  invalid: { row: number; title: string; error: string }[];
  applied: boolean;
}

/** With `dryRun`, only reports what the file would do. */
export const importEvents = (file: File, dryRun: boolean) =>
  send<ImportReport>(`/api/import${dryRun ? '?dryRun=1' : ''}`, {
    method: 'POST',
    headers: { 'content-type': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' },
    body: file,
  });

export interface Backup {
  name: string;
  size: number;
  /** ISO timestamp */
  savedAt: string;
  /** Saved automatically just before a restore, so the restore can be undone. */
  beforeRestore: boolean;
}

export const fetchBackups = () => request<Backup[]>('GET', '/api/backups');
export const restoreBackup = (name: string) =>
  request<void>('POST', `/api/backups/${encodeURIComponent(name)}/restore`);

export interface SharePointStatus {
  /** The folder the data is copied to; null when no SharePoint folder is configured. */
  folder: string | null;
  /** ISO timestamp of the last successful copy. */
  lastSavedAt?: string | null;
  error?: string | null;
}

export const fetchSharePointStatus = () => request<SharePointStatus>('GET', '/api/sharepoint');

/** Whether this installation is a trial with sample content. */
export const fetchIsDemo = () =>
  request<{ demo?: boolean }>('GET', '/api/health').then((health) => health.demo === true);
