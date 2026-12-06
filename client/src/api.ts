import { ApiError, DuplicateError, isEditConflict } from './files/rules.ts';
import { NeedsApprovalError } from './files/approval.ts';
import { israelIsoDate } from './dates';
import type { DataPanel, HealthReport } from './files/health.ts';
import { type Filters, filterParams } from './filters';
import { setServerTerms } from './audience';
import type {
  CalendarEvent, Category, CategoryScope, Change, ChangeRequest, DefaultFilter, DeletedEvent, Draft, EventDraft, EventFields, Layer, LayerKind, Location,
  LocationClassification, Plan, SiteSettings, Space, Status, Stay, Unit, User, UserInput,
} from './types';
import type { Booking, Clash } from './locationRules.ts';

export { ApiError, isEditConflict };

/**
 * The site is built in two forms. Hosted: these functions call a server. File-only (for a
 * SharePoint folder, with no server): the same requests are answered inside the browser.
 */
export const FILE_ONLY = import.meta.env.VITE_BACKEND === 'files';
// The server build keeps its own words for internal events (see audience.ts).
if (!FILE_ONLY) setServerTerms();
const local = () => import('./files/index.ts');

async function request<T>(method: string, url: string, body?: unknown): Promise<T> {
  if (FILE_ONLY) return (await local()).backend.handle(method, url, body);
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
  params.set('from', from);
  params.set('to', to);
  return request<CalendarEvent[]>('GET', `/api/events?${params}`);
}

/**
 * The search across all dates: every event that passes the filters on screen (the search text
 * included), of any date. Not the graph-only flag of the yearly graph.
 */
export const searchEvents = (filters: Filters) => request<CalendarEvent[]>('GET', `/api/events?${filterParams(filters)}`);

/** The events in the period that block the units beneath them - whatever the filters are. */
export const fetchBlockingEvents = (from: string, to: string) =>
  request<CalendarEvent[]>('GET', `/api/events?${new URLSearchParams({ from, to, blocking: '1' })}`);

export const fetchStatuses = () => request<Status[]>('GET', '/api/statuses');

/** SharePoint version: the places of the list, in their order (the server version has none - a server version gap). */
export const fetchLocations = () => (FILE_ONLY ? request<Location[]>('GET', '/api/locations') : Promise.resolve([] as Location[]));
type LocationInput = { name: string; unitId: string; order: string | number; classification?: LocationClassification };
export const createLocation = (input: LocationInput) => request<Location>('POST', '/api/locations', input);
export const updateLocation = (id: string, input: LocationInput) => request<Location>('PUT', `/api/locations/${id}`, input);
/** Deletes a place: its events keep its name as typed text. */
export const deleteLocation = (id: string) => request<void>('DELETE', `/api/locations/${id}`);
/** How many events are booked at a place from today on (asked before deleting it). */
export const fetchLocationUsage = (id: string) => request<{ future: number }>('GET', `/api/locations/${id}/usage`);
/** How many future events at a place would no longer be allowed to choose it, were it saved as given (a warning only). */
export const fetchLocationNarrowing = (id: string, next: { unitId: string; classification: LocationClassification }) =>
  request<{ count: number; layers?: number }>('POST', `/api/locations/${id}/narrowing`, next);
/**
 * What else takes the event's place of the list at an overlapping time, as filled in (internal
 * events too, in full); a warning only.
 */
export const fetchLocationClashes = (event: Partial<EventFields> & { id?: string }) => request<Clash[]>('POST', '/api/locations/clashes', event);
export type { Clash };
export { clashText, managesLocations, mayManageExisting, mayManageLocation, viewableLocations } from './locationRules.ts';
/** "לוח מיקומים" (SharePoint version): the bookings from `from` to `to` (both included), at one place or ('') all of one's own. */
export const fetchLocationBookings = (from: string, to: string, locationId: string) =>
  request<Booking[]>('GET', `/api/locations/bookings?${new URLSearchParams({ from, to, ...(locationId ? { locationId } : {}) })}`);
export type { Booking };
type StatusInput = { name: string; strike: boolean; order: string | number };
export const createStatus = (input: StatusInput) => request<Status>('POST', '/api/statuses', input);
export const updateStatus = (id: string, input: StatusInput) => request<Status>('PUT', `/api/statuses/${id}`, input);
export const deleteStatus = (id: string) => request<void>('DELETE', `/api/statuses/${id}`);

export const fetchLayers = () => request<Layer[]>('GET', '/api/layers');
type LayerInput = { name: string; color: string; kind: LayerKind; editors: string[]; order: string | number; icon: string };
export const createLayer = (input: LayerInput) => request<Layer>('POST', '/api/layers', input);
export const updateLayer = (id: string, input: Partial<LayerInput>) => request<Layer>('PUT', `/api/layers/${id}`, input);
/** With `withEvents`, the layer's events are deleted along with it. */
export const deleteLayer = (id: string, withEvents = false) =>
  request<void>('DELETE', `/api/layers/${id}${withEvents ? '?withEvents=1' : ''}`);
/** Adds days to a holidays layer; days already in it (same name and date) are skipped. */
export const addHolidays = (id: string, holidays: { title: string; startDate: string; endDate: string }[]) =>
  request<{ added: number; skipped: number }>('POST', `/api/layers/${id}/holidays`, { holidays });

/** Requests to change locked events: all of them for an administrator, one's own for anyone else. */
export const fetchRequests = () => request<ChangeRequest[]>('GET', '/api/requests');
/**
 * Asks an administrator for a change: to a locked event (`subject` "מופע", the default), or to the
 * units beneath one's own (`subject` "מסגרת"). `changes` holds the fields as they should be.
 * SharePoint version: also an event in blocked dates ("חסימה"), with a twin above ("כפילות"), or
 * of a מסגרת that needs approval ("אישור", see approval.ts).
 */
export const createRequest = (input: {
  subject?: 'מופע' | 'מסגרת' | 'חסימה' | 'כפילות' | 'אישור'; targetId?: string; action: 'הוספה' | 'עדכון' | 'מחיקה' | 'שחזור'; changes?: Record<string, unknown>; note: string;
}) => request<ChangeRequest>('POST', '/api/requests', input);
export const decideRequest = (id: string, decision: 'approve' | 'reject', reason = '') =>
  request<ChangeRequest>('POST', `/api/requests/${id}/${decision}`, { reason });
/** Approves the given pending requests (those in view) that need no closer look. */
export const approveAllRequests = (ids: string[]) =>
  request<{ approved: number; left: number }>('POST', '/api/requests/approve-all', { ids });

/** Whether a refusal is about blocked dates - which can be asked of whoever set the block. */
export const isBlockedError = (error: unknown) => error instanceof ApiError && error.status === 403 && /^התאריכים חסומים/.test(error.message);

/**
 * Whether a refusal is about a מסגרת that needs approval (SharePoint version only): then the change
 * can be sent as an "אישור" request.
 */
export const isNeedsApproval = (error: unknown): error is NeedsApprovalError => error instanceof NeedsApprovalError;

/**
 * SharePoint version: whether a change needs approval (approvalSteps; the form and the details
 * window say so up front), and whether the user may mark a unit "דורשת אישור" (mayMarkUnit).
 */
export { approvalSteps, mayMarkUnit } from './files/approval.ts';

/** Whether a refusal is about the same event already being there (SharePoint version only). */
export const isDuplicateError = (error: unknown): error is DuplicateError => error instanceof DuplicateError;
/**
 * Whether the same event is in a unit above: then an administrator may save anyway (resent with
 * `confirmDuplicate`), and an editor may send it for approval (a "כפילות" request).
 */
export const isAncestorDuplicate = (error: unknown): error is DuplicateError => error instanceof DuplicateError && error.ancestor;

export const fetchSettings = () => request<SiteSettings>('GET', '/api/settings');
export const updateSettings = (changes: Partial<SiteSettings>) =>
  request<SiteSettings>('PUT', '/api/settings', changes);

/**
 * With `shown` (the query of shownOthersParam in filters.ts), the changes of other units' local and/or
 * shared events too (one's own are always there).
 */
export const fetchChanges = (shown = '') => request<Change[]>('GET', `/api/changes${shown ? `?${shown}` : ''}`);

/**
 * SharePoint version: an event's change log entries of the last 90 days, newest first. With
 * `shown`, as for the events, other units' local and/or shared events too.
 */
export const fetchEventHistory = (id: string, shown = '') =>
  request<Change[]>('GET', `/api/events/${id}/history${shown ? `?${shown}` : ''}`);

export const fetchEvent = (id: string) => request<CalendarEvent>('GET', `/api/events/${id}`);
/** `confirmDuplicate`: saved even though the same event is in a unit above (an administrator only). */
export const createEvent = (fields: EventFields & { confirmDuplicate?: boolean }) =>
  request<CalendarEvent>('POST', '/api/events', fields);
/** `version` is the version the change is based on; the server refuses a stale one (409). */
export const updateEvent = (id: string, changes: Partial<EventFields> & { version: number; confirmDuplicate?: boolean }) =>
  request<CalendarEvent>('PUT', `/api/events/${id}`, changes);
export const deleteEvent = (id: string) => request<void>('DELETE', `/api/events/${id}`);

/** Every event, of every date, internal ones too - for an administrator choosing events to delete. */
export const fetchAllEvents = () => request<CalendarEvent[]>('GET', '/api/events?internal=1');
/** An administrator deletes these events at once; those already gone are skipped. */
export const deleteEvents = (ids: string[]) =>
  request<{ deleted: number }>('POST', '/api/events/delete-many', { ids });

/** The recycle bin: the events the logged-in user deleted (only theirs), newest first. */
export const fetchRecycleBin = () => request<DeletedEvent[]>('GET', '/api/deleted');
/** Puts an event from the recycle bin back as it was. */
/** `confirmDuplicate`: restored even though the same event is in a unit above (an administrator only). */
export const restoreDeleted = (id: string, confirmDuplicate = false) =>
  request<CalendarEvent>('POST', `/api/deleted/${encodeURIComponent(id)}/restore`, confirmDuplicate ? { confirmDuplicate } : undefined);

export const fetchCurrentUser = () =>
  request<{ user: User | null }>('GET', '/api/auth/me').then((result) => result.user);

export const login = (username: string, password: string) =>
  request<{ user: User }>('POST', '/api/auth/login', { username, password }).then((r) => r.user);

export const logout = () => request<void>('POST', '/api/auth/logout');

export const changePassword = (currentPassword: string, newPassword: string) =>
  request<void>('POST', '/api/auth/password', { currentPassword, newPassword });

/** SharePoint version only: saves the signed-in user's default filter (null deletes it); answers with the user. */
export const saveDefaultFilter = (defaultFilter: DefaultFilter | null) =>
  request<{ user: User }>('PUT', '/api/auth/default-filter', { defaultFilter }).then((r) => r.user);

export const fetchUsers = () => request<User[]>('GET', '/api/users');
export const createUser = (input: UserInput) => request<User>('POST', '/api/users', input);
/** The user's name stays in the history as it is; deactivating keeps the account instead. */
export const deleteUser = (id: string) => request<void>('DELETE', `/api/users/${id}`);
export const updateUser = (id: string, input: Partial<UserInput>) =>
  request<User>('PUT', `/api/users/${id}`, input);

/** `color`: not sent in the SharePoint version (a top unit's colour is set on its own, see setUnitColor). */
type UnitInput = { name: string; parentId: string; color?: string; order: string | number; icon: string };
type CategoryInput = {
  name: string; color: string; edgesOnly: boolean; colorsDay: boolean;
  /** SharePoint version only (a server version gap): see Category.ownerUnit. */
  ownerUnit?: string; ownerScope?: CategoryScope;
  /** SharePoint version only (a server version gap): see Category.needsLocation. */
  needsLocation?: boolean;
};

export const createUnit = (input: UnitInput) => request<Unit>('POST', '/api/units', input);
/** SharePoint version: marks a unit "דורשת אישור", or clears it - on its own, not with the unit's other fields. */
export const setUnitApproval = (id: string, needsApproval: boolean) =>
  request<Unit>('PUT', `/api/units/${id}/approval`, { needsApproval });
/**
 * SharePoint version: the colour of a unit, on its own and at once - an administrator's for a top
 * unit, an editor's choice for a unit beneath their own (null: "כמו המסגרת שמעל").
 */
export const setUnitColor = (id: string, color: string | null) =>
  request<{ unit: Unit; choices: NonNullable<SiteSettings['unitColorChoices']> }>('PUT', `/api/units/${id}/color`, { color });
export const updateUnit = (id: string, input: UnitInput) =>
  request<Unit>('PUT', `/api/units/${id}`, input);
/** With `withEvents`, the unit's events are deleted along with it. */
export const deleteUnit = (id: string, withEvents = false) =>
  request<void>('DELETE', `/api/units/${id}${withEvents ? '?withEvents=1' : ''}`);

// ---------- "תעסוקה" (SharePoint version only; a server version gap) ----------

/** The spaces of the occupancy graph (none in the server version). */
export const fetchSpaces = () => (FILE_ONLY ? request<Space[]>('GET', '/api/spaces') : Promise.resolve([] as Space[]));
type SpaceInput = { name: string; unitId: string; classification: LocationClassification; active: boolean };
export const createSpace = (input: SpaceInput) => request<Space>('POST', '/api/spaces', input);
export const updateSpace = (id: string, input: Partial<SpaceInput>) => request<Space>('PUT', `/api/spaces/${id}`, input);
/** An administrator's new order of the spaces (`ids` in their order; any not listed go after them). */
export const orderSpaces = (ids: string[]) => request<Space[]>('PUT', '/api/spaces/order', { ids });
/** Deletes a space - refused while it has stays in any plan. */
export const deleteSpace = (id: string) => request<void>('DELETE', `/api/spaces/${id}`);
/** The stays from today on that a space saved as given would no longer let in (a warning only). */
export const fetchSpaceNarrowing = (id: string, next: { unitId: string; classification: LocationClassification }) =>
  request<{ stays: Stay[] }>('POST', `/api/spaces/${id}/narrowing`, next);
/** The stays: a visitor, the approved plan only; anyone logged in, every plan (or `plan` alone). */
export const fetchStays = (plan?: Plan) =>
  (FILE_ONLY ? request<Stay[]>('GET', `/api/stays${plan ? `?plan=${plan}` : ''}`) : Promise.resolve([] as Stay[]));
/** An administrator marks a מסגרת "ניתן לשיבוץ", or clears it (its stays stay). */
export const setUnitSchedulable = (id: string, schedulable: boolean) => request<Unit>('PUT', `/api/units/${id}/schedulable`, { schedulable });
/** An administrator's colour for a מסגרת in the occupancy graph (null: the automatic one). */
export const setOccupancyColor = (id: string, color: string | null) => request<Unit>('PUT', `/api/units/${id}/occupancy-color`, { color });
/** The top מסגרות that own drafts B and C ('' for none). */
export const saveDraftOwners = (owners: { B?: string; C?: string }) =>
  request<NonNullable<SiteSettings['draftOwners']>>('PUT', '/api/occupancy/owners', owners);
/** The marks of the plans as the screen showed them (see planMarks): refused (409) when one changed since. */
type Seen = Partial<Record<Plan, string>>;
/** Approving draft A (an administrator): the approved plan becomes the same as it. */
/** `changed` false: the draft was the same as the approved plan - nothing was done. */
/** `year`: the year on screen - only its stays are approved (the approved plan's other years stay). */
export const approveDraftPlan = (plan: Draft, seen?: Seen, year?: number) =>
  request<{ changed: boolean }>('POST', `/api/occupancy/plans/${plan}/approve`, { seen, year });
/** "איפוס" of a draft, of the year on screen (`year`) only. */
export const resetDraftPlan = (plan: Draft, seen?: Seen, year?: number) => request<void>('POST', `/api/occupancy/plans/${plan}/reset`, { seen, year });
/**
 * A copy into a draft: from the approved plan (the draft replaced), or the part of draft B or C
 * merged in (`added`, `replaced`, `skipped` - its counts) - of the year on screen (`year`) only. `changed` false: nothing was done.
 */
export const copyIntoDraft = (plan: Draft, from: Plan, seen?: Seen, year?: number) =>
  request<{ changed: boolean; added?: number; replaced?: number; skipped?: number }>('POST', `/api/occupancy/plans/${plan}/copy`, { from, seen, year });
/** The one-time split of stays that cross the year (an administrator; see splitCrossingStays): how many were split. */
export const splitYearStays = () => request<{ split: number }>('POST', '/api/occupancy/split-years');
/** A new stay in a draft ("+" in the graph); every rule is checked again on saving. */
export const createStay = (stay: Pick<Stay, 'plan' | 'spaceId' | 'unitId' | 'start' | 'end'>) => request<Stay>('POST', '/api/stays', stay);
/** A stay moved, shortened or lengthened, on the version it was based on. */
export const updateStay = (id: string, change: Partial<Pick<Stay, 'spaceId' | 'unitId' | 'start' | 'end'>> & { version: number }) =>
  request<Stay>('PUT', `/api/stays/${id}`, change);
/** A handover: `first` ends the day before `date`, `second` starts on it - both saved together. */
export const handOverStays = (first: Stay, second: Stay, date: string) =>
  request<Stay[]>('POST', '/api/stays/handover', { first: first.id, second: second.id, date, firstVersion: first.version, secondVersion: second.version });
/** Deletes a stay, on the version the screen has (refused when it changed meanwhile). */
export const deleteStay = (stay: Stay) => request<void>('DELETE', `/api/stays/${stay.id}?version=${stay.version}`);
/** A column of the occupancy graph: a holiday (in its layer's colour), or an event marked "הצגה בתעסוקה". */
export interface OccupancyColumn {
  id: string;
  title: string;
  startDate: string;
  endDate: string;
  color?: string;
}
/** The holidays and the events marked "הצגה בתעסוקה" in a period - for everyone (none in the server version). */
export const fetchOccupancyColumns = (from: string, to: string) =>
  (FILE_ONLY
    ? request<{ holidays: OccupancyColumn[]; marked: OccupancyColumn[] }>('GET', `/api/occupancy/columns?${new URLSearchParams({ from, to })}`)
    : Promise.resolve({ holidays: [] as OccupancyColumn[], marked: [] as OccupancyColumn[] }));

export const createCategory = (input: CategoryInput) =>
  request<Category>('POST', '/api/categories', input);
export const updateCategory = (id: string, input: CategoryInput) =>
  request<Category>('PUT', `/api/categories/${id}`, input);
export const deleteCategory = (id: string) => request<void>('DELETE', `/api/categories/${id}`);

const XLSX_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

/** Saves a file made in the browser under the given name. */
function downloadFile(fileName: string, file: BlobPart, type: string) {
  const link = document.createElement('a');
  link.download = fileName;
  link.href = URL.createObjectURL(new Blob([file], { type }));
  document.body.appendChild(link);
  link.click();
  link.remove();
  setTimeout(() => URL.revokeObjectURL(link.href), 60_000);
}

/**
 * Server version only (the header's "ייצוא לאקסל"): downloads the events passing the filters as an
 * Excel file. The SharePoint version exports from the settings instead (see exportExcel).
 */
export function exportEvents(filters: Filters) {
  const link = document.createElement('a');
  link.download = `calendar-${israelIsoDate(new Date())}.xlsx`;
  link.href = `/api/export?${filterParams(filters)}`;
  document.body.appendChild(link);
  link.click();
  link.remove();
}

/** SharePoint version: what the settings' "ייצוא לאקסל" exports. */
export interface ExcelExportChoice { from: string; to: string; units: string[]; layers: string[] }

/** SharePoint version: downloads the events of the chosen dates, מסגרות and layers as an Excel file. */
export async function exportExcel(choice: ExcelExportChoice) {
  const file = await (await local()).backend.exportFile(choice);
  downloadFile(`calendar-${choice.from}-${choice.to}.xlsx`, file, XLSX_TYPE);
}

/** SharePoint version: downloads the empty Excel file for an import ("הורדת קובץ ריק לייבוא"). */
export async function downloadExcelTemplate() {
  const file = await (await local()).backend.templateFile();
  downloadFile('calendar-import.xlsx', file, XLSX_TYPE);
}

/** "הוספה ל-Outlook": an .ics text (see ics.ts) downloaded as a file of that name. */
export function downloadIcs(fileName: string, text: string) {
  downloadFile(fileName, text, 'text/calendar;charset=utf-8');
}

export interface ImportReport {
  added: number;
  invalid: { row: number; title: string; error: string }[];
  applied: boolean;
}

/** With `dryRun`, only reports what the file would do. */
export const importEvents = async (file: File, dryRun: boolean): Promise<ImportReport> =>
  FILE_ONLY
    ? (await local()).backend.importFile(await file.arrayBuffer(), dryRun)
    : send<ImportReport>(`/api/import${dryRun ? '?dryRun=1' : ''}`, {
        method: 'POST',
        headers: { 'content-type': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' },
        body: file,
      });

export interface Backup {
  name: string;
  size: number;
  /** ISO timestamp; only the day (YYYY-MM-DD) for a daily backup whose time could not be had (SharePoint version without REST). */
  savedAt: string;
  /**
   * A copy recorded by the site rather than a daily backup: saved just before a restore (so the
   * restore can be undone), before a risky action, or by hand ("גיבוי עכשיו").
   */
  beforeRestore: boolean;
  /** What the copy was kept before (SharePoint version); absent from the server version. */
  label?: string;
  /** SharePoint version: the events files that were damaged when the copy was kept - it lacks them. */
  partial?: string[];
}

export const fetchBackups = () => request<Backup[]>('GET', '/api/backups');
/** "גיבוי עכשיו" (SharePoint version only). */
export const backUpNow = () => request<void>('POST', '/api/backups');
export const restoreBackup = (name: string) =>
  request<void>('POST', `/api/backups/${encodeURIComponent(name)}/restore`);
/**
 * File-only version: restores one damaged events file alone from a backup (see SiteState.damaged).
 * `dryRun`: only how many events would come back. Resolves with that count.
 */
export const repairFromBackup = (name: string, file: string, dryRun: boolean) =>
  request<{ events: number }>(dryRun ? 'GET' : 'POST', `/api/backups/${encodeURIComponent(name)}/repair/${encodeURIComponent(file)}`);

export interface SharePointStatus {
  /** The folder the data is copied to; null when no SharePoint folder is configured. */
  folder: string | null;
  /** ISO timestamp of the last successful copy. */
  lastSavedAt?: string | null;
  error?: string | null;
}

export const fetchSharePointStatus = () => request<SharePointStatus>('GET', '/api/sharepoint');

export interface SiteState {
  /** A trial installation with sample content. */
  demo: boolean;
  /** File-only version in a folder that has no administrator yet: the first one must be created. */
  setup: boolean;
  /** File-only version: the folder still has the single data file of an earlier version, to be split. */
  split: boolean;
  /** File-only version: a later version of the site was uploaded since this page was loaded; nothing is saved until it is reloaded. */
  newVersion: boolean;
  /**
   * File-only version: the events files that could not be read just now (damaged), each with the
   * מסגרת its file is named for - null for the layers file - and the names of all the מסגרות whose
   * events it holds (the one it is named for first). The site goes on without them.
   */
  damaged: { file: string; unit: string | null; units: string[] | null }[];
}

export const fetchSiteState = () =>
  request<Partial<SiteState>>('GET', '/api/health').then((state) => ({
    demo: state.demo === true,
    setup: state.setup === true,
    split: state.split === true,
    newVersion: state.newVersion === true,
    damaged: (Array.isArray(state.damaged) ? state.damaged : []).map((file) => ({
      ...file,
      units: Array.isArray(file.units) ? file.units : file.unit === null ? null : [file.unit],
    })),
  }));

/** File-only version: splits the single data file of an earlier version into this version's files. */
export const splitDataFile = () => request<void>('POST', '/api/split');

/** Creates the first administrator of a new file-only installation, and logs in as them. */
export const setUpSite = (input: { username: string; fullName: string; password: string }) =>
  request<{ user: User }>('POST', '/api/setup', input).then((result) => result.user);

/** File-only version: calls `listener` when someone else's save is noticed. */
export async function onDataChanged(listener: () => void) {
  if (FILE_ONLY) (await local()).onDataChanged(listener);
}

/**
 * File-only version: `listener` hears false when reading the SharePoint folder starts failing, and
 * true when it succeeds again.
 */
export async function onReadState(listener: (ok: boolean) => void) {
  if (FILE_ONLY) (await local()).onReadState(listener);
}

/** What the saving in the background reports (see onSaveState). */
export interface SaveState {
  pending: number;
  failed?: string;
  /** With `failed`, for a new or changed event: the form as filled in, to open it again. */
  about?: { draft?: EventDraft; /** Who made the change: only they may open the form again. */ userId?: string };
}

/**
 * File-only version: event changes are shown at once and saved in the background. `listener`
 * hears how many are still being saved, and why one failed (it is then no longer shown) - or that a
 * saved event change was overwritten by someone else's save and could not be made again.
 */
export async function onSaveState(listener: (state: SaveState) => void) {
  if (FILE_ONLY) (await local()).onSaveState(listener as (state: { pending: number; failed?: string; about?: unknown }) => void);
}

export type { DataPanel, FileRow, Finding, HealthReport } from './files/health.ts';

/** File-only version (administrator): each data file's size, events, last save, revision and site version. */
export const fetchDataPanel = () => request<DataPanel>('GET', '/api/diagnostics/files');
/** File-only version (administrator): "בדיקת תקינות" - reads the files and reports what looks wrong, changing nothing. */
export const fetchHealthCheck = () => request<HealthReport>('GET', '/api/diagnostics/health');

/** File-only version: a description of the connection to the SharePoint folder, for troubleshooting. */
export const fetchDiagnostics = async () => (FILE_ONLY ? (await local()).diagnostics() : null);
