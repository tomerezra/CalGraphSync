// The site's API, answered inside the browser. The screens ask for the same addresses as in the
// hosted version ("/api/events" and so on); here the answers are worked out from the data file in
// the SharePoint folder instead of by a server.
//
// Logins and permissions are checked here, in the browser. That keeps people from changing things
// by mistake and keeps units apart, but it is not a lock: anyone SharePoint lets write to the
// folder could change the data file directly.
//
// This file only routes each address to its topic: auth.ts (first run and logins), events.ts
// (events and the recycle bin), changes.ts (recent changes and an event's history), users.ts,
// units.ts (units, categories and statuses), layers.ts, locations.ts (places of the list), bookings.ts ("לוח מיקומים"),
// occupancy.ts ("תעסוקה": spaces, stays and plans), requests.ts (requests and approvals), settings.ts (settings, backups
// and the data files), health.ts (the diagnostics data panel and health check) and transfer.ts
// (Excel). What they share is in context.ts.
import { Database, newSiteData } from './database.ts';
import { ApiError, statusesOf } from './rules.ts';
import { Context, HASH_ROUNDS, type SessionStore } from './context.ts';
import { changePassword, logIn, logOut, type LoginFailures, me, saveDefaultFilter, setUp } from './auth.ts';
import { eventHistory, recentChanges } from './changes.ts';
import { createEvent, deleteEvent, deleteEvents, getEvent, listEvents, recycleBin, restoreEvent, updateEvent } from './events.ts';
import { createUser, deleteUser, listUsers, updateUser } from './users.ts';
import { deleteCategory, deleteStatus, deleteUnit, saveCategory, saveStatus, saveUnit, saveUnitColor, setUnitApproval } from './units.ts';
import { addHolidays, deleteLayer, saveLayer } from './layers.ts';
import { deleteLocation, formClashes, listLocations, locationNarrowing, locationUsage, saveLocation } from './locations.ts';
import { proposedFrom } from './requests.ts';
import { locationBookings } from './bookings.ts';
import { approveAll, createRequest, decideRequest, listRequests } from './requests.ts';
import { backUpNow, health, listBackups, repairFromBackup, restoreBackup, saveSettings, siteSettings, split } from './settings.ts';
import { type ExportChoice, exportFile, importFile, templateFile } from './transfer.ts';
import { dataPanel, healthCheck } from './health.ts';
import {
  approvePlan, copyIntoPlan, createStay, deleteSpace, deleteStay, handOver, listSpaces, listStays, occupancyColumns, orderSpaces, resetPlan, saveDraftOwners, saveSpace,
  setOccupancyColor, setUnitSchedulable, splitYearStays, updateStay,
  spaceNarrowing,
} from './occupancy.ts';
import { shownOthersOf } from '../audience.ts';

export type { SessionStore } from './context.ts';
export { namesOf, splitApproval } from './changes.ts';

const MUST_CHANGE_PASSWORD = 'יש לבחור סיסמה אישית לפני שממשיכים';

interface Request {
  method: string;
  path: string;
  query: URLSearchParams;
  body: any;
}

const byOrder = <T extends { order: number | null }>(rows: T[]) => [...rows].sort((a, b) => (a.order ?? 0) - (b.order ?? 0));

export class Backend {
  private ctx: Context;
  private failures: LoginFailures = new Map();

  /** Event changes are saved in the background unless `waitForSaves` (used by tests of the saving itself). */
  constructor(database: Database, session: SessionStore, rounds = HASH_ROUNDS, waitForSaves = false) {
    this.ctx = new Context(database, session, rounds, waitForSaves);
  }

  /** Answers one request of the site. Throws ApiError with the same statuses a server would send. */
  async handle(method: string, url: string, body?: any): Promise<any> {
    const ctx = this.ctx;
    const parsed = new URL(url, 'http://local');
    const request: Request = { method, path: parsed.pathname.replace(/^\/api/, ''), query: parsed.searchParams, body: body ?? {} };
    if (method === 'GET' || ['/auth/password', '/auth/logout', '/auth/login', '/setup', '/split'].includes(request.path)) return this.route(request);
    // A change: one fresh look at the folder first - who is asking may have been logged out
    // meanwhile (a password changed in another browser), and someone else may just have saved.
    // Held for the rest of the request (see Database.holdLook), which reads the folder again only
    // when it must - except for the logins (/auth/), which do not hold it.
    const holds = !request.path.startsWith('/auth/');
    const data = (holds ? await ctx.database.holdLook() : await ctx.database.look()) ?? newSiteData();
    try {
      // A user still on a password an administrator gave may look, change the password or log out - nothing else.
      if (ctx.currentUser(data)?.mustChangePassword) throw new ApiError(403, MUST_CHANGE_PASSWORD);
      return await this.route(request);
    } finally {
      if (holds) ctx.database.releaseLook();
    }
  }

  /** Sends one request to the topic module that answers it. */
  private async route(request: Request): Promise<any> {
    const ctx = this.ctx;
    const { method } = request;
    const route = (m: string, pattern: RegExp) => (method === m ? request.path.match(pattern) : null);
    let match: RegExpMatchArray | null;

    if (route('GET', /^\/health$/)) return health(ctx);
    if (route('POST', /^\/split$/)) return split(ctx);
    if (route('POST', /^\/setup$/)) return setUp(ctx, request.body);

    if (route('GET', /^\/auth\/me$/)) return me(ctx);
    if (route('POST', /^\/auth\/login$/)) return logIn(ctx, this.failures, request.body);
    if (route('POST', /^\/auth\/logout$/)) return logOut(ctx);
    if (route('POST', /^\/auth\/password$/)) return changePassword(ctx, request.body);
    if (route('PUT', /^\/auth\/default-filter$/)) return saveDefaultFilter(ctx, request.body);

    if (route('GET', /^\/units$/)) return (await ctx.data()).units;
    if (route('GET', /^\/categories$/)) return (await ctx.data()).categories;
    if (route('GET', /^\/events$/)) return listEvents(ctx, request.query);
    if (route('GET', /^\/changes$/)) return recentChanges(ctx, shownOthersOf(request.query));
    if ((match = route('GET', /^\/events\/([^/]+)\/history$/))) return eventHistory(ctx, match[1], shownOthersOf(request.query));
    if ((match = route('GET', /^\/events\/([^/]+)$/))) return getEvent(ctx, match[1]);

    if (route('POST', /^\/events$/)) return createEvent(ctx, request.body);
    if ((match = route('PUT', /^\/events\/([^/]+)$/))) return updateEvent(ctx, match[1], request.body);
    if ((match = route('DELETE', /^\/events\/([^/]+)$/))) return deleteEvent(ctx, match[1]);
    if (route('POST', /^\/events\/delete-many$/)) return deleteEvents(ctx, request.body);
    if (route('GET', /^\/deleted$/)) return recycleBin(ctx);
    if ((match = route('POST', /^\/deleted\/([^/]+)\/restore$/))) return restoreEvent(ctx, match[1], request.body);

    if (route('GET', /^\/users$/)) return listUsers(ctx);
    if (route('POST', /^\/users$/)) return createUser(ctx, request.body);
    if ((match = route('PUT', /^\/users\/([^/]+)$/))) return updateUser(ctx, match[1], request.body);
    if ((match = route('DELETE', /^\/users\/([^/]+)$/))) return deleteUser(ctx, match[1]);

    if (route('POST', /^\/units$/)) return saveUnit(ctx, null, request.body);
    if ((match = route('PUT', /^\/units\/([^/]+)$/))) return saveUnit(ctx, match[1], request.body);
    if ((match = route('PUT', /^\/units\/([^/]+)\/approval$/))) return setUnitApproval(ctx, match[1], request.body);
    if ((match = route('PUT', /^\/units\/([^/]+)\/color$/))) return saveUnitColor(ctx, match[1], request.body);
    if ((match = route('PUT', /^\/units\/([^/]+)\/schedulable$/))) return setUnitSchedulable(ctx, match[1], request.body);
    if ((match = route('PUT', /^\/units\/([^/]+)\/occupancy-color$/))) return setOccupancyColor(ctx, match[1], request.body);
    if ((match = route('DELETE', /^\/units\/([^/]+)$/))) return deleteUnit(ctx, match[1], request.query.get('withEvents') === '1');
    if (route('POST', /^\/categories$/)) return saveCategory(ctx, null, request.body);
    if ((match = route('PUT', /^\/categories\/([^/]+)$/))) return saveCategory(ctx, match[1], request.body);
    if ((match = route('DELETE', /^\/categories\/([^/]+)$/))) return deleteCategory(ctx, match[1]);

    if (route('GET', /^\/statuses$/)) return statusesOf(await ctx.data());
    if (route('POST', /^\/statuses$/)) return saveStatus(ctx, null, request.body);
    if ((match = route('PUT', /^\/statuses\/([^/]+)$/))) return saveStatus(ctx, match[1], request.body);
    if ((match = route('DELETE', /^\/statuses\/([^/]+)$/))) return deleteStatus(ctx, match[1]);

    if (route('GET', /^\/layers$/)) return byOrder((await ctx.data()).layers);
    if (route('POST', /^\/layers$/)) return saveLayer(ctx, null, request.body);
    if ((match = route('PUT', /^\/layers\/([^/]+)$/))) return saveLayer(ctx, match[1], request.body);
    if ((match = route('DELETE', /^\/layers\/([^/]+)$/))) return deleteLayer(ctx, match[1], request.query.get('withEvents') === '1');
    if ((match = route('POST', /^\/layers\/([^/]+)\/holidays$/))) return addHolidays(ctx, match[1], request.body);

    if (route('GET', /^\/locations$/)) return listLocations(ctx);
    if (route('GET', /^\/locations\/bookings$/)) return locationBookings(ctx, request.query);
    if (route('POST', /^\/locations\/clashes$/)) return formClashes(ctx, request.body, proposedFrom);
    if (route('POST', /^\/locations$/)) return saveLocation(ctx, null, request.body);
    if ((match = route('GET', /^\/locations\/([^/]+)\/usage$/))) return locationUsage(ctx, match[1]);
    if ((match = route('POST', /^\/locations\/([^/]+)\/narrowing$/))) return locationNarrowing(ctx, match[1], request.body);
    if ((match = route('PUT', /^\/locations\/([^/]+)$/))) return saveLocation(ctx, match[1], request.body);
    if ((match = route('DELETE', /^\/locations\/([^/]+)$/))) return deleteLocation(ctx, match[1]);

    // "תעסוקה" (see occupancy.ts).
    if (route('GET', /^\/spaces$/)) return listSpaces(ctx);
    if (route('POST', /^\/spaces$/)) return saveSpace(ctx, null, request.body);
    if ((match = route('POST', /^\/spaces\/([^/]+)\/narrowing$/))) return spaceNarrowing(ctx, match[1], request.body);
    // Before "/spaces/<id>": "order" is not a space's id.
    if (route('PUT', /^\/spaces\/order$/)) return orderSpaces(ctx, request.body);
    if ((match = route('PUT', /^\/spaces\/([^/]+)$/))) return saveSpace(ctx, match[1], request.body);
    if ((match = route('DELETE', /^\/spaces\/([^/]+)$/))) return deleteSpace(ctx, match[1]);
    if (route('GET', /^\/stays$/)) return listStays(ctx, request.query);
    if (route('POST', /^\/stays$/)) return createStay(ctx, request.body);
    if (route('POST', /^\/stays\/handover$/)) return handOver(ctx, request.body);
    if ((match = route('PUT', /^\/stays\/([^/]+)$/))) return updateStay(ctx, match[1], request.body);
    if ((match = route('DELETE', /^\/stays\/([^/]+)$/))) return deleteStay(ctx, match[1], request.query);
    if (route('GET', /^\/occupancy\/columns$/)) return occupancyColumns(ctx, request.query);
    if (route('PUT', /^\/occupancy\/owners$/)) return saveDraftOwners(ctx, request.body);
    if ((match = route('POST', /^\/occupancy\/plans\/([^/]+)\/approve$/))) return approvePlan(ctx, match[1], request.body);
    if ((match = route('POST', /^\/occupancy\/plans\/([^/]+)\/reset$/))) return resetPlan(ctx, match[1], request.body);
    if ((match = route('POST', /^\/occupancy\/plans\/([^/]+)\/copy$/))) return copyIntoPlan(ctx, match[1], request.body);
    if (route('POST', /^\/occupancy\/split-years$/)) return splitYearStays(ctx);

    if (route('GET', /^\/requests$/)) return listRequests(ctx);
    if (route('POST', /^\/requests$/)) return createRequest(ctx, request.body);
    if (route('POST', /^\/requests\/approve-all$/)) return approveAll(ctx, request.body);
    if ((match = route('POST', /^\/requests\/([^/]+)\/(approve|reject)$/))) {
      return decideRequest(ctx, match[1], match[2], request.body);
    }

    if (route('GET', /^\/settings$/)) return siteSettings((await ctx.data()).settings);
    if (route('PUT', /^\/settings$/)) return saveSettings(ctx, request.body);

    if (route('GET', /^\/backups$/)) return listBackups(ctx);
    if (route('POST', /^\/backups$/)) return backUpNow(ctx);
    if ((match = route('POST', /^\/backups\/([^/]+)\/restore$/))) return restoreBackup(ctx, match[1]);
    if ((match = route('GET', /^\/backups\/([^/]+)\/repair\/([^/]+)$/))) return repairFromBackup(ctx, match[1], match[2], true);
    if ((match = route('POST', /^\/backups\/([^/]+)\/repair\/([^/]+)$/))) return repairFromBackup(ctx, match[1], match[2], false);
    if (route('GET', /^\/diagnostics\/files$/)) return dataPanel(ctx);
    if (route('GET', /^\/diagnostics\/health$/)) return healthCheck(ctx);
    // The "SharePoint folder" panel of the hosted version does not apply: the folder is the data.
    if (route('GET', /^\/sharepoint$/)) return { folder: null };

    throw new ApiError(404, 'הנתיב לא נמצא');
  }

  // ---------- Excel ----------

  /**
   * The events of the chosen dates, מסגרות and layers, as an Excel file (see exportFile). For a
   * logged-in user.
   */
  async exportFile(choice: ExportChoice): Promise<ArrayBuffer> {
    return exportFile(this.ctx, choice);
  }

  /** The empty Excel file for an import, with this user's dropdowns. */
  async templateFile(): Promise<ArrayBuffer> {
    return templateFile(this.ctx);
  }

  /** Reports which rows of an uploaded Excel file would add events and, unless `dryRun`, adds them. */
  async importFile(file: ArrayBuffer, dryRun: boolean) {
    return importFile(this.ctx, file, dryRun);
  }
}
