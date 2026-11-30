// The site's settings, its backups, and the state of the data files in the folder.
import { ApiError } from './rules.ts';
import { type Context, text } from './context.ts';
import type { SiteSettings } from '../types.ts';
import { isTableColor } from '../palette.ts';
import { OCCUPANCY_COLOR } from '../stayEvents.ts';

const MAX_SITE_NAME = 60;
const LOGO = /^data:image\/(png|jpeg|webp);base64,[A-Za-z0-9+/=]+$/;
const MAX_LOGO_LENGTH = 30000;

export async function health(ctx: Context) {
  const data = await ctx.database.read();
  // `setup` tells the site that this folder has no administrator yet; `split`, that it still
  // has the single data file of an earlier version, which an administrator is to split.
  // `newVersion`: a later version of the site has written the files since this page was loaded.
  const newer = await ctx.database.newerVersion();
  // `damaged`: the events files that could not be read, for the notice everyone sees.
  const damaged = await ctx.database.damagedFiles();
  return {
    ok: true, demo: false, setup: !data || data.users.length === 0, split: await ctx.database.needsSplit(),
    ...(newer ? { newVersion: true } : {}),
    ...(damaged.length ? { damaged } : {}),
  };
}

export async function split(ctx: Context) {
  ctx.requireAdmin(await ctx.data(true));
  await ctx.database.splitLegacy();
  return undefined;
}

/** The site settings as the page gets them: without the files' colour-model marker (see SiteSettings.colorModel). */
export function siteSettings(settings: SiteSettings): SiteSettings {
  const { colorModel: _marker, ...shown } = settings;
  return shown;
}

export function saveSettings(ctx: Context, body: any) {
  return ctx.database.mutate((draft) => {
    ctx.requireAdmin(draft);
    if (typeof body.siteName === 'string') {
      const name = text(body.siteName);
      if (name.length > MAX_SITE_NAME) throw new ApiError(400, `שם האתר ארוך מדי (עד ${MAX_SITE_NAME} תווים)`);
      draft.settings.siteName = name;
    }
    if (typeof body.siteLogo === 'string') {
      const logo = text(body.siteLogo);
      if (logo && (!LOGO.test(logo) || logo.length > MAX_LOGO_LENGTH)) throw new ApiError(400, 'הסמל אינו תמונה תקינה או שהוא גדול מדי');
      draft.settings.siteLogo = logo;
    }
    // "תעסוקה": the colour of the stays in the calendar - a colour of the table, or the default
    // (which, like "" or null, clears the choice).
    if (body.occupancyColor !== undefined) {
      const color = typeof body.occupancyColor === 'string' ? body.occupancyColor.trim().toLowerCase() : '';
      if (!color || color === OCCUPANCY_COLOR) delete draft.settings.occupancyColor;
      else if (isTableColor(color)) draft.settings.occupancyColor = color;
      else throw new ApiError(400, 'הצבע אינו מטבלת הצבעים');
    }
    return siteSettings(draft.settings);
  });
}

export async function listBackups(ctx: Context) {
  ctx.requireAdmin(await ctx.data(true));
  return ctx.database.listBackups();
}

/** "גיבוי עכשיו": an administrator keeps a copy of all the data, listed with the backups. */
export async function backUpNow(ctx: Context) {
  ctx.requireAdmin(await ctx.data(true));
  await ctx.database.backUpNow((draft) => void ctx.requireAdmin(draft));
  return undefined;
}

/** `encodedName` as it came in the address. */
export async function restoreBackup(ctx: Context, encodedName: string) {
  ctx.requireAdmin(await ctx.data(true));
  const name = decodeURIComponent(encodedName);
  if (!(await ctx.database.hasBackup(name))) throw new ApiError(404, 'הגיבוי לא נמצא');
  await ctx.database.restore(name);
  return undefined;
}

/**
 * Restoring one damaged events file alone from a backup (`encodedName`, `encodedFile` as they came
 * in the address; see Database.repairFile). `dryRun`: only how many events would come back.
 */
export async function repairFromBackup(ctx: Context, encodedName: string, encodedFile: string, dryRun: boolean) {
  ctx.requireAdmin(await ctx.data(true));
  const name = decodeURIComponent(encodedName);
  const file = decodeURIComponent(encodedFile);
  if (!(await ctx.database.hasBackup(name))) throw new ApiError(404, 'הגיבוי לא נמצא');
  if (dryRun) return { events: await ctx.database.repairCount(name, file) };
  return { events: await ctx.database.repairFile(name, file, (draft) => void ctx.requireAdmin(draft)) };
}
