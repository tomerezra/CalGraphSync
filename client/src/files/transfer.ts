// SharePoint version: the Excel events tool - export, the empty file for an import, and the import.
// For system administrators and editors (an editor's own מסגרות only); not for a visitor who is not
// logged in. The Excel code is large and is only loaded when it is used.
import { ApiError, newId } from './rules.ts';
import { type Context } from './context.ts';
import { binSince } from './events.ts';
import type { ImportReport } from './excel.ts';
import { excelOwners } from '../excelTool.ts';

/** What to export: the dates (YYYY-MM-DD, both days included) and the chosen מסגרות and layers. */
export interface ExportChoice { from: string; to: string; units: string[]; layers: string[] }

const DATE = /^\d{4}-\d{2}-\d{2}$/;

/**
 * The events of the chosen מסגרות and layers whose dates overlap the chosen dates, as an Excel file.
 * Only what the user may export counts (see excelOwners): never a holidays layer, nor an event whose
 * מסגרת or layer was deleted. The filters on screen play no part.
 */
export async function exportFile(ctx: Context, choice: ExportChoice): Promise<ArrayBuffer> {
  const { eventsWorkbook } = await import('./excel.ts');
  const data = await ctx.data(true);
  const user = ctx.requireUser(data);
  if (!DATE.test(choice.from ?? '') || !DATE.test(choice.to ?? '')) throw new ApiError(400, 'יש לבחור תאריכים');
  if (choice.to < choice.from) throw new ApiError(400, 'תאריך הסיום לפני תאריך ההתחלה');
  const owners = excelOwners(user, data.units, data.layers);
  const units = new Set(owners.units.map((unit) => unit.id).filter((id) => choice.units?.includes(id)));
  const layers = new Set(owners.layers.map((layer) => layer.id).filter((id) => choice.layers?.includes(id)));
  const events = data.events
    .filter((event) => (event.layerId ? layers.has(event.layerId) : units.has(event.unitId)))
    .filter((event) => event.startDate <= choice.to && event.endDate >= choice.from)
    .sort((a, b) =>
      a.startDate.localeCompare(b.startDate) || (a.startTime || '').localeCompare(b.startTime || '') || a.title.localeCompare(b.title, 'he'));
  return eventsWorkbook(data, user, events);
}

/** The empty file for an import: the columns and this user's dropdowns, without rows. */
export async function templateFile(ctx: Context): Promise<ArrayBuffer> {
  const { eventsWorkbook } = await import('./excel.ts');
  const data = await ctx.data(true);
  return eventsWorkbook(data, ctx.requireUser(data), []);
}

/**
 * Reports which rows of an uploaded Excel file would add events and, unless `dryRun`, adds them.
 * An import only adds new events (see importRows). A safety copy of all the data is kept first.
 */
export async function importFile(ctx: Context, file: ArrayBuffer, dryRun: boolean) {
  const { importRows, readImport } = await import('./excel.ts');
  const data = await ctx.data(true);
  const user = ctx.requireUser(data);
  // An import can add to any events file, and checks against them all.
  ctx.database.requireIntact(user.role);
  // Chosen now, once: an import can touch many files, and is made again in full when such a save is
  // cut short - finding the rows it already added by their ids. A recycle-bin record past its time
  // (no longer shown in the bin) does not count.
  const since = binSince();
  const now = new Date().toISOString();
  const rows = (await readImport(file)).map((row) => ({ ...row, id: newId('E') }));
  const preview = importRows(rows, structuredClone(data), user, true, since, now);
  // A dry run reports only. So does a file that adds nothing: the data file is not rewritten.
  if (dryRun || preview.added === 0) return { ...preview, applied: false };
  const report = await ctx.database.mutateWithCopy(
    (_before, done: ImportReport) => (done.added > 0 ? 'לפני ייבוא מאקסל' : null),
    (draft) => {
      // Still logged in, as the same user who asked: rows are never added in someone else's name.
      const acting = ctx.requireUser(draft);
      if (acting.id !== user.id) throw new ApiError(401, 'נדרשת התחברות');
      ctx.database.requireIntact(acting.role);
      return importRows(rows, draft, acting, false, since, now);
    },
  );
  return { ...report, applied: true };
}
