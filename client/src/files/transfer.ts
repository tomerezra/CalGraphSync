// Excel export and import. The Excel code is large and is only loaded when someone exports or
// imports.
import { newId } from './rules.ts';
import { type Context } from './context.ts';
import { filterEvents } from './filters.ts';
import { binSince } from './events.ts';
import type { ImportReport } from './excel.ts';

/** The events passing the filters, as an Excel file. Open to everyone, like viewing. */
export async function exportFile(ctx: Context, query: URLSearchParams): Promise<ArrayBuffer> {
  const { exportWorkbook } = await import('./excel.ts');
  const data = await ctx.data(true);
  return exportWorkbook(data, filterEvents(data, query, ctx.currentUser(data)));
}

/**
 * Reports which rows of an uploaded Excel file would add events and, unless `dryRun`, adds them.
 * An import only adds new events (see importRows).
 */
export async function importFile(ctx: Context, file: ArrayBuffer, dryRun: boolean) {
  const { importRows, readImport } = await import('./excel.ts');
  const data = await ctx.data(true);
  const admin = ctx.requireAdmin(data);
  // An import can add to any events file, and checks against them all.
  ctx.database.requireIntact();
  // New rows get their ids now, once: an import can touch many files, and is made again in full
  // when such a save is cut short - finding the rows it already added. A row whose id is neither on
  // the site nor in the recycle bin is a new event too, under a new id (the same one for each row
  // with that id, so that the file's own repeat is still caught), so as not to clash with anything.
  // A recycle-bin record past its time (no longer shown in the bin) does not count.
  const since = binSince();
  const known = new Set([
    ...data.events.map((event) => event.id),
    ...data.deleted.filter((record) => record.deletedAt > since).map((record) => record.event.id),
  ]);
  const given = new Map<string, string>();
  const fresh = new Set<string>();
  const rows = (await readImport(file)).map((row) => {
    if (row.record.id && known.has(row.record.id)) return row;
    const key = row.record.id || `row ${row.row}`;
    if (!given.has(key)) given.set(key, newId('E'));
    const id = given.get(key)!;
    fresh.add(id);
    return { ...row, record: { ...row.record, id } };
  });
  const preview = importRows(rows, structuredClone(data), admin, true, fresh, since);
  // A dry run reports only. So does a file that adds nothing: the data file is not rewritten.
  if (dryRun || preview.added === 0) return { ...preview, applied: false };
  // A copy of all the data is kept first, when the import really adds something.
  const report = await ctx.database.mutateWithCopy(
    (_before, done: ImportReport) => (done.added > 0 ? 'לפני ייבוא מאקסל' : null),
    (draft) => {
      const admin = ctx.requireAdmin(draft);
      ctx.database.requireIntact();
      return importRows(rows, draft, admin, false, fresh, since);
    },
  );
  return { ...report, applied: true };
}
