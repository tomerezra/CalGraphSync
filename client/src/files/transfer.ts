// Excel export and import. The Excel code is large and is only loaded when someone exports or
// imports.
import { newId } from './rules.ts';
import { type Context } from './context.ts';
import { filterEvents } from './filters.ts';
import type { ImportReport } from './excel.ts';

/** The events passing the filters, as an Excel file. Open to everyone, like viewing. */
export async function exportFile(ctx: Context, query: URLSearchParams): Promise<ArrayBuffer> {
  const { exportWorkbook } = await import('./excel.ts');
  const data = await ctx.data(true);
  return exportWorkbook(data, filterEvents(data, query, ctx.currentUser(data)));
}

/** Reports what an uploaded Excel file would change and, unless `dryRun`, makes the changes. */
export async function importFile(ctx: Context, file: ArrayBuffer, dryRun: boolean) {
  const { importRows, readImport } = await import('./excel.ts');
  const data = await ctx.data(true);
  const admin = ctx.requireAdmin(data);
  // New rows get their ids now, once: an import can touch many files, and is made again in full
  // when such a save is cut short - finding the rows it already added.
  const rows = (await readImport(file)).map((row) =>
    row.record.id ? row : { ...row, record: { ...row.record, id: newId('E') } },
  );
  const preview = importRows(rows, structuredClone(data), admin, true);
  // A dry run reports only. So does a file that changes nothing: the data file is not rewritten.
  if (dryRun || preview.added + preview.updated === 0) return { ...preview, applied: false };
  // A copy of all the data is kept first, when the import really adds or changes something.
  const report = await ctx.database.mutateWithCopy(
    (_before, done: ImportReport) => (done.added + done.updated > 0 ? 'לפני ייבוא מאקסל' : null),
    (draft) => importRows(rows, draft, ctx.requireAdmin(draft), false),
  );
  return { ...report, applied: true };
}
