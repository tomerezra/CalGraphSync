import { type ReactNode, useCallback, useEffect, useMemo, useRef, useState } from 'react';
import {
  type Backup, backUpNow, type DataPanel, downloadExcelTemplate, exportExcel, fetchBackups, fetchDataPanel, fetchHealthCheck, FILE_ONLY,
  fetchDiagnostics, fetchSharePointStatus, fetchSiteState, fetchUnits, type HealthReport, type SiteState, importEvents, type ImportReport,
  repairFromBackup, restoreBackup, type SharePointStatus,
} from './api';
import { israelIsoDate, showDate, showStamp } from './dates';
import { DateField } from './DateField';
import { FilterPanel } from './FilterPanel';
import { exportChoice, exportColumns, exportKeys, exportSummary, exportWording, listCounts, NOTHING_EXPORTED, setAllItems } from './filterLists';
import { currentMonthRange, excelOwners, exportPickUnits } from './excelTool';
import { errorClass } from './notices';
import { message as errorMessage } from './helpers';
import { KEPT_COPIES, SPACES_FILE } from './files/database.ts';
import {
  NO_PROBLEMS, repairConfirmParts, REPAIR_DONE, REPAIR_EMPTY, REPAIR_TITLE, restoreDamagedNote, UNUSED_NOT_CHECKED,
} from './files/rules.ts';
import { namesOfFile } from './files/dataFiles.ts';
import type { Layer, Unit, User } from './types';

const message = (error: unknown) => errorMessage(error, 'הפעולה נכשלה');

/** When a backup was saved. Only its day, for a daily backup whose time could not be had (YYYY-MM-DD). */
function savedAt(value: string) {
  return /^\d{4}-\d{2}-\d{2}$/.test(value) ? showDate(value) : showStamp(value);
}

/** "512 KB", "1.4 MB". */
export function showSize(bytes: number) {
  if (bytes < 1024 * 1024) return `${Math.max(1, Math.round(bytes / 1024))} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
}

/** What a backup is, as listed. */
const backupKind = (backup: Backup) => (backup.beforeRestore ? (backup.label ?? 'המצב שלפני שחזור') : 'גיבוי יומי');

/**
 * SharePoint version, while an events file is damaged: restoring that file alone from a backup
 * (see Database.repairFile). Copies that lack the file (Backup.partial) are not offered; a backup
 * with nothing to bring back says so and cannot be confirmed.
 */
function RepairDamaged({ damaged, backups, onDone }: {
  damaged: SiteState['damaged'][number];
  backups: Backup[];
  onDone: (text: string) => void;
}) {
  const { file, units: unit } = damaged;
  const [open, setOpen] = useState(false);
  const [chosen, setChosen] = useState('');
  const chosenRef = useRef('');
  const [count, setCount] = useState<number | null>(null);
  const [error, setError] = useState<string | null>(null);
  const [busy, setBusy] = useState(false);
  const usable = backups.filter((backup) => !backup.partial?.includes(file));

  function close() {
    setOpen(false);
    setChosen('');
    chosenRef.current = '';
    setCount(null);
    setError(null);
  }

  function choose(name: string) {
    setChosen(name);
    chosenRef.current = name;
    setCount(null);
    setError(null);
    if (!name) return;
    // Only the answer about the backup still chosen counts.
    repairFromBackup(name, file, true).then(
      (answer) => chosenRef.current === name && setCount(answer.events),
      (e) => chosenRef.current === name && setError(message(e)),
    );
  }

  async function repair() {
    setBusy(true);
    setError(null);
    try {
      const { events } = await repairFromBackup(chosen, file, false);
      close();
      onDone(REPAIR_DONE(unit, events));
    } catch (e) {
      setError(message(e));
    } finally {
      setBusy(false);
    }
  }

  if (!open) {
    return (
      <p className="repair-damaged">
        <button type="button" onClick={() => setOpen(true)}>{REPAIR_TITLE(unit)}</button>
      </p>
    );
  }
  const confirm = count !== null && count > 0 ? repairConfirmParts(unit, count) : null;
  return (
    <div className="report repair-damaged">
      <h3>{REPAIR_TITLE(unit)}</h3>
      {usable.length ? (
        <label>
          גיבוי:
          <select value={chosen} disabled={busy} onChange={(e) => choose(e.target.value)}>
            <option value="">בחירת גיבוי</option>
            {usable.map((backup) => (
              <option key={backup.name} value={backup.name}>{savedAt(backup.savedAt)} · {backupKind(backup)}</option>
            ))}
          </select>
        </label>
      ) : (
        <p className="hint">אין גיבוי שאפשר לשחזר ממנו את המופעים האלה.</p>
      )}
      {count === 0 && <p className="error warning" role="status">{REPAIR_EMPTY(unit)}</p>}
      {error && <p className="error" role="status">{error}</p>}
      {confirm && (
        <div className="repair-confirm">
          <p><strong>{confirm.question}</strong></p>
          <p>{confirm.kept}</p>
          <p>לא יחזרו:</p>
          <ul>
            {confirm.notBack.map((line) => <li key={line}>{line}</li>)}
          </ul>
        </div>
      )}
      <footer>
        {confirm && (
          <button type="button" className="danger" disabled={busy} onClick={repair}>{busy ? 'משחזר…' : 'כן, לשחזר'}</button>
        )}
        <button type="button" disabled={busy} onClick={close}>ביטול</button>
      </footer>
    </div>
  );
}

/**
 * SharePoint version: the data files at a glance, and "בדיקת תקינות", which only reports - a line
 * about an event opens it.
 */
function DataFilesPanel({ backups, onOpenEvent }: { backups: Backup[]; onOpenEvent?: (eventId: string) => void }) {
  // Either the table or the reason it could not be read - never an old table under a new error.
  const [loaded, setLoaded] = useState<{ panel: DataPanel; error?: undefined } | { panel?: undefined; error: string } | null>(null);
  const panel = loaded?.panel ?? null;
  const panelError = loaded?.error ?? null;
  const [report, setReport] = useState<HealthReport | null>(null);
  const [checking, setChecking] = useState(false);
  const [checkError, setCheckError] = useState<string | null>(null);

  const load = useCallback(() => {
    fetchDataPanel().then((read) => setLoaded({ panel: read }), (e) => setLoaded({ error: message(e) }));
  }, []);
  // Read again whenever the backups list is (after an import, a restore or "גיבוי עכשיו").
  useEffect(load, [load, backups]);

  async function check() {
    setChecking(true);
    setCheckError(null);
    setReport(null);
    try {
      setReport(await fetchHealthCheck());
    } catch (e) {
      setCheckError(message(e));
    } finally {
      setChecking(false);
    }
  }

  const events = panel?.files.reduce((sum, file) => sum + (file.events ?? 0), 0) ?? 0;
  const copies = backups.filter((backup) => backup.beforeRestore).length;
  return (
    <div className="panel">
      <header>
        <h2>נתוני הקבצים</h2>
        <span>
          <button type="button" onClick={load}>רענון</button>{' '}
          <button type="button" disabled={checking} onClick={check}>{checking ? 'בודק…' : 'בדיקת תקינות'}</button>
        </span>
      </header>
      <p className="hint">
        קובצי הנתונים שבתיקייה. "בדיקת תקינות" רק בודקת ומדווחת, ואינה משנה דבר.
      </p>
      {panelError && <p className={errorClass(panelError)} role="alert">{panelError}</p>}
      {panel && (
        <>
          <div className="table-wrap">
            <table className="data-files">
              <thead>
                <tr>
                  <th>קובץ</th>
                  <th>גודל</th>
                  <th>מופעים</th>
                  <th>שמירה אחרונה</th>
                  <th>גרסת האתר</th>
                  <th>מספר שמירות</th>
                </tr>
              </thead>
              <tbody>
                {panel.files.map((file) => (
                  <tr key={file.name}>
                    <td>
                      <span dir="ltr">{file.name}</span>
                      {file.state === 'missing' && <span className="hint"> · טרם נוצר (אין בו נתונים)</span>}
                      {file.state === 'damaged' && <span className="hint damaged-mark"> · פגום (לא ניתן לקרוא אותו)</span>}
                    </td>
                    <td>{file.size === null ? '—' : <span dir="ltr">{showSize(file.size)}</span>}</td>
                    <td>{file.events === null ? '—' : file.events}</td>
                    <td>{file.modified ? showStamp(file.modified) : '—'}</td>
                    <td>{file.siteVersion || '—'}</td>
                    <td>{file.revision ?? '—'}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
          <ul className="counts">
            <li><strong>{panel.files.length}</strong> קבצי נתונים</li>
            <li><strong>{events}</strong> מופעים בקבצים</li>
            <li><strong>{backups.length - copies}</strong> גיבויים יומיים</li>
            <li><strong>{copies}</strong> עותקי ביטחון</li>
          </ul>
        </>
      )}
      {checkError && <p className={errorClass(checkError)} role="alert">{checkError}</p>}
      {report && (
        <div className={report.findings.length ? 'report' : 'report success'} role="status">
          <h3>תוצאות בדיקת התקינות</h3>
          {report.findings.length ? (
            <ul className="findings">
              {report.findings.map((finding, index) => (
                <li key={index}>
                  {finding.eventId && onOpenEvent ? (
                    <button type="button" className="link" onClick={() => onOpenEvent(finding.eventId!)}>{finding.text}</button>
                  ) : finding.text}
                </li>
              ))}
            </ul>
          ) : <p>{NO_PROBLEMS}</p>}
          {!report.unusedChecked && <p className="hint">{UNUSED_NOT_CHECKED}</p>}
        </div>
      )}
    </div>
  );
}

function Counts({ report }: { report: ImportReport }) {
  return (
    <ul className="counts">
      <li><strong>{report.added}</strong> {report.added === 1 ? 'מופע חדש' : 'מופעים חדשים'}</li>
      <li className={report.invalid.length ? 'bad' : undefined}>
        <strong>{report.invalid.length}</strong> {report.invalid.length === 1 ? 'שורה שתדולג' : 'שורות שידולגו'}
      </li>
    </ul>
  );
}

/**
 * Choosing an Excel file to import: a report of what it would do first, then the import itself.
 * `asButton` (SharePoint version): a "ייבוא מאקסל" button opens the file chooser.
 */
function ImportPart({ asButton, before, onImported }: { asButton: boolean; before?: ReactNode; onImported: () => void }) {
  const input = useRef<HTMLInputElement>(null);
  const [file, setFile] = useState<File | null>(null);
  const [preview, setPreview] = useState<ImportReport | null>(null);
  const [done, setDone] = useState<ImportReport | null>(null);
  const [importError, setImportError] = useState<string | null>(null);
  const [busy, setBusy] = useState(false);

  function reset() {
    setFile(null);
    setPreview(null);
    if (input.current) input.current.value = '';
  }

  async function choose(chosen: File | undefined) {
    reset();
    setDone(null);
    setImportError(null);
    if (!chosen) return;
    setBusy(true);
    try {
      setPreview(await importEvents(chosen, true));
      setFile(chosen);
    } catch (e) {
      setImportError(message(e));
      if (input.current) input.current.value = '';
    } finally {
      setBusy(false);
    }
  }

  async function apply() {
    if (!file) return;
    setBusy(true);
    try {
      setDone(await importEvents(file, false));
      reset();
      onImported();
    } catch (e) {
      setImportError(message(e));
    } finally {
      setBusy(false);
    }
  }

  return (
    <>
      <div className={asButton ? 'excel-buttons' : undefined}>
        {before}
        <input
          ref={input}
          type="file"
          accept=".xlsx"
          aria-label="קובץ אקסל לייבוא"
          hidden={asButton}
          disabled={busy}
          onChange={(e) => choose(e.target.files?.[0])}
        />
        {asButton && (
          <button type="button" disabled={busy} onClick={() => input.current?.click()}>ייבוא מאקסל</button>
        )}
      </div>

      {importError && <p className={errorClass(importError)} role="alert">{importError}</p>}

      {preview && (
        <div className="report">
          <h3>מה יקרה אם הקובץ ייובא</h3>
          <Counts report={preview} />
          {preview.invalid.length > 0 && (
            <>
              <p className="hint">
                {preview.invalid.length === 1 ? 'השורה הזו תדולג.' : 'השורות האלה ידולגו.'}
                {preview.added > 0 && ' שאר השורות ייובאו.'}
              </p>
              <div className="table-wrap">
                <table>
                  <thead>
                    <tr>
                      <th>שורה בקובץ</th>
                      <th>כותרת</th>
                      <th>הסיבה</th>
                    </tr>
                  </thead>
                  <tbody>
                    {preview.invalid.map((bad) => (
                      <tr key={bad.row}>
                        <td>{bad.row}</td>
                        <td>{bad.title || '—'}</td>
                        <td>{bad.error}</td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </>
          )}
          <footer>
            <button
              type="button"
              className="primary"
              disabled={busy || preview.added === 0}
              onClick={apply}
            >
              ביצוע הייבוא
            </button>
            <button type="button" onClick={reset}>ביטול</button>
            {preview.added === 0 && <span className="hint">אין בקובץ מופעים חדשים לייבא.</span>}
          </footer>
        </div>
      )}

      {done && (
        <div className="report success" role="status">
          <h3>הייבוא בוצע</h3>
          <p>
            {done.added === 1 ? 'נוסף מופע אחד.' : `נוספו ${done.added} מופעים.`}
            {done.invalid.length === 1 && ' שורה אחת דולגה.'}
            {done.invalid.length > 1 && ` ${done.invalid.length} שורות דולגו.`}
          </p>
        </div>
      )}
    </>
  );
}

/**
 * SharePoint version: "ייבוא וייצוא לאקסל" - the export of chosen dates and מסגרות (everything the
 * user may export is chosen at first; the filters on screen play no part), the empty file and the
 * import. For system administrators and editors (an editor's own מסגרות only, see excelOwners).
 */
function ExcelPanel({ units, viewerUnits, layers, currentUser, onImported }: {
  units: Unit[];
  /** The units in the colours the user sees (see unitsForViewer): the picker's colours only. */
  viewerUnits: Unit[];
  layers: Layer[];
  currentUser: User;
  onImported: () => void;
}) {
  const owners = useMemo(() => excelOwners(currentUser, units, layers), [currentUser, units, layers]);
  const [range, setRange] = useState(() => currentMonthRange(israelIsoDate(Date.now())));
  const [invalid, setInvalid] = useState({ from: false, to: false });
  // What was unticked (keys, see exportKeys); everything else is chosen (so is a מסגרת added meanwhile).
  const [unticked, setUnticked] = useState<string[]>([]);
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState<string | null>(null);

  // The picker "מה לייצא" (the filter panel, see filterLists.ts): the layers with their colours, and
  // the מסגרות the user may export as a tree (an editor's own מסגרת is the top of theirs).
  const pickLayers = useMemo(() => {
    const byId = new Map(layers.map((layer) => [layer.id, layer]));
    return owners.layers.map((layer) => ({ id: layer.id, name: layer.name, color: byId.get(layer.id)?.color }));
  }, [owners, layers]);
  // In the colours the user sees, as in the filter bar (see exportPickUnits).
  const pickUnits = useMemo(
    () => exportPickUnits(units, viewerUnits, new Set(owners.units.map((unit) => unit.id))),
    [owners, units, viewerUnits],
  );
  // Layers first, then the מסגרות in tree order.
  const keys = exportKeys(pickLayers, pickUnits);
  const chosen = keys.filter((key) => !unticked.includes(key));
  // An editor has no layers to export: the wording speaks of מסגרות only.
  const wording = exportWording(pickLayers.length > 0);
  const datesWrong = !invalid.from && !invalid.to && !!range.from && !!range.to && range.to < range.from;
  const ready = !invalid.from && !invalid.to && !!range.from && !!range.to && !datesWrong && chosen.length > 0;

  async function run(action: () => Promise<void>) {
    setBusy(true);
    setError(null);
    try {
      await action();
    } catch (e) {
      setError(message(e));
    } finally {
      setBusy(false);
    }
  }

  const exportChosen = () => run(() => exportExcel({
    from: range.from,
    to: range.to,
    ...exportChoice(chosen),
  }));

  return (
    <div className="panel excel-panel">
      <header>
        <h2>ייבוא וייצוא לאקסל</h2>
      </header>
      <p className="hint">בקובץ יש רק מופעים. הקובץ שמייצאים הוא גם התבנית לייבוא.</p>

      <div className="excel-part">
        <h3>ייצוא</h3>
        <div className="form excel-export-row">
          <DateField
            label="מתאריך"
            value={range.from}
            required
            onChange={(from) => setRange((current) => ({ ...current, from }))}
            onInvalid={(bad) => setInvalid((current) => ({ ...current, from: bad }))}
          />
          <DateField
            label="עד תאריך"
            value={range.to}
            required
            onChange={(to) => setRange((current) => ({ ...current, to }))}
            onInvalid={(bad) => setInvalid((current) => ({ ...current, to: bad }))}
          />
          <div className="excel-owners">
            <span>{wording.label}</span>
            <FilterPanel
              label="נבחרו"
              title="מה לייצא"
              value={unticked.filter((key) => keys.includes(key))}
              counts={(left) => listCounts(keys, left)}
              summary={exportSummary}
              nothingNote={NOTHING_EXPORTED}
              setAll={(show) => setAllItems(keys, show)}
              columns={(draft, change) => exportColumns(pickLayers, pickUnits, draft, change)}
              onConfirm={setUnticked}
            />
          </div>
          <button type="button" className="primary" disabled={busy || !ready} onClick={exportChosen}>ייצוא לאקסל</button>
        </div>
        {datesWrong && <p className="error" role="alert">תאריך הסיום לפני תאריך ההתחלה.</p>}
        <p className="hint">{wording.hint}</p>
        {chosen.length === 0 && <p className="hint">{wording.pickOne}</p>}
        {error && <p className={errorClass(error)} role="alert">{error}</p>}
      </div>

      <div className="excel-part">
        <h3>ייבוא</h3>
        <p className="hint">
          ממלאים שורות בקובץ ריק (או בקובץ שיוצא) ומייבאים. הייבוא מוסיף רק מופעים חדשים, ולפניו מוצג דוח לאישור.
        </p>
        <ImportPart
          asButton
          before={<button type="button" disabled={busy} onClick={() => run(downloadExcelTemplate)}>הורדת קובץ ריק לייבוא</button>}
          onImported={onImported}
        />
      </div>
    </div>
  );
}

/**
 * Import and export (with a report before anything is changed) and restore from a backup.
 * `excelOnly` (SharePoint version, an editor): the Excel part alone.
 */
export function TransferTab({ units, viewerUnits, layers, currentUser, excelOnly, onChanged, onOpenEvent }: {
  units: Unit[];
  /** The units in the colours the user sees: for the export picker only (see ExcelPanel). */
  viewerUnits: Unit[];
  layers: Layer[];
  currentUser: User;
  excelOnly: boolean;
  onChanged: () => void;
  onOpenEvent?: (eventId: string) => void;
}) {
  const [busy, setBusy] = useState(false);
  const [backups, setBackups] = useState<Backup[]>([]);
  const [confirming, setConfirming] = useState<string | null>(null);
  // The events files damaged just now, looked at when a restore is about to be confirmed: the
  // restore writes each from the backup - unless the backup lacks it (see Database.restore) - and says so.
  const [damagedNow, setDamagedNow] = useState<SiteState['damaged']>([]);
  // The units now, to name the files a partial copy lacks (see namesOfFile).
  const [unitsNow, setUnitsNow] = useState<Unit[]>([]);
  useEffect(() => {
    if (!confirming) return;
    fetchSiteState().then((state) => setDamagedNow(state.damaged), () => setDamagedNow([]));
    fetchUnits().then(setUnitsNow, () => setUnitsNow([]));
  }, [confirming]);
  const damagedNote = (backup: Backup) => {
    const lacks = (file: string) => backup.partial?.includes(file) ?? false;
    const damagedFiles = new Set(damagedNow.map((damaged) => damaged.file));
    return restoreDamagedNote(
      damagedNow.filter((damaged) => !lacks(damaged.file)).map((damaged) => damaged.units),
      damagedNow.filter((damaged) => lacks(damaged.file)).map((damaged) => damaged.units),
      // The stays of "תעסוקה" a copy lacks are named in its label (see PARTIAL_SPACES_COPY), not here.
      (backup.partial ?? []).filter((file) => !damagedFiles.has(file) && file !== SPACES_FILE).map((file) => namesOfFile(file, unitsNow)),
    );
  };
  const [backupMessage, setBackupMessage] = useState<{ ok: boolean; text: string } | null>(null);

  const [sharePoint, setSharePoint] = useState<SharePointStatus | null>(null);
  const [diagnostics, setDiagnostics] = useState<string | null>(null);

  // The events files damaged now, each offered a restore of its own (see RepairDamaged).
  const [damagedFiles, setDamagedFiles] = useState<SiteState['damaged']>([]);

  const loadBackups = useCallback(() => {
    // An editor has the Excel part only.
    if (excelOnly) return;
    fetchBackups().then(setBackups, (e) => setBackupMessage({ ok: false, text: message(e) }));
    fetchSiteState().then((state) => setDamagedFiles(state.damaged), () => setDamagedFiles([]));
    fetchSharePointStatus().then(setSharePoint, () => setSharePoint(null));
    fetchDiagnostics().then(setDiagnostics);
  }, [excelOnly]);
  useEffect(loadBackups, [loadBackups]);

  const imported = () => {
    onChanged();
    loadBackups();
  };

  async function restore(name: string) {
    setBusy(true);
    setBackupMessage(null);
    try {
      await restoreBackup(name);
      setBackupMessage({ ok: true, text: 'הנתונים שוחזרו. המצב שלפני השחזור נשמר ברשימה, למקרה שצריך לחזור אליו.' });
      onChanged();
    } catch (e) {
      setBackupMessage({ ok: false, text: message(e) });
    } finally {
      setConfirming(null);
      setBusy(false);
      loadBackups();
    }
  }

  async function backUp() {
    setBusy(true);
    setBackupMessage(null);
    try {
      await backUpNow();
      setBackupMessage({ ok: true, text: 'הגיבוי נשמר ומופיע ברשימה.' });
    } catch (e) {
      setBackupMessage({ ok: false, text: message(e) });
    } finally {
      setBusy(false);
      loadBackups();
    }
  }

  if (excelOnly) return <ExcelPanel units={units} viewerUnits={viewerUnits} layers={layers} currentUser={currentUser} onImported={onChanged} />;

  return (
    <>
      {FILE_ONLY ? (
        <ExcelPanel units={units} viewerUnits={viewerUnits} layers={layers} currentUser={currentUser} onImported={imported} />
      ) : (
        <div className="panel">
          <header>
            <h2>ייבוא מופעים מאקסל</h2>
          </header>
          <p className="hint">
            הקובץ צריך להיות במבנה של קובץ הייצוא (כפתור "ייצוא לאקסל" בלוח). הייבוא מוסיף רק מופעים חדשים:
            שורה של מופע שכבר קיים מדולגת, ושום מופע לא משתנה ולא נמחק. לפני הייבוא מוצג דוח לאישור.
          </p>
          <ImportPart asButton={false} onImported={imported} />
        </div>
      )}

      {sharePoint?.folder && (
        <div className="panel">
          <header>
            <h2>תיקיית SharePoint</h2>
          </header>
          <p className="hint">
            אחרי כל שמירה, קובץ הנתונים והגיבויים מועתקים לתיקייה <span dir="ltr">{sharePoint.folder}</span>.
            העריכה נעשית רק דרך האתר: שינוי של הקובץ בתיקייה עצמה לא ייקלט, ויוחלף בהעתקה הבאה.
          </p>
          {sharePoint.error ? (
            <p className="error" role="alert">
              ההעתקה האחרונה נכשלה, והאתר ינסה שוב בעוד דקה. הנתונים באתר עצמו שמורים. פרטי התקלה:{' '}
              <span dir="ltr">{sharePoint.error}</span>
            </p>
          ) : (
            <p className="report success" role="status">
              {sharePoint.lastSavedAt
                ? `התיקייה מעודכנת. הועתק לאחרונה ב-${showStamp(sharePoint.lastSavedAt)}.`
                : 'ההעתקה הראשונה עדיין לא הסתיימה.'}
            </p>
          )}
        </div>
      )}

      <div className="panel">
        <header>
          <h2>שחזור מגיבוי</h2>
          {FILE_ONLY && (
            <button type="button" disabled={busy} onClick={backUp}>גיבוי עכשיו</button>
          )}
        </header>
        <p className="hint">
          גיבוי נשמר אוטומטית פעם ביום, לפני השינוי הראשון של אותו יום (לא ביום שבו קובץ מופעים פגום).
          {FILE_ONLY && ` עותק ביטחון נשמר גם לפני מחיקת שכבה או מסגרת עם המופעים שלה, לפני מחיקה מרובה, לפני ייבוא מאקסל ובלחיצה על "גיבוי עכשיו" (נשמרים ${KEPT_COPIES} העותקים האחרונים).`}{' '}
          שחזור מחזיר את המופעים, המסגרות,
          הקטגוריות, הסטטוסים{FILE_ONLY ? ', השכבות והמיקומים' : ' והשכבות'} למצבם בגיבוי. המשתמשים, יומן השינויים, הבקשות וסל המחזור אינם משתנים, ומסגרת
          שמשויך אליה משתמש נשארת.
        </p>
        {backupMessage && (
          <p className={backupMessage.ok ? 'report success' : 'error'} role="status">{backupMessage.text}</p>
        )}
        {FILE_ONLY && damagedFiles.map((damaged) => (
          <RepairDamaged
            key={damaged.file}
            damaged={damaged}
            backups={backups}
            onDone={(text) => {
              setBackupMessage({ ok: true, text });
              onChanged();
              loadBackups();
            }}
          />
        ))}
        <div className="table-wrap">
          <table className="backups">
            <thead>
              <tr>
                <th>נשמר ב</th>
                <th>סוג</th>
                <th />
              </tr>
            </thead>
            <tbody>
              {backups.map((backup) => (
                <tr key={backup.name}>
                  <td>{savedAt(backup.savedAt)}</td>
                  <td>{backupKind(backup)}</td>
                  <td>
                    {confirming === backup.name ? (
                      <>
                        <span>לשחזר? המופעים, המסגרות, הקטגוריות, הסטטוסים{FILE_ONLY ? ', השכבות והמיקומים' : ' והשכבות'} יחזרו למצבם ברגע הגיבוי, וכל שינוי בהם מאז יוחלף. </span>
                        {damagedNote(backup) && <span>{damagedNote(backup)} </span>}
                        <button type="button" className="danger" disabled={busy} onClick={() => restore(backup.name)}>
                          כן, לשחזר
                        </button>{' '}
                        <button type="button" onClick={() => setConfirming(null)}>ביטול</button>
                      </>
                    ) : (
                      <button type="button" disabled={busy} onClick={() => setConfirming(backup.name)}>
                        שחזור
                      </button>
                    )}
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      </div>

      {FILE_ONLY && <DataFilesPanel backups={backups} onOpenEvent={onOpenEvent} />}

      {diagnostics && (
        <div className="panel">
          <header>
            <h2>אבחון החיבור ל-SharePoint</h2>
            <button type="button" onClick={() => fetchDiagnostics().then(setDiagnostics)}>רענון</button>
          </header>
          <p className="hint">
            כך האתר ניגש לתיקייה, ומה קרה בבקשות האחרונות. אם שמירה נכשלת, הטקסט הזה (או צילום שלו)
            הוא מה שנדרש כדי לאתר את הבעיה.
          </p>
          <textarea className="diagnostics" readOnly dir="ltr" value={diagnostics} />
        </div>
      )}
    </>
  );
}
