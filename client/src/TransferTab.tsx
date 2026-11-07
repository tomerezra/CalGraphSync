import { useCallback, useEffect, useRef, useState } from 'react';
import {
  type Backup, backUpNow, fetchBackups, FILE_ONLY, fetchDiagnostics, fetchSharePointStatus, importEvents, type ImportReport, restoreBackup,
  type SharePointStatus,
} from './api';
import { showDate, showStamp } from './dates';
import { errorClass } from './notices';
import { message as errorMessage } from './helpers';
import { KEPT_COPIES } from './files/database.ts';

const message = (error: unknown) => errorMessage(error, 'הפעולה נכשלה');

/** When a backup was saved. Only its day, for a daily backup whose time could not be had (YYYY-MM-DD). */
function savedAt(value: string) {
  return /^\d{4}-\d{2}-\d{2}$/.test(value) ? showDate(value) : showStamp(value);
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

/** Import from Excel (with a report before anything is changed) and restore from a backup. */
export function TransferTab({ onChanged }: { onChanged: () => void }) {
  const input = useRef<HTMLInputElement>(null);
  const [file, setFile] = useState<File | null>(null);
  const [preview, setPreview] = useState<ImportReport | null>(null);
  const [done, setDone] = useState<ImportReport | null>(null);
  const [importError, setImportError] = useState<string | null>(null);
  const [busy, setBusy] = useState(false);

  const [backups, setBackups] = useState<Backup[]>([]);
  const [confirming, setConfirming] = useState<string | null>(null);
  const [backupMessage, setBackupMessage] = useState<{ ok: boolean; text: string } | null>(null);

  const [sharePoint, setSharePoint] = useState<SharePointStatus | null>(null);
  const [diagnostics, setDiagnostics] = useState<string | null>(null);

  const loadBackups = useCallback(() => {
    fetchBackups().then(setBackups, (e) => setBackupMessage({ ok: false, text: message(e) }));
    fetchSharePointStatus().then(setSharePoint, () => setSharePoint(null));
    fetchDiagnostics().then(setDiagnostics);
  }, []);
  useEffect(loadBackups, [loadBackups]);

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
      onChanged();
      loadBackups();
    } catch (e) {
      setImportError(message(e));
    } finally {
      setBusy(false);
    }
  }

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

  return (
    <>
      <div className="panel">
        <header>
          <h2>ייבוא מופעים מאקסל</h2>
        </header>
        <p className="hint">
          הקובץ צריך להיות במבנה של קובץ הייצוא (כפתור "ייצוא לאקסל" בלוח). הייבוא מוסיף רק מופעים חדשים:
          שורה של מופע שכבר קיים מדולגת, ושום מופע לא משתנה ולא נמחק. לפני הייבוא מוצג דוח לאישור.
        </p>
        <input
          ref={input}
          type="file"
          accept=".xlsx"
          aria-label="קובץ אקסל לייבוא"
          disabled={busy}
          onChange={(e) => choose(e.target.files?.[0])}
        />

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
      </div>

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
          גיבוי נשמר אוטומטית פעם ביום, לפני השינוי הראשון של אותו יום.
          {FILE_ONLY && ` עותק ביטחון נשמר גם לפני מחיקת מסגרת או שכבה עם המופעים שלה, לפני מחיקה מרובה, לפני ייבוא מאקסל ובלחיצה על "גיבוי עכשיו" (נשמרים ${KEPT_COPIES} העותקים האחרונים).`}{' '}
          שחזור מחזיר את המופעים, המסגרות,
          הקטגוריות, הסטטוסים והשכבות למצבם בגיבוי. המשתמשים, יומן השינויים, הבקשות וסל המחזור אינם משתנים, ומסגרת
          שמשויך אליה משתמש נשארת.
        </p>
        {backupMessage && (
          <p className={backupMessage.ok ? 'report success' : 'error'} role="status">{backupMessage.text}</p>
        )}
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
                  <td>{backup.beforeRestore ? (backup.label ?? 'המצב שלפני שחזור') : 'גיבוי יומי'}</td>
                  <td>
                    {confirming === backup.name ? (
                      <>
                        <span>לשחזר? המופעים, המסגרות, הקטגוריות, הסטטוסים והשכבות יחזרו למצבם ברגע הגיבוי, וכל שינוי בהם מאז יוחלף. </span>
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
