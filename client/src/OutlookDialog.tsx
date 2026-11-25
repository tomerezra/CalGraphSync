// "הוספה ל-Outlook (לפי הסינון)" (SharePoint version, system administrators only): the events of the
// month on screen that the filters show - as the list view asks for them, multi-day events crossing
// the month's edge included - in one .ics file. The days of a holidays layer are left out. In the week
// of the monthly calendar: the events of that week, the same way.
import { useEffect, useState } from 'react';
import { downloadIcs, fetchEvents } from './api';
import { monthBounds } from './dates';
import { weekBounds } from './weekView';
import type { Filters } from './filters';
import { buildIcs, bulkEvents, bulkFileName, type IcsLookups } from './ics';
import { Modal } from './Modal';
import { errorClass } from './notices';
import type { CalendarEvent } from './types';

export function OutlookDialog({ month, week = null, filters, lookups, onClose }: {
  /** YYYY-MM */
  month: string;
  /** The week on screen (its Sunday), when the monthly calendar shows a week: then that week instead. */
  week?: string | null;
  filters: Filters;
  lookups: IcsLookups;
  onClose: () => void;
}) {
  const [events, setEvents] = useState<CalendarEvent[] | null>(null);
  const [error, setError] = useState<string | null>(null);
  const { layers } = lookups;

  useEffect(() => {
    let live = true;
    const { first, last } = week ? weekBounds(week) : monthBounds(month);
    fetchEvents(first, last, filters).then(
      (found) => live && setEvents(bulkEvents(found, layers)),
      (e: Error) => live && setError(e.message || 'טעינת המופעים נכשלה'),
    );
    return () => {
      live = false;
    };
  }, [month, week, filters, layers]);
  const period = week ? 'השבוע' : 'החודש';

  function download() {
    if (!events?.length) return;
    downloadIcs(bulkFileName(week ?? month), buildIcs(events, lookups));
    onClose();
  }

  return (
    <Modal open title="הוספה ל-Outlook" onClose={onClose}>
      <div className="form outlook-dialog">
        {error ? (
          <p className={errorClass(error)} role="alert">{error}</p>
        ) : !events ? (
          <p>טוען…</p>
        ) : events.length === 0 ? (
          <p>אין מופעים להורדה ב{week ? 'שבוע' : 'חודש'} שעל המסך, לפי הסינון הנוכחי.</p>
        ) : (
          <>
            <p>
              {events.length === 1 ? (
                <>יורד <b>מופע אחד</b> של {period} שעל המסך, לפי הסינון הנוכחי.</>
              ) : (
                <>יורדים <b>{events.length}</b> מופעים של {period} שעל המסך, לפי הסינון הנוכחי.</>
              )}
            </p>
            {/* Not when there is only one: it would say the same thing twice. */}
            {events.length > 1 && <p className="hint">כדאי לנסות קודם עם מופע אחד.</p>}
          </>
        )}
        <footer>
          <button type="button" className="primary" disabled={!events?.length} onClick={download}>
            הורדה
          </button>
          <button type="button" onClick={onClose}>ביטול</button>
        </footer>
      </div>
    </Modal>
  );
}
