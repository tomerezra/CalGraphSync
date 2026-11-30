// SharePoint version, "תעסוקה": the details of a stay clicked in the monthly or weekly calendar -
// read-only, with "פתח בתעסוקה", which opens the occupancy graph on the approved plan at that stay.
// Nothing is changed from here: no editing, duplicating nor deleting.
import { safeColor } from './colors';
import { showDate } from './dates';
import { cardDates, eventDays } from './legend';
import { Modal } from './Modal';
import { daysText } from './occupancyGraph';
import { OPEN_IN_OCCUPANCY, STAY_DETAILS_NOTE, type StayEvent } from './stayEvents';
import type { Unit } from './types';
import { unitPath } from './units';

export function StayDetails({ event, units, onOpen, onClose }: {
  event: StayEvent | null;
  units: Map<string, Unit>;
  onOpen: (event: StayEvent) => void;
  onClose: () => void;
}) {
  return (
    <Modal open={!!event} title={event?.title ?? ''} onClose={onClose}>
      {event && (
        <>
          <p className="when">
            {cardDates(event.startDate, event.endDate)} · {daysText(eventDays(event))}
          </p>
          <dl>
            <dt>כניסה</dt>
            <dd>{showDate(event.startDate)}</dd>
            <dt>יציאה</dt>
            <dd>{showDate(event.endDate)}</dd>
            <dt>מרחב</dt>
            <dd>{event.spaceName}</dd>
            <dt>מסגרת</dt>
            <dd>
              <span className="swatch" style={{ background: safeColor(units.get(event.unitId)?.color) }} />
              {units.has(event.unitId) ? unitPath(units, event.unitId) : event.unitName}
            </dd>
          </dl>
          <p className="description">{STAY_DETAILS_NOTE}</p>
          <footer className="actions">
            <button type="button" className="primary" onClick={() => onOpen(event)}>
              {OPEN_IN_OCCUPANCY}
            </button>
            <button type="button" onClick={onClose}>סגירה</button>
          </footer>
        </>
      )}
    </Modal>
  );
}
