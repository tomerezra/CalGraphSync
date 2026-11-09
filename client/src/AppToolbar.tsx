// The row of buttons above the calendar (moved out of App.tsx): the view, a new event, and what the
// colours follow.
import { FILE_ONLY } from './api';
import type { View } from './filters';
import type { ColorBy } from './types';

// The list view and "לוח לפי מיקום" are in the SharePoint version only (see docs/next-steps.md,
// server version gaps); the latter only for whoever may see the bookings of a place (`showPlaces`).
const VIEWS: { value: View; label: string }[] = [
  { value: 'month', label: 'לוח חודשי' },
  { value: 'year', label: 'גרף שנתי' },
  ...(FILE_ONLY ? [{ value: 'list' as const, label: 'רשימה' }] : []),
];
const PLACES_VIEW: { value: View; label: string } = { value: 'places', label: 'לוח לפי מיקום' };

const COLOR_MODES: { value: ColorBy; label: string }[] = [
  { value: 'unit', label: 'מסגרת' },
  { value: 'category', label: 'קטגוריה' },
];

export function AppToolbar({
  view, onViewChange, canEdit, onNewEvent, colorBy, onColorByChange, showPlaces = false,
}: {
  view: View;
  onViewChange: (view: View) => void;
  canEdit: boolean;
  onNewEvent: () => void;
  colorBy: ColorBy;
  onColorByChange: (colorBy: ColorBy) => void;
  /** Whether "לוח לפי מיקום" is offered (SharePoint version, see viewableLocations). */
  showPlaces?: boolean;
}) {
  return (
    <div className="toolbar">
      <div className="segmented" role="group" aria-label="תצוגה">
        {(FILE_ONLY && showPlaces ? [...VIEWS, PLACES_VIEW] : VIEWS).map((option) => (
          <button
            key={option.value}
            type="button"
            aria-pressed={view === option.value}
            onClick={() => onViewChange(option.value)}
          >
            {option.label}
          </button>
        ))}
      </div>
      {canEdit && (
        <button
          type="button"
          className="primary"
          onClick={onNewEvent}
        >
          מופע חדש
        </button>
      )}
      {/* "לוח לפי מיקום" is always coloured by מסגרת. */}
      {view !== 'places' && (
        <div className="color-by segmented" role="group" aria-label="צבע לפי">
          <span>צבע לפי</span>
          {COLOR_MODES.map((mode) => (
            <button
              key={mode.value}
              type="button"
              aria-pressed={colorBy === mode.value}
              onClick={() => onColorByChange(mode.value)}
            >
              {mode.label}
            </button>
          ))}
        </div>
      )}
    </div>
  );
}
