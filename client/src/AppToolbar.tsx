// The row of buttons above the calendar (moved out of App.tsx): the view, a new event, what the
// colours follow, and the "מקרא" button that opens and closes the legend.
import { FILE_ONLY } from './api';
import type { View } from './filters';
import type { ColorBy } from './types';

// The list view and "לוח מיקומים" are in the SharePoint version only (see docs/next-steps.md,
// server version gaps); the latter only for whoever may see the bookings of a place (`showPlaces`).
const VIEWS: { value: View; label: string }[] = [
  { value: 'month', label: 'לוח חודשי' },
  { value: 'year', label: 'גרף שנתי' },
  ...(FILE_ONLY ? [{ value: 'list' as const, label: 'רשימה' }] : []),
];
const PLACES_VIEW: { value: View; label: string } = { value: 'places', label: 'לוח מיקומים' };

const COLOR_MODES: { value: ColorBy; label: string }[] = [
  { value: 'unit', label: 'מסגרת' },
  { value: 'category', label: 'קטגוריה' },
];

export function AppToolbar({
  view, onViewChange, canEdit, onNewEvent, colorBy, onColorByChange, showPlaces = false,
  legendOpen = false, onLegendToggle, colorTools = true,
}: {
  view: View;
  onViewChange: (view: View) => void;
  canEdit: boolean;
  onNewEvent: () => void;
  colorBy: ColorBy;
  onColorByChange: (colorBy: ColorBy) => void;
  /** Whether "לוח מיקומים" is offered (SharePoint version, see viewableLocations). */
  showPlaces?: boolean;
  /** Whether the legend ("מקרא") is open on screen (see legendOpen.ts). */
  legendOpen?: boolean;
  onLegendToggle?: () => void;
  /** Whether "צבע לפי" and "מקרא" are shown (not in "תעסוקה", which has colours of its own). */
  colorTools?: boolean;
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
      {/* "לוח מיקומים" is always coloured by מסגרת, and has no legend. */}
      {view !== 'places' && colorTools && (
        <div className="toolbar-end">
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
          {/* Opens and closes the legend on screen; it is printed either way. */}
          {onLegendToggle && (
            <div className="legend-toggle segmented">
              <button type="button" aria-pressed={legendOpen} aria-controls="app-legend" onClick={onLegendToggle}>
                {/* Two colour squares and their lines, as in the approved look (16.11). */}
                <svg width="14" height="14" viewBox="0 0 14 14" aria-hidden="true">
                  <rect x="1.5" y="2" width="3" height="3" rx="1" fill="#e5534b" />
                  <rect x="1.5" y="9" width="3" height="3" rx="1" fill="#2e7d6b" />
                  <path d="M7 3.5h5.5M7 10.5h5.5" stroke="currentColor" strokeWidth="1.6" strokeLinecap="round" />
                </svg>
                מקרא
              </button>
            </div>
          )}
        </div>
      )}
    </div>
  );
}
