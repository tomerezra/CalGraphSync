// The legend under the buttons (moved out of App.tsx): what the colours stand for, then the marks.
import { useMemo } from 'react';
import { safeColor } from './colors';
import type { View } from './filters';
import { legendFamilies, legendHint, legendItems, type OnScreen } from './legend';
import { LegendCards } from './LegendCards';
import { RECENT_DAYS } from './RecentChanges';
import { type Category, type ColorBy, HOLIDAYS, type Layer, type Unit } from './types';
import { unitTree } from './units';
import { IconImage } from './IconField';
import { FILE_ONLY } from './api';
import { OCCUPANCY_CATEGORY_ID } from './stayEvents';

export function AppLegend({
  lookups, onScreen, colorBy, view, week = false, blockedHere, ownTopId, closed = false,
}: {
  lookups: { units: Unit[]; categories: Category[]; layers: Layer[] } | null;
  /** What the view on screen has events of: the colour legend lists only those. */
  onScreen: OnScreen;
  colorBy: ColorBy;
  view: Exclude<View, 'places'>;
  /** The monthly calendar shows one week (SharePoint version). */
  week?: boolean;
  /** Editors (not administrators) can be blocked by events of the units above them. */
  blockedHere: boolean;
  /**
   * SharePoint version: the top unit of the viewer's branch - every other branch's card is
   * collapsed (null: all of them); not given (the server version): none (see legendFamilies).
   */
  ownTopId?: string | null;
  /** Closed by the toolbar's "מקרא" button: hidden on screen only, still printed (styles.css). */
  closed?: boolean;
}) {
  // Coloured by unit, the units come in a card per top unit (legendFamilies); coloured by category,
  // in one flat row.
  const legend = useMemo(() => {
    if (!lookups) return null;
    if (colorBy === 'unit') {
      const families = legendFamilies(onScreen, lookups.units, lookups.layers, ownTopId);
      // SharePoint version: the stays in the calendar have the one colour of "תעסוקה", whatever "צבע לפי" is.
      const occupancy = (onScreen.categories.has(OCCUPANCY_CATEGORY_ID) && lookups.categories.find((category) => category.id === OCCUPANCY_CATEGORY_ID)) || null;
      return { ...families, occupancy, items: [], count: families.layers.length + families.cards.length + (occupancy ? 1 : 0) };
    }
    const flat = legendItems(onScreen, colorBy, {
      units: unitTree(lookups.units).map(({ unit }) => unit),
      categories: lookups.categories,
      layers: lookups.layers,
    });
    return { ...flat, occupancy: null, cards: null, count: flat.layers.length + flat.items.length };
  }, [lookups, onScreen, colorBy, ownTopId]);

  // The legend has rows of its own, under the buttons: what the colours stand for, then the marks.
  if (!legend) return null;
  return (
    <div id="app-legend" className={closed ? 'legends legends-closed' : 'legends'}>
    {/* Without anything on screen there is nothing to explain: the row is left out. */}
    {legend.count > 0 && (
      <div className={legend.cards ? 'legend-colors families' : 'legend-colors'}>
        {legend.cards ? (
          <LegendCards layers={legend.layers} cards={legend.cards} occupancy={legend.occupancy} />
        ) : (
          <ul className="legend">
            {/* The layers first. Coloured by category, an events layer's colour is not in use: only
                the holidays layers keep theirs. */}
            {legend.layers.map((layer) => (
              <li key={layer.id}>
                <span
                  className={layer.kind === HOLIDAYS ? 'swatch holiday-swatch' : 'swatch layer-swatch'}
                  style={{ ['--layer-color' as string]: safeColor(layer.color) }}
                />
                {layer.icon && <IconImage className="unit-icon" src={layer.icon} />}
                {layer.name}
              </li>
            ))}
            {legend.items.map((item) => (
              <li key={item.id}>
                <span className="swatch" style={{ background: safeColor(item.color) }} />
                {'icon' in item && item.icon && <IconImage className="unit-icon" src={item.icon} />}
                {item.name}
              </li>
            ))}
          </ul>
        )}
        <span className="legend-hint">{legendHint(week ? 'week' : view, colorBy)}</span>
      </div>
    )}
    <ul className="legend legend-marks">
      <li>
        <span className="lock-mark" />
        נעול על ידי מנהל מערכת
      </li>
      <li>
        <span className="noentry-mark" />
        חוסם הוספת מופעים
      </li>
      {/* SharePoint version: "מקומי" (one person) and "משותף" (two people) - see audience.ts. */}
      <li>
        <span className="internal-mark" />
        {FILE_ONLY ? 'מקומי' : 'מופע פנימי'}
      </li>
      {FILE_ONLY && (
        <li>
          <span className="parent-mark" />
          משותף
        </li>
      )}
      {blockedHere && (
        <li>
          <span className="blocked-swatch" />
          ימים חסומים להוספת מופעים
        </li>
      )}
      <li>
        <span className="recent-mark" />
        שונה ב-{RECENT_DAYS} הימים האחרונים
      </li>
    </ul>
    </div>
  );
}
