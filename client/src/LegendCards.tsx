import { safeColor } from './colors';
import type { FamilyCard, FamilyEntry, FamilySub } from './legend';
import { type Category, HOLIDAYS, type Layer } from './types';
import { IconImage } from './IconField';

/**
 * The first row of the legend when coloured by unit (see legendFamilies in legend.ts): the layers'
 * card first, then a card per top unit in its family colour. Hovering an entry with a "▾" shows,
 * at once, the units beneath it that have events on screen, each with its colour; clicks do
 * nothing. A collapsed card (another branch, SharePoint version) is its header alone, whose "▾"
 * shows the branch's units, indented, without colours. On paper the lists are written out.
 */
export function LegendCards({ layers, cards, occupancy = null }: {
  layers: Layer[];
  cards: FamilyCard[];
  /** SharePoint version: "תעסוקה", the one colour of the stays in the calendar, when any are shown. */
  occupancy?: Category | null;
}) {
  return (
    <ul className="legend-cards">
      {layers.length > 0 && (
        <li className="legend-card layers-card">
          <div className="legend-card-head">שכבות</div>
          <ul className="legend-card-entries">
            {layers.map((layer) => (
              <li key={layer.id}>
                <span
                  className={layer.kind === HOLIDAYS ? 'swatch holiday-swatch' : 'swatch layer-swatch'}
                  style={{ ['--layer-color' as string]: safeColor(layer.color) }}
                />
                {layer.icon && <IconImage className="unit-icon" src={layer.icon} />}
                {layer.name}
              </li>
            ))}
          </ul>
        </li>
      )}
      {occupancy && (
        <li className="legend-card occupancy-card" style={{ ['--family' as string]: safeColor(occupancy.color) }}>
          <div className="legend-card-head">
            <span className="swatch" style={{ background: safeColor(occupancy.color) }} />
            {occupancy.name}
          </div>
        </li>
      )}
      {cards.map(({ unit, entries, collapsed, list }) => (
        <li key={unit.id} className={collapsed ? 'legend-card collapsed' : 'legend-card'} style={{ ['--family' as string]: safeColor(unit.color) }}>
          <div
            className={list.length ? 'legend-card-head has-list' : 'legend-card-head'}
            onMouseEnter={list.length ? (e) => placeList(e.currentTarget) : undefined}
          >
            <span className="swatch" style={{ background: safeColor(unit.color) }} />
            {unit.icon && <IconImage className="unit-icon" src={unit.icon} />}
            {unit.name}
            {list.length > 0 && <SubList subs={list} squares={false} />}
          </div>
          {entries.length > 0 && (
            <ul className="legend-card-entries">
              {entries.map((entry) => (
                <Entry key={entry.unit.id} entry={entry} />
              ))}
            </ul>
          )}
        </li>
      ))}
    </ul>
  );
}

/** Space kept between a hover list and the window's left edge. */
const EDGE = 8;

/**
 * The hover list opens under the entry from its right edge; when that would reach the window's
 * left edge (an entry at the end of a row), it opens from the entry's left edge instead.
 */
function placeList(entry: HTMLElement) {
  const list = entry.querySelector<HTMLElement>('.legend-subs');
  if (!list) return;
  list.classList.remove('opens-right');
  if (entry.getBoundingClientRect().right - list.offsetWidth < EDGE) list.classList.add('opens-right');
}

function Entry({ entry: { unit, subs, hasList } }: { entry: FamilyEntry }) {
  return (
    <li className={hasList ? 'has-list' : undefined} onMouseEnter={hasList ? (e) => placeList(e.currentTarget) : undefined}>
      <span className="swatch" style={{ background: safeColor(unit.color) }} />
      {unit.icon && <IconImage className="unit-icon" src={unit.icon} />}
      {unit.name}
      {hasList && <SubList subs={subs} squares />}
    </li>
  );
}

/**
 * The "▾" and the list it opens: shown while the mouse is over the entry or header (styles.css),
 * and written out under it on paper. `squares`: each unit with its colour (the viewer's own branch).
 */
function SubList({ subs, squares }: { subs: FamilySub[]; squares: boolean }) {
  return (
    <>
      <span className="legend-more" aria-hidden="true">
        ▾
      </span>
      <ul className="legend-subs">
        {subs.map((sub) => (
          <li key={sub.unit.id} style={{ paddingInlineStart: `${sub.indent * 14}px` }}>
            {squares && <span className="swatch" style={{ background: safeColor(sub.unit.color) }} />}
            {sub.unit.icon && <IconImage className="unit-icon" src={sub.unit.icon} />}
            {sub.unit.name}
          </li>
        ))}
      </ul>
    </>
  );
}
