// SharePoint version, "תעסוקה": the rows of the occupancy graph - a space's row with its bars, gaps,
// "+" and drag handles, a bar with its hover card, and the names above the rows (holidays, marked
// events). Drawn by plain functions of the graph's drawing (see OccupancyView).
import type React from 'react';
import type { ReactNode } from 'react';
import type { OccupancyColumn } from './api';
import { topUnitOf } from './audience';
import { safeColor, textColorOn } from './colors';
import { addDays, showDateRange } from './dates';
import { DELETED_UNIT } from './orphans';
import { daysOverlap, DRAFT_LETTER, isDraft, planName, POSH_COLORS, POSH_LABEL, POSH_TEXT, quotedSpace, shortDate } from './occupancyRules';
import { daysOf, daysText, holeKey, plusPlace, plusSpots, rowStays, spanOf, stayRange } from './occupancyGraph';
import type { OccupancyView } from './occupancyView';
import type { Space, Stay } from './types';

function showBarCard(g: OccupancyView, e: React.MouseEvent, stay: Stay) {
  const { dragRef, hoverFrame, hoverNext, tipControl, unitName, spaceName, admin, posh, spaceLight, units, spaceById } = g;
  if (dragRef.current) return;
  if (!hoverFrame.current) {
    hoverFrame.current = requestAnimationFrame(() => {
      hoverFrame.current = 0;
      const next = hoverNext.current;
      hoverNext.current = null;
      if (next && !dragRef.current) tipControl.current?.(next);
    });
  }
  hoverNext.current = {
    x: e.clientX,
    y: e.clientY,
    content: (
      <>
        <b>{unitName(stay)} · {spaceName(stay.spaceId)}</b>
        <div><span className="dnum">{showDateRange(stay.start, stay.end)}</span> · {daysText(daysOf(stay))}</div>
        {stay.copiedFrom && (
          <span className="tip-src">מ{planName(stay.copiedFrom)}{stay.plan === 'A' || admin ? '' : ' – קריאה בלבד'}</span>
        )}
        {posh && (
          <div className="posh-line">
            <i style={{ background: POSH_COLORS[spaceLight(stay)] }} />
            {POSH_LABEL[spaceLight(stay)]} · אחראית: {units.find((unit) => unit.id === spaceById.get(stay.spaceId)?.unitId)?.name ?? DELETED_UNIT}
          </div>
        )}
      </>
    ),
  };
}

/** A space's row; `first`: the top one, right under the pinned head (its narrow "+" goes on its bottom edge). */
export function row(g: OccupancyView, space: Space, first = false) {
  const { shownStays, planStays, plan, units, compared, barStyle, stacked, unitName, gapsOf, holeFlash, canAddIn, shownGesture, openPlus, inYear, from, to, totalDays, trackWidth, percent, offsetOf, drag, stayById, canChange, admin, today, startDrag, noRoomSpace, colorOf, year } = g;
  const list = rowStays(shownStays, plan, space.id);
  const real = rowStays(planStays, plan, space.id);
  const owner = space.unitId;
  const stripe = safeColor(topUnitOf(units, owner)?.color ?? units.find((unit) => unit.id === owner)?.color);
  const ownerName = units.find((unit) => unit.id === owner)?.name ?? '';
  const topName = topUnitOf(units, owner)?.name ?? '';
  const extras: ReactNode[] = [];
  // The compare view: the approved place of a changed stay under the bars (dashed grey), and an
  // approved stay the draft has no copy of over them (a red dashed bar "נמחק").
  const under: ReactNode[] = [];
  for (const ghost of compared?.ghosts.filter((one) => one.stay.spaceId === space.id) ?? []) {
    const style = barStyle(ghost.stay);
    if (!style) continue;
    if (ghost.kind === 'was') under.push(<span key={`was${ghost.stay.id}`} className="cmp-ghost cmp-was" style={style} aria-hidden="true" />);
    else {
      // Its words on hover too (a narrow one cannot be read) - unless a bar of the draft lies under it:
      // then the bar keeps its own clicks and hover card.
      const covers = list.some((stay) => daysOverlap(stay, ghost.stay));
      extras.push(
        <span
          key={`del${ghost.stay.id}`}
          className={`cmp-ghost cmp-del${stacked.ghostIds.has(ghost.stay.id) ? ' is-stacked' : ''}${covers ? '' : ' has-title'}`}
          style={style}
          title={covers ? undefined : `${unitName(ghost.stay)} · נמחק · ${stayRange(ghost.stay, year)}`}
        >
          {unitName(ghost.stay)} · נמחק
        </span>,
      );
    }
  }
  // The gaps: in a draft they block approval; in the approved plan, a plain mark.
  for (const gap of gapsOf.filter((one) => one.spaceId === space.id)) {
    const style = barStyle({ start: gap.from, end: gap.to });
    if (!style) continue;
    const days = daysOf({ start: gap.from, end: gap.to });
    extras.push(
      isDraft(plan) ? (
        <span
          key={`gap${gap.from}`}
          className={`gap-mark hole${stacked.gapKeys.has(holeKey(gap)) ? ' is-stacked' : ''}${holeFlash === holeKey(gap) ? ' is-flash' : ''}`}
          data-hole={holeKey(gap)}
          style={style}
          title={`חור ${shortDate(gap.from)}–${shortDate(gap.to)} – יש למלא לפני אישור`}
        >
          חור – יש למלא לפני אישור
        </span>
      ) : (
        <span key={`gap${gap.from}`} className="gap-mark" style={style} title={`רווח ${daysText(days)} · ${shortDate(gap.from)}–${shortDate(gap.to)}`}>
          רווח {daysText(days)}
        </span>
      ),
    );
  }
  if (canAddIn(space) && !shownGesture) {
    for (const spot of plusSpots(real)) {
      if (!spot.prev) {
        extras.push(
          <button key="first" type="button" className="c-plus first" onClick={() => openPlus(space, spot)}>
            + שיבוץ ראשון
          </button>,
        );
        continue;
      }
      const place = plusPlace(spot, from, to, totalDays, trackWidth);
      if (!place) continue;
      const { startDay } = place;
      // Over a hole of a draft: the hole's words in its hover text too (the handles and the "+" cover the hole's own).
      const hole = isDraft(plan) && gapsOf.find((gap) => gap.spaceId === space.id && gap.from === startDay);
      // A gap too narrow for the "+" inside it: a small round "+" above the row's edge, over the gap's middle
      // (on the bottom edge in the top row, so the pinned head does not cover it).
      extras.push(
        <button
          key={`plus${spot.prev.id}`}
          type="button"
          className={place.narrow ? `c-plus is-narrow${first ? ' at-bottom' : ''}` : 'c-plus'}
          style={{ insetInlineStart: place.narrow ? percent(place.middle) : `calc(${percent(offsetOf(startDay))} + 3px)` }}
          title={hole ? `חור – יש למלא לפני אישור · ${shortDate(hole.from)}–${shortDate(hole.to)} · שיבוץ חדש` : `שיבוץ חדש מ־${shortDate(startDay)}`}
          aria-label={`שיבוץ חדש ב${quotedSpace(space.name)} מ־${shortDate(startDay)}`}
          onClick={() => openPlus(space, place.opensYear ? { prev: null, next: spot.next, from: startDay } : spot)}
        >
          +
        </button>,
      );
    }
  }
  // The handles: the border between two bars that follow each other, and the free ends.
  // Drawn where the bars are shown (a dragged border or end with them); not while a bar is moved.
  if (shownGesture?.type !== 'move' && drag?.kind !== 'move') {
    list.forEach((shown, index) => {
      const stay = stayById(shown.id);
      if (!stay || !canChange(stay)) return;
      const nextShown = list[index + 1];
      const next = nextShown && stayById(nextShown.id);
      const prev = list[index - 1];
      const touchesNext = !!next && nextShown.start === addDays(shown.end, 1);
      const touchesPrev = !!prev && shown.start === addDays(prev.end, 1);
      const at = (date: string) => ({ insetInlineStart: percent(offsetOf(date)) });
      if (touchesNext) {
        if (canChange(next) && (admin || next.start > today) && inYear(nextShown.start)) {
          extras.push(
            <span
              key={`border${stay.id}`}
              className="h-border"
              style={at(nextShown.start)}
              title="גרירה = החלפה. לחיצה = הקלדת יום ההחלפה"
              onPointerDown={(e) => startDrag(e, 'border', stay, next)}
            />,
          );
        }
      } else if (inYear(addDays(shown.end, 1))) {
        extras.push(
          <span
            key={`end${stay.id}`}
            className="h-edge h-end"
            style={at(addDays(shown.end, 1))}
            title="גרירה = שינוי הסוף. לחיצה = הקלדת תאריך"
            onPointerDown={(e) => startDrag(e, 'end', stay)}
          />,
        );
      }
      if (!touchesPrev && (admin || stay.start > today) && inYear(shown.start)) {
        extras.push(
          <span
            key={`start${stay.id}`}
            className="h-edge h-start"
            style={at(shown.start)}
            title="גרירה = שינוי ההתחלה. לחיצה = הקלדת תאריך"
            onPointerDown={(e) => startDrag(e, 'start', stay)}
          />,
        );
      }
    });
  }
  return (
    <div
      key={space.id}
      className={`yt-row occ-row tint-c${space.active ? '' : ' is-inactive'}${noRoomSpace === space.id ? ' no-room' : ''}`}
      data-space={space.id}
      style={{ ['--tint' as string]: colorOf(owner), ['--stripe' as string]: stripe }}
    >
      <div className="yt-label">
        <span className="yt-name" title={`${space.name} · אחראית: ${ownerName}${topName && topName !== ownerName ? ` (${topName})` : ''}`}>
          {space.name}
        </span>
        {!space.active && <span className="tag-off">לא פעיל</span>}
      </div>
      <div className="yt-track" title={space.active ? undefined : 'המרחב לא פעיל: אי אפשר לשבץ בו'}>
        {under}
        {list.map((stay) => bar(g, stay))}
        {extras}
      </div>
    </div>
  );
}

function bar(g: OccupancyView, stay: Stay) {
  const { stayById, canChange, admin, today, bubble, previewIds, previewBad, flash, compared, posh, spaceLight, colorOf, barStyle, unitName, startDrag, dragRef, setTip, suppressClick, setBubble } = g;
  const style = barStyle(stay);
  if (!style) return null;
  // "פו״ש": a solid light by the space's responsible מסגרת, with dark text; otherwise the מסגרת's colour.
  const color = posh ? POSH_COLORS[spaceLight(stay)] : colorOf(stay.unitId);
  const original = stayById(stay.id) ?? stay;
  const movable = canChange(original) && (admin || original.start > today);
  const selected = (bubble?.kind === 'details' || bubble?.kind === 'edit') && bubble.stayId === stay.id;
  const classes = ['yt-event', 'occ-bar'];
  if (stay.end < today) classes.push('is-past');
  if (selected) classes.push('is-selected');
  if (previewIds.has(stay.id)) classes.push(previewBad ? 'is-bad' : 'is-preview');
  if (movable) classes.push('can-drag');
  if (flash === stay.id) classes.push('is-flash');
  const mark = compared?.marks.get(stay.id);
  if (mark) classes.push(`cmp-${mark}`);
  return (
    <button
      key={stay.id}
      type="button"
      className={classes.join(' ')}
      data-stay={stay.id}
      aria-label={`${unitName(stay)}, ${showDateRange(stay.start, stay.end)}${stay.copiedFrom ? `, מ${planName(stay.copiedFrom)}` : ''}`}
      style={{ ...style, background: color, color: posh ? POSH_TEXT : textColorOn(color) }}
      onPointerDown={movable ? (e) => startDrag(e, 'move', original) : undefined}
      onMouseEnter={(e) => showBarCard(g, e, stay)}
      onMouseMove={(e) => showBarCard(g, e, stay)}
      onMouseLeave={() => !dragRef.current && setTip(null)}
      onClick={() => {
        if (suppressClick.current) return;
        setTip(null);
        setBubble({ kind: 'details', stayId: stay.id, asking: false });
      }}
    >
      {/* Copied from another draft: its letter, before the name. */}
      {stay.copiedFrom && <span className="src-badge">{DRAFT_LETTER[stay.copiedFrom]}</span>}
      {unitName(stay)}
    </button>
  );
}

export function nameChip({ from, totalDays }: Pick<OccupancyView, 'from' | 'totalDays'>, column: OccupancyColumn, kind: 'hol' | 'evt') {
  const span = spanOf({ start: column.startDate, end: column.endDate }, from, totalDays);
  if (!span) return null;
  const when = column.startDate === column.endDate ? shortDate(column.startDate) : `${shortDate(column.startDate)}–${shortDate(column.endDate)}`;
  return (
    <span
      key={column.id}
      className={`name-chip ${kind}`}
      style={{ insetInlineStart: `${span.start}%`, width: `calc(${span.width}% - 1px)`, ...(column.color ? { ['--hol' as string]: safeColor(column.color) } : {}) }}
      title={`${column.title} · ${when}`}
    >
      {column.title}
    </span>
  );
}
