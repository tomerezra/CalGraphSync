// SharePoint version, "תעסוקה": dragging in the occupancy graph - a border between two bars, an end of
// a bar, or a bar to another row. The window listeners are set once; they read the latest of
// everything through `live` (set on every drawing of the graph).
import type React from 'react';
import { type ReactNode, type RefObject, useEffect, useRef, useState } from 'react';
import type { Bubble } from './OccupancyBubbles';
import { borderDate, boundaryAt, dayAt, endDate, type Gesture, gestureChanges, movePlacement, startDate } from './occupancyGraph';
import type { Tip } from './OccupancyTip';
import type { Plan, Stay } from './types';

export interface Drag {
  kind: 'border' | 'end' | 'start' | 'move';
  stayId: string;
  secondId?: string;
  track: DOMRect;
  x0: number;
  y0: number;
  moved: boolean;
  gesture: Gesture | null;
  problem: string;
  /** The problem is that a stay would start after the year on screen: letting go shows "אי אפשר". */
  pastYear: boolean;
}

/** What the drag's listeners read, as of the latest drawing. */
export interface DragLive {
  planStays: Stay[];
  from: string;
  to: string;
  totalDays: number;
  gestureProblem: (gesture: Gesture) => string;
  yearProblem: (gesture: Gesture) => string;
  dragTip: (current: Drag) => ReactNode;
  plan: Plan;
  stays: Stay[];
}

export function useStayDrag({ live, rootRef, setTip, setBubble, suppressClick, hoverFrame }: {
  live: RefObject<DragLive>;
  rootRef: RefObject<HTMLDivElement | null>;
  setTip: (next: Tip | null) => void;
  setBubble: (next: Bubble | null) => void;
  suppressClick: RefObject<boolean>;
  hoverFrame: RefObject<number>;
}) {
  const [drag, setDrag] = useState<Drag | null>(null);
  const dragRef = useRef<Drag | null>(null);

  function startDrag(e: React.PointerEvent, kind: Drag['kind'], stay: Stay, second?: Stay) {
    if (e.button !== 0) return;
    const track = (e.currentTarget as HTMLElement).closest('.yt-track');
    if (!track) return;
    dragRef.current = { kind, stayId: stay.id, secondId: second?.id, track: track.getBoundingClientRect(), x0: e.clientX, y0: e.clientY, moved: false, gesture: null, problem: '', pastYear: false };
    dragPointer.current = null;
    if (kind !== 'move') e.preventDefault();
  }

  // A drag follows the pointer once per frame (the last place it reached); letting go first catches up.
  const dragPointer = useRef<{ x: number; y: number } | null>(null);
  const dragFrame = useRef(0);

  useEffect(() => {
    function move(e: PointerEvent) {
      const current = dragRef.current;
      if (!current) return;
      if (!current.moved && Math.abs(e.clientX - current.x0) + Math.abs(e.clientY - current.y0) < 5) return;
      current.moved = true;
      dragPointer.current = { x: e.clientX, y: e.clientY };
      if (!dragFrame.current) {
        dragFrame.current = requestAnimationFrame(() => {
          dragFrame.current = 0;
          follow();
        });
      }
    }
    function follow() {
      const current = dragRef.current;
      const e = dragPointer.current && { clientX: dragPointer.current.x, clientY: dragPointer.current.y };
      if (!current || !e) return;
      const { planStays: list, from: first, to: last, totalDays: total, gestureProblem: check, yearProblem: pastYear, dragTip: tipOf } = live.current;
      const stay = list.find((candidate) => candidate.id === current.stayId);
      if (!stay) return;
      const row = list.filter((candidate) => candidate.spaceId === stay.spaceId).sort((a, b) => a.start.localeCompare(b.start));
      const boundary = boundaryAt(current.track, e.clientX, first, total);
      let gesture: Gesture | null = null;
      if (current.kind === 'border') {
        const second = list.find((candidate) => candidate.id === current.secondId);
        if (second) gesture = { type: 'border', first: stay.id, second: second.id, date: borderDate(stay, second, boundary) };
      } else if (current.kind === 'end') {
        gesture = { type: 'end', id: stay.id, end: endDate(stay, row, boundary) };
      } else if (current.kind === 'start') {
        gesture = { type: 'start', id: stay.id, start: startDate(stay, row, boundary) };
      } else {
        const rows = [...(rootRef.current?.querySelectorAll<HTMLElement>('.occ-row') ?? [])];
        const target = rows.find((element) => {
          const rect = element.getBoundingClientRect();
          return e.clientY >= rect.top && e.clientY < rect.bottom;
        });
        const spaceId = target?.dataset.space;
        if (spaceId && spaceId !== stay.spaceId) {
          const targetTrack = target!.querySelector('.yt-track')!.getBoundingClientRect();
          const targetRow = list.filter((candidate) => candidate.spaceId === spaceId).sort((a, b) => a.start.localeCompare(b.start));
          gesture = { type: 'move', id: stay.id, spaceId, ...movePlacement(stay, targetRow, dayAt(targetTrack, e.clientX, first, total), { from: first, to: last }) };
        }
      }
      current.gesture = gesture;
      const problem = gesture ? check(gesture) : '';
      const yearText = gesture && !problem ? pastYear(gesture) : '';
      current.problem = problem || yearText;
      current.pastYear = !!yearText;
      setDrag({ ...current });
      setTip({ x: e.clientX, y: e.clientY, content: tipOf(current), bad: !!current.problem });
    }
    function up() {
      if (dragFrame.current) {
        cancelAnimationFrame(dragFrame.current);
        dragFrame.current = 0;
        follow();
      }
      const current = dragRef.current;
      dragRef.current = null;
      if (!current) return;
      setDrag(null);
      setTip(null);
      const stay = live.current.planStays.find((candidate) => candidate.id === current.stayId);
      if (!stay) return;
      if (!current.moved) {
        // A click on a border or an end: its date can be typed.
        if (current.kind === 'border' && current.secondId) {
          const second = live.current.planStays.find((candidate) => candidate.id === current.secondId);
          if (second) setBubble({ kind: 'confirm', gesture: { type: 'border', first: stay.id, second: second.id, date: second.start } });
        } else if (current.kind === 'end') setBubble({ kind: 'confirm', gesture: { type: 'end', id: stay.id, end: stay.end } });
        else if (current.kind === 'start') setBubble({ kind: 'confirm', gesture: { type: 'start', id: stay.id, start: stay.start } });
        // A plain click on a bar opens its details (onClick).
        return;
      }
      // The click that ends a drag opens nothing.
      suppressClick.current = true;
      setTimeout(() => {
        suppressClick.current = false;
      }, 0);
      if (!current.gesture) return;
      // Let go where it started (or an end already at the year's edge): nothing changes, nothing to confirm.
      if (!gestureChanges(live.current.planStays, current.gesture)) return;
      if (current.pastYear) {
        // A drag that would start a stay after the year (a move, a border or a start): the bubble
        // stands at the stay's own place, where it stays.
        setBubble({ kind: 'blocked', text: current.problem, spaceId: stay.spaceId, start: stay.start, end: stay.end });
        return;
      }
      if (current.kind === 'move' && current.problem) {
        const g = current.gesture as Extract<Gesture, { type: 'move' }>;
        setBubble({ kind: 'blocked', text: current.problem, spaceId: g.spaceId, start: g.start, end: g.end });
        return;
      }
      setBubble({ kind: 'confirm', gesture: current.gesture });
    }
    window.addEventListener('pointermove', move);
    window.addEventListener('pointerup', up);
    return () => {
      window.removeEventListener('pointermove', move);
      window.removeEventListener('pointerup', up);
      if (dragFrame.current) cancelAnimationFrame(dragFrame.current);
      if (hoverFrame.current) cancelAnimationFrame(hoverFrame.current);
    };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  return { drag, dragRef, startDrag };
}
