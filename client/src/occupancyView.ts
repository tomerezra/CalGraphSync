// SharePoint version, "תעסוקה": what the parts of the occupancy graph (OccupancyGraph.tsx) share - the
// data, the state and the actions of one drawing - so that the drawing of the rows, the bubbles, the
// draft row and the windows can live in files of their own. Types only.
import type React from 'react';
import type { ReactNode, RefObject } from 'react';
import type { Bubble } from './OccupancyBubbles';
import type { Tip } from './OccupancyTip';
import type { compareView, copiedSources, DraftAsk, draftTools, Gesture, PlusSpot, stackedMarks } from './occupancyGraph';
import type { Comparison, Hole, Merge, PoshLight, Rules, Who } from './occupancyRules';
import type { Draft, Plan, SiteSettings, Space, Stay, Unit, User } from './types';
import type { Drag } from './useStayDrag';

type Setter<T> = React.Dispatch<React.SetStateAction<T>>;

export interface OccupancyView {
  // ---------- the data ----------
  units: Unit[];
  spaces: Space[];
  stays: Stay[];
  /** The stays of the plan on screen, and the same as drawn (a drag or a confirm shown on them). */
  planStays: Stay[];
  /** The stays of the plan on screen in the year on screen (by their first day): the whole-draft actions act on these only. */
  yearStays: Stay[];
  shownStays: Stay[];
  settings: SiteSettings;
  user: User | null;
  who: Who | null;
  admin: boolean;
  plan: Plan;
  editable: boolean;
  rules: Rules;
  today: string;
  year: number;
  month: string;
  from: string;
  to: string;
  totalDays: number;
  modeSwitch: ReactNode;
  onMonthChange: (month: string) => void;

  // ---------- names, colours, lookups ----------
  unitName: (stay: Pick<Stay, 'unitId' | 'unitName'>) => string;
  spaceName: (spaceId: string) => string;
  colorOf: (unitId: string) => string;
  spaceLight: (stay: Pick<Stay, 'spaceId' | 'unitId'>) => PoshLight;
  spaceById: Map<string, Space>;
  spaceOf: (stay: Stay) => Space | undefined;
  stayById: (id: string) => Stay | undefined;
  stayIndex: Map<string, Stay>;
  canChange: (stay: Stay) => boolean;
  canAddIn: (space: Space) => boolean;
  gestureProblem: (gesture: Gesture) => string;

  // ---------- the bubble and saving ----------
  bubble: Bubble | null;
  setBubble: (next: Bubble | null) => void;
  busy: boolean;
  save: (action: () => Promise<unknown>, flashId?: string, saidAfter?: string) => Promise<void>;
  saveEdit: (stay: Stay, edit: Extract<Bubble, { kind: 'edit' }>) => void;
  saveGesture: (gesture: Gesture) => void;
  openPlus: (space: Space, spot: PlusSpot) => void;
  /** The width of the rows' track on screen (px; 0 until measured), for the "+" of a narrow gap. */
  trackWidth: number;

  // ---------- dragging and the hover card ----------
  drag: Drag | null;
  dragRef: RefObject<Drag | null>;
  startDrag: (e: React.PointerEvent, kind: Drag['kind'], stay: Stay, second?: Stay) => void;
  suppressClick: RefObject<boolean>;
  setTip: (next: Tip | null) => void;
  tipControl: RefObject<((tip: Tip | null) => void) | null>;
  hoverFrame: RefObject<number>;
  hoverNext: RefObject<Tip | null>;
  shownGesture: Gesture | null;
  previewIds: Set<string>;
  previewBad: boolean;
  noRoomSpace: string | undefined;
  flash: string | null;

  // ---------- drawing ----------
  percent: (days: number) => string;
  offsetOf: (date: string) => number;
  inYear: (date: string) => boolean;
  barStyle: (stretch: { start: string; end: string }) => { insetInlineStart: string; width: string } | null;
  compared: ReturnType<typeof compareView> | null;
  stacked: ReturnType<typeof stackedMarks>;
  gapsOf: Hole[];
  holeFlash: string | null;
  posh: boolean;
  choosePosh: (next: boolean) => void;
  showHolidays: boolean;
  flipHolidays: () => void;

  // ---------- the whole draft ----------
  tools: ReturnType<typeof draftTools>;
  comparison: Comparison | null;
  compare: Partial<Record<Draft, boolean>>;
  setCompare: Setter<Partial<Record<Draft, boolean>>>;
  compareOn: boolean;
  ask: DraftAsk | null;
  setAsk: Setter<DraftAsk | null>;
  approveOpen: boolean;
  setApproveOpen: Setter<boolean>;
  planError: string | null;
  setPlanError: Setter<string | null>;
  done: { plan: Plan; text: string } | null;
  setDone: Setter<{ plan: Plan; text: string } | null>;
  runPlanAction: (action: DraftAsk | 'approve') => Promise<void>;
  openAsk: (next: DraftAsk) => void;
  openMerge: (from: Draft) => void;
  runMerge: (from: Draft) => Promise<void>;
  setMergeOpen: Setter<{ from: Draft; all: boolean } | null>;
  mergePreview: Merge | null;
  jumpToStay: (stay: Stay) => void;
  jumpToHole: (hole: Hole) => void;
  choosePlan: (next: Plan) => void;
  plans: Plan[];
  draftOwnerName: (draft: Plan) => string;
  myDraft: Draft | undefined;
  approveBlocked: string;
  sources: ReturnType<typeof copiedSources>;
}
