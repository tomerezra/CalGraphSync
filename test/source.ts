// Shared helpers for the tests that read the site's source text (client/src): reading a file, or a
// screen whose code is split over several files, and reading one CSS rule of styles.css.
import assert from 'node:assert/strict';
import fs from 'node:fs';

export const SRC = new URL('../client/src/', import.meta.url);

/** A file of client/src, as text. */
export const readSource = (file: string) => fs.readFileSync(new URL(file, SRC), 'utf8');

/** The text with every run of white space (new lines too) made one space. */
export const flat = (text: string) => text.replace(/\s+/g, ' ');

/**
 * The screens whose code is split over several files (moved, not changed - code scan finding 12, 2.12):
 * the main file first, then its parts. A test of what such a screen draws or does reads them all.
 */
export const PARTS: Record<string, string[]> = {
  'OccupancyGraph.tsx': [
    'OccupancyGraph.tsx', 'useStayDrag.ts', 'OccupancyRows.tsx', 'OccupancyBubbles.tsx', 'OccupancyStayDialog.tsx', 'OccupancyPlanWindows.tsx', 'OccupancyPlanBar.tsx',
    'OccupancyTip.tsx', 'occupancyPrefs.ts', 'TimelineNav.tsx',
  ],
  'EventForm.tsx': ['EventForm.tsx', 'eventFormHelpers.ts', 'EventOwnerSelect.tsx', 'EventLinksField.tsx', 'EventFormNotes.tsx', 'BlockChooser.tsx'],
  'LocationsTab.tsx': ['LocationsTab.tsx', 'ResponsibleUnitFields.tsx'],
  'SpacesTab.tsx': ['SpacesTab.tsx', 'ResponsibleUnitFields.tsx'],
  'YearTimeline.tsx': ['YearTimeline.tsx', 'TimelineNav.tsx'],
  'EventList.tsx': ['EventList.tsx', 'TimelineNav.tsx'],
  'LocationView.tsx': ['LocationView.tsx', 'TimelineNav.tsx'],
};

/** A screen's code: its file, and the files split off it (see PARTS); any other file as it is. */
export const readComponent = (file: string) => (PARTS[file] ?? [file]).map(readSource).join('\n');

/**
 * The declarations of the first rule of `css` whose selector list is exactly `selector`. The rule
 * starts a line; `indented` also finds one written further in (inside an @media block, say).
 */
export function cssRule(css: string, selector: string, { indented = false } = {}) {
  const escaped = selector.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const match = css.match(new RegExp(`(?:^|\\n)${indented ? '\\s*' : ''}${escaped}\\s*\\{([^}]*)\\}`));
  assert.ok(match, `missing rule ${selector}`);
  return match[1];
}
