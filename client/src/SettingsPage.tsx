import { useState } from 'react';
import { CategoriesTab } from './CategoriesTab';
import { DeleteEventsTab } from './DeleteEventsTab';
import { DisplayTab } from './DisplayTab';
import { FILE_ONLY, managesLocations } from './api';
import { LocationsTab } from './LocationsTab';
import { LayersTab } from './LayersTab';
import { SpacesTab } from './SpacesTab';
import { StatusesTab } from './StatusesTab';
import { TransferTab } from './TransferTab';
import { ADMIN, type Category, type Layer, type Location, type SiteSettings, type Status, type Unit, type User } from './types';
import { UnitsTab } from './UnitsTab';
import { UsersPage } from './UsersPage';
import { transferTab } from './excelTool';

interface Props {
  units: Unit[];
  /** The units in the colours the user sees (see unitsForViewer): for the export picker only; every
   * other settings screen shows the stored colours. */
  viewerUnits: Unit[];
  layers: Layer[];
  categories: Category[];
  statuses: Status[];
  /** SharePoint version: the places of the list. */
  locations: Location[];
  settings: SiteSettings;
  currentUser: User;
  /** Units, categories or events were changed and must be loaded again. */
  onChanged: () => void;
  /** An editor's change to the units was sent to an administrator for approval. */
  onRequested: () => void;
  /** Opens an event's details card (a "בדיקת תקינות" line about an event). */
  onOpenEvent?: (eventId: string) => void;
}

// An editor manages only the units beneath their own; the rest is for an administrator.
// Layers always come before מסגרות, so "שכבות" is the first tab (an administrator's only).
const TABS = [
  { id: 'layers', label: 'שכבות', adminOnly: true },
  { id: 'units', label: 'מסגרות', adminOnly: false },
  { id: 'categories', label: 'קטגוריות', adminOnly: true },
  { id: 'statuses', label: 'סטטוסים', adminOnly: true },
  // SharePoint version: administrators and every editor (see managesLocations).
  { id: 'locations', label: 'מיקומים', adminOnly: false },
  // SharePoint version: "תעסוקה", an administrator's only.
  { id: 'spaces', label: 'מרחבים', adminOnly: true },
  { id: 'display', label: 'תצוגה', adminOnly: true },
  { id: 'users', label: 'משתמשים', adminOnly: true },
  { id: 'delete-events', label: 'מחיקת מופעים', adminOnly: true },
  // SharePoint version: editors too, with the Excel tool only, under its own name (see transferTab).
  { id: 'transfer', label: 'ייבוא וגיבוי', adminOnly: true },
] as const;

export function SettingsPage({ units, viewerUnits, layers, categories, statuses, locations, settings, currentUser, onChanged, onRequested, onOpenEvent }: Props) {
  const [tab, setTab] = useState<(typeof TABS)[number]['id']>('units');
  const isAdmin = currentUser.role === ADMIN;
  const placesTab = FILE_ONLY && managesLocations(currentUser, units);
  const transfer = transferTab(currentUser.role, FILE_ONLY);
  const shown = (entry: (typeof TABS)[number]) =>
    entry.id === 'locations' ? placesTab : entry.id === 'transfer' ? transfer.shown : entry.id === 'spaces' ? FILE_ONLY && isAdmin
      : isAdmin || !entry.adminOnly;

  return (
    <section className="settings">
      <nav className="tabs" role="tablist">
        {TABS.filter(shown).map(({ id, label }) => (
          <button key={id} type="button" role="tab" aria-selected={tab === id} onClick={() => setTab(id)}>
            {id === 'transfer' ? transfer.label : label}
          </button>
        ))}
      </nav>
      {tab === 'units' && (
        <UnitsTab units={units} layers={layers} settings={settings} currentUser={currentUser} onChanged={onChanged} onRequested={onRequested} />
      )}
      {isAdmin && tab === 'categories' && <CategoriesTab categories={categories} units={units} occupancyColor={settings.occupancyColor} onChanged={onChanged} />}
      {isAdmin && tab === 'statuses' && <StatusesTab statuses={statuses} onChanged={onChanged} />}
      {placesTab && tab === 'locations' && <LocationsTab locations={locations} units={units} currentUser={currentUser} onChanged={onChanged} />}
      {FILE_ONLY && isAdmin && tab === 'spaces' && <SpacesTab units={units} settings={settings} onChanged={onChanged} />}
      {isAdmin && tab === 'display' && <DisplayTab settings={settings} onChanged={onChanged} />}
      {isAdmin && tab === 'layers' && <LayersTab layers={layers} units={units} settings={settings} onChanged={onChanged} />}
      {isAdmin && tab === 'users' && <UsersPage units={units} currentUser={currentUser} />}
      {isAdmin && tab === 'delete-events' && (
        <DeleteEventsTab units={units} layers={layers} categories={categories} statuses={statuses} onChanged={onChanged} />
      )}
      {transfer.shown && tab === 'transfer' && (
        <TransferTab
          units={units}
          viewerUnits={viewerUnits}
          layers={layers}
          currentUser={currentUser}
          excelOnly={transfer.excelOnly}
          onChanged={onChanged}
          onOpenEvent={onOpenEvent}
        />
      )}
    </section>
  );
}
