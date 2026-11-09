import { useState } from 'react';
import { CategoriesTab } from './CategoriesTab';
import { DeleteEventsTab } from './DeleteEventsTab';
import { DisplayTab } from './DisplayTab';
import { LayersTab } from './LayersTab';
import { StatusesTab } from './StatusesTab';
import { TransferTab } from './TransferTab';
import { ADMIN, type Category, type Layer, type SiteSettings, type Status, type Unit, type User } from './types';
import { UnitsTab } from './UnitsTab';
import { UsersPage } from './UsersPage';

interface Props {
  units: Unit[];
  layers: Layer[];
  categories: Category[];
  statuses: Status[];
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
const TABS = [
  { id: 'units', label: 'מסגרות', adminOnly: false },
  { id: 'categories', label: 'קטגוריות', adminOnly: true },
  { id: 'statuses', label: 'סטטוסים', adminOnly: true },
  { id: 'display', label: 'תצוגה', adminOnly: true },
  { id: 'layers', label: 'שכבות', adminOnly: true },
  { id: 'users', label: 'משתמשים', adminOnly: true },
  { id: 'delete-events', label: 'מחיקת מופעים', adminOnly: true },
  { id: 'transfer', label: 'ייבוא וגיבוי', adminOnly: true },
] as const;

export function SettingsPage({ units, layers, categories, statuses, settings, currentUser, onChanged, onRequested, onOpenEvent }: Props) {
  const [tab, setTab] = useState<(typeof TABS)[number]['id']>('units');
  const isAdmin = currentUser.role === ADMIN;

  return (
    <section className="settings">
      <nav className="tabs" role="tablist">
        {TABS.filter((entry) => isAdmin || !entry.adminOnly).map(({ id, label }) => (
          <button key={id} type="button" role="tab" aria-selected={tab === id} onClick={() => setTab(id)}>
            {label}
          </button>
        ))}
      </nav>
      {tab === 'units' && (
        <UnitsTab units={units} layers={layers} settings={settings} currentUser={currentUser} onChanged={onChanged} onRequested={onRequested} />
      )}
      {isAdmin && tab === 'categories' && <CategoriesTab categories={categories} units={units} onChanged={onChanged} />}
      {isAdmin && tab === 'statuses' && <StatusesTab statuses={statuses} onChanged={onChanged} />}
      {isAdmin && tab === 'display' && <DisplayTab settings={settings} onChanged={onChanged} />}
      {isAdmin && tab === 'layers' && <LayersTab layers={layers} units={units} onChanged={onChanged} />}
      {isAdmin && tab === 'users' && <UsersPage units={units} currentUser={currentUser} />}
      {isAdmin && tab === 'delete-events' && (
        <DeleteEventsTab units={units} layers={layers} categories={categories} statuses={statuses} onChanged={onChanged} />
      )}
      {isAdmin && tab === 'transfer' && <TransferTab onChanged={onChanged} onOpenEvent={onOpenEvent} />}
    </section>
  );
}
