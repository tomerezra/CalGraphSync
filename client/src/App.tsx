import { useCallback, useEffect, useMemo, useState } from 'react';
import { LoginDialog, PasswordDialog, SetupDialog } from './AccountDialogs';
import {
  exportEvents, fetchCategories, fetchChanges, fetchCurrentUser, fetchEvent, fetchSettings, fetchSiteState,
  fetchStatuses, fetchUnits, logout, onDataChanged, updateEvent,
} from './api';
import { safeColor } from './colors';
import { CopyLink } from './CopyLink';
import { toIsoDate } from './dates';
import { EventDetails } from './EventDetails';
import { EventForm } from './EventForm';
import { FilterBar } from './FilterBar';
import { type Filters, readUrl, type View, writeUrl, type Zoom } from './filters';
import { MonthCalendar } from './MonthCalendar';
import {
  ADMIN,
  DEFAULT_SETTINGS,
  type CalendarEvent,
  type Category,
  type Change,
  type ColorBy,
  type EventDraft,
  type SiteSettings,
  type Status,
  type Unit,
  type User,
} from './types';
import { editableUnitIds, unitTree } from './units';
import { RecentChanges, RECENT_DAYS } from './RecentChanges';
import { SettingsPage } from './SettingsPage';
import { YearTimeline } from './YearTimeline';

const VIEWS: { value: View; label: string }[] = [
  { value: 'month', label: 'לוח חודשי' },
  { value: 'year', label: 'גרף שנתי' },
];

const COLOR_MODES: { value: ColorBy; label: string }[] = [
  { value: 'unit', label: 'מסגרת' },
  { value: 'category', label: 'קטגוריה' },
];

const byId = <T extends { id: string }>(items: T[]) => new Map(items.map((item) => [item.id, item]));

export function App() {
  const [lookups, setLookups] = useState<{ units: Unit[]; categories: Category[]; statuses: Status[] } | null>(null);
  const [user, setUser] = useState<User | null>(null);
  const [page, setPage] = useState<'calendar' | 'settings'>('calendar');
  const [dialog, setDialog] = useState<'login' | 'password' | null>(null);
  const [colorBy, setColorBy] = useState<ColorBy>('unit');
  // Filters and the month on screen live in the address bar, so the view can be shared as a link.
  const [initialView] = useState(readUrl);
  const [filters, setFilters] = useState<Filters>(initialView.filters);
  const [view, setView] = useState<View>(initialView.view);
  const [month, setMonth] = useState(initialView.month);
  const [zoom, setZoom] = useState<Zoom>(initialView.zoom);
  useEffect(() => writeUrl(filters, { view, month, zoom }), [filters, view, month, zoom]);
  const [selected, setSelected] = useState<CalendarEvent | null>(null);
  const [draft, setDraft] = useState<EventDraft | null>(null);
  const [refreshKey, setRefreshKey] = useState(0);
  // A failed action (as opposed to `error`, which is a failed load).
  const [notice, setNotice] = useState<string | null>(null);
  const [error, setError] = useState<string | null>(null);
  const [demo, setDemo] = useState(false);
  const [settings, setSettings] = useState<SiteSettings>(DEFAULT_SETTINGS);
  const [needsSetup, setNeedsSetup] = useState(false);

  const loadLookups = useCallback(() => {
    Promise.all([fetchUnits(), fetchCategories(), fetchStatuses()])
      .then(([units, categories, statuses]) => setLookups({ units, categories, statuses }))
      .catch((e: Error) => setError(e.message));
    fetchSettings().then(setSettings, () => undefined);
  }, []);

  useEffect(() => {
    loadLookups();
    fetchCurrentUser().then(setUser, () => setUser(null));
    fetchSiteState().then(
      (state) => {
        setDemo(state.demo);
        setNeedsSetup(state.setup);
      },
      (e: Error) => setError(e.message),
    );
    // File-only version: pick up what other people save.
    onDataChanged(() => {
      loadLookups();
      setRefreshKey((key) => key + 1);
    });
  }, [loadLookups]);

  const [changes, setChanges] = useState<Change[]>([]);
  const [showChanges, setShowChanges] = useState(false);
  useEffect(() => {
    fetchChanges().then(setChanges, () => setChanges([]));
  }, [refreshKey]);

  async function openChanged(eventId: string) {
    try {
      setSelected(await fetchEvent(eventId));
      setShowChanges(false);
    } catch (e) {
      setNotice(e instanceof Error ? e.message : 'המופע לא נמצא');
    }
  }

  const units = useMemo(() => byId(lookups?.units ?? []), [lookups]);
  const categories = useMemo(() => byId(lookups?.categories ?? []), [lookups]);

  const editableUnits = useMemo(
    () => editableUnitIds(user, lookups?.units ?? []),
    [user, lookups],
  );
  const canEdit = editableUnits.size > 0;
  const refresh = () => setRefreshKey((key) => key + 1);

  function newEvent(startDate: string, endDate: string) {
    if (!lookups || !canEdit) return;
    const allowed = unitTree(lookups.units.filter((unit) => editableUnits.has(unit.id)));
    setDraft({
      title: '',
      startDate,
      endDate,
      startTime: '',
      endTime: '',
      // The user's own unit, which is also the top of what they may edit.
      unitId: user && editableUnits.has(user.unitId) ? user.unitId : (allowed[0]?.unit.id ?? ''),
      categoryId: lookups.categories[0]?.id ?? '',
      location: '',
      description: '',
      // The first status in the list is the one a new event starts with.
      status: lookups.statuses[0]?.name ?? '',
      // The default: an event of several days is in the yearly graph, a one-day event is not.
      showInGraph: startDate !== endDate,
      blockedUnits: '',
    });
  }

  async function moveEvent(event: CalendarEvent, startDate: string, endDate: string) {
    try {
      await updateEvent(event.id, { startDate, endDate, version: event.version });
      setNotice(null);
    } catch (e) {
      setNotice(e instanceof Error ? e.message : 'העדכון נכשל');
      throw e;
    } finally {
      refresh();
    }
  }

  // Editors (not administrators) can be blocked by events of the units above them.
  const blockedHere = !!user && user.role !== ADMIN && view === 'month';
  const isAdmin = user?.role === ADMIN;
  // Editors reach the settings too, for the units beneath their own.
  const showSettings = page === 'settings' && !!user;
  const legend = colorBy === 'unit' ? lookups?.units : lookups?.categories;

  async function signOut() {
    await logout().catch(() => {});
    setUser(null);
    setDraft(null);
    setPage('calendar');
  }

  return (
    <div className="app">
      <header className="app-header">
        <div className="title">
          <h1>לוח שנה ארגוני</h1>
          {/* Kept here, apart from everything that comes and goes, so it is always in the same place. */}
          <button type="button" className="changes-button" onClick={() => setShowChanges(true)}>
            שינויים אחרונים
            {changes.length > 0 && <span className="count">{changes.length}</span>}
          </button>
        </div>
        <nav className="account">
          {user ? (
            <>
              <span className="who">
                {user.fullName} · {user.role}
              </span>
              <button type="button" onClick={() => setPage(showSettings ? 'calendar' : 'settings')}>
                {showSettings ? 'חזרה ללוח' : isAdmin ? 'הגדרות' : 'ניהול מסגרות'}
              </button>
              <button type="button" onClick={() => setDialog('password')}>החלפת סיסמה</button>
              <button type="button" onClick={signOut}>התנתקות</button>
            </>
          ) : (
            <button type="button" onClick={() => setDialog('login')}>התחברות לעריכה</button>
          )}
        </nav>
      </header>

      {demo && (
        <p className="demo-banner">
          סביבת התנסות עם נתוני הדגמה. מה שמוזן כאן נמחק כשהשרת נרדם (אחרי כרבע שעה בלי שימוש), ואין
          להזין מידע אמיתי של הארגון.
        </p>
      )}
      {error && (
        <p className="error" role="alert">
          {error}
        </p>
      )}
      {notice && (
        <p className="error notice" role="alert">
          {notice}
          <button type="button" className="close" aria-label="סגירה" onClick={() => setNotice(null)}>
            ×
          </button>
        </p>
      )}

      {user && showSettings && lookups ? (
        <SettingsPage
          units={lookups.units}
          categories={lookups.categories}
          statuses={lookups.statuses}
          settings={settings}
          currentUser={user}
          onChanged={() => {
            loadLookups();
            refresh();
          }}
        />
      ) : (
        <>
          {lookups && (
            <FilterBar
              filters={filters}
              units={lookups.units}
              categories={lookups.categories}
              statuses={lookups.statuses}
              onChange={setFilters}
            />
          )}
          <div className="toolbar">
            <div className="segmented" role="group" aria-label="תצוגה">
              {VIEWS.map((option) => (
                <button
                  key={option.value}
                  type="button"
                  aria-pressed={view === option.value}
                  onClick={() => setView(option.value)}
                >
                  {option.label}
                </button>
              ))}
            </div>
            <CopyLink />
            <button
              type="button"
              onClick={() => exportEvents(filters).catch((e: Error) => setNotice(e.message))}
            >
              ייצוא לאקסל
            </button>
            {canEdit && (
              <button
                type="button"
                className="primary"
                onClick={() => newEvent(toIsoDate(new Date()), toIsoDate(new Date()))}
              >
                מופע חדש
              </button>
            )}
            <div className="color-by segmented" role="group" aria-label="צבע לפי">
              <span>צבע לפי</span>
              {COLOR_MODES.map((mode) => (
                <button
                  key={mode.value}
                  type="button"
                  aria-pressed={colorBy === mode.value}
                  onClick={() => setColorBy(mode.value)}
                >
                  {mode.label}
                </button>
              ))}
            </div>
          </div>

          {/* The legend has a row of its own, under the buttons. */}
          {legend && (
            <ul className="legend">
              {legend.map((item) => (
                <li key={item.id}>
                  <span className="swatch" style={{ background: safeColor(item.color) }} />
                  {'icon' in item && item.icon && <img className="unit-icon" src={item.icon} alt="" />}
                  {item.name}
                </li>
              ))}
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
          )}

          <main className="calendar">
            {lookups && view === 'year' && (
              <YearTimeline
                units={lookups.units}
                unitsById={units}
                categories={categories}
                colorBy={colorBy}
                filters={filters}
                month={month}
                zoom={zoom}
                onMonthChange={setMonth}
                onZoomChange={setZoom}
                statuses={lookups.statuses}
                pinTopUnits={settings.pinTopUnits}
                refreshKey={refreshKey}
                onSelect={setSelected}
                onError={setError}
              />
            )}
            {lookups && view === 'month' && (
              <MonthCalendar
                units={units}
                categories={categories}
                statuses={lookups.statuses}
                colorBy={colorBy}
                filters={filters}
                initialMonth={month}
                onMonthChange={setMonth}
                user={user}
                editableUnits={editableUnits}
                refreshKey={refreshKey}
                onSelect={setSelected}
                onCreate={newEvent}
                onMove={moveEvent}
                onBlocked={setNotice}
                onError={setError}
              />
            )}
          </main>
        </>
      )}

      <EventDetails
        event={selected}
        units={units}
        categories={categories}
        canEdit={!!selected && editableUnits.has(selected.unitId)}
        onEdit={(event) => {
          setSelected(null);
          setDraft(event);
        }}
        onDuplicate={({ id, version, ...copy }) => {
          setSelected(null);
          setDraft(copy);
        }}
        onDeleted={() => {
          setSelected(null);
          refresh();
        }}
        onClose={() => setSelected(null)}
      />

      {showChanges && (
        <RecentChanges
          changes={changes}
          units={units}
          onOpen={openChanged}
          onClose={() => setShowChanges(false)}
        />
      )}

      {draft && lookups && (
        <EventForm
          draft={draft}
          units={lookups.units}
          editableUnits={editableUnits}
          user={user}
          categories={lookups.categories}
          statuses={lookups.statuses}
          onClose={() => setDraft(null)}
          onSaved={() => {
            setDraft(null);
            refresh();
          }}
        />
      )}

      {dialog === 'login' && (
        <LoginDialog
          onClose={() => setDialog(null)}
          onLogin={(loggedIn) => {
            setUser(loggedIn);
            setDialog(null);
          }}
        />
      )}
      {dialog === 'password' && <PasswordDialog onClose={() => setDialog(null)} />}
      {needsSetup && (
        <SetupDialog
          onDone={(admin) => {
            setUser(admin);
            setNeedsSetup(false);
            loadLookups();
          }}
        />
      )}
    </div>
  );
}
