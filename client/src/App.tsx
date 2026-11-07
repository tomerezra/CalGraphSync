import { useCallback, useEffect, useLayoutEffect, useMemo, useRef, useState } from 'react';
import { flushSync } from 'react-dom';
import { LoginDialog, PasswordDialog, SetupDialog, SplitDialog } from './AccountDialogs';
import {
  createRequest, exportEvents, isAncestorDuplicate, isBlockedError, fetchCategories, fetchChanges, fetchRequests, fetchCurrentUser, fetchEvent, fetchSettings, fetchSiteState,
  fetchLayers, fetchStatuses, fetchUnits, FILE_ONLY, logout, onDataChanged, onReadState, onSaveState, saveDefaultFilter, updateEvent,
} from './api';
import { blockRequestTo, errorClass } from './notices';
import { safeColor } from './colors';
import { toIsoDate } from './dates';
import { byId } from './helpers';
import { EventDetails } from './EventDetails';
import { EventList } from './EventList';
import { EventForm } from './EventForm';
import { FilterBar } from './FilterBar';
import { type FilterChoices, filtersAtSignIn } from './defaultFilter';
import { HelpDialog } from './HelpDialog';
import { Brand } from './Brand';
import { WhatsNew, whatsNewPending } from './WhatsNew';
import { type Filters, NO_FILTERS, readUrl, type View, writeUrl, type Zoom } from './filters';
import { type DetailKey, readDetails, writeDetails } from './listDetails';
import { monthTitle } from './listView';
import { filterLine, pageRule, printBrand, printStamp } from './printHeader';
import { DISPLAY_VERSION } from './version';
import { MonthCalendar } from './MonthCalendar';
import {
  ADMIN,
  DEFAULT_SETTINGS,
  DEFAULT_SITE_NAME,
  type CalendarEvent,
  type Category,
  type Change,
  type ChangeRequest,
  type ColorBy,
  type DefaultFilter,
  type EventDraft,
  HOLIDAYS,
  type Layer,
  PENDING,
  type SiteSettings,
  type Status,
  type Unit,
  type User,
} from './types';
import { editableLayerIds } from './layers';
import { legendFamilies, legendHint, legendItems, NOTHING_ON_SCREEN, type OnScreen, sameOnScreen } from './legend';
import { LegendCards } from './LegendCards';
import { editableUnitIds, unitTree } from './units';
import { countNewChanges, effectiveMarker, isNewChange, markerToStore, readMarker, writeMarker } from './newChanges';
import { RecentChanges, RECENT_DAYS } from './RecentChanges';
import { RequestsDialog, toEditors } from './RequestsDialog';
import { afterFailedRead, readKey } from './requestsList';
import { SettingsPage } from './SettingsPage';
import { YearTimeline } from './YearTimeline';

// The list view is in the SharePoint version only (see docs/next-steps.md, server version gaps).
const VIEWS: { value: View; label: string }[] = [
  { value: 'month', label: 'לוח חודשי' },
  { value: 'year', label: 'גרף שנתי' },
  ...(FILE_ONLY ? [{ value: 'list' as const, label: 'רשימה' }] : []),
];

const COLOR_MODES: { value: ColorBy; label: string }[] = [
  { value: 'unit', label: 'מסגרת' },
  { value: 'category', label: 'קטגוריה' },
];

export function App() {
  const [lookups, setLookups] = useState<{ units: Unit[]; categories: Category[]; statuses: Status[]; layers: Layer[] } | null>(null);
  const [user, setUser] = useState<User | null>(null);
  const [signingOut, setSigningOut] = useState(false);
  const [page, setPage] = useState<'calendar' | 'settings'>('calendar');
  const [dialog, setDialog] = useState<'login' | 'password' | null>(null);
  const [colorBy, setColorBy] = useState<ColorBy>('unit');
  // Filters and the month on screen live in the address bar, so the view can be shared as a link.
  const [initialView] = useState(readUrl);
  const [filters, setFilters] = useState<Filters>(initialView.filters);
  const [view, setView] = useState<View>(FILE_ONLY || initialView.view !== 'list' ? initialView.view : 'month');
  const [month, setMonth] = useState(initialView.month);
  const [zoom, setZoom] = useState<Zoom>(initialView.zoom);
  useEffect(() => writeUrl(filters, { view, month, zoom }), [filters, view, month, zoom]);
  const [selected, setSelected] = useState<CalendarEvent | null>(null);
  const [draft, setDraft] = useState<EventDraft | null>(null);
  // The draft is a form opened again as it was filled in (after a failed save): nothing in it is a default.
  const [draftAsFilled, setDraftAsFilled] = useState(false);
  // The days of a new event are blocked for the user: the form says so up front.
  const [blockedNotice, setBlockedNotice] = useState<string | null>(null);
  const [refreshKey, setRefreshKey] = useState(0);
  // A failed action (as opposed to `error`, which is a failed load).
  const [notice, setNotice] = useState<string | null>(null);
  // A background save of a new or changed event that failed: its form, to open again from the notice.
  const [reopen, setReopen] = useState<{ message: string; draft: EventDraft; userId: string } | null>(null);
  // Someone other than the one who filled in the form tried to open it again.
  const [reopenRefused, setReopenRefused] = useState(false);
  // "פתיחה מחדש" was pressed while logged out: the form opens once the user has logged in.
  const [reopenAfterLogin, setReopenAfterLogin] = useState(false);
  // File-only version: a later version of the site was uploaded; this page saves nothing until reloaded.
  const [newVersion, setNewVersion] = useState(false);
  // File-only version: reading the SharePoint folder fails just now (cleared when a read succeeds).
  const [unreachable, setUnreachable] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [demo, setDemo] = useState(false);
  const [settings, setSettings] = useState<SiteSettings>(DEFAULT_SETTINGS);
  const [needsSetup, setNeedsSetup] = useState(false);
  // The name an administrator gave the site, or the usual one.
  const siteName = settings.siteName || DEFAULT_SITE_NAME;
  useEffect(() => {
    document.title = siteName;
  }, [siteName]);
  // File-only version: the folder still has the single data file of an earlier version.
  const [needsSplit, setNeedsSplit] = useState(false);
  const [splitLater, setSplitLater] = useState(false);
  // File-only version: event changes still on their way to the folder.
  const [saving, setSaving] = useState(0);

  const loadLookups = useCallback(() => {
    Promise.all([fetchUnits(), fetchCategories(), fetchStatuses(), fetchLayers()])
      .then(([units, categories, statuses, layers]) => setLookups({ units, categories, statuses, layers }))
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
        setNeedsSplit(state.split);
        setNewVersion(state.newVersion);
      },
      (e: Error) => setError(e.message),
    );
    // File-only version: pick up what other people save - and notice a newer version of the site.
    onDataChanged(() => {
      loadLookups();
      setRefreshKey((key) => key + 1);
      fetchSiteState().then((state) => setNewVersion(state.newVersion), () => undefined);
    });
    onReadState((ok) => setUnreachable(!ok));
    onSaveState((state) => {
      setSaving(state.pending);
      if (state.failed) {
        setNotice(state.failed);
        setReopen(state.about?.draft ? { message: state.failed, draft: state.about.draft, userId: state.about.userId ?? '' } : null);
        setReopenRefused(false);
      }
    });
  }, [loadLookups]);

  const [changes, setChanges] = useState<Change[]>([]);
  const [showChanges, setShowChanges] = useState(false);
  const [showHelp, setShowHelp] = useState(false);
  // What changed in this version: for editors and administrators, once they are logged in.
  const [whatsNewClosed, setWhatsNewClosed] = useState(false);
  const showWhatsNew = !!user && !user.mustChangePassword && !whatsNewClosed && whatsNewPending();
  // Requests to change locked events: all of them for an administrator, one's own for an editor.
  const [requests, setRequests] = useState<ChangeRequest[]>([]);
  const [showRequests, setShowRequests] = useState(false);
  // A done action worth a word (a request sent), as opposed to `notice`, which is a failure.
  const [info, setInfo] = useState<string | null>(null);
  // Who is logged in and the internal-events choice decide which internal events' changes are listed.
  // A failed read keeps the last list read for the same user and choice (the count does not drop to
  // 0, see afterFailedRead); logging out clears it at once, and a reply that a newer read (or
  // logging out) replaced is ignored.
  const changesReadFor = useRef<string | null>(null);
  const changesUser = useRef<string | null>(null);
  useEffect(() => {
    const userId = user?.id ?? null;
    if (changesUser.current && changesUser.current !== userId) {
      changesReadFor.current = null;
      setChanges([]);
    }
    changesUser.current = userId;
    const key = readKey(userId, filters.internal);
    let current = true;
    fetchChanges(filters.internal).then(
      (list) => {
        if (!current) return;
        changesReadFor.current = key;
        setChanges(list);
      },
      () => {
        if (current) setChanges((previous) => afterFailedRead(previous, changesReadFor.current, key));
      },
    );
    return () => {
      current = false;
    };
  }, [refreshKey, user, filters.internal]);
  // "New since your last visit" (SharePoint version, logged-in users; see newChanges.ts): the button
  // counts only the changes after this browser's marker for the user, and opening the list moves
  // the marker on. While the list is open, its entries are tagged by the marker as it was on opening.
  const tracksNew = FILE_ONLY && !!user;
  // Read afresh each time: another tab may have moved it on.
  const marker = user ? effectiveMarker(readMarker(user.id)) : null;
  const [openedMarker, setOpenedMarker] = useState<string | null>(null);
  const changesCount = tracksNew ? countNewChanges(changes, marker, user.username) : changes.length;
  // Shown again when the marker moved (the count on the button follows it).
  const [, setMarkerVersion] = useState(0);

  function openChanges() {
    if (user && tracksNew) {
      const stored = readMarker(user.id);
      setOpenedMarker(effectiveMarker(stored));
      const next = markerToStore(changes, stored);
      if (next) {
        writeMarker(user.id, next);
        setMarkerVersion((version) => version + 1);
      }
    }
    setShowChanges(true);
  }

  // Whose requests the list holds: a failed read keeps the last list only for that same user.
  const requestsReadFor = useRef<string | null>(null);
  useEffect(() => {
    if (!user) {
      requestsReadFor.current = null;
      return setRequests([]);
    }
    // A read that a newer one (or logging out) replaced is ignored.
    let current = true;
    fetchRequests().then(
      (list) => {
        if (!current) return;
        requestsReadFor.current = user.id;
        setRequests(list);
      },
      () => {
        if (current) setRequests((previous) => afterFailedRead(previous, requestsReadFor.current, user.id));
      },
    );
    return () => {
      current = false;
    };
  }, [user, refreshKey]);
  // The ones waiting for this user to decide. An administrator's own: not those sent to the
  // editors of a blocking unit, which an administrator can decide too, but need not (unless only
  // an administrator can, see toEditors).
  const pendingRequests = requests.filter(
    (request) => request.status === PENDING && request.canDecide && !(user?.role === ADMIN && toEditors(request)),
  ).length;

  function requested() {
    setInfo('הבקשה נשלחה לאישור. אפשר לעקוב אחריה בכפתור "בקשות", בלשונית "נשלחו".');
    refresh();
  }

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
  const layers = useMemo(() => byId(lookups?.layers ?? []), [lookups]);

  const editableUnits = useMemo(
    () => editableUnitIds(user, lookups?.units ?? []),
    [user, lookups],
  );
  const editableLayers = useMemo(() => editableLayerIds(user, lookups?.layers ?? []), [user, lookups]);
  const canEdit = editableUnits.size > 0 || editableLayers.size > 0;
  const canEditEvent = useCallback(
    (event: CalendarEvent) => (event.layerId ? editableLayers.has(event.layerId) : editableUnits.has(event.unitId)),
    [editableLayers, editableUnits],
  );
  const refresh = () => setRefreshKey((key) => key + 1);
  // Logging in or out changes which internal events are shown: load the events again.
  const userId = user?.id;
  const firstUser = useRef(true);
  useEffect(() => {
    if (firstUser.current) {
      firstUser.current = false;
      return;
    }
    refresh();
  }, [userId]);

  function newEvent(startDate: string, endDate: string, blocked?: string) {
    if (!lookups || !canEdit) return;
    setBlockedNotice(blocked ?? null);
    setDraftAsFilled(false);
    const allowed = unitTree(lookups.units.filter((unit) => editableUnits.has(unit.id)));
    // Someone who edits only layers (an outside body's liaison) starts in their first layer.
    const firstLayer = allowed.length ? '' : (lookups.layers.find((layer) => editableLayers.has(layer.id))?.id ?? '');
    setDraft({
      title: '',
      startDate,
      endDate,
      startTime: '',
      endTime: '',
      // The user's own unit, which is also the top of what they may edit.
      unitId: user && editableUnits.has(user.unitId) ? user.unitId : (allowed[0]?.unit.id ?? ''),
      layerId: firstLayer,
      categoryId: lookups.categories[0]?.id ?? '',
      location: '',
      description: '',
      // The first status in the list is the one a new event starts with.
      status: lookups.statuses[0]?.name ?? '',
      // The default: an event of several days is in the yearly graph, a one-day event is not.
      showInGraph: startDate !== endDate,
      blockedUnits: '',
      locked: false,
      internal: false,
    });
  }

  async function moveEvent(event: CalendarEvent, startDate: string, endDate: string) {
    // A locked event stays where it is; anyone but an administrator can ask for it to be moved.
    if (event.locked && user?.role !== ADMIN) {
      const ask = window.confirm('המופע נעול על ידי מנהל מערכת. לשלוח בקשה להזזה לתאריכים החדשים?');
      if (ask) {
        await createRequest({ targetId: event.id, action: 'עדכון', changes: { startDate, endDate }, note: '' })
          .then(requested, (e: Error) => setNotice(e.message));
      }
      throw new Error('locked');
    }
    try {
      await updateEvent(event.id, { startDate, endDate, version: event.version });
      setNotice(null);
    } catch (e) {
      // Moved into blocked dates: can be asked of whoever set the block (of administrators when a twin
      // is above, or the block is a layer's).
      if (isBlockedError(e) && window.confirm(`${(e as Error).message}\nלשלוח בקשה להזזה ${blockRequestTo((e as Error).message)}?`)) {
        await createRequest({ subject: 'חסימה', action: 'עדכון', targetId: event.id, changes: { startDate, endDate }, note: '' })
          .then(requested, (err: Error) => setNotice(err.message));
        throw e;
      }
      // The same event in a unit above: moved anyway by an administrator, asked for by an editor.
      if (isAncestorDuplicate(e)) {
        // An editor is told that going on sends a request (as with blocked dates above).
        if (!window.confirm(user?.role === ADMIN ? `${e.message} להמשיך?` : `${e.message}\nלשלוח בקשה לאישור מנהל מערכת?`)) throw e;
        if (user?.role === ADMIN) {
          try {
            await updateEvent(event.id, { startDate, endDate, version: event.version, confirmDuplicate: true });
            setNotice(null);
            return;
          } catch (err) {
            setNotice(err instanceof Error ? err.message : 'העדכון נכשל');
            throw err;
          }
        }
        await createRequest({ subject: 'כפילות', action: 'עדכון', targetId: event.id, changes: { startDate, endDate }, note: '' })
          .then(requested, (err: Error) => setNotice(err.message));
        throw e;
      }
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
  // What the view on screen has events of (each view reports it once its events are loaded): the
  // colour legend lists only those, in the order they are shown everywhere else - the layers, then
  // the units as in the tree or the categories as listed.
  const [onScreen, setOnScreen] = useState<OnScreen>(NOTHING_ON_SCREEN);
  const reportOnScreen = useCallback((next: OnScreen) => setOnScreen((current) => (sameOnScreen(current, next) ? current : next)), []);
  // Coloured by unit, the units come in a card per top unit (legendFamilies); coloured by category,
  // in one flat row.
  const legend = useMemo(() => {
    if (!lookups) return null;
    if (colorBy === 'unit') {
      const families = legendFamilies(onScreen, lookups.units, lookups.layers);
      return { ...families, items: [], count: families.layers.length + families.cards.length };
    }
    const flat = legendItems(onScreen, colorBy, {
      units: unitTree(lookups.units).map(({ unit }) => unit),
      categories: lookups.categories,
      layers: lookups.layers,
    });
    return { ...flat, cards: null, count: flat.layers.length + flat.items.length };
  }, [lookups, onScreen, colorBy]);

  // The details the list (and its print) shows besides the title and the date: each user's own
  // choice, kept in this browser (see listDetails.ts).
  const [details, setDetails] = useState<DetailKey[]>(() => readDetails(userId));
  useEffect(() => setDetails(readDetails(userId)), [userId]);
  function changeDetails(next: DetailKey[]) {
    setDetails(next);
    writeDetails(userId, next);
  }

  // Print (SharePoint version): exactly what is on screen - the month view or the list, with the
  // filters on. Not the yearly graph, which does not fit a page.
  const printable = FILE_ONLY && !showSettings && view !== 'year';
  const [printTime, setPrintTime] = useState(() => new Date());
  useEffect(() => {
    if (!FILE_ONLY) return;
    // Also when printing from the browser's own menu: the time printed is the time of printing.
    const stamp = () => flushSync(() => setPrintTime(new Date()));
    window.addEventListener('beforeprint', stamp);
    return () => window.removeEventListener('beforeprint', stamp);
  }, []);
  // The page rule: the month view across the page, the list along it; at the foot of the first page
  // the time of printing, who printed and the site's version (see pageRule). A layout effect, so the
  // rule is rewritten within the print's own `beforeprint` (flushSync above), before the page is laid out.
  const printedBy = user?.fullName;
  useLayoutEffect(() => {
    if (!FILE_ONLY) return;
    const style = document.createElement('style');
    style.textContent = pageRule({
      orientation: view === 'list' ? 'portrait' : 'landscape',
      // "עמוד X מתוך Y" in the list only: the month is always printed on one page.
      pageNumbers: view === 'list',
      // Only where the print shows the month or the list (as the header at the top of the page).
      foot: printable ? { stamp: printStamp(printTime, printedBy), brand: printBrand(DISPLAY_VERSION) } : null,
    });
    document.head.appendChild(style);
    return () => style.remove();
  }, [view, printable, printTime, printedBy]);

  function reopenForm(failedDraft: EventDraft) {
    setBlockedNotice(null);
    setDraft(failedDraft);
    setDraftAsFilled(true);
    setReopen(null);
    setNotice(null);
  }

  async function signOut() {
    setSigningOut(true);
    await logout().catch(() => {});
    setSigningOut(false);
    signedInId.current = null; // at once, before the next render, for answers that arrive in between
    setUser(null);
    setDraft(null);
    setPage('calendar');
    // Back to the normal view, as "נקה סינון" - a default filter applied at sign-in goes with it.
    setFilters(NO_FILTERS);
    // Messages about the previous user's actions go with them.
    setInfo(null);
    setNotice(null);
  }

  // SharePoint version only: the signed-in user's default filter, saved or deleted from the filter bar.
  const [savingDefault, setSavingDefault] = useState(false);
  // The signed-in user's id as of the last render, so a late answer can tell whether they are still here.
  const signedInId = useRef<string | null>(null);
  signedInId.current = user?.id ?? null;
  async function changeDefaultFilter(saved: DefaultFilter | null) {
    setSavingDefault(true);
    const askedBy = signedInId.current;
    try {
      const updated = await saveDefaultFilter(saved);
      // Only for the one still signed in (not after signing out, or as someone else) - user and message alike.
      setUser((current) => (current?.id === updated.id ? { ...current, defaultFilter: updated.defaultFilter } : current));
      if (signedInId.current === updated.id) {
        setInfo(saved ? 'הסינון נשמר כברירת המחדל שלך ויוחל בכל התחברות.' : 'ברירת המחדל נמחקה. מההתחברות הבאה יוצג הלוח הרגיל.');
      }
    } catch (e) {
      if (signedInId.current !== null && signedInId.current === askedBy) setNotice((e as Error).message);
    } finally {
      setSavingDefault(false);
    }
  }
  const filterChoices: FilterChoices | null = lookups && {
    units: lookups.units,
    layerIds: lookups.layers.map((layer) => layer.id),
    categoryIds: lookups.categories.map((category) => category.id),
    statusNames: lookups.statuses.map((status) => status.name),
  };

  return (
    <div className={`app view-${view}`}>
      <header className="app-header">
        <div className="title">
          <h1>
            {settings.siteLogo && <img className="site-logo" src={settings.siteLogo} alt="" />}
            {siteName}
          </h1>
          {/* Kept here, apart from everything that comes and goes, so it is always in the same place. */}
          <button type="button" className="changes-button" onClick={openChanges}>
            שינויים אחרונים
            {changesCount > 0 && <span className="count">{changesCount}</span>}
          </button>
          <button type="button" onClick={() => exportEvents(filters).catch((e: Error) => setNotice(e.message))}>
            ייצוא לאקסל
          </button>
          {printable && (
            <button type="button" onClick={() => window.print()}>
              הדפסה
            </button>
          )}
          {user && (isAdmin || requests.length > 0 || editableUnits.size > 0) && (
            <button type="button" className="changes-button" onClick={() => setShowRequests(true)}>
              בקשות
              {pendingRequests > 0 && <span className="count">{pendingRequests}</span>}
            </button>
          )}
          {saving > 0 && (
            <span className="saving" role="status">
              שומר…
            </span>
          )}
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
              <button type="button" onClick={signOut} disabled={signingOut}>
                {signingOut ? 'מתנתק…' : 'התנתקות'}
              </button>
            </>
          ) : (
            <button type="button" onClick={() => setDialog('login')}>התחברות לעריכה</button>
          )}
          {/* At the far (left) end of the header. */}
          <button type="button" className="help-button" aria-label="מדריך למשתמש" title="מדריך למשתמש" onClick={() => setShowHelp(true)}>
            ?
          </button>
        </nav>
      </header>

      {demo && (
        <p className="demo-banner">
          סביבת התנסות עם נתוני הדגמה. מה שמוזן כאן נמחק כשהשרת נרדם (אחרי כרבע שעה בלי שימוש), ואין
          להזין מידע אמיתי של הארגון.
        </p>
      )}
      {newVersion && (
        <p className="demo-banner" role="alert">
          הועלתה גרסה חדשה – יש לרענן את העמוד. עד אז אפשר רק לצפות.{' '}
          <button type="button" onClick={() => window.location.reload()}>רענון</button>
        </p>
      )}
      {unreachable && (
        <p className="error warning connection-notice" role="status">
          אין חיבור ל-SharePoint, המידע עשוי להיות לא מעודכן
        </p>
      )}
      {needsSplit && !isAdmin && (
        <p className="demo-banner">
          האתר עודכן לגרסה חדשה, ומנהל מערכת צריך לפתוח אותו ולאשר את עדכון קובצי הנתונים. עד אז אפשר לצפות
          אבל לא לשמור.
        </p>
      )}
      {error && (
        <p className={errorClass(error)} role="alert">
          {error}
        </p>
      )}
      {info && (
        <p className="info notice" role="status">
          {info}
          <button type="button" className="close" aria-label="סגירה" onClick={() => setInfo(null)}>
            ×
          </button>
        </p>
      )}
      {notice && (
        <p className={`${errorClass(notice)} notice`} role="alert">
          {notice}
          {/* The change that could not be saved is not lost: its form opens again as it was filled in. */}
          {reopen?.message === notice && (
            <button
              type="button"
              onClick={() => {
                // The form needs a logged-in user (the save may have failed for want of one): log in first.
                if (!user) {
                  setReopenAfterLogin(true);
                  setDialog('login');
                  return;
                }
                // Only the one who filled it in: the save would otherwise be made in someone else's name.
                if (user.id !== reopen.userId) return setReopenRefused(true);
                reopenForm(reopen.draft);
              }}
            >
              פתיחה מחדש
            </button>
          )}
          {reopen?.message === notice && reopenRefused && (
            <span> אפשר לפתוח מחדש רק בהתחברות של מי שהקליד את המופע.</span>
          )}
          <button type="button" className="close" aria-label="סגירה" onClick={() => setNotice(null)}>
            ×
          </button>
        </p>
      )}

      {user && showSettings && lookups ? (
        <SettingsPage
          units={lookups.units}
          layers={lookups.layers}
          categories={lookups.categories}
          statuses={lookups.statuses}
          settings={settings}
          currentUser={user}
          onChanged={() => {
            loadLookups();
            refresh();
          }}
          onRequested={requested}
        />
      ) : (
        <>
          {lookups && (
            <FilterBar
              filters={filters}
              units={lookups.units}
              categories={lookups.categories}
              statuses={lookups.statuses}
              layers={lookups.layers}
              onChange={setFilters}
              defaultFilter={
                FILE_ONLY && user
                  ? {
                      saved: !!user.defaultFilter,
                      busy: savingDefault,
                      onSave: (saved) => void changeDefaultFilter(saved),
                      onDelete: () => void changeDefaultFilter(null),
                    }
                  : undefined
              }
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

          {/* The legend has rows of its own, under the buttons: what the colours stand for, then the marks. */}
          {legend && (
            <div className="legends">
            {/* Without anything on screen there is nothing to explain: the row is left out. */}
            {legend.count > 0 && (
              <div className={legend.cards ? 'legend-colors families' : 'legend-colors'}>
                {legend.cards ? (
                  <LegendCards layers={legend.layers} cards={legend.cards} />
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
                        {layer.icon && <img className="unit-icon" src={layer.icon} alt="" />}
                        {layer.name}
                      </li>
                    ))}
                    {legend.items.map((item) => (
                      <li key={item.id}>
                        <span className="swatch" style={{ background: safeColor(item.color) }} />
                        {'icon' in item && item.icon && <img className="unit-icon" src={item.icon} alt="" />}
                        {item.name}
                      </li>
                    ))}
                  </ul>
                )}
                <span className="legend-hint">{legendHint(view, colorBy)}</span>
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
              <li>
                <span className="internal-mark" />
                מופע פנימי
              </li>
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
          )}

          {printable && lookups && (
            <div className="print-only print-head">
              <div>
                <div className="print-site">{siteName}</div>
                <div className="print-month">{monthTitle(month)}</div>
              </div>
              <div className="print-filters">
                <div>
                  <b>סינון:</b> {filterLine(filters, { units, categories, layers })}
                </div>
                <div>
                  <b>צבע לפי:</b> {colorBy === 'category' ? 'קטגוריה' : 'מסגרת'}
                </div>
              </div>
            </div>
          )}
          <main className="calendar">
            {lookups && view === 'year' && (
              <YearTimeline
                units={lookups.units}
                unitsById={units}
                categories={categories}
                layers={lookups.layers}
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
                onScreenChange={reportOnScreen}
              />
            )}
            {lookups && view === 'month' && (
              <MonthCalendar
                units={units}
                categories={categories}
                layers={layers}
                statuses={lookups.statuses}
                colorBy={colorBy}
                filters={filters}
                initialMonth={month}
                onMonthChange={setMonth}
                user={user}
                canEditEvent={canEditEvent}
                canCreate={canEdit}
                refreshKey={refreshKey}
                onSelect={setSelected}
                onCreate={newEvent}
                onMove={moveEvent}
                onError={setError}
                onScreenChange={reportOnScreen}
              />
            )}
            {lookups && view === 'list' && FILE_ONLY && (
              <EventList
                units={units}
                categories={categories}
                layers={layers}
                statuses={lookups.statuses}
                colorBy={colorBy}
                filters={filters}
                month={month}
                onMonthChange={setMonth}
                canCreate={canEdit}
                refreshKey={refreshKey}
                details={details}
                onDetailsChange={changeDetails}
                onSelect={setSelected}
                onCreate={newEvent}
                onClearFilters={() => setFilters(NO_FILTERS)}
                onError={setError}
                onScreenChange={reportOnScreen}
              />
            )}
          </main>
        </>
      )}

      <EventDetails
        event={selected}
        units={units}
        categories={categories}
        layers={layers}
        canEdit={!!selected && canEditEvent(selected)}
        user={user}
        requests={requests}
        onRequested={() => {
          setSelected(null);
          requested();
        }}
        onEdit={(event) => {
          setSelected(null);
          setBlockedNotice(null);
          setDraftAsFilled(false);
          setDraft(event);
        }}
        onDuplicate={({ id, version, ...copy }) => {
          setSelected(null);
          // A copy is a new event of the one who makes it: not locked.
          setBlockedNotice(null);
          setDraftAsFilled(false);
          setDraft({ ...copy, locked: false });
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
          layers={layers}
          onOpen={openChanged}
          onClose={() => setShowChanges(false)}
          // The recycle bin is in the SharePoint version only (see docs/next-steps.md, server version gaps).
          showRecycleBin={!!user && FILE_ONLY}
          isNew={user && tracksNew ? (change) => isNewChange(change, openedMarker, user.username) : undefined}
          onRestored={refresh}
          isAdmin={user?.role === ADMIN}
        />
      )}

      {draft && lookups && (
        <EventForm
          draft={draft}
          asFilled={draftAsFilled}
          units={lookups.units}
          editableUnits={editableUnits}
          layers={lookups.layers}
          editableLayers={editableLayers}
          blockedNotice={blockedNotice}
          user={user}
          categories={lookups.categories}
          statuses={lookups.statuses}
          onClose={() => setDraft(null)}
          onSaved={(asked) => {
            setDraft(null);
            if (asked) requested();
            else refresh();
          }}
        />
      )}

      {dialog === 'login' && (
        <LoginDialog
          onClose={() => {
            setDialog(null);
            setReopenAfterLogin(false);
          }}
          onLogin={(loggedIn) => {
            setUser(loggedIn);
            setDialog(null);
            // The saved default filter, unless the screen already filters (a link, a choice made before).
            // Only on this sign-in itself: reloading the page while signed in does not apply it again.
            if (FILE_ONLY) setFilters((current) => filtersAtSignIn(current, loggedIn.defaultFilter, filterChoices));
            if (reopenAfterLogin && reopen) {
              if (loggedIn.id === reopen.userId) reopenForm(reopen.draft);
              else setReopenRefused(true);
            }
            setReopenAfterLogin(false);
          }}
        />
      )}
      {dialog === 'password' && <PasswordDialog onClose={() => setDialog(null)} />}
      {/* Still on the initial password: a password of one's own comes first. */}
      {user?.mustChangePassword && (
        <PasswordDialog
          initial={{ onLogout: signOut }}
          onClose={() => fetchCurrentUser().then(setUser, () => setUser(null))}
        />
      )}
      {showHelp && <HelpDialog onClose={() => setShowHelp(false)} />}
      {showWhatsNew && !dialog && <WhatsNew onClose={() => setWhatsNewClosed(true)} />}
      {showRequests && user && (
        <RequestsDialog
          requests={requests}
          user={user}
          units={units}
          categories={categories}
          layers={layers}
          onOpenEvent={(eventId) => {
            setShowRequests(false);
            openChanged(eventId);
          }}
          onChanged={refresh}
          onClose={() => setShowRequests(false)}
        />
      )}

      <footer className="app-footer"><Brand /></footer>
      {needsSplit && isAdmin && !splitLater && (
        <SplitDialog
          onDone={() => {
            setNeedsSplit(false);
            loadLookups();
            refresh();
          }}
          onLater={() => setSplitLater(true)}
        />
      )}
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
