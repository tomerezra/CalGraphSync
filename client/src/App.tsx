import { useCallback, useEffect, useLayoutEffect, useMemo, useRef, useState } from 'react';
import { flushSync } from 'react-dom';
import { LoginDialog, PasswordDialog, SetupDialog, SplitDialog } from './AccountDialogs';
import {
  approvalSteps, createRequest, exportEvents, isAncestorDuplicate, isBlockedError, isNeedsApproval, fetchCurrentUser, fetchEvent, fetchSettings, fetchSiteState,
  fetchCategories, fetchLayers, fetchLocations, fetchStatuses, fetchUnits, FILE_ONLY, logout, managesLocations, onDataChanged, onReadState, onSaveState, saveDefaultFilter, type SiteState, updateEvent,
  viewableLocations,
} from './api';
import { AppHeader } from './AppHeader';
import { AppLegend } from './AppLegend';
import { AppNotices, type Reopen } from './AppNotices';
import { AppToolbar } from './AppToolbar';
import { useRecentChanges, useRequests } from './appData';
import { approvalQuestion, blockedDatesRequest, hasPendingApproval, pastBlockQuestion } from './notices';
import { toIsoDate } from './dates';
import { byId } from './helpers';
import { EventDetails } from './EventDetails';
import { EventList } from './EventList';
import { EventForm } from './EventForm';
import { FilterBar } from './FilterBar';
import { type FilterChoices, filtersAtSignIn, navigationType, openedFresh } from './defaultFilter';
import { normalizeUnitFilter } from './unitFilter';
import { HelpDialog } from './HelpDialog';
import { Brand } from './Brand';
import { WhatsNew, whatsNewPending } from './WhatsNew';
import { activeFilterCount, type Filters, NO_FILTERS, readUrl, shownOthersParam, type View, writeUrl, type Zoom } from './filters';
import { type DetailKey, readDetails, writeDetails } from './listDetails';
import { readLegendOpen, writeLegendOpen } from './legendOpen';
import { monthTitle } from './listView';
import { filterLine, pageRule, printBrand, printStamp } from './printHeader';
import { DISPLAY_VERSION } from './version';
import { LocationView } from './LocationView';
import { isPrintableView, leavePlaces, startView } from './locationWeek';
import { MonthCalendar } from './MonthCalendar';
import { focusLostOnEnter, fullScreenShown } from './fullScreen';
import { monthOfWeek, sundayOf, weekTitle } from './weekView';
import { OutlookDialog } from './OutlookDialog';
import {
  ADMIN,
  DEFAULT_SETTINGS,
  DEFAULT_SITE_NAME,
  type CalendarEvent,
  type Category,
  type ColorBy,
  type DefaultFilter,
  type EventDraft,
  type Layer,
  type Location,
  type SiteSettings,
  type Status,
  type Unit,
  type User,
} from './types';
import { editableLayerIds } from './layers';
import { canEditInDetails } from './orphans';
import { NOTHING_ON_SCREEN, type OnScreen, ownTopOf, sameOnScreen } from './legend';
import { editableUnitIds, unitTree } from './units';
import { unitsForViewer } from './unitColors';
import { isNewChange } from './newChanges';
import { RecentChanges } from './RecentChanges';
import { RequestsDialog } from './RequestsDialog';
import { SettingsPage } from './SettingsPage';
import { settingsButtonLabel } from './excelTool';
import { YearTimeline } from './YearTimeline';
import { type GraphMode, GraphModeSwitch, OccupancyGraph } from './OccupancyGraph';
import { isStayEvent, type StayEvent, withOccupancyCategory } from './stayEvents';
import { StayDetails } from './StayDetails';

export function App() {
  // `locations`: the places of the list (SharePoint version; none in the server version).
  // As read: the settings screens show these (the stored colours); the calendar shows `lookups` (below).
  const [stored, setLookups] = useState<{ units: Unit[]; categories: Category[]; statuses: Status[]; layers: Layer[]; locations: Location[] } | null>(null);
  const [user, setUser] = useState<User | null>(null);
  // Whether the first look at who is logged in has answered ("לוח מיקומים" waits for it before giving up).
  const [userChecked, setUserChecked] = useState(false);
  const [signingOut, setSigningOut] = useState(false);
  const [page, setPage] = useState<'calendar' | 'settings'>('calendar');
  const [dialog, setDialog] = useState<'login' | 'password' | null>(null);
  const [colorBy, setColorBy] = useState<ColorBy>('unit');
  // Filters and the month on screen live in the address bar, so the view can be shared as a link.
  const [initialView] = useState(() => readUrl(FILE_ONLY));
  const [filters, setFilters] = useState<Filters>(initialView.filters);
  const [view, setView] = useState<View>(startView(initialView.view, FILE_ONLY));
  const [month, setMonth] = useState(initialView.month);
  const [zoom, setZoom] = useState<Zoom>(initialView.zoom);
  // SharePoint version: the week shown by the monthly calendar (its Sunday), or null for the month.
  const [shownWeek, setShownWeek] = useState<string | null>(FILE_ONLY ? initialView.week : null);
  useEffect(() => writeUrl(filters, { view, month, zoom, week: shownWeek }), [filters, view, month, zoom, shownWeek]);
  // Another view (the yearly graph, the list, "לוח מיקומים") shows a month: back in the monthly
  // calendar, the month is shown again.
  const changeView = (next: View) => {
    if (next !== 'month') setShownWeek(null);
    setView(next);
  };
  const weekShown = view === 'month' && !!shownWeek;
  // SharePoint version: what the yearly graph shows - events, or "תעסוקה" (the occupancy graph).
  const [graphMode, setGraphMode] = useState<GraphMode>('events');
  const occupancyShown = FILE_ONLY && view === 'year' && graphMode === 'occupancy';
  const [selected, setSelected] = useState<CalendarEvent | null>(null);
  // SharePoint version, "תעסוקה": a stay clicked in the calendar (its details), and the stay "פתח
  // בתעסוקה" opens the occupancy graph at (`key`: every press, the same stay too).
  const [selectedStay, setSelectedStay] = useState<StayEvent | null>(null);
  const [occupancyFocus, setOccupancyFocus] = useState<{ stayId: string; key: number } | null>(null);
  const selectEvent = useCallback((event: CalendarEvent) => (isStayEvent(event) ? setSelectedStay(event) : setSelected(event)), []);
  function openInOccupancy(event: StayEvent) {
    setSelectedStay(null);
    changeView('year');
    setGraphMode('occupancy');
    setMonth(event.startDate.slice(0, 7));
    setOccupancyFocus({ stayId: event.stay.id, key: Date.now() });
  }
  const [draft, setDraft] = useState<EventDraft | null>(null);
  // The draft is a form opened again as it was filled in (after a failed save): nothing in it is a default.
  const [draftAsFilled, setDraftAsFilled] = useState(false);
  // The days of a new event are blocked for the user: the form says so up front.
  const [blockedNotice, setBlockedNotice] = useState<string | null>(null);
  const [refreshKey, setRefreshKey] = useState(0);
  // A failed action (as opposed to `error`, which is a failed load).
  const [notice, setNotice] = useState<string | null>(null);
  // A background save of a new or changed event that failed: its form, to open again from the notice.
  const [reopen, setReopen] = useState<Reopen | null>(null);
  // Someone other than the one who filled in the form tried to open it again.
  const [reopenRefused, setReopenRefused] = useState(false);
  // "פתיחה מחדש" was pressed while logged out: the form opens once the user has logged in.
  const [reopenAfterLogin, setReopenAfterLogin] = useState(false);
  // File-only version: a later version of the site was uploaded; this page saves nothing until reloaded.
  const [newVersion, setNewVersion] = useState(false);
  // File-only version: reading the SharePoint folder fails just now (cleared when a read succeeds).
  const [unreachable, setUnreachable] = useState(false);
  // File-only version: events files that could not be read (damaged) in the last look.
  const [damaged, setDamaged] = useState<SiteState['damaged']>([]);
  const [error, setError] = useState<string | null>(null);
  const [demo, setDemo] = useState(false);
  const [settings, setSettings] = useState<SiteSettings>(DEFAULT_SETTINGS);
  const [needsSetup, setNeedsSetup] = useState(false);
  // The name an administrator gave the site, or the usual one: the header and the print. The
  // browser tab and bookmarks always say "CalGraphSync" (client/index.html), whatever this name is.
  const siteName = settings.siteName || DEFAULT_SITE_NAME;
  // File-only version: the folder still has the single data file of an earlier version.
  const [needsSplit, setNeedsSplit] = useState(false);
  const [splitLater, setSplitLater] = useState(false);
  // File-only version: event changes still on their way to the folder.
  const [saving, setSaving] = useState(0);

  const loadLookups = useCallback(() => {
    // The settings with the rest, so the colours each user sees come with the units (no flicker).
    Promise.all([fetchUnits(), fetchCategories(), fetchStatuses(), fetchLayers(), fetchLocations(), fetchSettings().catch(() => null)])
      .then(([units, categories, statuses, layers, locations, read]) => {
        if (read) setSettings(read);
        setLookups({ units, categories, statuses, layers, locations });
      })
      .catch((e: Error) => setError(e.message));
  }, []);

  // SharePoint version: the user already signed in when the page was opened afresh (not reloaded;
  // see openedFresh) - their saved default is applied once the lists are known (an effect below).
  const [signedInOnOpen, setSignedInOnOpen] = useState<User | null>(null);
  useEffect(() => {
    loadLookups();
    const fresh = FILE_ONLY && openedFresh(navigationType());
    fetchCurrentUser()
      .then((found) => {
        setUser(found);
        if (fresh && found) setSignedInOnOpen(found);
      }, () => setUser(null))
      .finally(() => setUserChecked(true));
    fetchSiteState().then(
      (state) => {
        setDemo(state.demo);
        setNeedsSetup(state.setup);
        setNeedsSplit(state.split);
        setNewVersion(state.newVersion);
        setDamaged(state.damaged);
      },
      (e: Error) => setError(e.message),
    );
    // File-only version: pick up what other people save - and notice a newer version of the site.
    onDataChanged(() => {
      loadLookups();
      setRefreshKey((key) => key + 1);
      fetchSiteState().then((state) => {
        setNewVersion(state.newVersion);
        setDamaged(state.damaged);
      }, () => undefined);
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

  const { changes, week, showChanges, setShowChanges, tracksNew, openedMarker, changesCount, openChanges } =
    useRecentChanges(user, shownOthersParam(filters), refreshKey);
  const [showHelp, setShowHelp] = useState(false);
  // What changed in this version: for editors and administrators, once they are logged in.
  const [whatsNewClosed, setWhatsNewClosed] = useState(false);
  const showWhatsNew = !!user && !user.mustChangePassword && !whatsNewClosed && whatsNewPending();
  // Requests to change locked events: all of them for an administrator, one's own for an editor.
  const { requests, pendingRequests } = useRequests(user, refreshKey);
  const [showRequests, setShowRequests] = useState(false);
  // The request the window opens on (clicked in "לוח מיקומים"), if any.
  const [focusRequest, setFocusRequest] = useState<string | undefined>(undefined);
  // A done action worth a word (a request sent), as opposed to `notice`, which is a failure.
  const [info, setInfo] = useState<string | null>(null);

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

  // SharePoint version: every view shows the units in the colours the user's own chain chose (see
  // unitsForViewer) - an administrator by their own unit, if any; without one, and logged out, the
  // top units' colours.
  const viewerUnitId = user?.unitId || null;
  const lookups = useMemo(
    () => (stored && FILE_ONLY
      ? { ...stored, units: unitsForViewer(stored.units, stored.layers, settings.unitColorChoices, viewerUnitId) }
      : stored),
    [stored, settings.unitColorChoices, viewerUnitId],
  );
  const units = useMemo(() => byId(lookups?.units ?? []), [lookups]);
  // SharePoint version: the legend opens the viewer's own branch only (see legendFamilies).
  const legendOwnTop = useMemo(() => (FILE_ONLY ? ownTopOf(stored?.units ?? [], viewerUnitId) : undefined), [stored, viewerUnitId]);
  const categories = useMemo(() => byId(lookups?.categories ?? []), [lookups]);
  // SharePoint version: the category filter, the legend and the print header also know "תעסוקה",
  // the pseudo-category of the stays in the calendar (stayEvents.ts) - not the event form.
  const filterCategories = useMemo(
    () => (FILE_ONLY ? withOccupancyCategory(lookups?.categories ?? [], settings.occupancyColor) : (lookups?.categories ?? [])),
    [lookups, settings.occupancyColor],
  );
  const filterCategoriesById = useMemo(() => byId(filterCategories), [filterCategories]);
  const legendLookups = useMemo(() => lookups && { ...lookups, categories: filterCategories }, [lookups, filterCategories]);
  const layers = useMemo(() => byId(lookups?.layers ?? []), [lookups]);

  const editableUnits = useMemo(
    () => editableUnitIds(user, lookups?.units ?? []),
    [user, lookups],
  );
  const editableLayers = useMemo(() => editableLayerIds(user, lookups?.layers ?? []), [user, lookups]);
  // "לוח מיקומים" (SharePoint version): the places whose bookings the user may see; the view is
  // offered only when there are any. Anyone else (logged out too) is taken back to the month.
  const ownPlaces = useMemo(
    () => (FILE_ONLY && user && lookups ? viewableLocations(user, lookups.units, lookups.locations) : []),
    [user, lookups],
  );
  const placesAllowed = ownPlaces.length > 0;
  useEffect(() => {
    if (leavePlaces(view, placesAllowed, userChecked, !!lookups)) setView('month');
  }, [view, placesAllowed, userChecked, lookups]);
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
      // is above, or the block is a layer's) - or, when the move needs approval too (SharePoint
      // version, as the form works it out), sent as one "אישור" request, the block its first step.
      if (isBlockedError(e)) {
        const needsApproval = FILE_ONLY && !!user && !!lookups && approvalSteps(user, lookups.units, event, event, lookups.locations).length > 0;
        if (window.confirm(pastBlockQuestion((e as Error).message, needsApproval, approvalQuestion(requests, event.id, user?.username), 'להזזה'))) {
          await createRequest({ subject: blockedDatesRequest(needsApproval), action: 'עדכון', targetId: event.id, changes: { startDate, endDate }, note: '' })
            .then(requested, (err: Error) => setNotice(err.message));
          throw e;
        }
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
      // Into, out of or within a מסגרת that needs approval (SharePoint version): the bar goes back,
      // and the move can be sent for approval.
      if (isNeedsApproval(e)) {
        if (window.confirm(`${e.message}\n${approvalQuestion(requests, event.id, user?.username)}`)) {
          await createRequest({ subject: 'אישור', action: 'עדכון', targetId: event.id, changes: { startDate, endDate }, note: '' })
            .then(requested, (err: Error) => setNotice(err.message));
        }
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
  // SharePoint version: the full-screen mode of the month (fullScreen.ts). Not remembered (never in
  // the address bar or storage); it ends whenever the month is no longer on screen.
  const [fullScreen, setFullScreen] = useState(false);
  const fullShown = fullScreenShown({ fileOnly: FILE_ONLY, on: fullScreen, view, week: shownWeek, settings: showSettings });
  useEffect(() => {
    if (fullScreen && !fullShown) setFullScreen(false);
  }, [fullScreen, fullShown]);
  // Entering the mode moves the focus to "✕ יציאה" when it would otherwise be lost (on the hidden
  // "⛶ מסך מלא", or nowhere), so Tab and Enter reach the way out first.
  const fullScreenExit = useRef<HTMLButtonElement>(null);
  useEffect(() => {
    if (fullShown && focusLostOnEnter(document.activeElement, document.body)) fullScreenExit.current?.focus();
  }, [fullShown]);
  // What the view on screen has events of (each view reports it once its events are loaded): the
  // colour legend lists only those, in the order they are shown everywhere else - the layers, then
  // the units as in the tree or the categories as listed.
  const [onScreen, setOnScreen] = useState<OnScreen>(NOTHING_ON_SCREEN);
  const reportOnScreen = useCallback((next: OnScreen) => setOnScreen((current) => (sameOnScreen(current, next) ? current : next)), []);

  // The details the list (and its print) shows besides the title and the date: each user's own
  // choice, kept in this browser (see listDetails.ts).
  const [details, setDetails] = useState<DetailKey[]>(() => readDetails(userId));
  useEffect(() => setDetails(readDetails(userId)), [userId]);
  function changeDetails(next: DetailKey[]) {
    setDetails(next);
    writeDetails(userId, next);
  }

  // The legend ("מקרא"), opened and closed by the toolbar's button: each user's own choice, kept in
  // this browser (see legendOpen.ts). Closed, it is hidden on screen only - it is always printed.
  const [legendOpen, setLegendOpen] = useState(() => readLegendOpen(userId));
  useEffect(() => setLegendOpen(readLegendOpen(userId)), [userId]);
  function toggleLegend() {
    const next = !legendOpen;
    setLegendOpen(next);
    writeLegendOpen(userId, next);
  }

  // Print (SharePoint version): exactly what is on screen - the month view or the list, with the
  // filters on (the week of the monthly calendar too, on one page). Not the yearly graph, which does
  // not fit a page, nor "לוח מיקומים".
  const printable = FILE_ONLY && !showSettings && isPrintableView(view);
  // "הוספה ל-Outlook (לפי הסינון)" (SharePoint version, system administrators only): the month on
  // screen, so in the month view and the list - not the yearly graph, which has no single month. In
  // the week of the monthly calendar: that week.
  const outlookOffered = FILE_ONLY && isAdmin && !showSettings && (view === 'month' || view === 'list');
  const [showOutlook, setShowOutlook] = useState(false);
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
    // A default still waiting for the lists (signed in on a fresh opening) is the former user's - drop it
    // at once, so it never reaches the visitor's screen.
    setSignedInOnOpen(null);
    setSigningOut(true);
    await logout().catch(() => {});
    setSigningOut(false);
    signedInId.current = null; // at once, before the next render, for answers that arrive in between
    setUser(null);
    setDraft(null);
    setShowOutlook(false);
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
        setInfo(saved ? 'הסינון נשמר כברירת המחדל שלך ויוחל בכל התחברות ובכל פתיחה חדשה של האתר.' : 'ברירת המחדל נמחקה. מההתחברות הבאה יוצג הלוח הרגיל.');
      }
    } catch (e) {
      if (signedInId.current !== null && signedInId.current === askedBy) setNotice((e as Error).message);
    } finally {
      setSavingDefault(false);
    }
  }
  // SharePoint version: an old link that chooses units (`units=`, maybe with "exact") is worked out
  // once the units are known, into the units it hides (see unitFilter.ts) - the address bar follows.
  // Accepted difference (rare): events of a מסגרת deleted since the link was made were hidden by its
  // `units=` list (not chosen), and show after this - only existing מסגרות can be listed as hidden.
  useEffect(() => {
    if (!FILE_ONLY || !lookups || !(filters.units.length || filters.unitsExact)) return;
    setFilters((current) => ({ ...current, ...normalizeUnitFilter(lookups.units, current), units: [], unitsExact: false }));
  }, [lookups, filters.units, filters.unitsExact]);
  const filterChoices: FilterChoices | null = lookups && {
    units: lookups.units,
    layerIds: lookups.layers.map((layer) => layer.id),
    categoryIds: filterCategories.map((category) => category.id),
    statusNames: lookups.statuses.map((status) => status.name),
  };
  // A fresh opening already signed in (a new tab, or Chrome opened again with its tabs): the saved
  // default, as at sign-in (user, 7.12) - once, when the lists are known. Not after a refresh (F5):
  // the filters on screen stay. No default saved: the screen stays as it is.
  useEffect(() => {
    if (!signedInOnOpen || !filterChoices) return;
    setSignedInOnOpen(null);
    setFilters((current) => filtersAtSignIn(current, signedInOnOpen.defaultFilter, filterChoices));
  }, [signedInOnOpen, filterChoices]);


  return (
    <div className={`app view-${view}${fullShown ? ' is-full-screen' : ''}`}>
      <AppHeader
        siteName={siteName}
        siteLogo={settings.siteLogo}
        changesCount={changesCount}
        onOpenChanges={openChanges}
        onExport={FILE_ONLY ? undefined : () => exportEvents(filters)}
        onOutlook={outlookOffered ? () => setShowOutlook(true) : undefined}
        printable={printable}
        showRequestsButton={!!user && (isAdmin || requests.length > 0 || editableUnits.size > 0)}
        pendingRequests={pendingRequests}
        onShowRequests={() => {
          setFocusRequest(undefined);
          setShowRequests(true);
        }}
        saving={saving}
        user={user}
        showSettings={showSettings}
        settingsLabel={settingsButtonLabel(isAdmin, FILE_ONLY && managesLocations(user, lookups?.units ?? []), FILE_ONLY)}
        onToggleSettings={() => setPage(showSettings ? 'calendar' : 'settings')}
        onChangePassword={() => setDialog('password')}
        onSignOut={signOut}
        signingOut={signingOut}
        onLogin={() => setDialog('login')}
        onHelp={() => setShowHelp(true)}
      />

      <AppNotices
        demo={demo}
        newVersion={newVersion}
        unreachable={unreachable}
        damaged={damaged}
        needsSplit={needsSplit}
        isAdmin={isAdmin}
        error={error}
        info={info}
        onCloseInfo={() => setInfo(null)}
        notice={notice}
        onCloseNotice={() => setNotice(null)}
        reopen={reopen}
        reopenRefused={reopenRefused}
        onReopen={(failed) => {
          // The form needs a logged-in user (the save may have failed for want of one): log in first.
          if (!user) {
            setReopenAfterLogin(true);
            setDialog('login');
            return;
          }
          // Only the one who filled it in: the save would otherwise be made in someone else's name.
          if (user.id !== failed.userId) return setReopenRefused(true);
          reopenForm(failed.draft);
        }}
      />

      {user && showSettings && stored ? (
        <SettingsPage
          units={stored.units}
          viewerUnits={lookups?.units ?? stored.units}
          layers={stored.layers}
          categories={stored.categories}
          statuses={stored.statuses}
          locations={stored.locations}
          settings={settings}
          currentUser={user}
          onChanged={() => {
            loadLookups();
            refresh();
          }}
          onRequested={requested}
          onOpenEvent={openChanged}
        />
      ) : (
        <>
          {/* The filters do not apply to "לוח מיקומים", which shows every booking of the place. */}
          {lookups && view !== 'places' && (
            <FilterBar
              filters={filters}
              units={lookups.units}
              categories={filterCategories}
              statuses={lookups.statuses}
              layers={lookups.layers}
              onChange={setFilters}
              refreshKey={refreshKey}
              // A row of the search across all dates: its month, in the month view (from any view).
              // In the week of the monthly calendar: the week of the event's first day.
              onPickResult={(picked) => {
                if (weekShown) {
                  const sunday = sundayOf(picked);
                  setShownWeek(sunday);
                  setMonth(monthOfWeek(sunday));
                  return;
                }
                changeView('month');
                setMonth(picked.slice(0, 7));
              }}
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
          <AppToolbar
            view={view}
            onViewChange={changeView}
            canEdit={canEdit}
            onNewEvent={() => newEvent(toIsoDate(new Date()), toIsoDate(new Date()))}
            colorBy={colorBy}
            onColorByChange={setColorBy}
            showPlaces={placesAllowed}
            legendOpen={legendOpen}
            onLegendToggle={toggleLegend}
            // "תעסוקה" has colours of its own, and no "צבע לפי" nor legend.
            colorTools={!occupancyShown}
          />

          {/* Always rendered, so it is printed and measured for the page (printFit.ts) even when it
              is closed on screen. */}
          {view !== 'places' && !occupancyShown && (
            <AppLegend
              lookups={legendLookups}
              onScreen={onScreen}
              colorBy={colorBy}
              view={view}
              week={weekShown}
              blockedHere={blockedHere}
              ownTopId={legendOwnTop}
              closed={!legendOpen}
            />
          )}

          {printable && lookups && (
            <div className="print-only print-head">
              <div>
                <div className="print-site">{siteName}</div>
                <div className="print-month">
                  {weekShown && shownWeek ? (
                    <>
                      {weekTitle(shownWeek).name} <span className="print-week-range">{weekTitle(shownWeek).range}</span>
                    </>
                  ) : (
                    monthTitle(month)
                  )}
                </div>
              </div>
              <div className="print-filters">
                <div>
                  <b>סינון:</b> {filterLine(filters, { units, categories: filterCategoriesById, layers }, FILE_ONLY)}
                </div>
                <div>
                  <b>צבע לפי:</b> {colorBy === 'category' ? 'קטגוריה' : 'מסגרת'}
                </div>
              </div>
            </div>
          )}
          <main className="calendar">
            {lookups && occupancyShown && (
              <OccupancyGraph
                units={lookups.units}
                settings={settings}
                user={user}
                month={month}
                onMonthChange={setMonth}
                refreshKey={refreshKey}
                modeSwitch={<GraphModeSwitch mode={graphMode} onChange={setGraphMode} />}
                focus={occupancyFocus}
                onError={setError}
                onChanged={refresh}
              />
            )}
            {lookups && view === 'year' && !occupancyShown && (
              <YearTimeline
                modeSwitch={FILE_ONLY ? <GraphModeSwitch mode={graphMode} onChange={setGraphMode} /> : undefined}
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
                userId={userId}
                refreshKey={refreshKey}
                onSelect={setSelected}
                onError={setError}
                onScreenChange={reportOnScreen}
              />
            )}
            {/* The full-screen mode: only its way out, "מסונן" while a filter is on (the filters are hidden),
                and the month on screen, small (the calendar's own title is hidden; it follows ← →). */}
            {fullShown && (
              <div className="full-screen-bar">
                <span className="full-screen-month" aria-live="polite">{monthTitle(month)}</span>
                {activeFilterCount(filters) > 0 && <span className="full-screen-filtered">מסונן</span>}
                <button type="button" ref={fullScreenExit} className="full-screen-exit" onClick={() => setFullScreen(false)}>
                  ✕ יציאה
                </button>
              </div>
            )}
            {lookups && view === 'month' && (
              <MonthCalendar
                units={units}
                // "תעסוקה" too, in its chosen colour (SharePoint version).
                categories={filterCategoriesById}
                layers={layers}
                statuses={lookups.statuses}
                colorBy={colorBy}
                filters={filters}
                initialMonth={month}
                onMonthChange={setMonth}
                week={shownWeek}
                onWeekChange={setShownWeek}
                user={user}
                canEditEvent={canEditEvent}
                canCreate={canEdit}
                refreshKey={refreshKey}
                onSelect={selectEvent}
                onCreate={newEvent}
                onMove={moveEvent}
                onError={setError}
                onScreenChange={reportOnScreen}
                fullScreen={fullShown}
                onFullScreenChange={FILE_ONLY ? setFullScreen : undefined}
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
            {lookups && view === 'places' && placesAllowed && (
              <LocationView
                locations={ownPlaces}
                units={units}
                layers={layers}
                month={month}
                onMonthChange={setMonth}
                refreshKey={refreshKey}
                onOpenEvent={openChanged}
                onOpenRequest={(requestId) => {
                  if (!requests.some((request) => request.id === requestId)) return false;
                  setFocusRequest(requestId);
                  setShowRequests(true);
                  return true;
                }}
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
        layers={layers}
        statuses={lookups?.statuses ?? []}
        locations={lookups?.locations ?? []}
        // An administrator may also edit or delete an event whose unit or layer was deleted; dragging it stays off.
        canEdit={!!selected && canEditInDetails(user, selected, canEditEvent, units, layers)}
        user={user}
        requests={requests}
        shown={shownOthersParam(filters)}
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

      <StayDetails event={selectedStay} units={units} onOpen={openInOccupancy} onClose={() => setSelectedStay(null)} />

      {showOutlook && outlookOffered && lookups && (
        <OutlookDialog
          month={month}
          week={weekShown ? shownWeek : null}
          filters={filters}
          lookups={{ units, layers, categories, statuses: lookups.statuses }}
          onClose={() => setShowOutlook(false)}
        />
      )}

      {showChanges && (
        <RecentChanges
          changes={changes}
          units={units}
          layers={layers}
          onOpen={openChanged}
          onClose={() => setShowChanges(false)}
          // The recycle bin is in the SharePoint version only (see docs/next-steps.md, server version gaps).
          showRecycleBin={!!user && FILE_ONLY}
          // Only the last week's changes can be new, as on the button (see recentRange.ts).
          isNew={user && tracksNew ? (change) => week.includes(change) && isNewChange(change, openedMarker, user.username) : undefined}
          offerRanges={FILE_ONLY}
          onRestored={refresh}
          isAdmin={user?.role === ADMIN}
          currentUser={user}
          requests={requests}
          locations={lookups?.locations ?? []}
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
          replacesPending={hasPendingApproval(requests, draft.id, user?.username)}
          user={user}
          categories={lookups.categories}
          statuses={lookups.statuses}
          locations={lookups.locations}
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
            // The saved default filter, always - even over the filters the address already carries (a
            // link, or the address Chrome opened again after it was closed; see filtersAtSignIn).
            // A refresh while signed in does not apply it again; a fresh opening does (see above).
            setSignedInOnOpen(null);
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
          focusId={focusRequest}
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
