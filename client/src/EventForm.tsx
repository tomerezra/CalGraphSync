import { type FormEvent, useEffect, useMemo, useState } from 'react';
import {
  approvalSteps, type Clash, createEvent, createRequest, fetchEvent, fetchLocationClashes, FILE_ONLY, isAncestorDuplicate, isBlockedError,
  isEditConflict, isNeedsApproval, updateEvent,
} from './api';
import {
  clashWhen, listedLocation, LOCATION_NEEDS_HOURS, LOCATION_REQUIRED, locationChoiceProblem, locationProblem, mayChooseLocation, placeOptions,
} from './locationRules';
import { ASK_APPROVAL, blockedDatesRequest, blockRequestTo, errorClass, REPLACES_PENDING } from './notices';
import { confirmClose, Modal } from './Modal';
import {
  ADMIN,
  type CalendarEvent,
  type Category,
  type EventDraft,
  type EventFields,
  HOLIDAYS,
  type Layer,
  LAYER_EVENTS,
  type Location,
  type Status,
  type Unit,
  type User,
} from './types';
import { blockAfterOwnerChange, blockableUnits, blockedUnitIds, audienceByDefault, unitTree } from './units';
import { message as errorMessage } from './helpers';
import { DateField, TimeField } from './DateField';
import { unitName, withoutMissing } from './orphans';
import { END_BEFORE_START, endsBeforeStart, hasTimeProblem } from './dateInput';
import { linkProblem, linksOf, MAX_LINK_NAME, MAX_LINKS } from './links';
import { categoryChoices } from './categoryScope';
import { AUDIENCE_REQUIRED, audienceChoices, audienceHint, type AudienceLevel, audienceOf, parentUnitOf } from './audience';

interface Props {
  draft: EventDraft;
  /** The form is opened again as it was filled in (after a save that failed): the boxes stay as they were chosen. */
  asFilled?: boolean;
  units: Unit[];
  /** Units the current user may put events in. */
  editableUnits: Set<string>;
  layers: Layer[];
  /** Layers the current user may put events in. */
  editableLayers: Set<string>;
  categories: Category[];
  statuses: Status[];
  /** SharePoint version: the places of the list (none in the server version). */
  locations?: Location[];
  /** The logged-in user: decides which units they may choose to block. */
  user: User | null;
  onClose: () => void;
  /** Saved - or sent as a request (`requested`): for a locked event, or for blocked dates. */
  onSaved: (requested?: boolean) => void;
  /** The dates chosen are blocked for the user: said up front, before the form is filled. */
  blockedNotice?: string | null;
  /** SharePoint version: the user has an "אישור" request on this event still pending, which sending another replaces. */
  replacesPending?: boolean;
}

const message = (error: unknown) => errorMessage(error, 'השמירה נכשלה');

// The "פרטים נוספים" section opens up front when there is something in it to see.
const hasDetailsOf = (event: EventFields, statuses: Status[]) =>
  !!(event.startTime || event.location || event.locationId || event.description) || event.status !== statuses[0]?.name || linksOf(event).length > 0;

function fieldsOf(event: EventFields): EventFields {
  const {
    title, startDate, endDate, startTime, endTime,
    unitId, layerId, categoryId, location, description, status, showInGraph, blockedUnits, locked, internal,
  } = event;
  return {
    title, startDate, endDate, startTime, endTime,
    unitId, layerId: layerId ?? '', categoryId, location, description, status, showInGraph, blockedUnits, locked: locked === true,
    internal: internal === true,
    // SharePoint version only: the server version's list of fields has no links nor places of the
    // list (server version gaps). "" for a place typed in.
    // SharePoint version: the parent level of "למי מוצג" ("" for none; see audience.ts).
    ...(FILE_ONLY
      ? {
          links: linksOf(event).map((link) => ({ ...link })), locationId: event.locationId ?? '', audience: event.audience === 'parent' && internal !== true ? 'parent' as const : '' as const,
          // "הצגה בתעסוקה": an administrator's mark (the site keeps it on anyone else's save).
          showInOccupancy: event.showInOccupancy === true,
        }
      : {}),
  };
}

type Placed = Pick<EventFields, 'unitId' | 'layerId'> & { locationId?: string };

/**
 * Why the change needs approval, in words: the מסגרת that needs it (the one the event is in, or
 * goes to), and (SharePoint version) the place of the list it is (or goes) at.
 */
function approvalNote(units: Unit[], locations: Location[], kinds: Set<string>, before: Placed | null, after: Placed) {
  const states = [before, after].filter((state): state is Placed => !!state);
  const parts: string[] = [];
  if (kinds.has('unit')) {
    const names = [...new Set(states
      .filter((state) => !state.layerId)
      .map((state) => units.find((unit) => unit.id === state.unitId && unit.needsApproval)?.name)
      .filter(Boolean))];
    parts.push(names.length === 1 ? `המסגרת ${names[0]} דורשת אישור לשינויים במופעים שלה.` : `המסגרות ${names.join(' ו')} דורשות אישור לשינויים במופעים שלהן.`);
  }
  if (kinds.has('location')) {
    const places = [...new Map(states.map((state) => listedLocation(locations, state)).filter((place) => !!place).map((place) => [place.id, place])).values()];
    const names = places.map((place) => place.name);
    // One place: named with the מסגרת that approves it (when it still exists).
    const owner = places.length === 1 ? units.find((unit) => unit.id === places[0].unitId)?.name : undefined;
    parts.push(places.length === 1
      ? `המיקום ${names[0]} דורש אישור של ${owner ? `המסגרת ${owner}` : 'המסגרת האחראית עליו'}.`
      : `המיקומים ${names.join(' ו')} דורשים אישור של המסגרות האחראיות עליהם.`);
  }
  return parts.join(' ');
}

/** The categories the event may have where it is now: all of them in the server version (a server version gap). */
const categoriesOf = (fields: Pick<EventFields, 'unitId' | 'layerId'>, saved: EventDraft, categories: Category[], units: Unit[]) =>
  FILE_ONLY ? categoryChoices(fields, saved, categories, units) : categories;

export function EventForm({
  draft, asFilled = false, units, editableUnits, layers, editableLayers, categories, statuses, locations = [], user, onClose, onSaved, blockedNotice,
  replacesPending = false,
}: Props) {
  const [form, setForm] = useState<EventFields>(() => {
    const fields = fieldsOf(draft);
    // A new event starts as its unit's setting says (see audienceByDefault): by default, internal on
    // the second level or deeper.
    if (!draft.id && !asFilled && !fields.layerId) {
      const start = audienceByDefault(new Map(units.map((unit) => [unit.id, unit])), fields.unitId);
      fields.internal = start.internal;
      // SharePoint version: otherwise "משותף" when the unit says so, or "כולם" (a copy of an event
      // starts the same way, whatever its own level).
      if (FILE_ONLY) fields.audience = start.audience;
    }
    // An event whose unit, layer, category or status was deleted: that box starts empty, so an existing
    // one must be chosen before saving.
    const ids = (list: { id: string }[]) => new Set(list.map((item) => item.id));
    // A place of the list deleted since is kept as a place typed in, by its name.
    if (fields.locationId && !listedLocation(locations, fields)) fields.locationId = '';
    // SharePoint version: a new event (a copy, say) at a place its מסגרת may not choose starts
    // without a place; an existing one keeps its own (see mayChooseLocation).
    const startPlace = listedLocation(locations, fields);
    if (FILE_ONLY && !draft.id && startPlace && !mayChooseLocation(startPlace, fields, units)) {
      fields.locationId = '';
      fields.location = '';
    }
    // So does a category of another מסגרת (a new event's default category, say).
    return withoutMissing(fields, ids(units), ids(layers), categoriesOf(fields, draft, categories, units), statuses);
  });
  // What the form opened with, to tell whether anything was changed (see close).
  const [initial] = useState(form);
  // In a new event the internal checkbox follows the unit's level until the user sets it.
  const [internalChosen, setInternalChosen] = useState(!!draft.id || asFilled);
  const [version, setVersion] = useState(draft.version ?? 0);
  // In a new event the graph checkbox follows the dates (several days = shown) until the user sets it.
  const [graphChosen, setGraphChosen] = useState(!!draft.id || asFilled);
  // Someone else's newer copy of this event, when our save was refused.
  const [conflict, setConflict] = useState<CalendarEvent | null>(null);
  const [error, setError] = useState<string | null>(null);
  // The link row named by the error on saving, marked until the links change.
  const [badLinkRow, setBadLinkRow] = useState(-1);
  const [busy, setBusy] = useState(false);
  const isAdmin = user?.role === ADMIN;
  // A locked event: anyone but an administrator can only ask for the change.
  const askOnly = !!draft.id && draft.locked && !isAdmin;
  const [note, setNote] = useState('');
  // The save was refused because the dates are blocked: it can be sent to whoever set the block.
  const [refusedAsBlocked, setBlocked] = useState<string | null>(null);
  // SharePoint version: the event is (or goes) in a מסגרת that needs approval, and the change is not
  // the user's to make (see approvalSteps): said up front, and sent for approval. As the form is
  // filled in now - internal ("מקומי", or a top מסגרת's "משותף") before and after the change skips it, the מסגרת chosen may need it.
  // A place of the list too: its מסגרת approves (see approvalSteps).
  const steps = FILE_ONLY && !askOnly && !!user ? approvalSteps(user, units, draft.id ? draft : null, form, locations) : [];
  const needsApproval = steps.length > 0;

  // SharePoint version: who the event is shown to ("למי מוצג", see audience.ts) - "מקומי (own name)",
  // "משותף (the unit above)" or "ציבורי (כולם)". A top unit has no unit above: its own branch is
  // "משותף (own name)", saved as internal; a parent-level event moved there has no choice marked,
  // and must be given one before saving. No unit chosen yet: "המסגרת".
  const audienceParent = FILE_ONLY && !form.layerId ? parentUnitOf(units, form.unitId) : undefined;
  const choices = audienceChoices(units, form.unitId);
  const level = audienceOf(form);
  const audienceMissing = FILE_ONLY && !form.layerId && level === 'parent' && !audienceParent;
  // The marked מסגרת's approval (not a place's): said in the hint of the level chosen.
  const unitApproval = steps.some((step) => step.kinds.includes('unit'));
  function chooseLevel(next: AudienceLevel) {
    setInternalChosen(true);
    setError((current) => (current === AUDIENCE_REQUIRED ? null : current));
    setForm((current) => ({ ...current, internal: next === 'internal', audience: next === 'parent' ? 'parent' : '' }));
  }

  const unitOptions = useMemo(
    () => unitTree(units.filter((unit) => editableUnits.has(unit.id))),
    [units, editableUnits],
  );
  const layerOptions = useMemo(() => layers.filter((layer) => editableLayers.has(layer.id)), [layers, editableLayers]);
  // Only the categories the event may have where it is (see categoriesOf).
  const categoryOptions = useMemo(
    () => categoriesOf({ unitId: form.unitId, layerId: form.layerId }, draft, categories, units),
    [form.unitId, form.layerId, draft, categories, units],
  );
  const layer = layers.find((candidate) => candidate.id === form.layerId);
  // A day of a holidays layer is only a name and dates.
  const holiday = layer?.kind === HOLIDAYS;
  // SharePoint version: a category that needs a place (see locationProblem), and the place of the
  // list chosen. The list is offered in every category (the user's decision, 10.11), with "ללא
  // מיקום" where no place is needed and "אחר" for a place typed in (see placeOptions).
  const placeRequired = FILE_ONLY && !holiday && categories.find((category) => category.id === form.categoryId)?.needsLocation === true;
  const listed = listedLocation(locations, form);
  // The places the event's מסגרת (or layer) may choose (see mayChooseLocation; an administrator's
  // events too), and the event's own place while it keeps its מסגרת - even one it may no longer
  // choose. Worked out again whenever the מסגרת changes.
  const choosable = (location: Location, owner: Pick<EventFields, 'unitId' | 'layerId'>) =>
    mayChooseLocation(location, owner, units)
    || (!!draft.id && draft.locationId === location.id && owner.unitId === draft.unitId && (owner.layerId ?? '') === (draft.layerId ?? ''));
  const offeredPlaces = FILE_ONLY ? locations.filter((location) => choosable(location, form)) : locations;
  const [otherChosen, setOtherChosen] = useState(() => !!draft.location && !draft.locationId);
  const offerList = FILE_ONLY && !holiday && locations.length > 0;
  const placeChoice = listed ? listed.id : otherChosen || form.location ? 'other' : '';
  const placeMissing = placeRequired && !listed && !form.location.trim();

  // A layer event is never blocked: while a layer is chosen there is no blocked-dates notice and no
  // request; back in a unit, they show again.
  const blocked = form.layerId ? null : refusedAsBlocked;
  const notice = form.layerId ? null : blockedNotice;

  // The event was in an events layer when the form opened: its block there is an administrator's.
  const originalInLayer = !!draft.id && layers.find((candidate) => candidate.id === draft.layerId)?.kind === LAYER_EVENTS;
  // A block the editor had was taken off by moving the event into an events layer: said in the form.
  const [blockRemoved, setBlockRemoved] = useState(false);

  // Where the event belongs: a unit, or (written "layer:<id>") a layer.
  function setOwner(value: string) {
    const layerId = value.startsWith('layer:') ? value.slice('layer:'.length) : '';
    const next = { ...form, layerId, unitId: layerId ? '' : value };
    // A layer's event is everyone's. A new event follows the unit's default until "למי מוצג" is
    // chosen; once chosen, the parent level stays (shown to the new unit's parent; a top unit has
    // none, so the choice is asked again - see audienceMissing).
    if (layerId) {
      next.internal = false;
      if (FILE_ONLY) next.audience = '';
    } else if (!internalChosen) {
      const start = audienceByDefault(unitsById, value);
      next.internal = start.internal;
      if (FILE_ONLY) next.audience = start.audience;
    }
    // Coming back from a holiday, which has no category or status, start from the defaults. An empty
    // box of any other event (its category or status was deleted) stays empty until one is chosen.
    const allowed = categoriesOf(next, draft, categories, units);
    if (holiday) {
      next.categoryId ||= allowed[0]?.id ?? '';
      next.status ||= statuses[0]?.name ?? '';
    }
    // A category the new מסגרת (or layer) may not have is emptied, to be chosen again.
    if (next.categoryId && !allowed.some((category) => category.id === next.categoryId)) next.categoryId = '';
    // SharePoint version: so is a place of the list the new מסגרת (or layer) may not choose.
    const place = listedLocation(locations, next);
    if (FILE_ONLY && place && !choosable(place, next)) {
      next.locationId = '';
      next.location = '';
    }
    // A day of a holidays layer blocks nothing; in an events layer only an administrator's block
    // stays (see blockAfterOwnerChange).
    const chosen = layers.find((candidate) => candidate.id === layerId);
    next.blockedUnits = blockAfterOwnerChange(user, chosen, form.blockedUnits, initial.blockedUnits, originalInLayer);
    // Kept while moving from one events layer to another; gone once back in a unit.
    const intoLayer = chosen?.kind === LAYER_EVENTS && !isAdmin;
    setBlockRemoved((was) => intoLayer && (was || (!!form.blockedUnits && !next.blockedUnits)));
    setForm(next);
  }

  const unitsById = useMemo(() => new Map(units.map((unit) => [unit.id, unit])), [units]);
  // The units this user may block: all of them for an administrator, those beneath them for an editor.
  const blockable = useMemo(() => blockableUnits(user, units), [user, units]);
  const blockTree = useMemo(() => unitTree(blockable), [blockable]);

  // The date and time fields that are red (an invalid value typed): saving waits until none is.
  const [invalid, setInvalid] = useState<Record<string, boolean>>({});
  const flag = (name: string) => (bad: boolean) =>
    setInvalid((current) => (!!current[name] === bad ? current : { ...current, [name]: bad }));
  // Nothing is saved while a field is red, or while a one-day event ends before it starts.
  const cannotSave = Object.values(invalid).some(Boolean) || endsBeforeStart(form);

  // "פרטים נוספים": opened up front when there is something in it to see; after that the user may
  // close it - unless a time in it has an error, which opens it again (and keeps it open).
  const [detailsOpen, setDetailsOpen] = useState(() => hasDetailsOf(form, statuses));
  const timeProblem = hasTimeProblem(invalid, form);
  useEffect(() => {
    if (timeProblem) setDetailsOpen(true);
  }, [timeProblem]);
  // Opened by itself for a category that needs a place (the user's decision), when the form opens
  // or once such a category is chosen.
  useEffect(() => {
    if (placeRequired) setDetailsOpen(true);
  }, [placeRequired]);
  // The place error of the last save attempt goes away once the place (or the times) are filled in.
  const placeProblemNow = FILE_ONLY && !holiday ? locationProblem(categories, locations, form, draft.id ? draft : null) : '';
  useEffect(() => {
    setError((current) => (current && current !== placeProblemNow && [LOCATION_REQUIRED, LOCATION_NEEDS_HOURS].includes(current) ? null : current));
  }, [placeProblemNow]);

  // SharePoint version: what else takes the place of the list at the time chosen (internal events
  // too, in full) - a warning only, looked up shortly after the place or the times change.
  const [clashes, setClashes] = useState<Clash[]>([]);
  const clashKey = listed && form.startTime && form.endTime
    ? [listed.id, form.startDate, form.endDate, form.startTime, form.endTime].join('|') : '';
  useEffect(() => {
    setClashes([]);
    if (!clashKey) return;
    let current = true;
    const timer = window.setTimeout(() => {
      fetchLocationClashes({ ...form, id: draft.id }).then((found) => current && setClashes(found), () => undefined);
    }, 300);
    return () => {
      current = false;
      window.clearTimeout(timer);
    };
  }, [clashKey]);

  /** A place of the list chosen ("other": a place typed in, "אחר"; '': "ללא מיקום"). */
  function choosePlace(value: string) {
    const place = locations.find((candidate) => candidate.id === value);
    setOtherChosen(value === 'other');
    setForm((current) => ({ ...current, locationId: place?.id ?? '', location: place ? place.name : '' }));
  }

  const set = <K extends keyof EventFields>(key: K, value: EventFields[K]) =>
    setForm((current) => ({ ...current, [key]: value }));

  // The links (SharePoint version), row by row; an empty row is left out on saving.
  const links = linksOf(form);
  const setLink = (index: number, changes: { url?: string; name?: string }) => {
    setBadLinkRow(-1);
    setForm((current) => ({ ...current, links: linksOf(current).map((link, at) => (at === index ? { ...link, ...changes } : link)) }));
  };
  const addLink = () => setForm((current) => ({ ...current, links: [...linksOf(current), { url: '', name: '' }].slice(0, MAX_LINKS) }));
  const removeLink = (index: number) => {
    setBadLinkRow(-1);
    setForm((current) => ({ ...current, links: linksOf(current).filter((_, at) => at !== index) }));
  };

  function setDates(changes: { startDate?: string; endDate?: string }) {
    // Other dates may not be blocked: try saving them first.
    setBlocked(null);
    setForm((current) => {
      const startDate = changes.startDate ?? current.startDate;
      const requestedEnd = changes.endDate ?? current.endDate;
      const endDate = requestedEnd < startDate ? startDate : requestedEnd;
      return {
        ...current,
        startDate,
        endDate,
        showInGraph: graphChosen ? current.showInGraph : startDate !== endDate,
      };
    });
  }

  /** `confirmDuplicate`: the same event in a unit above was confirmed (an administrator's save goes ahead). */
  async function save(baseVersion = version, confirmDuplicate = false) {
    setBusy(true);
    setError(null);
    try {
      if (askOnly) {
        const { locked, showInOccupancy, ...changes } = form;
        await createRequest({ targetId: draft.id!, action: 'עדכון', changes, note });
        return onSaved(true);
      }
      const confirmed = confirmDuplicate ? { confirmDuplicate } : {};
      if (draft.id) await updateEvent(draft.id, { ...form, version: baseVersion, ...confirmed });
      else await createEvent({ ...form, ...confirmed });
      onSaved();
    } catch (err) {
      if (isBlockedError(err)) {
        // Said up front that it needs approval: sent at once as one "אישור" request (the block its
        // first step), with no second click.
        if (blockedDatesRequest(needsApproval) === 'אישור') await askApproval();
        else setBlocked((err as Error).message);
      } else if (isAncestorDuplicate(err)) {
        // The same event in a unit above: saved anyway by an administrator, sent for approval by an editor.
        if (!window.confirm(isAdmin ? `${err.message} להמשיך?` : `${err.message}\nלשלוח בקשה לאישור מנהל מערכת?`)) setError(err.message);
        else if (isAdmin) await save(baseVersion, true);
        else await askPastTwin();
      } else if (isNeedsApproval(err)) {
        // Needed after all (the מסגרת was marked meanwhile, say): sent once confirmed. Said up front
        // (needsApproval), it is sent at once.
        if (needsApproval || window.confirm(`${err.message}\n${ASK_APPROVAL}`)) await askApproval();
        else setError(err.message);
      } else if (draft.id && isEditConflict(err)) {
        // Someone else changed it meanwhile. (A duplicate or a damaged events file is a 409 too: its
        // message is shown below, and the form keeps what was typed.)
        const latest = await fetchEvent(draft.id).catch(() => null);
        if (latest) setConflict(latest);
        else setError(message(err));
      } else {
        setError(message(err));
      }
    } finally {
      setBusy(false);
    }
  }

  function submit(e: FormEvent) {
    e.preventDefault();
    // A save attempt with a time error shows the section where it is.
    if (timeProblem) setDetailsOpen(true);
    if (cannotSave) return;
    // "למי מוצג" emptied by a move to a top unit: chosen again before saving.
    if (audienceMissing) {
      setError(AUDIENCE_REQUIRED);
      return;
    }
    // The place its category needs, both times at a place of the list, and a place its מסגרת may choose: said where they are filled in.
    const placeProblem = FILE_ONLY && !holiday
      ? locationProblem(categories, locations, form, draft.id ? draft : null) || locationChoiceProblem(locations, units, form, draft.id ? draft : null) : '';
    if (placeProblem) {
      setDetailsOpen(true);
      setError(placeProblem);
      return;
    }
    // A link that cannot be saved is named by its row (empty rows are left out on saving; a holiday has no links).
    const badLink = holiday ? -1 : links.findIndex((link) => (link.url.trim() || link.name.trim()) && linkProblem({ url: link.url.trim(), name: link.name.trim() }));
    if (badLink !== -1) {
      setDetailsOpen(true);
      setBadLinkRow(badLink);
      const link = links[badLink];
      setError(`קישור ${badLink + 1}: ${linkProblem({ url: link.url.trim(), name: link.name.trim() })}`);
      return;
    }
    // Refused as blocked before the form said it needs approval (the מסגרת was changed since): one "אישור" request too.
    if (blocked) return blockedDatesRequest(needsApproval) === 'אישור' ? askApproval() : askPastBlock();
    save();
  }

  // Sends the event, as filled in, to whoever set the block (an administrator for a layer's block, see blockRequestTo).
  async function askPastBlock() {
    setBusy(true);
    setError(null);
    try {
      const { locked, showInOccupancy, ...changes } = form;
      await createRequest({ subject: 'חסימה', action: draft.id ? 'עדכון' : 'הוספה', targetId: draft.id, changes, note });
      onSaved(true);
    } catch (err) {
      setError(message(err));
    } finally {
      setBusy(false);
    }
  }

  // Sends the event, as filled in, to an administrator: its twin is in a unit above.
  async function askPastTwin() {
    setBusy(true);
    setError(null);
    try {
      const { locked, showInOccupancy, ...changes } = form;
      await createRequest({ subject: 'כפילות', action: draft.id ? 'עדכון' : 'הוספה', targetId: draft.id, changes, note });
      onSaved(true);
    } catch (err) {
      setError(message(err));
    } finally {
      setBusy(false);
    }
  }

  // Sends the event, as filled in, for approval (an "אישור" request; blocked dates, if any, are its first step).
  async function askApproval() {
    setBusy(true);
    setError(null);
    try {
      const { locked, showInOccupancy, ...changes } = form;
      await createRequest({ subject: 'אישור', action: draft.id ? 'עדכון' : 'הוספה', targetId: draft.id, changes, note });
      onSaved(true);
    } catch (err) {
      setError(message(err));
    } finally {
      setBusy(false);
    }
  }

  // Anything typed, chosen or reopened after a failed save is not thrown away without asking.
  const dirty = asFilled || note !== '' || JSON.stringify(form) !== JSON.stringify(initial);
  const close = () => confirmClose(dirty, onClose);

  function loadLatest(latest: CalendarEvent) {
    setForm(fieldsOf(latest));
    if (hasDetailsOf(latest, statuses)) setDetailsOpen(true);
    setVersion(latest.version);
    setConflict(null);
    setError(null);
  }

  return (
    <Modal open title={draft.id ? 'עריכת מופע' : 'מופע חדש'} onClose={close}>
      <form className="form" onSubmit={submit}>
        {/* First thing in the form, before anything is changed. */}
        {askOnly && (
          <div className="locked-note">
            <p>
              <span className="lock-mark" />
              המופע נעול על ידי מנהל מערכת. השינוי לא יישמר מיד, אלא יישלח לאישור מנהל מערכת.
            </p>
            <label>
              הסבר למנהל (לא חובה)
              <textarea rows={2} value={note} onChange={(e) => setNote(e.target.value)} />
            </label>
          </div>
        )}
        {needsApproval && (
          <div className="locked-note">
            <p>
              🔐 {approvalNote(units, locations, new Set(steps.flatMap((step) => step.kinds)), draft.id ? draft : null, form)}{' '}
              {draft.id ? 'השינוי' : 'המופע'} לא יישמר מיד, אלא יישלח לאישור.
              {replacesPending && ` ${REPLACES_PENDING}`}
            </p>
            <label>
              הסבר למאשר (לא חובה)
              <textarea rows={2} value={note} onChange={(e) => setNote(e.target.value)} />
            </label>
          </div>
        )}
        <label>
          כותרת
          <input value={form.title} onChange={(e) => set('title', e.target.value)} required />
        </label>
        <div className="row">
          <DateField label="מתאריך" value={form.startDate} required onChange={(startDate) => setDates({ startDate })} onInvalid={flag('startDate')} />
          <DateField
            label="עד תאריך"
            value={form.endDate}
            min={form.startDate}
            required
            onChange={(endDate) => setDates({ endDate })}
            onInvalid={flag('endDate')}
          />
        </div>
        <div className="row">
          <label>
            {layerOptions.length ? 'שכבה או מסגרת' : 'מסגרת'}
            <select
              value={form.layerId ? `layer:${form.layerId}` : form.unitId}
              onChange={(e) => setOwner(e.target.value)}
              required
            >
              {/* Its unit or layer was deleted: an existing one must be chosen. */}
              {!form.unitId && !form.layerId && (
                <option value="" disabled>
                  {layerOptions.length ? 'יש לבחור שכבה או מסגרת' : 'יש לבחור מסגרת'}
                </option>
              )}
              {layerOptions.length > 0 && (
                <optgroup label="שכבות">
                  {layerOptions.map((option) => (
                    <option key={option.id} value={`layer:${option.id}`}>
                      {option.name}
                    </option>
                  ))}
                </optgroup>
              )}
              {/* With layers to choose from too, each list under its own heading, layers first. */}
              {layerOptions.length > 0 && unitOptions.length > 0 ? (
                <optgroup label="מסגרות">
                  {unitOptions.map(({ unit, depth }) => (
                    <option key={unit.id} value={unit.id}>
                      {'   '.repeat(depth) + unit.name}
                    </option>
                  ))}
                </optgroup>
              ) : (
                unitOptions.map(({ unit, depth }) => (
                  <option key={unit.id} value={unit.id}>
                    {'   '.repeat(depth) + unit.name}
                  </option>
                ))
              )}
            </select>
          </label>
          {!holiday && (
          <label>
            קטגוריה
            <select
              value={form.categoryId}
              onChange={(e) => set('categoryId', e.target.value)}
              required
            >
              {!form.categoryId && (
                <option value="" disabled>
                  יש לבחור קטגוריה
                </option>
              )}
              {categoryOptions.map((category) => (
                <option key={category.id} value={category.id}>
                  {category.name}
                </option>
              ))}
            </select>
          </label>
          )}
        </div>

        {!holiday && (
        <label className="checkbox">
          <input
            type="checkbox"
            checked={form.showInGraph}
            onChange={(e) => {
              setGraphChosen(true);
              set('showInGraph', e.target.checked);
            }}
          />
          הצגה בגרף השנתי
        </label>
        )}
        {!form.layerId && FILE_ONLY && (
          // No heading (the user's choice); the name in each choice says who sees it.
          <fieldset className="choices audience-choices" aria-label="למי מוצג">
            {choices.map((choice) => (
              <label key={choice.level} className="checkbox">
                <input type="radio" name="audience" checked={level === choice.level} onChange={() => chooseLevel(choice.level)} />
                {choice.term} <span className="audience-of">({choice.name})</span>
              </label>
            ))}
          </fieldset>
        )}
        {!form.layerId && !FILE_ONLY && (
          <label className="checkbox">
            <input
              type="checkbox"
              checked={form.internal === true}
              onChange={(e) => {
                setInternalChosen(true);
                set('internal', e.target.checked);
              }}
            />
            מופע פנימי
          </label>
        )}
        {!form.layerId && !FILE_ONLY && form.internal && (
          <p className="field-hint">
            המופע מוצג רק למשתמשי המסגרת ושל המסגרות שמתחתיה. אחרים יראו אותו רק אם יסמנו "הצגת מופעים פנימיים" בסינון.
          </p>
        )}
        {/* SharePoint version: the level chosen in words, and "דורש אישור" only when this save needs
            the approval of a marked מסגרת (see approvalSteps). */}
        {!form.layerId && FILE_ONLY && (
          <p className="field-hint">
            {audienceHint(choices, level)}
            {!audienceMissing && unitApproval && ' דורש אישור.'}
          </p>
        )}
        {isAdmin && (
          <label className="checkbox">
            <input type="checkbox" checked={form.locked} onChange={(e) => set('locked', e.target.checked)} />
            נעילת המופע
          </label>
        )}
        {isAdmin && form.locked && (
          <p className="field-hint">רק מנהל מערכת יוכל לשנות או למחוק את המופע. אחרים יוכלו לשלוח בקשה לשינוי.</p>
        )}
        {/* SharePoint version, "תעסוקה": an administrator's mark; not for a day of a holidays layer (always a column there). */}
        {isAdmin && FILE_ONLY && !holiday && (
          <label className="checkbox">
            <input type="checkbox" checked={form.showInOccupancy === true} onChange={(e) => set('showInOccupancy', e.target.checked)} />
            הצגה בתעסוקה
          </label>
        )}
        {isAdmin && FILE_ONLY && !holiday && form.showInOccupancy && (
          <p className="field-hint">שם המופע ותאריכיו יוצגו בגרף "תעסוקה" לכולם, גם למי שלא רואה את המופע.</p>
        )}
        {holiday && <p className="field-hint">יום בשכבת חגים צובע את היום בלוח החודשי ואת העמודה שלו בגרף השנתי.</p>}
        {/* A day of a holidays layer blocks nothing; an events layer's block is set by an administrator only. */}
        {blockable.length > 0 && !holiday && (!form.layerId || isAdmin) && (
          <BlockChooser
            tree={blockTree}
            chosen={blockedUnitIds(form)}
            // Units blocked by someone with a wider reach are shown, but cannot be changed here.
            fixed={blockedUnitIds(form).filter((id) => !blockable.some((unit) => unit.id === id))}
            unitsById={unitsById}
            everyone={user?.role === ADMIN ? units.filter((unit) => !unit.parentId).map((unit) => unit.id) : null}
            // An event of a layer has no unit, so nothing is "beneath" it: ticking starts with nothing chosen.
            below={form.layerId ? [] : units.filter((unit) => unit.parentId === form.unitId && blockable.some((b) => b.id === unit.id)).map((unit) => unit.id)}
            onChange={(ids) => set('blockedUnits', ids.join(','))}
          />
        )}
        {/* Moved into an events layer by anyone but an administrator: the block they had is taken off. */}
        {blockRemoved && !!form.layerId && (
          <p className="request-warning">⚠ חסימת התאריכים תוסר בשמירה: במופע של שכבה רק מנהל מערכת קובע חסימה.</p>
        )}
        {/* Anyone else sees an events layer's block, and keeps it as it is on saving. */}
        {!!form.layerId && !holiday && !isAdmin && blockedUnitIds(form).length > 0 && (
          <p className="field-hint">
            חסימה שנקבעה על ידי מנהל מערכת: {blockedUnitIds(form).map((id) => unitName(unitsById, id)).join(', ')}
          </p>
        )}

        {!holiday && (
        <details
          open={detailsOpen}
          onToggle={(e) => {
            const details = e.currentTarget;
            // Not closed while a time in it has an error, or while its status box (or the place its
            // category needs) waits for a choice (a required box that is hidden cannot stop the save
            // with its message).
            if (!details.open && (timeProblem || !form.status || placeMissing)) details.open = true;
            else setDetailsOpen(details.open);
          }}
        >
          <summary>פרטים נוספים</summary>
          <div className="form">
            <div className="row">
              <TimeField
                label="שעת התחלה"
                value={form.startTime}
                onChange={(startTime) => {
                  set('startTime', startTime);
                  if (!startTime) set('endTime', '');
                }}
                onInvalid={flag('startTime')}
              />
              <TimeField
                label="שעת סיום"
                value={form.endTime}
                disabled={!form.startTime}
                problem={endsBeforeStart(form) ? END_BEFORE_START : null}
                onChange={(endTime) => set('endTime', endTime)}
                onInvalid={flag('endTime')}
              />
            </div>
            <label>
              סטטוס
              <select value={form.status} onChange={(e) => set('status', e.target.value)} required>
                {!form.status && (
                  <option value="" disabled>
                    יש לבחור סטטוס
                  </option>
                )}
                {statuses.map((status) => (
                  <option key={status.id}>{status.name}</option>
                ))}
              </select>
            </label>
            {offerList ? (
              <>
                <label>
                  מיקום
                  <select value={placeChoice} onChange={(e) => choosePlace(e.target.value)} required={placeRequired}>
                    {placeOptions(offeredPlaces, placeRequired, placeChoice).map((option) => (
                      <option key={option.value || 'none'} value={option.value} disabled={option.disabled}>
                        {option.label}
                      </option>
                    ))}
                  </select>
                </label>
                {placeChoice === 'other' && (
                  <label>
                    מיקום אחר
                    <input value={form.location} onChange={(e) => set('location', e.target.value)} required={placeRequired} />
                  </label>
                )}
                {listed && !(form.startTime && form.endTime) && <p className="field-hint">במיקום מהרשימה חובה למלא שעת התחלה ושעת סיום.</p>}
              </>
            ) : (
              <label>
                מיקום
                <input value={form.location} onChange={(e) => set('location', e.target.value)} required={placeRequired} />
              </label>
            )}
            <label>
              תיאור
              <textarea
                rows={3}
                value={form.description}
                onChange={(e) => set('description', e.target.value)}
              />
            </label>
            {FILE_ONLY && (
              <div className="links-field">
                <span className="links-heading">קישורים</span>
                {/* The column names once, above the rows (each input is named for screen readers). */}
                {links.length > 0 && (
                  <div className="link-grid">
                    <div className="link-row link-columns" aria-hidden="true">
                      <span>שם (לא חובה)</span>
                      <span>כתובת</span>
                      <span />
                    </div>
                    {links.map((link, index) => (
                      <div className="link-row" key={index}>
                        <input
                          value={link.name}
                          maxLength={MAX_LINK_NAME}
                          aria-label={`שם קישור ${index + 1}`}
                          onChange={(e) => setLink(index, { name: e.target.value })}
                        />
                        <input
                          value={link.url}
                          dir="ltr"
                          placeholder="https://"
                          aria-label={`כתובת קישור ${index + 1}`}
                          aria-invalid={index === badLinkRow ? true : undefined}
                          onChange={(e) => setLink(index, { url: e.target.value })}
                        />
                        <button type="button" onClick={() => removeLink(index)} aria-label={`הסרת קישור ${index + 1}`}>
                          הסרה
                        </button>
                      </div>
                    ))}
                  </div>
                )}
                {links.length < MAX_LINKS ? (
                  <button type="button" className="link add-link" onClick={addLink}>+ הוספת קישור</button>
                ) : (
                  <p className="field-hint">אפשר להוסיף עד {MAX_LINKS} קישורים.</p>
                )}
              </div>
            )}
          </div>
        </details>
        )}


        {(blocked || notice) && (
          <div className="locked-note">
            {needsApproval ? (
              // With a מסגרת that needs approval too: one request, the block its first step (the
              // explanation is typed once, in the approval note above).
              <p>
                ⛔ {blocked ?? notice}{' '}
                {blockRequestTo(blocked ?? notice ?? '') === 'לאישור מנהל מערכת'
                  ? 'לכן הבקשה תישלח לאישור מנהל מערכת.'
                  : 'לכן הבקשה תישלח קודם למסגרת שקבעה את החסימה, ואחר כך לאישור שהמסגרת דורשת.'}
              </p>
            ) : (
              <p>
                ⛔ {blocked ?? notice} אפשר לשלוח בקשה{' '}
                {blockRequestTo(blocked ?? notice ?? '')}: המופע יישמר רק אם יאשרו אותו.
              </p>
            )}
            {blocked && !needsApproval && (
              <label>
                הסבר (לא חובה)
                <textarea rows={2} value={note} onChange={(e) => setNote(e.target.value)} />
              </label>
            )}
          </div>
        )}

        {listed && clashes.length > 0 && (
          <div className="request-warning place-clash" role="status">
            <p>⚠ המיקום {listed.name} תפוס בזמן הזה:</p>
            <ul>
              {clashes.map((clash, index) => (
                // As clashText, with its time kept on one line.
                <li key={index}>
                  "{clash.title}" ({clash.owner}, <span className="clash-when">{clashWhen(clash)}</span>
                  {clash.pending ? ', ממתין לאישור' : ''})
                </li>
              ))}
            </ul>
            <p>אפשר {needsApproval ? 'לשלוח לאישור' : 'לשמור'} בכל זאת.</p>
          </div>
        )}

        {conflict ? (
          <div className="error" role="alert">
            <p>
              המופע עודכן בינתיים על ידי {conflict.updatedByName || conflict.updatedBy}. אפשר לטעון את הגרסה העדכנית (השינויים
              שלך כאן יאבדו), או לשמור בכל זאת ולדרוס אותה.
            </p>
            <footer>
              <button type="button" onClick={() => loadLatest(conflict)} disabled={busy}>
                טעינת הגרסה העדכנית
              </button>
              <button type="button" onClick={() => save(conflict.version)} disabled={busy || cannotSave}>
                שמירה בכל זאת
              </button>
            </footer>
          </div>
        ) : (
          error && <p className={errorClass(error)} role="alert">{error}</p>
        )}

        <footer>
          <button type="submit" className="primary" disabled={busy || !!conflict || cannotSave}>
            {askOnly || needsApproval ? 'שליחה לאישור' : blocked ? 'שליחת בקשה' : 'שמירה'}
          </button>
          <button type="button" onClick={close}>ביטול</button>
        </footer>
      </form>
    </Modal>
  );
}

interface BlockChooserProps {
  tree: { unit: Unit; depth: number }[];
  chosen: string[];
  fixed: string[];
  unitsById: Map<string, Unit>;
  /** The top units, when the user may block the whole organisation; null otherwise. */
  everyone: string[] | null;
  /** The units directly beneath the event's unit that the user may block. */
  below: string[];
  onChange: (ids: string[]) => void;
}

/** Choosing which units cannot add events while this one lasts. */
function BlockChooser({ tree, chosen, fixed, unitsById, everyone, below, onChange }: BlockChooserProps) {
  const [open, setOpen] = useState(chosen.length > 0);
  // Units covered because a unit above them is chosen.
  const implied = new Set<string>();
  for (const { unit } of tree) if (chosen.includes(unit.parentId) || implied.has(unit.parentId)) implied.add(unit.id);

  const toggle = (id: string) => onChange(chosen.includes(id) ? chosen.filter((other) => other !== id) : [...chosen, id]);
  // Replaces the user's own choices, keeping what was set from above.
  const choose = (ids: string[]) => onChange([...fixed, ...ids.filter((id) => !fixed.includes(id))]);
  const same = (ids: string[]) => ids.length > 0 && ids.length === chosen.length && ids.every((id) => chosen.includes(id));

  return (
    <div className="block-chooser">
      <label className="checkbox">
        <input
          type="checkbox"
          checked={open}
          onChange={(e) => {
            setOpen(e.target.checked);
            // Switching on starts from the usual choice: everything beneath the event's unit.
            choose(e.target.checked ? below : []);
          }}
        />
        חסימת התאריכים להוספת מופעים
      </label>
      {open && (
        <div className="block-panel">
          <p className="field-hint">
            בתאריכים של המופע, עורכים של המסגרות המסומנות (ושל המסגרות שמתחתיהן) לא יוכלו להוסיף מופעים.
            מנהל מערכת אינו נחסם.
          </p>
          <div className="block-shortcuts">
            {below.length > 0 && (
              <button type="button" aria-pressed={same(below)} onClick={() => choose(below)}>
                המסגרות שמתחת למסגרת המופע
              </button>
            )}
            {everyone && (
              <button type="button" aria-pressed={same(everyone)} onClick={() => choose(everyone)}>
                כל הארגון
              </button>
            )}
            <button type="button" onClick={() => choose([])}>ניקוי</button>
          </div>
          <div className="block-tree">
            {tree.map(({ unit, depth }) => (
              <label key={unit.id} style={{ paddingInlineStart: 4 + depth * 18 }}>
                <input
                  type="checkbox"
                  checked={chosen.includes(unit.id) || implied.has(unit.id)}
                  disabled={implied.has(unit.id)}
                  onChange={() => toggle(unit.id)}
                />
                {unit.name}
              </label>
            ))}
          </div>
          {fixed.length > 0 && (
            <p className="field-hint">
              נקבע על ידי דרג גבוה יותר ואינו ניתן לשינוי כאן: {fixed.map((id) => unitName(unitsById, id)).join(', ')}
            </p>
          )}
          {chosen.length === 0 && <p className="field-hint">לא נבחרו מסגרות, ולכן אין חסימה.</p>}
        </div>
      )}
    </div>
  );
}
