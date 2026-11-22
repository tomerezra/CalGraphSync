// Layers: event sets beside the organisation's units (holidays, say), with their own editors.
import { type CalendarEvent, HOLIDAYS, type Layer, type LayerKind } from '../types.ts';
import { type Data, type StoredUser } from './database.ts';
import { firstFreeColor } from '../palette.ts';
import { chosenColors } from '../unitColors.ts';
import { ApiError, canEditLayer, colorFor, newId, recolor, validateEvent, validateLayer } from './rules.ts';
import { type Context, text } from './context.ts';
import { deleteEventsWhere } from './events.ts';

/** The chosen editors of a layer, as a comma-separated list of the ids of existing users. */
function editorsOf(value: unknown, users: StoredUser[]) {
  const wanted = [...new Set(Array.isArray(value) ? value.map(String) : String(value ?? '').split(','))].filter(Boolean);
  if (wanted.some((id) => !users.some((user) => user.id === id))) throw new ApiError(400, 'אחד העורכים שנבחרו אינו קיים');
  return wanted.join(',');
}

export function saveLayer(ctx: Context, id: string | null, body: any) {
  // Chosen once: a save whose check missed it is made again, on data that already holds it.
  const newLayerId = newId('L');
  return ctx.database.mutate((draft) => {
    ctx.requireAdmin(draft);
    const done = !id && draft.layers.find((layer) => layer.id === newLayerId);
    if (done) return done;
    const current = id ? draft.layers.find((layer) => layer.id === id) : null;
    if (id && !current) throw new ApiError(404, 'השכבה לא נמצאה');
    const has = (key: string) => body[key] !== undefined && body[key] !== null && body[key] !== '';
    const layer: Layer = {
      id: current?.id ?? newLayerId,
      name: body.name !== undefined ? text(body.name) : (current?.name ?? ''),
      color: body.color !== undefined ? text(body.color) : (current?.color ?? ''),
      kind: (body.kind !== undefined ? text(body.kind) : (current?.kind ?? '')) as LayerKind,
      editors: body.editors !== undefined ? editorsOf(body.editors, draft.users) : (current?.editors ?? ''),
      order: has('order') ? Number(body.order) : (current?.order ?? Math.max(0, ...draft.layers.map((l) => l.order ?? 0)) + 1),
      icon: body.icon !== undefined ? text(body.icon) : (current?.icon ?? ''),
    };
    // A free colour of the table: one from outside it (an earlier version's) becomes the nearest free
    // one, and none the first free one no editor chose (while there is one). Its current colour
    // stays without a check (see chooseColor). A colour an editor chose for a unit goes back to
    // "כמו המסגרת שמעל" (see recolor).
    const wanted = layer.color || firstFreeColor(draft.units, draft.layers, 'layer', layer.id, chosenColors(draft.units, draft.layers, draft.settings.unitColorChoices));
    layer.color = colorFor(draft, 'layer', layer.id, wanted, false, current?.color);
    validateLayer(layer, draft);
    if (current) {
      // The kind decides what its events are made of, so it stays while it has events.
      if (layer.kind !== current.kind && draft.events.some((event) => event.layerId === current.id)) {
        throw new ApiError(400, 'אי אפשר לשנות את הסוג של שכבה שיש בה מופעים');
      }
      draft.layers[draft.layers.indexOf(current)] = layer;
    } else {
      draft.layers.push(layer);
    }
    recolor(draft);
    return draft.layers.find((candidate) => candidate.id === layer.id)!;
  });
}

export async function deleteLayer(ctx: Context, id: string, withEvents = false) {
  if (!(await ctx.data(true)).layers.some((layer) => layer.id === id)) throw new ApiError(404, 'השכבה לא נמצאה');
  // A copy of all the data is kept first when its events go with it (see mutateWithCopy).
  const copyLabel = (before: Data) => {
    const layer = before.layers.find((candidate) => candidate.id === id);
    return withEvents && layer && before.events.some((event) => event.layerId === id) ? `לפני מחיקת שכבה ${layer.name}` : null;
  };
  return ctx.database.mutateWithCopy(copyLabel, (draft) => {
    ctx.requireAdmin(draft);
    // Already deleted - by this very change, in a save that was made again.
    if (!draft.layers.some((layer) => layer.id === id)) return undefined;
    ctx.database.requireIntact();
    const events = draft.events.filter((event) => event.layerId === id).length;
    if (withEvents) deleteEventsWhere(draft, ctx.requireUser(draft).username, (event) => event.layerId === id);
    else if (events) throw new ApiError(400, `אי אפשר למחוק שכבה שיש בה ${events} מופעים. יש למחוק אותם קודם.`);
    draft.layers = draft.layers.filter((layer) => layer.id !== id);
    recolor(draft);
    return undefined;
  });
}

/**
 * Adds days to a holidays layer - the site works out a year's holidays and sends them here. A
 * day with the same name and start date as one already in the layer is skipped, so adding the
 * same year twice changes nothing.
 */
export function addHolidays(ctx: Context, id: string, body: any) {
  const days: any[] = Array.isArray(body.holidays) ? body.holidays : [];
  // Chosen once, outside the change, which may run more than once.
  const ids = days.map(() => newId('E'));
  const now = new Date().toISOString();
  return ctx.database.mutate((draft) => {
    const user = ctx.requireUser(draft);
    const layer = draft.layers.find((candidate) => candidate.id === id);
    if (!layer) throw new ApiError(404, 'השכבה לא נמצאה');
    if (!canEditLayer(user, layer)) throw new ApiError(403, 'אין לך הרשאה לערוך מופעים של שכבה זו');
    if (layer.kind !== HOLIDAYS) throw new ApiError(400, 'אפשר להוסיף חגים רק לשכבת חגים');
    const existing = new Set(draft.events.filter((event) => event.layerId === id).map((event) => `${event.title}|${event.startDate}`));
    let added = 0;
    days.forEach((day, index) => {
      const event: CalendarEvent = {
        id: ids[index], title: text(day?.title), startDate: text(day?.startDate), endDate: text(day?.endDate || day?.startDate),
        startTime: '', endTime: '', unitId: '', layerId: id, categoryId: '', location: '', description: '',
        status: '', showInGraph: false, blockedUnits: '', locked: false,
        createdBy: user.username, createdAt: now, updatedBy: user.username, updatedAt: now, version: 1,
      };
      validateEvent(event, draft);
      const key = `${event.title}|${event.startDate}`;
      if (existing.has(key)) return;
      existing.add(key);
      // Not written to the change log: a year's holidays would push everything else out of
      // "recent changes", and mark every holiday as just changed.
      draft.events.push(event);
      added += 1;
    });
    return { added, skipped: days.length - added };
  });
}
