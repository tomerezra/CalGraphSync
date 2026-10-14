import { ADMIN, HOLIDAYS, type Layer, type User } from './types';

/** The layers whose events the user may add and change: all of them for an administrator. */
export function editableLayerIds(user: User | null, layers: Layer[]) {
  if (!user) return new Set<string>();
  return new Set(
    layers.filter((layer) => user.role === ADMIN || layer.editors.split(',').includes(user.id)).map((layer) => layer.id),
  );
}

/** The ids of the holidays layers, whose days colour the calendar instead of being drawn as events. */
export const holidayLayerIds = (layers: Layer[]) =>
  new Set(layers.filter((layer) => layer.kind === HOLIDAYS).map((layer) => layer.id));
