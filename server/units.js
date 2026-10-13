/** The given unit ids together with every unit beneath them. */
export function withDescendants(units, ids) {
  const selected = new Set(ids);
  let grew = true;
  while (grew) {
    grew = false;
    for (const unit of units) {
      if (selected.has(unit.parentId) && !selected.has(unit.id)) {
        selected.add(unit.id);
        grew = true;
      }
    }
  }
  return selected;
}

/** The units above the given one, nearest first. */
export function ancestorsOf(units, id) {
  const byId = new Map(units.map((unit) => [unit.id, unit]));
  const above = [];
  const seen = new Set([id]);
  for (let unit = byId.get(byId.get(id)?.parentId); unit && !seen.has(unit.id); unit = byId.get(unit.parentId)) {
    seen.add(unit.id);
    above.push(unit.id);
  }
  return above;
}
