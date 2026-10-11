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
