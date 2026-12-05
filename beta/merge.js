// Both the browser's pending edits and the server reconcile against the version the user saw.
function mergeWorkspaceState(key, before, after, latest) {
  if (latest === before || latest === after) return after;
  const conflict = () => {
    throw Object.assign(new Error('This item changed in another session. Download a backup of this tab before reloading.'), { status: 409 });
  };
  if (!['synchronous.files', 'synchronous.records'].includes(key) || after === null) conflict();
  const records = text => new Map(JSON.parse(text || '[]').map(record => [record.id, record]));
  const base = records(before), edited = records(after), saved = records(latest);
  const equal = (a, b) => JSON.stringify(a) === JSON.stringify(b);
  for (const id of new Set([...base.keys(), ...edited.keys()])) {
    const old = base.get(id), next = edited.get(id), current = saved.get(id);
    if (equal(old, next) || equal(next, current)) continue;
    if (equal(current, old)) {
      if (next) saved.set(id, next);
      else saved.delete(id);
      continue;
    }
    // A deletion conflicts with a concurrent edit. Distinct fields can be merged safely.
    if (!old || !next || !current) conflict();
    const merged = { ...current };
    for (const field of new Set([...Object.keys(old), ...Object.keys(next)])) {
      if (equal(old[field], next[field]) || equal(current[field], next[field])) continue;
      if (field === 'updated' && Number.isFinite(current.updated) && Number.isFinite(next.updated)) {
        merged.updated = Math.max(current.updated, next.updated);
      } else {
        if (!equal(current[field], old[field])) conflict();
        if (Object.hasOwn(next, field)) Object.defineProperty(merged, field, { value: next[field], enumerable: true, configurable: true, writable: true });
        else delete merged[field];
      }
    }
    saved.set(id, merged);
  }
  return JSON.stringify([...saved.values()]);
}
if (typeof module !== 'undefined') module.exports = mergeWorkspaceState;
