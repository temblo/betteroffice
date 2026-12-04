/** The slides a host's strip selects, which the slide commands act on, kept per running editor. */
const selections = new WeakMap<object, { ids: readonly string[]; listeners: Set<() => void> }>();

function entry(run: object) {
  let current = selections.get(run);
  if (!current) {
    current = { ids: Object.freeze([]), listeners: new Set() };
    selections.set(run, current);
  }
  return current;
}

/** @internal The selected slide ids, in the order the host gave them. */
export function peerlessSlideSelection(run: object): readonly string[] {
  return entry(run).ids;
}

/** @internal */
export function setPeerlessSlideSelection(run: object, ids: readonly string[]): void {
  const current = entry(run);
  if (current.ids.length === ids.length && current.ids.every((id, index) => id === ids[index])) return;
  current.ids = Object.freeze([...ids]);
  for (const listener of [...current.listeners]) listener();
}

/** @internal */
export function subscribePeerlessSlideSelection(run: object, listener: () => void): () => void {
  const current = entry(run);
  current.listeners.add(listener);
  return () => { current.listeners.delete(listener); };
}
