// Which drawing object of one package is which of another. Names repeat, since a copy made in Excel keeps the
// name of what it was copied from, and ids are renumbered by editors that write a drawing afresh, so neither
// says it alone.

/** What there is to tell a drawing object by. */
export interface ObjectTraits {
  readonly id: string | undefined;
  readonly name: string | undefined;
  /** The kind of object: a shape, a connector, a group, a picture. */
  readonly kind: string;
  /** The object short of its id, its name and its place. */
  readonly content: string;
  /** Where it lies on the sheet or in its group. */
  readonly place: string | undefined;
  /** What it says, which an editor keeps when it writes the object in its own way. */
  readonly text: string;
}

// For each index of `to`, the partners of the closest paired objects before and behind it.
function neighbours(
  pairs: ReadonlyMap<number, number>,
  fromLength: number,
  toLength: number,
): (index: number) => [number, number] {
  const low: number[] = [],
    high: number[] = [];
  let last = -1,
    next = fromLength;
  for (let index = 0; index < toLength; index++) {
    low.push(last);
    last = pairs.get(index) ?? last;
  }
  for (let index = toLength - 1; index >= 0; index--) {
    high.push(next);
    next = pairs.get(index) ?? next;
  }
  high.reverse();
  return (index) => [low[index] ?? -1, high[index] ?? fromLength];
}

type Key = (traits: ObjectTraits) => string | undefined;

const joined = (...parts: readonly (string | undefined)[]): string | undefined =>
  parts.includes(undefined) ? undefined : parts.join('\u0000');

/**
 * Pair the objects of two lists one to one: for each index of `to`, the index in `from` it goes with. The
 * surest evidence is used up first, and what is alike in every respect is paired in order, the n-th with the
 * n-th. An object left without a partner was added, or in the other list removed.
 *
 * Ids are evidence only while they hold: where the objects nothing happened to have other ids than before,
 * the ids were handed out anew, and the same number says nothing.
 */
export function pairObjects(
  from: readonly ObjectTraits[],
  to: readonly ObjectTraits[],
): Map<number, number> {
  const pairs = new Map<number, number>();
  const free = new Set(from.keys());
  const pass = (key: Key, only?: 'unique' | 'in order'): void => {
    const waiting = new Map<string, number[]>();
    for (const index of free) {
      const traits = from[index];
      const value = traits && key(traits);
      if (value === undefined) continue;
      const known = waiting.get(value);
      if (known === undefined) waiting.set(value, [index]);
      else known.push(index);
    }
    const wanted = new Map<string, number[]>();
    for (const [index, traits] of to.entries()) {
      if (pairs.has(index)) continue;
      const value = key(traits);
      if (value === undefined || !waiting.has(value)) continue;
      const known = wanted.get(value);
      if (known === undefined) wanted.set(value, [index]);
      else known.push(index);
    }
    const near = neighbours(pairs, from.length, to.length);
    const pair = (index: number, origin: number): void => {
      pairs.set(index, origin);
      free.delete(origin);
    };
    for (const [value, indexes] of wanted) {
      const candidates = waiting.get(value) ?? [];
      if (only === 'unique' && (indexes.length > 1 || candidates.length > 1)) continue;
      // Of several alike, the ones between the same neighbours first.
      const rest: number[] = [];
      let at = 0;
      for (const index of indexes) {
        const [low, high] = near(index);
        while (at < candidates.length && (candidates[at] ?? 0) <= low) at++;
        const origin = candidates[at];
        if (origin === undefined || origin >= high) rest.push(index);
        else {
          pair(index, origin);
          at++;
        }
      }
      if (only === 'in order') continue;
      const left = candidates.filter((origin) => free.has(origin)).values();
      for (const index of rest) {
        const origin = left.next().value;
        if (origin !== undefined) pair(index, origin);
      }
    }
  };
  const whole: Key = ({kind, name, content, place}) =>
    joined(kind, name ?? '', content, place ?? '');
  pass((traits) => joined(whole(traits), traits.id));
  pass(whole);
  pass(({kind, name, content}) => joined(kind, name, content), 'unique');
  pass(({kind, name, place}) => joined(kind, name, place), 'unique');
  pass(({kind, name, text}) => (text === '' ? undefined : joined(kind, name, text)), 'unique');
  const known = [...pairs].filter(([index]) => to[index]?.id !== undefined);
  const kept = known.every(([index, origin]) => to[index]?.id === from[origin]?.id);
  const byId = (): void => {
    if (kept) pass(({id, name, kind}) => joined(kind, name, id));
  };
  // Ids nothing speaks for come after what the object says in its place.
  if (known.length > 0) byId();
  if (kept) pass(({id, kind, name, place, text}) => joined(kind, name, place, text, id));
  pass(({kind, name, place, text}) => joined(kind, name, place, text));
  byId();
  pass(({kind, content, place}) => joined(kind, content, place));
  pass(({kind, name, content}) => joined(kind, name, content));
  pass(({kind, name, place}) => joined(kind, name, place));
  // All that is left to go by is the name. Where ids hold, another id is another object, and where they do
  // not, one that took over the name of one removed is not between the same neighbours.
  if (!kept || known.length === 0) {
    pass(({kind, name}) => joined(kind, name), 'in order');
    pass(({name}) => name, 'in order');
  }
  if (kept) pass(({kind, id}) => joined(kind, id));
  pass(({kind, content}) => joined(kind, content), 'unique');
  pass(({kind, place}) => joined(kind, place), 'unique');
  return pairs;
}

/**
 * {@link pairObjects} for a list and the editor's rendering of it. An editor writes what it read in order, so
 * a rendering as long as the list, of the same kinds under the same names or in the same places, is all of it.
 */
export function pairRendered(
  from: readonly ObjectTraits[],
  to: readonly ObjectTraits[],
): Map<number, number> {
  const whole =
    from.length === to.length &&
    from.every((own, index) => {
      const other = to[index];
      return own.kind === other?.kind && (own.name === other.name || own.place === other.place);
    });
  if (whole) return new Map(from.map((_, index) => [index, index]));
  const pairs = pairObjects(from, to);
  if (from.length === to.length) {
    const taken = new Set(pairs.values());
    for (const index of to.keys())
      if (!pairs.has(index) && !taken.has(index)) pairs.set(index, index);
  }
  return pairs;
}
