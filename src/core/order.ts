/**
 * Marks the longest run of values that already goes up. Whatever is left out has moved.
 * Values must be different from each other.
 */
export function increasing(values: ArrayLike<number>): Uint8Array {
  const n = values.length;
  const ends: number[] = [];
  const before = new Int32Array(n).fill(-1);
  for (let i = 0; i < n; i++) {
    let lo = 0;
    let hi = ends.length;
    while (lo < hi) {
      const mid = (lo + hi) >> 1;
      if (values[ends[mid]] < values[i]) lo = mid + 1;
      else hi = mid;
    }
    if (lo > 0) before[i] = ends[lo - 1];
    ends[lo] = i;
  }
  const keep = new Uint8Array(n);
  for (let i = ends.length > 0 ? ends[ends.length - 1] : -1; i >= 0; i = before[i]) keep[i] = 1;
  return keep;
}

/**
 * Splits up the lines that have no partner yet. Each part stands between the same two neighbours in both sheets.
 * `from` and `to` are the matched lines, `restA` and `restB` the others. All but `to` go up.
 */
export function between(from: number[], to: number[], restA: number[], restB: number[]): { a: number[]; b: number[] }[] {
  const kept = increasing(to);
  const out: { a: number[]; b: number[] }[] = [];
  let x = 0;
  let y = 0;
  for (let n = 0; n <= from.length; n++) {
    if (n < from.length && !kept[n]) continue;
    const endA = from[n] ?? Infinity;
    const endB = to[n] ?? Infinity;
    const part: { a: number[]; b: number[] } = { a: [], b: [] };
    while (restA[x] < endA) part.a.push(restA[x++]);
    while (restB[y] < endB) part.b.push(restB[y++]);
    if (part.a.length > 0 && part.b.length > 0) out.push(part);
  }
  return out;
}

/** For each old position: 1 when it is matched and kept its place relative to the others. */
export function stable(toB: Int32Array): Uint8Array {
  const from: number[] = [];
  const to: number[] = [];
  for (let i = 0; i < toB.length; i++) {
    if (toB[i] >= 0) {
      from.push(i);
      to.push(toB[i]);
    }
  }
  const keep = increasing(to);
  const out = new Uint8Array(toB.length);
  for (let k = 0; k < from.length; k++) out[from[k]] = keep[k];
  return out;
}

/**
 * Lists every old and new position once: matched ones as a pair, the rest with -1 on one side.
 * The result follows the new order, and removed entries stay next to their old neighbours.
 */
export function mergeOrder(toB: Int32Array, nb: number, kept: Uint8Array): [number, number][] {
  const fromB = new Int32Array(nb).fill(-1);
  for (let i = 0; i < toB.length; i++) if (toB[i] >= 0) fromB[toB[i]] = i;
  const out: [number, number][] = [];
  let j = 0;
  for (let i = 0; i < toB.length; i++) {
    if (toB[i] < 0) {
      out.push([i, -1]);
    } else if (kept[i]) {
      for (; j < toB[i]; j++) out.push([fromB[j], j]);
      out.push([i, j++]);
    }
  }
  for (; j < nb; j++) out.push([fromB[j], j]);
  return out;
}
