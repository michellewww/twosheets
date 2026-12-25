import { increasing } from "./order.ts";

/** A removed or an added row costs 2, an edited one 3. So an edit beats removing one row and adding another. */
const ALONE = 2;
const EDITED = 3;

/** How expensive the cheapest way may get: about 1,000 edited rows at first, and less in tables that have little in common. */
const MOST = 3000;
const LESS = 1000;
const LEAST = 60;
/** The work for one table, so that none takes much longer than a second. */
const ALL_STEPS = 50_000_000;

const NEVER = -1_000_000_000;

/** Equal rows that follow each other: `length` rows from position `i` and `j` on. */
interface Run {
  i: number;
  j: number;
  length: number;
}

interface Way {
  runs: Run[];
  /** False when it became too expensive. Then the way only leads to `i` and `j`. */
  done: boolean;
  i: number;
  j: number;
}

/**
 * Finds the cheapest way to turn one list into the other, like Myers' algorithm for comparing texts.
 * It notes for every price how far one gets in the old list on each diagonal i - j = k.
 */
function cheapestWay(x: Int32Array, y: Int32Array, most: number): Way {
  const p = x.length;
  const q = y.length;
  const reach: Int32Array[] = [];
  const at = (cost: number, k: number): number => {
    if (cost < 0) return NEVER;
    const row = reach[cost];
    const n = k + (row.length >> 1);
    return n >= 0 && n < row.length ? row[n] : NEVER;
  };
  /** The furthest start on a diagonal, coming from an edited, a removed or an added row. */
  const edited = (cost: number, k: number): number => {
    const i = at(cost - EDITED, k) + 1;
    return i <= p && i - k <= q ? i : NEVER;
  };
  const removed = (cost: number, k: number): number => {
    const i = at(cost - ALONE, k - 1) + 1;
    return i <= p ? i : NEVER;
  };
  const added = (cost: number, k: number): number => {
    const i = at(cost - ALONE, k + 1);
    return i - k <= q ? i : NEVER;
  };

  let cost = 0;
  let k = p - q;
  for (; ; cost++) {
    const half = cost >> 1;
    const row = new Int32Array(2 * half + 1).fill(NEVER);
    for (let d = Math.max(-half, -q); d <= Math.min(half, p); d++) {
      let i = cost === 0 ? 0 : Math.max(at(cost - 1, d), edited(cost, d), removed(cost, d), added(cost, d));
      if (i < 0) continue;
      while (i < p && i - d < q && x[i] === y[i - d]) i++;
      row[d + half] = i;
    }
    reach.push(row);
    if (at(cost, k) === p) break;
    if (cost < most) continue;
    // Too expensive. Take the way that got furthest.
    for (let d = -half; d <= half; d++) if (2 * at(cost, d) - d > 2 * at(cost, k) - k) k = d;
    break;
  }

  const end = at(cost, k);
  const way: Way = { runs: [], done: end === p && end - k === q, i: end, j: end - k };
  for (let i = end; ; ) {
    if (cost > 0 && at(cost - 1, k) === i) {
      cost--;
      continue;
    }
    const steps = cost === 0 ? [0] : [edited(cost, k), removed(cost, k), added(cost, k)];
    const start = Math.max(...steps);
    if (i > start) way.runs.push({ i: start, j: start - k, length: i - start });
    if (cost === 0) return way;
    if (start === steps[0]) {
      cost -= EDITED;
      i = start - 1;
    } else if (start === steps[1]) {
      cost -= ALONE;
      k--;
      i = start - 1;
    } else {
      cost -= ALONE;
      k++;
      i = start;
    }
  }
}

/** Finds numbers that stand exactly once in both lists and in the same order. */
function landmarks(x: Int32Array, y: Int32Array, size: number): Run[] {
  const MANY = -1;
  const places = (ids: Int32Array): Int32Array => {
    const out = new Int32Array(size);
    ids.forEach((id, n) => {
      if (id > 0) out[id] = out[id] === 0 ? n + 1 : MANY;
    });
    return out;
  };
  const inX = places(x);
  const inY = places(y);
  const from: number[] = [];
  const to: number[] = [];
  x.forEach((id, i) => {
    if (id > 0 && inX[id] > 0 && inY[id] > 0) {
      from.push(i);
      to.push(inY[id] - 1);
    }
  });
  const keep = increasing(to);
  return from.map((i, n) => ({ i, j: to[n], length: 1 })).filter((_, n) => keep[n]);
}

/**
 * Finds fixed points in long lists. Where no row is unique, a few rows in a row may be:
 * "yes, no, no, yes" stands only once although "yes" and "no" are everywhere.
 */
function fixedPoints(x: Int32Array, y: Int32Array, size: number): Run[] {
  const shared = x.reduce((n, id) => (id > 0 ? n + 1 : n), 0);
  let best = landmarks(x, y, size);
  for (let width = 1; width <= 16 && best.length < shared * 0.1; width *= 2) {
    const numbers = new Map<number, number>();
    const widen = (ids: Int32Array, isNew: boolean): Int32Array =>
      ids.map((id, n) => {
        const next = ids[n + width] ?? 0;
        if (id <= 0 || next <= 0) return 0;
        const both = id * size + next;
        if (isNew && !numbers.has(both)) numbers.set(both, numbers.size + 1);
        return numbers.get(both) ?? 0;
      });
    x = widen(x, true);
    y = widen(y, false);
    size = numbers.size + 1;
    if (y.every((id) => id === 0)) break;
    const found = landmarks(x, y, size);
    if (found.length > best.length) best = found;
  }
  return best;
}

/** Matches equal rows without crossing over. Returns the new row for each old one, or -1. */
export function matchInOrder(a: Int32Array, b: Int32Array, size: number): Int32Array {
  const toB = new Int32Array(a.length).fill(-1);
  const numbers = new Int32Array(size);
  let steps = ALL_STEPS;
  // Parts that still have to be matched: a0 to a1 in the old list, b0 to b1 in the new one.
  const todo: [a0: number, a1: number, b0: number, b1: number, depth: number][] = [[0, a.length, 0, b.length, 0]];
  while (todo.length > 0) {
    let [a0, a1, b0, b1, depth] = todo.pop()!;
    while (a0 < a1 && b0 < b1 && a[a0] === b[b0]) toB[a0++] = b0++;
    while (a0 < a1 && b0 < b1 && a[a1 - 1] === b[b1 - 1]) toB[--a1] = --b1;
    if (a0 === a1 || b0 === b1) continue;

    // Number the rows that both sides have. All others can never be equal.
    for (let i = a0; i < a1; i++) numbers[a[i]] = -1;
    let shared = 0;
    let y = b.slice(b0, b1).map((id) => {
      if (numbers[id] === -1) numbers[id] = ++shared;
      return numbers[id] || -2;
    });
    let x = a.slice(a0, a1).map((id) => numbers[id]);
    for (let i = a0; i < a1; i++) numbers[a[i]] = 0;
    if (shared === 0) continue;

    const search = (limit: number): Way => {
      const most = Math.min(steps > 0 ? limit : LEAST, EDITED * Math.max(x.length, y.length));
      steps -= (most * most) / 2;
      return cheapestWay(x, y, most);
    };
    let way = search(MOST);
    if (!way.done && depth < 20) {
      const points = fixedPoints(x, y, shared + 1);
      if (points.length > 0) {
        let i = 0;
        let j = 0;
        for (const point of points) {
          toB[a0 + point.i] = b0 + point.j;
          todo.push([a0 + i, a0 + point.i, b0 + j, b0 + point.j, depth + 1]);
          i = point.i + 1;
          j = point.j + 1;
        }
        todo.push([a0 + i, a1, b0 + j, b1, depth + 1]);
        continue;
      }
    }
    // Without fixed points, go on step by step from the furthest place.
    for (; ; way = search(LESS)) {
      for (const { i, j, length } of way.runs) for (let n = 0; n < length; n++) toB[a0 + i + n] = b0 + j + n;
      if (way.done) break;
      a0 += way.i;
      b0 += way.j;
      x = x.subarray(way.i);
      y = y.subarray(way.j);
    }
  }
  return toB;
}

/**
 * Often a group of removed rows can start one row earlier or later: "Sum, Section C, Rent" or "Section C, Rent, Sum".
 * Moves such groups down as far as possible, because a sum belongs to the rows above it. `to` holds the partner of
 * each row or -1. `isBetter` can object, when the later row fits its partner better than the first row of the group.
 */
export function slideDown(rows: Int32Array, to: Int32Array, isBetter: (later: number, first: number, partner: number) => boolean): void {
  let first = 0;
  for (let n = 0; n < rows.length; n++) {
    if (to[n] < 0) continue;
    if (first < n && rows[first] === rows[n] && !isBetter(n, first, to[n])) {
      to[first++] = to[n];
      to[n] = -1;
    } else first = n + 1;
  }
}
