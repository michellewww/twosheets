import { matchInOrder, slideDown } from "./align.ts";
import { fit, keyCandidates, labelColumn, namesRows } from "./keys.ts";
import { isNameless, Likeness } from "./likeness.ts";
import { between, increasing } from "./order.ts";
import { forgiving, rowIds, tally } from "./table.ts";
import type { RowIds, Table } from "./table.ts";

export interface RowMatch {
  /** For each old row, its new row or -1. */
  toB: Int32Array;
  /** Columns that identify a row. Empty when whole rows were compared. */
  key: number[];
}

/** What the columns of a table are good for. */
export interface Roles {
  /** Columns that make two rows equal or different. */
  content: number[];
  /** Columns that may identify a row. */
  keys: number[];
  /** Columns that only number the rows. */
  counters: number[];
}

const OPEN = -1;
const LOCKED = -2;

/** Rows that have found each other so far. What is matched once stays matched. */
class Matches {
  readonly toB: Int32Array;
  readonly taken: Uint8Array;

  constructor(t: Table) {
    this.toB = new Int32Array(t.na).fill(OPEN);
    this.taken = new Uint8Array(t.nb);
  }

  pair(i: number, j: number): void {
    this.toB[i] = j;
    this.taken[j] = 1;
  }

  /** All rows that are still alone. */
  rest(): Gap {
    return {
      a: Array.from(this.toB.keys()).filter((i) => this.toB[i] === OPEN),
      b: Array.from(this.taken.keys()).filter((j) => !this.taken[j]),
    };
  }
}

/** Rows of both sheets that may belong together, such as those between the same two neighbours. */
interface Gap {
  a: number[];
  b: number[];
}

/** The rows that are still alone, split up by the matched rows that kept their order. */
function gaps(m: Matches, { a, b }: Gap): Gap[] {
  const matched = a.filter((i) => m.toB[i] >= 0);
  return between(matched, matched.map((i) => m.toB[i]), a.filter((i) => m.toB[i] === OPEN), b.filter((j) => !m.taken[j]));
}

/** How alike two rows are. 0 when it is not enough to match them. */
type Score = (i: number, j: number) => number;

/** Matches rows without crossing over, for the highest total likeness. `common` says how much two rows share, no matter what else they hold. */
function matchInPlace(m: Matches, { a, b }: Gap, score: Score, common: Score): void {
  const p = a.length;
  const q = b.length;
  const scores = new Float32Array(p * q);
  for (let i = 0; i < p; i++) for (let j = 0; j < q; j++) scores[i * q + j] = score(a[i], b[j]);
  const best = new Float32Array((p + 1) * (q + 1));
  for (let i = p - 1; i >= 0; i--) {
    for (let j = q - 1; j >= 0; j--) {
      const skip = Math.max(best[(i + 1) * (q + 1) + j], best[i * (q + 1) + j + 1]);
      const s = scores[i * q + j];
      best[i * (q + 1) + j] = s > 0 ? Math.max(skip, s + best[(i + 1) * (q + 1) + j + 1]) : skip;
    }
  }
  let [x, y] = [0, 0];
  for (let i = 0, j = 0; i < p && j < q; ) {
    const here = best[i * (q + 1) + j];
    const s = scores[i * q + j];
    if (s > 0 && here === Math.fround(s + best[(i + 1) * (q + 1) + j + 1])) {
      // Of several rows that have as much in common, the first one counts. A sum belongs to the rows above it.
      const most = common(a[i], b[j]) - 1e-9;
      const isAsGood = (x: number, y: number): boolean => scores[x * q + y] > 0 && common(a[x], b[y]) >= most;
      while (x < i && !isAsGood(x, j)) x++;
      while (y < j && !isAsGood(x, y)) y++;
      m.pair(a[x], b[y]);
      [x, y] = [++i, ++j];
    } else if (here === best[(i + 1) * (q + 1) + j]) i++;
    else j++;
  }
}

interface Pair {
  i: number;
  j: number;
  score: number;
}

/** Keeps the best pairs first, each row once. */
function takeBest(m: Matches, pairs: Pair[]): void {
  pairs.sort((x, y) => y.score - x.score || Math.abs(x.i - x.j) - Math.abs(y.i - y.j));
  for (const { i, j } of pairs) if (m.toB[i] === OPEN && !m.taken[j]) m.pair(i, j);
}

/**
 * For long lists: only looks at rows that share a rare value, and there at the rarest ones first.
 * The lists of rows by value are kept for the next gap, because there may be thousands of gaps.
 */
class RareValues {
  private readonly t: Table;
  private readonly columns: number[];
  private readonly like: Likeness;
  /** For each column and value: how many rows of the gap have it, and the first one. `next` leads on from there. */
  private readonly counts: Int32Array[];
  private readonly first: Int32Array[];
  private readonly next: Int32Array[];
  private readonly seen: Int32Array;

  constructor(t: Table, columns: number[], like: Likeness) {
    this.t = t;
    this.columns = columns;
    this.like = like;
    this.counts = columns.map((k) => new Int32Array(t.values[k].length));
    this.first = columns.map((k) => new Int32Array(t.values[k].length));
    this.next = columns.map(() => new Int32Array(t.nb));
    this.seen = new Int32Array(t.nb).fill(-1);
  }

  /** Values that more than `most` rows of the gap have are not rare. */
  pairs({ a, b }: Gap, most: number): Pair[] {
    this.columns.forEach((k, c) => {
      for (let n = b.length - 1; n >= 0; n--) {
        const id = this.t.b[k][b[n]];
        this.next[c][b[n]] = this.counts[c][id] > 0 ? this.first[c][id] : -1;
        this.first[c][id] = b[n];
        this.counts[c][id]++;
      }
    });
    const out = a.flatMap((i) => this.partners(i, most));
    this.columns.forEach((k, c) => {
      for (const j of b) this.counts[c][this.t.b[k][j]] = 0;
    });
    for (const j of b) this.seen[j] = -1;
    return out;
  }

  private partners(i: number, most: number): Pair[] {
    const rare: { c: number; id: number; weight: number }[] = [];
    this.columns.forEach((k, c) => {
      const id = this.t.a[k][i];
      const n = this.counts[c][id];
      if (id !== 0 && n > 0 && n <= most) rare.push({ c, id, weight: this.like.weight(c, id) });
    });
    rare.sort((x, y) => y.weight - x.weight);
    const found: Pair[] = [];
    for (const { c, id } of rare.slice(0, 5)) {
      for (let j = this.first[c][id]; j >= 0; j = this.next[c][j]) {
        if (this.seen[j] === i) continue;
        this.seen[j] = i;
        found.push({ i, j, score: this.like.of(i, j, false) });
      }
    }
    return found.sort((x, y) => y.score - x.score).slice(0, 4);
  }
}

/** Up to this many pairs of rows, texts are compared letter by letter, and all pairs are looked at. */
const FEW = 900;
const SOME = 40_000;

/**
 * Matches rows that were edited: first those at the same place, between the same neighbours,
 * then those that moved as well. Those need more proof than a few ordinary values in common.
 * Rows with a name of their own (their key) have to be more alike than others when their names differ.
 */
function matchEdited(t: Table, columns: number[], m: Matches, like: Likeness, key: RowIds | null): void {
  let work = 60_000_000 / columns.length;
  let rare: RareValues | null = null;
  const matched = m.toB.filter((j) => j >= 0);
  const isReordered = increasing(matched).reduce((n, kept) => n + kept, 0) < matched.length * 0.5;
  const isSmall = (gap: Gap): boolean => gap.a.length * gap.b.length <= Math.min(SOME, work);
  const isNamed = (i: number, j: number): boolean => key !== null && (key.a[i] !== 0 || key.b[j] !== 0);

  const label = key ? -1 : labelColumn(t, columns);
  const [labelsA, labelsB] = label < 0 ? [] : [tally(t.a[label], t.values[label].length), tally(t.b[label], t.values[label].length)];
  /** True for rows with the same label, such as "Total". In a long gap, a label that repeats may be a coincidence. */
  const hasSameLabel = (i: number, j: number, pairs: number): boolean => {
    if (label < 0 || t.a[label][i] === 0 || t.a[label][i] !== t.b[label][j]) return false;
    const id = t.a[label][i];
    return (labelsA![id] === 1 && labelsB![id] === 1) || like.evidence(i, j) >= Math.log2(pairs);
  };
  /** Rows at the same place. */
  const near = (i: number, j: number, pairs: number): number => {
    const named = isNamed(i, j);
    const alike = like.of(i, j, pairs <= FEW, !named);
    return alike >= (named ? 0.5 : 0.35) || hasSameLabel(i, j, pairs) ? alike : 0;
  };
  const inPlace = (gap: Gap): void => {
    const pairs = gap.a.length * gap.b.length;
    work -= pairs;
    matchInPlace(m, gap, (i, j) => near(i, j, pairs), (i, j) => like.common(i, j, pairs <= FEW));
  };

  const anywhere = (gap: Gap, isFar: boolean): void => {
    const pairs = gap.a.length * gap.b.length;
    if (pairs === 0) return;
    let found: Pair[] = [];
    if (isSmall(gap)) {
      work -= pairs;
      for (const i of gap.a) for (const j of gap.b) found.push({ i, j, score: like.of(i, j, pairs <= FEW) });
    } else {
      rare ??= new RareValues(t, columns, like);
      found = rare.pairs(gap, work > 0 ? 64 : 4);
      work -= gap.a.length * 100;
    }
    const proof = Math.log2(pairs) + 3;
    // After sorting, every row is somewhere else. In a table that kept its order, only few rows move, so they have to be more alike.
    const isRare = isFar && !isReordered;
    const least = (i: number, j: number): number => (isNamed(i, j) ? 0.5 : 0.35) + (isRare ? (isNamed(i, j) ? 0.25 : 0.15) : 0);
    takeBest(m, found.filter(({ i, j, score }) => score >= least(i, j) && like.evidence(i, j) >= proof));
  };

  /** Rows with nothing but numbers, such as a total without a label. Only their place can tell which one is which. */
  const onlyNumbers = (rows: number[], side: "a" | "b", except = -1): number[] => {
    const others = columns.filter((k) => k !== except);
    return rows.filter((r) => !key?.[side][r] && isNameless(t[side], t.values, others, r));
  };
  /** Subtotals often have the same label. The first one belongs to the rows above it. */
  const matchSums = ({ a, b }: Gap): void => {
    if (label >= 0) firstWithFirst({ a: onlyNumbers(a, "a", label), b: onlyNumbers(b, "b", label) }, m, t.a[label], t.b[label]);
  };

  const inLine = ({ a, b }: Gap): void => {
    const x = onlyNumbers(a, "a");
    const y = onlyNumbers(b, "b");
    if (x.length === y.length) x.forEach((i, n) => m.pair(i, y[n]));
    if (a.length !== b.length) return;
    a.forEach((i, n) => {
      const j = b[n];
      if (m.toB[i] !== OPEN || m.taken[j]) return;
      const isTitle = i < t.topA && j < t.topB;
      if (isTitle || near(i, j, a.length * b.length) > 0) m.pair(i, j);
    });
  };

  const rowsA = Array.from(m.toB.keys());
  const rowsB = Array.from(m.taken.keys());
  const parts: Gap[] = [
    { a: rowsA.slice(0, t.topA), b: rowsB.slice(0, t.topB) },
    { a: rowsA.slice(t.topA), b: rowsB.slice(t.topB) },
  ];
  const allGaps = (): Gap[] => parts.flatMap((part) => gaps(m, part));
  /** What was found splits up the rest, and in shorter gaps less can be a coincidence. */
  const lookCloser = (gap: Gap): void => {
    for (const inner of gaps(m, gap)) {
      if (!isSmall(inner) || inner.a.length + inner.b.length === gap.a.length + gap.b.length) continue;
      inPlace(inner);
      lookCloser(inner);
    }
  };
  for (const gap of allGaps()) {
    if (isSmall(gap)) inPlace(gap);
    else anywhere(gap, false);
    lookCloser(gap);
  }
  for (const gap of allGaps()) matchSums(gap);
  for (const gap of allGaps()) {
    inLine(gap);
    lookCloser(gap);
  }
  anywhere(m.rest(), true);
}

/** Collects rows with the same number. The first one is at the end of its list, so that pop() takes them in order. */
function byNumber(rows: number[], ids: Int32Array): Map<number, number[]> {
  const out = new Map<number, number[]>();
  for (let n = rows.length - 1; n >= 0; n--) {
    const list = out.get(ids[rows[n]]);
    if (list) list.push(rows[n]);
    else out.set(ids[rows[n]], [rows[n]]);
  }
  return out;
}

/** Matches rows with the same number, such as those with the same label: the first one with the first one, and so on. */
function firstWithFirst({ a, b }: Gap, m: Matches, idsA: Int32Array, idsB: Int32Array): void {
  const waiting = byNumber(b, idsB);
  for (const i of a) {
    const j = idsA[i] === 0 ? undefined : waiting.get(idsA[i])?.pop();
    if (j !== undefined) m.pair(i, j);
  }
}

/**
 * Matches equal rows that stand somewhere else now. In a table that kept its order this needs proof:
 * a common row such as "yes, no" could be any other one, unless a whole group of rows moved with it.
 */
function matchMoved(t: Table, m: Matches, { a, b, size }: RowIds, like: Likeness, keptOrder: boolean): void {
  const rest = m.rest();
  const restA = rest.a.filter((i) => a[i] !== 0);
  const restB = rest.b.filter((j) => b[j] !== 0);
  const waiting = byNumber(restB, b);
  const leftA = new Int32Array(size);
  for (const i of restA) leftA[a[i]]++;

  const to = m.toB.slice();
  const used = m.taken.slice();
  const link = (i: number, j: number): void => {
    to[i] = j;
    used[j] = 1;
  };
  /** Rows next to a moved row have moved along when they are equal, too. */
  const follow = (i: number, j: number, step: 1 | -1): void => {
    for (let x = i + step, y = j + step; a[x] > 0 && a[x] === b[y] && to[x] === OPEN && !used[y]; x += step, y += step) link(x, y);
  };
  const unique = restA.filter((i) => leftA[a[i]] === 1 && waiting.get(a[i])?.length === 1);
  for (const i of unique) link(i, waiting.get(a[i])![0]);
  for (const i of unique) {
    follow(i, to[i], 1);
    follow(i, to[i], -1);
  }
  for (const i of restA) {
    if (to[i] !== OPEN) continue;
    const list = waiting.get(a[i]) ?? [];
    while (list.length > 0 && used[list[list.length - 1]]) list.pop();
    const j = list.pop();
    if (j === undefined) continue;
    link(i, j);
    follow(i, j, 1);
  }

  const moved = restA.filter((i) => to[i] !== OPEN);
  const inA = tally(a, size);
  const inB = tally(b, size);
  const bits = (i: number): number => {
    const copies = inA[a[i]] + inB[a[i]];
    return copies === 2 ? like.evidence(i, to[i]) : Math.log2((t.na + t.nb) / copies);
  };
  const proof = keptOrder ? Math.log2((restA.length * restB.length) / moved.length) + 3 : 0;
  for (let n = 0; n < moved.length; ) {
    const group = [moved[n]];
    while (moved[n + group.length] === moved[n] + group.length && to[moved[n] + group.length] === to[moved[n]] + group.length) group.push(moved[n + group.length]);
    if (group.reduce((sum, i) => sum + bits(i), 0) >= proof) for (const i of group) m.pair(i, to[i]);
    n += group.length;
  }
}

function matchByContent(t: Table, same: number[], columns: number[], like: Likeness): Int32Array {
  const m = new Matches(t);
  const ids = rowIds(t, same);
  const toB = matchInOrder(ids.a, ids.b, ids.size);
  slideDown(ids.a, toB, (later, first, j) => like.evidence(later, j) > like.evidence(first, j));
  const toA = new Int32Array(t.nb).fill(OPEN);
  toB.forEach((j, i) => {
    if (j >= 0) toA[j] = i;
  });
  slideDown(ids.b, toA, (later, first, i) => like.evidence(i, later) > like.evidence(i, first));
  let inOrder = 0;
  toA.forEach((i, j) => {
    if (i < 0) return;
    m.pair(i, j);
    inOrder++;
  });
  matchMoved(t, m, ids, like, inOrder >= Math.min(t.na, t.nb) * 0.5);
  matchEdited(t, columns, m, like, null);
  if (t.na === 1 && t.nb === 1) m.pair(0, 0);
  return m.toB;
}

/** Several rows share a key. Equal ones belong together, then those that have more in common than others. */
function matchGroup({ a, b }: Gap, m: Matches, whole: RowIds, like: Likeness): void {
  const waiting = byNumber(b, whole.b);
  for (const i of a) {
    const j = waiting.get(whole.a[i])?.pop();
    if (j !== undefined) m.pair(i, j);
  }
  const rest = { a: a.filter((i) => m.toB[i] === OPEN), b: b.filter((j) => !m.taken[j]) };
  if (rest.a.length * rest.b.length > FEW) return;
  const pairs = rest.a.flatMap((i) => rest.b.map((j) => ({ i, j, score: like.of(i, j, false, true), proof: like.evidence(i, j) })));
  const least = pairs.reduce((low, { proof }) => Math.min(low, proof), Infinity);
  takeBest(m, pairs.filter(({ proof }) => proof > least + 1e-9));
}

/** The other rows with the same key, such as two subtotals with new sums: first those between the same neighbours, then as they come. */
function matchNamesakes(t: Table, m: Matches, key: RowIds): void {
  for (const gap of gaps(m, { a: [...Array(t.na).keys()], b: [...Array(t.nb).keys()] })) firstWithFirst(gap, m, key.a, key.b);
  firstWithFirst(m.rest(), m, key.a, key.b);
}

/**
 * When someone chose the key, rows with different keys are different rows. An "ID" that was found
 * automatically may have been corrected, so there the rest of a row can speak against it.
 */
function matchByKey(t: Table, key: number[], columns: number[], like: Likeness, isChosen: boolean): Int32Array {
  const m = new Matches(t);
  const ids = rowIds(t, key);
  const { a, b, size } = ids;
  const groups = (ids: Int32Array): { head: Int32Array; next: Int32Array } => {
    const head = new Int32Array(size).fill(-1);
    const next = new Int32Array(ids.length).fill(-1);
    for (let i = ids.length - 1; i >= 0; i--) {
      next[i] = head[ids[i]];
      head[ids[i]] = i;
    }
    return { head, next };
  };
  const inA = groups(a);
  const inB = groups(b);
  const list = ({ head, next }: { head: Int32Array; next: Int32Array }, id: number): number[] => {
    const out: number[] = [];
    for (let i = head[id]; i >= 0; i = next[i]) out.push(i);
    return out;
  };
  let whole: RowIds | null = null;
  for (let id = 1; id < size; id++) {
    const i = inA.head[id];
    const j = inB.head[id];
    if (i < 0 || j < 0) continue;
    if (inA.next[i] < 0 && inB.next[j] < 0) m.pair(i, j);
    else matchGroup({ a: list(inA, id), b: list(inB, id) }, m, (whole ??= rowIds(t, columns)), like);
  }
  if (whole) matchNamesakes(t, m, ids);
  if (isChosen) {
    m.toB.forEach((j, i) => {
      if (j === OPEN && a[i] !== 0 && i >= t.topA) m.toB[i] = LOCKED;
    });
    b.forEach((id, j) => {
      if (id !== 0 && j >= t.topB) m.taken[j] = 1;
    });
  }
  matchEdited(t, columns, m, like, ids);
  return m.toB.map((j) => Math.max(j, OPEN));
}

/** What it takes to explain a row that only one sheet has. */
function costAlone(ids: Int32Array[], row: number, columns: number[]): number {
  let filled = 0;
  for (const k of columns) if (ids[k][row] !== 0) filled++;
  return 1 + filled * 0.5;
}

/** How much would have to be explained: changed cells, plus rows that only one sheet has. */
function cost(t: Table, toB: Int32Array, columns: number[]): number {
  let total = 0;
  const taken = new Uint8Array(t.nb);
  for (let i = 0; i < t.na; i++) {
    const j = toB[i];
    if (j < 0) {
      total += costAlone(t.a, i, columns);
      continue;
    }
    taken[j] = 1;
    for (const k of columns) if (t.a[k][i] !== t.b[k][j]) total++;
  }
  for (let j = 0; j < t.nb; j++) if (!taken[j]) total += costAlone(t.b, j, columns);
  return total;
}

/** For each column: how many cells must differ, however the rows are matched. */
function unavoidable(t: Table, columns: number[]): number[] {
  return columns.map((k) => {
    const size = t.values[k].length;
    const inA = tally(t.a[k], size);
    const inB = tally(t.b[k], size);
    return Math.min(t.na, t.nb) - inA.reduce((sum, n, id) => sum + Math.min(n, inB[id]), 0);
  });
}

/** One way to match all rows, and how much it leaves to explain. */
interface Found extends RowMatch {
  cost: number;
}

/** In wider tables, rows have enough in common even when one column is new in every row. */
const NARROW = 30;

/**
 * Finds which old row became which new row.
 *
 * It tries columns that could be the name of a row, and compares whole rows when that leaves
 * more differences than there must be. Whatever leaves the fewest to explain is right.
 */
export function matchRows(table: Table, wanted: number[] | "content" | null, { content, keys, counters }: Roles): RowMatch {
  if (content.length === 0 || table.na === 0 || table.nb === 0) return { toB: new Int32Array(table.na).fill(OPEN), key: [] };
  const t = forgiving(table);
  const like = new Likeness(t, content);
  if (Array.isArray(wanted)) return { toB: matchByKey(t, wanted, content, like, true), key: wanted };

  const byKey = (key: number[]): Found => {
    const toB = matchByKey(t, key, content, like, false);
    return { toB, key, cost: cost(t, toB, content) };
  };
  const few = Math.min(t.na, t.nb);
  const must = unavoidable(t, content);
  const goodEnough = must.reduce((sum, n) => sum + n, 0) * 1.1 + ((t.na + t.nb) / 2) * content.length * 0.02;

  const byContent = (): Found => {
    let best: Found | null = null;
    const attempt = (same: number[]): void => {
      if (best && best.cost <= goodEnough) return;
      const toB = matchByContent(t, same, content, like);
      const found = { toB, key: [], cost: cost(t, toB, content) };
      if (!best || found.cost < best.cost - 1) best = found;
    };
    // Columns with mostly new values say nothing about which row is which.
    const steady = content.filter((_, n) => must[n] <= few * 0.5);
    if (steady.length > 0 && steady.length < content.length) attempt(steady);
    attempt(content);
    // Sorted differently, and one column is new in every row: then no two rows are equal, but they are without that column.
    const matched = best!.toB.reduce((n, j) => (j >= 0 ? n + 1 : n), 0);
    if (matched < few * 0.5 && content.length > 2 && content.length <= NARROW) {
      const without = content.map((k) => content.filter((other) => other !== k)).map((same) => ({ same, shared: fit(t, same).shared }));
      const [first] = without.sort((x, y) => y.shared - x.shared);
      if (first.shared >= 0.5) attempt(first.same);
    }
    return best!;
  };

  // An ID stays with its row, unless all rows were numbered again. Then the difference is large.
  const hasIds = (key: number[]): boolean => key.some((k) => namesRows(t.names[k]));
  const candidates = wanted === null ? keyCandidates(t, keys) : [];
  let best: Found | null = null;
  for (const key of [...candidates.filter(hasIds), ...candidates.filter((key) => !hasIds(key))]) {
    const found = byKey(key);
    if (!best || found.cost < best.cost * (hasIds(best.key) && !hasIds(key) ? 0.5 : 0.95) - 1) best = found;
  }
  if (!best || best.cost > goodEnough) {
    const found = byContent();
    // Rows with a name are easier to follow, so whole rows have to do clearly better.
    if (!best || found.cost <= best.cost * (hasIds(best.key) ? 0.5 : 0.8) - 1) best = found;
  }
  for (const k of wanted === null ? counters : []) {
    const found = byKey([k]);
    const isBetterName: boolean = hasIds([k]) && !hasIds(best.key);
    if (found.cost < best.cost * 0.95 - 1 || (found.cost <= best.cost && isBetterName)) best = found;
  }
  return { toB: best.toB, key: best.key };
}
