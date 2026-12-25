import { asNumber, rowIds, tally } from "./table.ts";
import type { Table } from "./table.ts";
import { tidyDate } from "./value.ts";
import type { Value } from "./types.ts";

const ID_WORDS =
  /(^|[^\p{L}])(id|sku|code|key|no|nr|num|number|ref|reference|isbn|ean|upc|gtin|uuid|guid|e-?mail|user ?name|login|account|iban|invoice|order|ticket|serial|asin|nummer|codigo|código)([^\p{L}]|$)|^#$|编号|番号|номер/iu;

/** True for "Order ID" and "orderId", but not for "Paid". */
const isIdName = (name: string): boolean => ID_WORDS.test(name) || /[a-z]I[dD]$/.test(name);

/** Names of columns that number the lines of a list. */
const LINE_WORDS = /^\W*(no|nr|num|number|line|row|pos|position|#|lfd\.? ?nr)\W*$/iu;

/** The first number when a column just counts its rows (1, 2, 3 …), otherwise null. */
function countsFrom(ids: Int32Array, values: Value[]): number | null {
  let first: number | null = null;
  let seen = 0;
  for (const id of ids) {
    if (id === 0) continue;
    const n = asNumber(values[id]);
    if (n === null || !Number.isInteger(n)) return null;
    first ??= n;
    if (n !== first + seen) return null;
    seen++;
  }
  return seen >= 3 && seen >= ids.length * 0.8 ? first : null;
}

/** Columns that number the rows in both sheets. They say where a row is, not what it is. */
export function counterColumns(t: Table): Set<number> {
  const out = new Set<number>();
  for (let k = 0; k < t.a.length; k++) {
    const first = countsFrom(t.a[k], t.values[k]);
    if (first !== null && first === countsFrom(t.b[k], t.values[k])) out.add(k);
  }
  return out;
}

/** True for names such as "Order ID", but not for "No.", which only numbers the lines. */
export function namesRows(name: string): boolean {
  return isIdName(name) && !LINE_WORDS.test(name);
}

/** How well some columns tell the rows apart. */
interface Fit {
  /** The share of rows with a value of their own, in the sheet where it is lower. */
  unique: number;
  /** The share of rows that these columns would match one to one. */
  shared: number;
}

export function fit(t: Table, key: number[]): Fit {
  const ids = rowIds(t, key);
  const a = ids.a.subarray(t.topA);
  const b = ids.b.subarray(t.topB);
  const inA = tally(a, ids.size);
  const inB = tally(b, ids.size);
  let distinctA = 0;
  let distinctB = 0;
  let shared = 0;
  for (let id = 1; id < ids.size; id++) {
    if (inA[id] > 0) distinctA++;
    if (inB[id] > 0) distinctB++;
    if (inA[id] === 1 && inB[id] === 1) shared++;
  }
  if (a.length === 0 || b.length === 0) return { unique: 0, shared: 0 };
  // One row may lack a name of its own: a total at the bottom often has none, and one name may occur twice.
  const unique = Math.min(distinctA / Math.max(1, a.length - 1), distinctB / Math.max(1, b.length - 1), 1);
  return { unique, shared: shared / Math.min(a.length, b.length) };
}

/** Numbers or dates that go up (or down) from row to row, such as 17, 18, 21. With only a few rows that proves nothing. */
function isSorted(ids: Int32Array, values: Value[]): boolean {
  let last: number | string | null = null;
  let up = 0;
  let n = 0;
  for (const id of ids) {
    const v = values[id];
    const next = asNumber(v) ?? (typeof v === "string" ? tidyDate(v) : null);
    if (next === null) continue;
    if (last !== null && typeof last === typeof next) up += next > last ? 1 : -1;
    n++;
    last = next;
  }
  return n >= 5 && n >= ids.length * 0.9 && Math.abs(up) >= (n - 1) * 0.8;
}

const isYear = (n: number): boolean => Number.isInteger(n) && n >= 1900 && n <= 2100;

/**
 * True when people would call a row by its value in this column. Amounts, prices and long texts
 * can be unique too, but nobody would. Dates and numbers are good names in a list sorted by them.
 */
function canName(t: Table, k: number): boolean {
  if (isIdName(t.names[k])) return true;
  const values = t.values[k];
  const a = t.a[k].subarray(t.topA);
  if (isSorted(a, values) || isSorted(t.b[k].subarray(t.topB), values)) return true;
  const sample = [...new Set(a.subarray(0, 200))].filter((id) => id > 0).map((id) => values[id]);
  const numbers = sample.map(asNumber).filter((n) => n !== null);
  // Numbers such as 104233 and 117301 are long and have the same number of digits. Amounts do not.
  const areCodes = numbers.every((n) => Number.isInteger(n) && n >= 100_000 && String(n).length === String(numbers[0]).length);
  const areYears = numbers.every(isYear);
  const unlikely = sample.filter((v) => (asNumber(v) !== null ? !areCodes && !areYears : typeof v === "string" && (v.length > 60 || tidyDate(v) !== null)));
  return unlikely.length <= sample.length * 0.5;
}

/**
 * The column that comes closest to naming the rows, or -1. Some of its names may repeat,
 * such as "Subtotal", so it cannot be a key. But at the same place, the same name means the same row.
 */
export function labelColumn(t: Table, columns: number[]): number {
  let label = -1;
  let most = 0;
  for (const k of columns) {
    if (!canName(t, k)) continue;
    const { unique } = fit(t, [k]);
    if (unique >= 0.5 && unique > most) [label, most] = [k, unique];
  }
  return label;
}

/** Keys that give nearly every row a name of its own, the best ones first: single columns, or two together when no single one will do. */
export function keyCandidates(t: Table, columns: number[]): number[][] {
  const best = (keys: number[][]): number[][] =>
    keys
      .map((key) => ({ key, ...fit(t, key) }))
      .filter(({ unique, shared }) => unique >= 0.97 && shared >= 0.4)
      .map(({ key, shared }) => ({ key, score: shared + (key.some((k) => isIdName(t.names[k])) ? 0.15 : 0) - key.reduce((sum, k) => sum + Math.min(k, 10), 0) * 0.01 }))
      .sort((x, y) => y.score - x.score)
      .slice(0, 3)
      .map(({ key }) => key);

  const names = columns.filter((k) => canName(t, k));
  const singles = best(names.map((k) => [k]));
  if (singles.length > 0) return singles;
  const parts = names
    .filter((k) => t.values[k].length > 2)
    .sort((x, y) => t.values[y].length - t.values[x].length)
    .slice(0, 6)
    .sort((x, y) => x - y);
  // The second column has to help. One with new values in many rows would only tear those rows apart.
  const alone = new Map(parts.map((k) => [k, fit(t, [k]).shared]));
  const helps = (pair: number[]): boolean => pair.every((k) => fit(t, pair).shared > alone.get(k)!);
  return best(parts.flatMap((x, n) => parts.slice(n + 1).map((y) => [x, y])).filter(helps));
}
