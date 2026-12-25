import { asNumber, tally } from "./table.ts";
import type { Table } from "./table.ts";
import { readDate } from "./value.ts";
import type { Value } from "./types.ts";

/** How alike two texts are, from 0 to 1, by the pairs of letters they share. */
function textLikeness(x: string, y: string): number {
  if (x === y) return 1;
  const pairs = new Map<string, number>();
  for (let i = 0; i < x.length - 1; i++) {
    const p = x.slice(i, i + 2);
    pairs.set(p, (pairs.get(p) ?? 0) + 1);
  }
  let shared = 0;
  for (let i = 0; i < y.length - 1; i++) {
    const p = y.slice(i, i + 2);
    const left = pairs.get(p) ?? 0;
    if (left > 0) {
      shared++;
      pairs.set(p, left - 1);
    }
  }
  return (2 * shared) / (x.length + y.length - 2);
}

const digits = (s: string): string => s.replace(/\D+/g, " ");

/** The words of a value that may be misspelt or reworded. "" for numbers, dates and codes, which are right or wrong. */
function wordsOf(v: Value): string {
  if (typeof v !== "string") return "";
  const s = v.slice(0, 200).trim().toLowerCase();
  const letters = s.replace(/[^\p{L}]/gu, "").length;
  return letters < 4 || letters < s.length * 0.5 || readDate(s, "day") ? "" : s;
}

/** Comparing texts letter by letter is slow, so there is a limit for each table. */
const TEXTS = 300_000;

/**
 * Works out how alike two rows are. A value counts by how much it tells:
 * a name that only one row has says a lot, a "yes" that every second row has says little.
 */
export class Likeness {
  private readonly t: Table;
  private readonly columns: number[];
  /** For each column and value: the share of rows that have it. */
  private readonly shares: Float64Array[];
  private readonly weights: Float64Array[];
  private readonly words: (string | undefined)[][];
  private texts = TEXTS;

  constructor(t: Table, columns: number[]) {
    this.t = t;
    this.columns = columns;
    this.words = columns.map(() => []);
    this.shares = columns.map((k) => {
      const inA = tally(t.a[k], t.values[k].length);
      const inB = tally(t.b[k], t.values[k].length);
      return Float64Array.from(inA, (n, id) => {
        const m = inB[id];
        return n > 0 && m > 0 ? (n + m) / (t.na + t.nb) : n / t.na + m / t.nb;
      });
    });
    this.weights = this.shares.map((shares) => shares.map((share, id) => (id === 0 || share === 0 ? 0 : Math.log2(1 + 1 / share))));
  }

  /**
   * From 0 (nothing in common) to 1 (equal). With `texts`, almost equal texts count too.
   * With `near`, the plain number of equal cells counts as well: at the same place, one edited cell
   * between two ordinary values is still an edit.
   */
  of(i: number, j: number, texts: boolean, near = false): number {
    let same = 0;
    let all = 0;
    let equal = 0;
    let filled = 0;
    for (let c = 0; c < this.columns.length; c++) {
      const k = this.columns[c];
      const x = this.t.a[k][i];
      const y = this.t.b[k][j];
      if (x === 0 && y === 0) continue;
      filled++;
      const w = Math.max(this.weights[c][x], this.weights[c][y]);
      if (x === y) {
        same += w;
        equal++;
      } else if (x !== 0 && y !== 0) {
        if (texts) same += w * 0.8 * this.wording(c, x, y);
      }
      all += x === 0 || y === 0 ? w * 0.5 : w;
    }
    if (all === 0) return 0;
    return near ? Math.max(same / all, (same / all + equal / filled) / 2) : same / all;
  }

  /** How much two rows have in common, no matter what else they hold. */
  common(i: number, j: number, texts: boolean): number {
    let sum = 0;
    this.columns.forEach((k, c) => {
      const x = this.t.a[k][i];
      const y = this.t.b[k][j];
      if (x === 0 || y === 0) return;
      const w = Math.max(this.weights[c][x], this.weights[c][y]);
      if (x === y) sum += w;
      else if (texts) sum += w * 0.8 * this.wording(c, x, y);
    });
    return sum;
  }

  /** How surprising it would be if the equal cells of two rows were a coincidence, in bits. */
  evidence(i: number, j: number): number {
    let bits = 0;
    this.columns.forEach((k, c) => {
      const id = this.t.a[k][i];
      if (id !== 0 && id === this.t.b[k][j]) bits -= Math.log2(this.shares[c][id]);
    });
    return bits;
  }

  weight(c: number, id: number): number {
    return this.weights[c][id];
  }

  private wording(c: number, x: number, y: number): number {
    const words = this.words[c];
    const values = this.t.values[this.columns[c]];
    const p = (words[x] ??= wordsOf(values[x]));
    const q = (words[y] ??= wordsOf(values[y]));
    if (!p || !q || this.texts <= 0 || digits(p) !== digits(q)) return 0;
    this.texts--;
    const alike = textLikeness(p, q);
    return alike >= 0.5 ? alike : 0;
  }
}

/** True when a row holds nothing but numbers, so that only its place can tell which one it is. */
export function isNameless(ids: Int32Array[], values: Value[][], columns: number[], row: number): boolean {
  return columns.every((k) => {
    const v = values[k][ids[k][row]];
    return typeof v !== "string" || asNumber(v) !== null;
  });
}
