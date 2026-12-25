import { plainNumber } from "./value.ts";
import type { Value } from "./types.ts";

/**
 * The columns two sheets share. Each cell is a small number: equal numbers mean equal values
 * within that column, and 0 means empty.
 */
export interface Table {
  na: number;
  nb: number;
  /** Number of rows above the header, such as a title and notes. */
  topA: number;
  topB: number;
  a: Int32Array[];
  b: Int32Array[];
  /** One example value for each number, by column. */
  values: Value[][];
  names: string[];
}

/** One number for each row, equal for equal rows. Rows without any value have 0. */
export interface RowIds {
  a: Int32Array;
  b: Int32Array;
  /** All numbers are smaller than this. */
  size: number;
}

export function asNumber(v: Value): number | null {
  return typeof v === "number" ? v : typeof v === "string" ? plainNumber(v.trim()) : null;
}

/** Looks at several columns as if they were one. */
export function rowIds(t: Table, columns: number[]): RowIds {
  if (columns.length === 1) {
    const k = columns[0];
    return { a: t.a[k], b: t.b[k], size: t.values[k].length };
  }
  const seen = new Map<number, number>();
  let size = 1;
  const side = (ids: Int32Array[], n: number): Int32Array => {
    const h1 = new Int32Array(n).fill(0x2f0b4c47);
    const h2 = new Int32Array(n).fill(0x5bd1e995);
    const filled = new Uint8Array(n);
    for (const k of columns) {
      const column = ids[k];
      for (let i = 0; i < n; i++) {
        let x = Math.imul(column[i] + 1, 0xcc9e2d51);
        x ^= x >>> 15;
        h1[i] = (Math.imul(h1[i] ^ x, 0x01000193) + 0x9e3779b9) | 0;
        h2[i] = Math.imul(((h2[i] << 13) | (h2[i] >>> 19)) ^ x, 0x1b873593);
        if (column[i] !== 0) filled[i] = 1;
      }
    }
    const out = new Int32Array(n);
    for (let i = 0; i < n; i++) {
      if (!filled[i]) continue;
      const hash = (h1[i] >>> 0) * 2097152 + (h2[i] >>> 11);
      let id = seen.get(hash);
      if (id === undefined) {
        id = size++;
        seen.set(hash, id);
      }
      out[i] = id;
    }
    return out;
  };
  const a = side(t.a, t.na);
  const b = side(t.b, t.nb);
  return { a, b, size };
}

/** How often each number occurs. */
export function tally(ids: Int32Array, size: number): Int32Array {
  const counts = new Int32Array(size);
  for (const id of ids) counts[id]++;
  return counts;
}

/** A value without what gets lost or added by accident: spaces, capital letters and zeros in front. */
const bare = (v: Value): string => String(v).replace(/\s+/g, "").toLowerCase().replace(/^0+(?=.)/, "");

/** Longer texts are left as they are, because cleaning them all up would take too long. */
const LONG = 2000;

/**
 * IDs often lose the zeros in front, or gain a space at the end, on their way through another program.
 * For finding rows, a value that only the old sheet has therefore counts as the one like it that only the new sheet has.
 */
export function forgiving(t: Table): Table {
  const a = t.a.map((column, k) => {
    const values = t.values[k];
    const inA = tally(column, values.length);
    const inB = tally(t.b[k], values.length);
    const isShort = (v: Value): boolean => typeof v !== "string" || v.length <= LONG;
    const alone = values.map((_, id) => id).filter((id) => id > 0 && (inA[id] === 0 || inB[id] === 0) && isShort(values[id]));
    if (!alone.some((id) => typeof values[id] === "string")) return column;
    const onlyB = new Map<string, number>();
    for (const id of alone) {
      if (inA[id] > 0) continue;
      const text = bare(values[id]);
      onlyB.set(text, onlyB.has(text) ? 0 : id);
    }
    const instead = new Map<number, number>();
    for (const id of alone) {
      if (inB[id] > 0) continue;
      const text = bare(values[id]);
      const other = onlyB.get(text);
      if (other) instead.set(id, other);
      onlyB.delete(text);
    }
    return instead.size > 0 ? column.map((id) => instead.get(id) ?? id) : column;
  });
  return { ...t, a };
}
