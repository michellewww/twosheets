import { simpleName } from "./headers.ts";
import { Interner } from "./interner.ts";
import { between } from "./order.ts";
import { readDate, tidyDate, writtenAmount } from "./value.ts";
import type { Sheet, Value } from "./types.ts";

export interface ColumnPair {
  a: number;
  b: number;
  /** True when only similar values or the same place speak for this pair. Once the rows are matched, it has to prove right. */
  guess?: boolean;
}

/** Columns that hold anything at all, even if it is only a formula without a result. */
export function usedColumns(sheet: Sheet): number[] {
  const used = new Uint8Array(sheet.width);
  sheet.rows.forEach((row, r) => {
    for (let c = 0; c < row.length; c++) if (row[c] !== null) used[c] = 1;
    sheet.formulas?.[r]?.forEach((formula, c) => {
      if (formula) used[c] = 1;
    });
  });
  return Array.from(used.keys()).filter((c) => used[c]);
}

/** A sheet and the row that holds its column names, or -1. */
export interface NamedSheet {
  sheet: Sheet;
  header: number;
  /** One name for each column. "" when it has none. */
  names: string[];
}

function repeatedNames(names: string[]): Set<string> {
  const seen = new Set<string>();
  const repeated = new Set<string>();
  for (const name of names) {
    if (name !== "" && seen.has(name)) repeated.add(name);
    seen.add(name);
  }
  return repeated;
}

/**
 * Reads the column names. Often there are group labels above them, such as "2025" and "2026" over
 * "Plan, Actual, Plan, Actual". There the label becomes a part of the name: "2025 Plan".
 */
export function nameColumns(sheet: Sheet, header: number): NamedSheet {
  const texts = (row: Value[] = []): string[] => Array.from({ length: sheet.width }, (_, c) => String(row[c] ?? "").replace(/\s+/g, " ").trim());
  const names = texts(sheet.rows[header]);
  let full = names;
  let repeated = repeatedNames(names);
  for (let r = header - 1; r >= 0 && repeated.size > 0 && sheet.rowNumbers[r + 1] - sheet.rowNumbers[r] === 1; r--) {
    const labels = texts(sheet.rows[r]);
    if (labels.filter(Boolean).length < 2) break;
    let label = "";
    full = full.map((name, c) => {
      label = labels[c] || label;
      return name === "" ? labels[c] : repeated.has(name) ? `${label} ${name}`.trim() : name;
    });
    repeated = repeatedNames(full);
  }
  return { sheet, header, names: repeated.size === 0 ? full : names };
}

/** True for the same text, and for the same date written in two ways, such as "2026-01-01" and "Jan-26". */
export function isSameName(x: string, y: string): boolean {
  if (x === y) return true;
  // The date may be a group label, as in "2026-01-01 Plan" and "Jan-26 Plan".
  const p = x.split(" ");
  const q = y.split(" ");
  while (p.length > 1 && q.length > 1 && p.at(-1) === q.at(-1)) {
    p.pop();
    q.pop();
  }
  const [old, now] = [p.join(" "), q.join(" ")];
  const date = tidyDate(old) ?? tidyDate(now);
  if (!date) return false;
  return (["day", "month"] as const).some((order) => {
    const other = readDate(tidyDate(old) ? now : old, order);
    return other !== null && date.startsWith(other.text, other.from);
  });
}

/** A column stays the same one when its texts gain or lose spaces. */
export const withoutSpaces = (v: Value): Value => (typeof v === "string" ? v.trim() : v);

/** A value without its "$" or "%", so that columns of a workbook and a CSV file look alike. */
export function roughValue(v: Value): Value {
  return typeof v === "string" ? (writtenAmount(v)?.value ?? v.trim()) : v;
}

interface Bag {
  counts: Map<number, number>;
  size: number;
}

function overlap(x: Bag, y: Bag): number {
  const [small, large] = x.counts.size <= y.counts.size ? [x, y] : [y, x];
  let shared = 0;
  for (const [id, n] of small.counts) shared += Math.min(n, large.counts.get(id) ?? 0);
  return shared / Math.max(1, x.size, y.size);
}

const inOrder = (a: number[], b: number[]): ColumnPair[] => a.slice(0, b.length).map((c, k) => ({ a: c, b: b[k] }));

/** Columns without a partner, split up by their matched neighbours. */
export function columnGaps(pairs: ColumnPair[], restA: number[], restB: number[]): { a: number[]; b: number[] }[] {
  const sorted = [...pairs].sort((p, q) => p.a - q.a);
  return between(sorted.map((p) => p.a), sorted.map((p) => p.b), restA, restB);
}

/** Pairs up columns by their place, when the same number of them stands between two matched neighbours. */
export function samePlace(pairs: ColumnPair[], restA: number[], restB: number[]): ColumnPair[] {
  return columnGaps(pairs, restA, restB).flatMap(({ a, b }) => (a.length === b.length || pairs.length === 0 ? inOrder(a, b) : []));
}

/** Decides which column of the old sheet belongs to which column of the new one. */
export function alignColumns(a: NamedSheet, b: NamedSheet, read: (v: Value) => Value): ColumnPair[] {
  let restA = usedColumns(a.sheet);
  let restB = usedColumns(b.sheet);
  const pairs: ColumnPair[] = [];
  const settle = (found: ColumnPair[]): void => {
    pairs.push(...found);
    const doneA = new Set(found.map((p) => p.a));
    const doneB = new Set(found.map((p) => p.b));
    restA = restA.filter((c) => !doneA.has(c));
    restB = restB.filter((c) => !doneB.has(c));
  };

  /** Pairs up columns that share at least a part of their values, the most similar ones first. */
  const byContent = (ca: number[], cb: number[], least: number): ColumnPair[] => {
    if (ca.length === 0 || cb.length === 0) return [];
    const ids = new Interner();
    // Long and very wide sheets are thinned out, in the same way on both sides.
    const most = Math.min(5000, Math.max(20, 20_000_000 / (ca.length * cb.length)));
    const thin = Math.ceil(Math.max(a.sheet.rows.length, b.sheet.rows.length) / most);
    const reach = Math.max(50, 1_000_000 / ca.length);
    const bags = ({ sheet, header }: NamedSheet, columns: number[]): Bag[] => {
      const out = columns.map((): Bag => ({ counts: new Map(), size: 0 }));
      sheet.rows.forEach((row, r) => {
        if (r === header) return;
        columns.forEach((c, k) => {
          const id = ids.id(read(row[c] ?? null));
          if (id === 0 || (thin > 1 && (Math.imul(id, 0x9e3779b1) >>> 0) % thin !== 0)) return;
          out[k].counts.set(id, (out[k].counts.get(id) ?? 0) + 1);
          out[k].size++;
        });
      });
      return out;
    };
    const x = bags(a, ca);
    const y = bags(b, cb);
    const found: { a: number; b: number; score: number }[] = [];
    x.forEach((p, i) => {
      y.forEach((q, j) => {
        if (Math.abs(i - j) > reach) return;
        const score = overlap(p, q);
        // A column that says "yes" everywhere proves little, unless it stands in the same place.
        const telling = Math.min(p.counts.size, q.counts.size) >= 3 || ca[i] === cb[j];
        if (score >= least && telling) found.push({ a: ca[i], b: cb[j], score: score - Math.abs(ca[i] - cb[j]) * 1e-6 });
      });
    });
    found.sort((p, q) => q.score - p.score);
    const doneA = new Set<number>();
    const doneB = new Set<number>();
    const out: ColumnPair[] = [];
    for (const { a: ca, b: cb } of found) {
      if (doneA.has(ca) || doneB.has(cb)) continue;
      doneA.add(ca);
      doneB.add(cb);
      out.push({ a: ca, b: cb });
    }
    return out;
  };
  if (a.header >= 0) {
    const byName = (simplify: (name: string) => string): void => {
      const groups = new Map<string, { a: number[]; b: number[] }>();
      const collect = (side: "a" | "b", names: string[], columns: number[]): void => {
        for (const c of columns) {
          const name = simplify(names[c]);
          if (!name) continue;
          const group = groups.get(name) ?? { a: [], b: [] };
          group[side].push(c);
          groups.set(name, group);
        }
      };
      collect("a", a.names, restA);
      collect("b", b.names, restB);
      const found = [...groups.values()].flatMap(({ a: ca, b: cb }) => {
        if (ca.length === 0 || cb.length === 0) return [];
        // When several columns share a name, their values tell them apart. If not, their order does.
        const alike = ca.length + cb.length > 2 ? byContent(ca, cb, 0.5) : [];
        const doneA = new Set(alike.map((p) => p.a));
        const doneB = new Set(alike.map((p) => p.b));
        return [...alike, ...inOrder(ca.filter((c) => !doneA.has(c)), cb.filter((c) => !doneB.has(c)))];
      });
      settle(found);
    };
    byName((s) => s);
    byName(simpleName);
    // Dates may be written in another way: a workbook has "2026-01-01" where a CSV file says "Jan-26".
    const datesA = restA.filter((c) => /\d/.test(a.names[c]));
    const datesB = restB.filter((c) => /\d/.test(b.names[c]));
    if (datesA.length * datesB.length <= 250_000) {
      const found: ColumnPair[] = [];
      for (const c of datesA) {
        const same = datesB.findIndex((d) => isSameName(a.names[c], b.names[d]));
        if (same >= 0) found.push({ a: c, b: datesB.splice(same, 1)[0] });
      }
      settle(found);
    }
    settle(byContent(restA, restB, 0.5).map((p) => ({ ...p, guess: true })));
    // Columns without a name: pair them up when both sheets have the same number of them.
    const namelessA = restA.filter((c) => !a.names[c]);
    const namelessB = restB.filter((c) => !b.names[c]);
    if (namelessA.length === namelessB.length) settle(inOrder(namelessA, namelessB));
    return pairs;
  }

  // Without names, go by content first. What is left goes by position, but the rows may prove that wrong later.
  settle(byContent(restA, restB, 0.15));
  settle(samePlace(pairs, restA, restB));
  return pairs.map((p) => ({ ...p, guess: true }));
}
