import { roughValue } from "./columns.ts";
import { simpleName } from "./headers.ts";
import { Interner } from "./interner.ts";
import type { Sheet, Workbook } from "./types.ts";

export interface SheetPairs {
  /** For each new sheet that has a partner: the old one. */
  toA: Map<number, number>;
  /** False when a CSV file was compared with one sheet of a workbook. The other sheets are no news then. */
  complete: boolean;
  notes: string[];
}

/** The first different values of a sheet, up to a limit. */
function sample(sheet: Sheet, ids: Interner, most: number): Set<number> {
  const out = new Set<number>();
  for (const row of sheet.rows.slice(0, 400)) {
    for (const v of row.slice(0, 200)) if (v !== null) out.add(ids.id(roughValue(v)));
    if (out.size >= most) break;
  }
  return out;
}

/** Enough values to recognise a sheet. */
const MANY = 20_000;

/** The share of values that two sheets have in common. */
function likeness(x: Set<number>, y: Set<number>): number {
  let shared = 0;
  for (const id of x) if (y.has(id)) shared++;
  return (2 * shared) / Math.max(1, x.size + y.size);
}

/** A CSV file holds one table, so this looks for the sheet it came from. */
function pairWithText(a: Workbook, b: Workbook): SheetPairs {
  const book = a.type === "csv" ? b : a;
  const text = a.type === "csv" ? a.sheets[0] : b.sheets[0];
  const ids = new Interner();
  const values = sample(text, ids, MANY);
  const scores = book.sheets.map((s) => likeness(sample(s, ids, MANY), values));
  const best = scores.indexOf(Math.max(...scores));
  return {
    toA: new Map([a.type === "csv" ? [best, 0] : [0, best]]),
    complete: false,
    notes:
      book.sheets.length > 1
        ? [`“${text.name}” was compared with the sheet “${book.sheets[best].name}”, which is the closest match. ${book.name} has ${book.sheets.length} sheets.`]
        : [],
  };
}

/** Decides which old sheet belongs to which new one: by name, and by content when a sheet was renamed. */
export function pairSheets(a: Workbook, b: Workbook): SheetPairs {
  if ((a.type === "csv") !== (b.type === "csv") && a.sheets.length > 0 && b.sheets.length > 0) return pairWithText(a, b);
  const toA = new Map<number, number>();
  const used = new Set<number>();
  const link = (i: number, j: number): void => {
    toA.set(j, i);
    used.add(i);
  };
  for (const simplify of [(s: string) => s, simpleName]) {
    const names = a.sheets.map((s) => simplify(s.name));
    b.sheets.forEach((s, j) => {
      const name = simplify(s.name);
      const i = toA.has(j) ? -1 : names.findIndex((x, n) => x === name && !used.has(n));
      if (i >= 0) link(i, j);
    });
  }
  if (a.sheets.length === 1 && b.sheets.length === 1) {
    link(0, 0);
    return { toA, complete: true, notes: [] };
  }
  const ids = new Interner();
  const most = Math.min(MANY, 20_000_000 / Math.max(1, (a.sheets.length - used.size) * (b.sheets.length - toA.size)));
  const rest = (sheets: Sheet[], isDone: (n: number) => boolean): { n: number; values: Set<number> }[] =>
    sheets.flatMap((sheet, n) => (isDone(n) ? [] : [{ n, values: sample(sheet, ids, most) }]));
  const restB = rest(b.sheets, (j) => toA.has(j));
  const found = rest(a.sheets, (i) => used.has(i)).flatMap((x) => restB.map((y) => ({ i: x.n, j: y.n, score: likeness(x.values, y.values) })));
  found.sort((x, y) => y.score - x.score || Math.abs(x.i - x.j) - Math.abs(y.i - y.j));
  for (const { i, j, score } of found) if (score >= 0.5 && !used.has(i) && !toA.has(j)) link(i, j);
  return { toA, complete: true, notes: [] };
}
