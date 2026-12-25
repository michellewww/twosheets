import { alignColumns, columnGaps, isSameName, nameColumns, roughValue, samePlace, usedColumns, withoutSpaces } from "./columns.ts";
import type { ColumnPair } from "./columns.ts";
import { explainFormulas } from "./explain.ts";
import { listNames, quote } from "./facts.ts";
import { columnLetters } from "./format.ts";
import { columnIndex } from "./formulas.ts";
import { harmonise } from "./harmonise.ts";
import type { Reader, Reading, Side } from "./harmonise.ts";
import { findHeaders, simpleName } from "./headers.ts";
import { Interner } from "./interner.ts";
import { counterColumns } from "./keys.ts";
import { mergeOrder, stable } from "./order.ts";
import { findPatterns } from "./patterns.ts";
import { matchRows } from "./rows.ts";
import type { RowMatch } from "./rows.ts";
import { pairSheets } from "./sheets.ts";
import type { Table } from "./table.ts";
import { tidyNumber, writtenAmount } from "./value.ts";
import type { DecimalMark } from "./value.ts";
import type { CellDiff, CellKind, ColumnDiff, Counts, Options, RowDiff, Sheet, SheetDiff, SheetOptions, Value, Workbook, WorkbookDiff } from "./types.ts";

const NO_CELLS: CellDiff[] = [];

function noCounts(): Counts {
  return {
    cells: 0,
    formulas: 0,
    overwritten: 0,
    results: 0,
    written: 0,
    rowsAdded: 0,
    rowsRemoved: 0,
    rowsMoved: 0,
    rowsChanged: 0,
    rowsSame: 0,
    columnsAdded: 0,
    columnsRemoved: 0,
    columnsRenamed: 0,
    columnsMoved: 0,
  };
}

/** Counts the cells that differ when both sheets are compared position by position, as many tools do. */
function countByPosition(a: Sheet, b: Sheet): number {
  const same = (x: Value, y: Value): boolean => {
    if (x === y) return true;
    if (typeof x === "number" && typeof y === "number") return tidyNumber(x) === tidyNumber(y);
    return x !== null && y !== null && String(x) === String(y);
  };
  let total = 0;
  let i = 0;
  let j = 0;
  while (i < a.rows.length || j < b.rows.length) {
    const ra = i < a.rows.length ? a.rowNumbers[i] : Infinity;
    const rb = j < b.rows.length ? b.rowNumbers[j] : Infinity;
    const x: Value[] = ra <= rb ? a.rows[i++] : [];
    const y: Value[] = rb <= ra ? b.rows[j++] : [];
    for (let c = 0; c < Math.max(x.length, y.length); c++) if (!same(x[c] ?? null, y[c] ?? null)) total++;
  }
  return total;
}

/** Tells whether each file has real numbers and dates (a workbook) or only text (a CSV file). */
interface Typed {
  a: boolean;
  b: boolean;
}

function settingsFor(options: Options, a: Sheet, b: Sheet): SheetOptions {
  const own = Object.entries(options.sheets ?? {}).find(([name]) => [a.name, b.name].some((s) => simpleName(s) === simpleName(name)))?.[1];
  return { key: own?.key ?? options.key, ignoreColumns: own?.ignoreColumns ?? options.ignoreColumns };
}

/** Column names in the settings for these sheets. A letter such as "C" may stand for a column without a name. */
function namedColumns(options: Options, a: Sheet, b: Sheet): string[] {
  const { key, ignoreColumns = [] } = settingsFor(options, a, b);
  const isLetter = (name: string): boolean => /^[a-z]{1,3}$/i.test(name.trim()) && columnIndex(name.trim()) < Math.max(a.width, b.width);
  return [...(Array.isArray(key) ? key : []), ...ignoreColumns].filter((name) => name.trim() !== "" && !isLetter(name));
}

/** Two sheets that belong together, and what is known about them so far. */
class SheetPair {
  readonly a: Sheet;
  readonly b: Sheet;
  readonly headerA: number;
  readonly headerB: number;
  readonly namesA: string[];
  readonly namesB: string[];
  /** All rows but the header, as indexes in the sheet's rows. */
  readonly rowsA: number[];
  readonly rowsB: number[];
  /** All columns that hold anything. */
  readonly columnsA: number[];
  readonly columnsB: number[];
  readonly pairs: ColumnPair[] = [];
  /** For each pair of columns: how to read it. */
  readonly readings: Reading[] = [];
  readonly table: Table;
  private readonly options: Options;
  private readonly typed: Typed;

  constructor(a: Sheet, b: Sheet, options: Options, typed: Typed) {
    this.a = a;
    this.b = b;
    this.options = options;
    this.typed = typed;
    [this.headerA, this.headerB] = findHeaders(a, b, namedColumns(options, a, b));
    this.rowsA = [...a.rows.keys()].filter((r) => r !== this.headerA);
    this.rowsB = [...b.rows.keys()].filter((r) => r !== this.headerB);
    this.columnsA = usedColumns(a);
    this.columnsB = usedColumns(b);
    this.table = {
      na: this.rowsA.length,
      nb: this.rowsB.length,
      topA: Math.max(0, this.headerA),
      topB: Math.max(0, this.headerB),
      a: [],
      b: [],
      values: [],
      names: [],
    };
    const x = nameColumns(a, this.headerA);
    const y = nameColumns(b, this.headerB);
    this.namesA = x.names;
    this.namesB = y.names;
    const pairs = alignColumns(x, y, this.isMixed ? roughValue : withoutSpaces);
    for (const p of pairs.sort((x, y) => x.b - y.b)) this.add(p);
  }

  /** True when a workbook is compared with a CSV file, which only holds what was on screen. */
  get isMixed(): boolean {
    return this.typed.a !== this.typed.b;
  }

  add(p: ColumnPair): void {
    const side = (sheet: Sheet, rows: number[], column: number, typed: boolean): Side => ({
      values: rows.map((r) => sheet.rows[r][column] ?? null),
      format: (n) => sheet.formats?.[rows[n]]?.[column],
      typed,
    });
    const x = side(this.a, this.rowsA, p.a, this.typed.a);
    const y = side(this.b, this.rowsB, p.b, this.typed.b);
    const reading = harmonise(x, y);
    const ids = new Interner(this.options);
    const number = ({ values, format }: Side, read?: Reader): Int32Array => Int32Array.from(values, (v, n) => ids.id(read ? read(v, format(n)) : v));
    this.pairs.push(p);
    this.readings.push(reading);
    this.table.a.push(number(x, reading.a));
    this.table.b.push(number(y, reading.b));
    this.table.values.push(ids.values);
    this.table.names.push(this.namesB[p.b] || this.namesA[p.a]);
  }

  remove(k: number): void {
    for (const list of [this.pairs, this.readings, this.table.a, this.table.b, this.table.values, this.table.names]) list.splice(k, 1);
  }

  /** Finds shared columns by name, or by letter when the sheet has no names. */
  find(name: string): number[] {
    const wanted = simpleName(name);
    if (wanted === "") return [];
    const all = [...this.pairs.keys()];
    const names = all.map((k) => [this.namesA[this.pairs[k].a], this.namesB[this.pairs[k].b]]);
    const exact = all.filter((k) => names[k].includes(name));
    if (exact.length > 0) return exact;
    const loose = all.filter((k) => names[k].some((s) => simpleName(s) === wanted));
    return loose.length > 0 ? loose : all.filter((k) => columnLetters(this.pairs[k].b) === name.trim().toUpperCase());
  }

  /** True when most cells of a column are calculated in both sheets. Then it only follows from the others. */
  isCalculated(k: number): boolean {
    const mostly = (sheet: Sheet, rows: number[], column: number): boolean =>
      sheet.formulas !== undefined && rows.reduce((n, r) => (sheet.formulas?.[r]?.[column] ? n + 1 : n), 0) >= Math.max(1, rows.length * 0.5);
    return mostly(this.a, this.rowsA, this.pairs[k].a) && mostly(this.b, this.rowsB, this.pairs[k].b);
  }
}

/**
 * How well two columns agree in rows that belong together. The score goes from 0 (no better than by chance) to 1.
 * The proof says in bits how surprising that is: "yes" in the same three rows says little, in the same thirty rows a lot.
 */
function agreement(x: number[], y: number[]): { score: number; proof: number } {
  const inX = new Map<number, number>();
  const inY = new Map<number, number>();
  const both = new Map<number, number>();
  let rows = 0;
  let equal = 0;
  x.forEach((id, n) => {
    if (id === 0 && y[n] === 0) return;
    rows++;
    if (id === y[n]) {
      equal++;
      both.set(id, (both.get(id) ?? 0) + 1);
    }
    inX.set(id, (inX.get(id) ?? 0) + 1);
    inY.set(y[n], (inY.get(y[n]) ?? 0) + 1);
  });
  if (x.length === 0) return { score: 0, proof: 0 };
  if (equal === rows) return { score: 1, proof: surprise(both, inX, rows) };
  let chance = 0;
  for (const [id, n] of inX) chance += (n * (inY.get(id) ?? 0)) / rows;
  return { score: (equal - chance) / (rows - chance), proof: surprise(both, inX, rows) - 3 * (rows - equal) };
}

function surprise(equal: Map<number, number>, all: Map<number, number>, rows: number): number {
  let bits = 0;
  for (const [id, n] of equal) bits += n * Math.log2(rows / (all.get(id) ?? rows));
  return bits;
}

/**
 * Decides about columns that names alone cannot match, now that it is known which rows belong together:
 * a column with the same values in the same rows was renamed. Returns true when it changed any pair.
 */
function settleRest(s: SheetPair, match: RowMatch): boolean {
  const matched: [number, number][] = [];
  match.toB.forEach((j, i) => {
    if (j >= 0) matched.push([i, j]);
  });
  const sure = s.pairs.filter((p, k) => !p.guess || agreement(matched.map(([i]) => s.table.a[k][i]), matched.map(([, j]) => s.table.b[k][j])).score >= 0.5);
  const doneA = new Set(sure.map((p) => p.a));
  const doneB = new Set(sure.map((p) => p.b));
  const rest = (): [number[], number[]] => [s.columnsA.filter((c) => !doneA.has(c)), s.columnsB.filter((c) => !doneB.has(c))];
  const settle = (p: ColumnPair): void => {
    if (doneA.has(p.a) || doneB.has(p.b)) return;
    doneA.add(p.a);
    doneB.add(p.b);
    sure.push(p);
  };

  const [restA, restB] = rest();
  const pairs = restA.length * restB.length;
  if (pairs > 0 && pairs <= 250_000) {
    const step = Math.ceil(matched.length / Math.min(2000, 20_000_000 / pairs));
    const some = matched.filter((_, n) => n % step === 0);
    const ids = new Interner();
    const read = (sheet: Sheet, r: number, c: number): number => ids.id((s.isMixed ? roughValue : withoutSpaces)(sheet.rows[r][c] ?? null));
    const x = new Map(restA.map((c) => [c, some.map(([i]) => read(s.a, s.rowsA[i], c))]));
    const y = new Map(restB.map((c) => [c, some.map(([, j]) => read(s.b, s.rowsB[j], c))]));
    const found = restA.flatMap((a) => restB.map((b) => ({ a, b, ...agreement(x.get(a)!, y.get(b)!) })));
    found.sort((p, q) => q.score - p.score || Math.abs(p.a - p.b) - Math.abs(q.a - q.b));
    for (const { a, b, score, proof } of found) if (score >= 0.6 && proof >= Math.log2(pairs) + 3) settle({ a, b });
    const isEqual = (a: number, b: number): boolean => agreement(x.get(a)!, y.get(b)!).score === 1 || s.table.na + s.table.nb === 0;
    // Between the same neighbours, equal values are enough. Without names, even the place alone is.
    for (const gap of columnGaps(sure, ...rest())) {
      let next = 0;
      for (const a of gap.a) {
        const n = gap.b.findIndex((b, m) => m >= next && isEqual(a, b));
        if (n < 0) continue;
        settle({ a, b: gap.b[n] });
        next = n + 1;
      }
    }
    if (s.headerA < 0) samePlace(sure, ...rest()).forEach(settle);
  }

  const key = (p: ColumnPair): string => `${p.a} ${p.b}`;
  const wanted = new Set(sure.map(key));
  const before = s.pairs.length;
  for (let k = before - 1; k >= 0; k--) if (!wanted.delete(key(s.pairs[k]))) s.remove(k);
  const removed = before - s.pairs.length;
  for (const p of sure) if (wanted.has(key(p))) s.add(p);
  return removed + wanted.size > 0;
}

/** Finds out which rows belong together, and which columns only number them. */
function findRows(s: SheetPair, settings: SheetOptions, chosen: Set<number>): { match: RowMatch; counters: Set<number> } {
  const every = [...s.pairs.keys()].filter((k) => !chosen.has(k));
  const counters = counterColumns(s.table);
  // When every column is ignored, only the number of rows is left to compare.
  if (every.length === 0 && chosen.size > 0) return { match: { toB: Int32Array.from({ length: s.table.na }, (_, i) => (i < s.table.nb ? i : -1)), key: [] }, counters };
  const keys = every.filter((k) => !counters.has(k));
  const typed = keys.filter((k) => !s.isCalculated(k));
  const content = [typed, keys, every].find((list) => list.length > 0) ?? [];
  const named = Array.isArray(settings.key) ? settings.key.map((name) => s.find(name)) : [];
  const isKnown = named.length > 0 && named.every((found) => found.length > 0);
  const wanted = settings.key === "content" ? "content" : isKnown ? [...new Set(named.map(([first]) => first))] : null;
  const match = matchRows(s.table, wanted, { content, keys: keys.length > 0 ? keys : every, counters: every.filter((k) => counters.has(k)) });
  return { match, counters };
}

/** Lists the columns in the order of the new sheet, with removed ones next to their old neighbours. */
function describeColumns(s: SheetPair, settings: SheetOptions, ignoreCase: boolean): { columns: ColumnDiff[]; pairOf: number[] } {
  const placeA = new Map(s.columnsA.map((c, n) => [c, n]));
  const placeB = new Map(s.columnsB.map((c, n) => [c, n]));
  const toB = new Int32Array(s.columnsA.length).fill(-1);
  const pairAt = new Int32Array(s.columnsA.length).fill(-1);
  s.pairs.forEach((p, k) => {
    const n = placeA.get(p.a) ?? -1;
    toB[n] = placeB.get(p.b) ?? -1;
    pairAt[n] = k;
  });
  const kept = stable(toB);
  const ignored = new Set((settings.ignoreColumns ?? []).flatMap((name) => s.find(name)));
  const isIgnored = (name: string): boolean => (settings.ignoreColumns ?? []).some((wanted) => name !== "" && simpleName(wanted) === simpleName(name));
  const pairOf: number[] = [];
  const columns = mergeOrder(toB, s.columnsB.length, kept).map(([i, j]): ColumnDiff => {
    const a = i < 0 ? -1 : s.columnsA[i];
    const b = j < 0 ? -1 : s.columnsB[j];
    const k = i < 0 ? -1 : pairAt[i];
    pairOf.push(k);
    const old = a < 0 ? "" : s.namesA[a];
    const now = b < 0 ? "" : s.namesB[b];
    const isRenamed = k >= 0 && !(ignoreCase && old.toLowerCase() === now.toLowerCase()) && !isSameName(old, now);
    const name = b < 0 ? old || columnLetters(a) : now || columnLetters(b);
    return {
      kind: k < 0 ? (b < 0 ? "removed" : "added") : isRenamed ? "renamed" : "same",
      a,
      b,
      name,
      oldName: a < 0 ? name : old || columnLetters(a),
      moved: k >= 0 && kept[i] === 0,
      ...(ignored.has(k) || (k < 0 && isIgnored(old || now)) ? { ignored: "chosen" as const } : {}),
      changed: 0,
    };
  });
  return { columns, pairOf };
}

/** True when so many rows are somewhere else that the sheet was sorted differently. */
function isReordered(toB: Int32Array, kept: Uint8Array): boolean {
  let matched = 0;
  let moved = 0;
  let groups = 0;
  let last = -2;
  toB.forEach((j, i) => {
    if (j < 0) return;
    matched++;
    if (kept[i]) return;
    moved++;
    if (i !== last + 1 || j !== toB[last] + 1) groups++;
    last = i;
  });
  return groups >= 4 && moved > matched * 0.25;
}

interface Compared {
  diff: SheetDiff;
  /** How to read each of the columns in `diff`. Missing for those that only one sheet has. */
  readings: (Reading | undefined)[];
}

function compareSheets(a: Sheet, b: Sheet, options: Options, typed: Typed): Compared {
  const s = new SheetPair(a, b, options, typed);
  const settings = settingsFor(options, a, b);
  const chosen = (): Set<number> => new Set((settings.ignoreColumns ?? []).flatMap((name) => s.find(name)));
  let { match, counters } = findRows(s, settings, chosen());
  if (settleRest(s, match)) ({ match, counters } = findRows(s, settings, chosen()));

  const t = s.table;
  const { columns, pairOf } = describeColumns(s, settings, options.ignoreCase ?? false);
  const isRenumbered = (k: number): boolean => match.toB.some((j, i) => j >= 0 && t.a[k][i] !== t.b[k][j]);
  columns.forEach((c, n) => {
    const k = pairOf[n];
    if (!c.ignored && counters.has(k) && !match.key.includes(k) && isRenumbered(k)) c.ignored = "counter";
  });

  const kindOf = cellRules(s, options);
  const compared = columns.map((c, n) => ({ c, n, k: pairOf[n] })).filter((x) => x.k >= 0 && !x.c.ignored);
  const kept = stable(match.toB);
  const reordered = isReordered(match.toB, kept);
  const rows: RowDiff[] = mergeOrder(match.toB, t.nb, kept).map(([i, j]) => {
    if (i < 0) return { kind: "added", a: -1, b: s.rowsB[j], moved: false, cells: NO_CELLS };
    if (j < 0) return { kind: "removed", a: s.rowsA[i], b: -1, moved: false, cells: NO_CELLS };
    let cells = NO_CELLS;
    for (const { n, k } of compared) {
      const kind = kindOf(k, i, j);
      if (!kind) continue;
      if (cells === NO_CELLS) cells = [];
      cells.push({ column: n, kind });
    }
    return { kind: "same", a: s.rowsA[i], b: s.rowsB[j], moved: !reordered && !kept[i], cells };
  });

  const diff: SheetDiff = {
    kind: "same",
    name: b.name,
    oldName: a.name,
    a: -1,
    b: -1,
    headerA: s.headerA,
    headerB: s.headerB,
    columns,
    rows,
    key: match.key.map((k) => pairOf.indexOf(k)).sort((x, y) => x - y),
    auto: !(settings.key === "content" || (settings.key?.length && settings.key.every((name) => s.find(name).length > 0))),
    reordered,
    counts: noCounts(),
    patterns: [],
    byPosition: countByPosition(a, b),
  };
  return { diff, readings: pairOf.map((k) => s.readings[k]) };
}

/** Says for one cell of two matched rows how it differs, or null when it does not. */
function cellRules(s: SheetPair, options: Options): (k: number, i: number, j: number) => CellKind | null {
  const { a, b, table, pairs, readings, isMixed } = s;
  const strict = new Interner();
  const isRelaxed = Boolean(options.ignoreCase || options.ignoreSpaces);
  const tolerance = options.tolerance ?? 0;
  const numberIn = (v: Value, mark: DecimalMark): number | null => (typeof v === "number" ? v : typeof v === "string" ? (writtenAmount(v, mark)?.value ?? null) : null);

  return (k, i, j) => {
    const [ra, rb] = [s.rowsA[i], s.rowsB[j]];
    const [ca, cb] = [pairs[k].a, pairs[k].b];
    const x = a.rows[ra][ca] ?? null;
    const y = b.rows[rb][cb] ?? null;
    if (x === y) return null;
    if (table.a[k][i] === table.b[k][j]) {
      if (isMixed || (typeof x === "number" && typeof y === "number")) return null;
      return isRelaxed && strict.id(x) !== strict.id(y) ? null : "written";
    }
    const { agree, marks } = readings[k];
    if (agree(x, a.formats?.[ra]?.[ca], y, b.formats?.[rb]?.[cb])) return isMixed ? null : "written";
    if (tolerance > 0) {
      const p = numberIn(x, marks[0]);
      const q = numberIn(y, marks[1]);
      if (p !== null && q !== null && Math.abs(p - q) <= tolerance * (1 + 1e-9)) return null;
    }
    return "value";
  };
}

function finish({ diff: d, readings }: Compared, a: Sheet, b: Sheet): void {
  const n = d.counts;
  for (const row of d.rows) {
    if (row.kind === "added") n.rowsAdded++;
    else if (row.kind === "removed") n.rowsRemoved++;
    else {
      if (row.moved) n.rowsMoved++;
      let changed = false;
      for (const cell of row.cells) {
        if (cell.kind === "written") n.written++;
        else {
          changed = true;
          if (cell.kind === "result") n.results++;
          else {
            n.cells++;
            d.columns[cell.column].changed++;
            if (cell.kind === "formula") n.formulas++;
            if (cell.kind === "overwritten") n.overwritten++;
          }
        }
      }
      if (changed) {
        row.kind = "changed";
        n.rowsChanged++;
      } else n.rowsSame++;
    }
  }
  for (const c of d.columns) {
    if (c.ignored === "chosen") continue;
    if (c.kind === "added") n.columnsAdded++;
    if (c.kind === "removed") n.columnsRemoved++;
    if (c.kind === "renamed") n.columnsRenamed++;
    if (c.moved) n.columnsMoved++;
  }
  d.patterns = findPatterns(d, a, b, readings);
  d.kind = isUnchanged(n) && !d.reordered ? "same" : "changed";
}

function isUnchanged(n: Counts): boolean {
  return (
    n.cells + n.results + n.rowsAdded + n.rowsRemoved + n.rowsMoved + n.columnsAdded + n.columnsRemoved + n.columnsRenamed + n.columnsMoved === 0
  );
}

/** A sheet that only one of the workbooks has. */
function loneSheet(sheet: Sheet, kind: "added" | "removed", index: number): SheetDiff {
  const [header] = findHeaders(sheet, sheet);
  const rows = sheet.rows.map((_, r) => r).filter((r) => r !== header);
  const old = kind === "removed";
  const { names } = nameColumns(sheet, header);
  return {
    kind,
    name: sheet.name,
    oldName: sheet.name,
    a: old ? index : -1,
    b: old ? -1 : index,
    headerA: old ? header : -1,
    headerB: old ? -1 : header,
    columns: usedColumns(sheet).map((c) => {
      const name = names[c] || columnLetters(c);
      return { kind, a: old ? c : -1, b: old ? -1 : c, name, oldName: name, moved: false, changed: 0 };
    }),
    rows: rows.map((r) => ({ kind, a: old ? r : -1, b: old ? -1 : r, moved: false, cells: NO_CELLS })),
    key: [],
    auto: true,
    reordered: false,
    counts: noCounts(),
    patterns: [],
    byPosition: 0,
  };
}

/** Points out names in the options that lead nowhere, because a misspelt name would change nothing. */
function checkOptions(options: Options, sheets: SheetDiff[]): string[] {
  const both = sheets.filter((d) => d.a >= 0 && d.b >= 0);
  const notes = new Set<string>();
  const check = ({ key, ignoreColumns }: SheetOptions, among: SheetDiff[], where: string): void => {
    const known = (name: string): ColumnDiff[] => {
      const wanted = simpleName(name);
      const isIt = (c: ColumnDiff): boolean => simpleName(c.name) === wanted || simpleName(c.oldName) === wanted || columnLetters(c.b) === name.toUpperCase();
      return among.flatMap((d) => d.columns.filter(isIt));
    };
    const keys = Array.isArray(key) ? key : [];
    for (const name of [...keys, ...(ignoreColumns ?? [])]) {
      if (name.trim() !== "" && known(name).length === 0) notes.add(`There is no column named “${name}”${where}.`);
    }
    for (const name of keys) {
      const found = known(name);
      if (found.length === 0 || found.some((c) => c.a >= 0 && c.b >= 0)) continue;
      notes.add(`The column “${name}” is only in the ${found[0].a >= 0 ? "old" : "new"} file, so it cannot tell which rows belong together.`);
    }
  };
  if (both.length > 0) check(options, both, "");
  for (const [name, own] of Object.entries(options.sheets ?? {})) {
    const found = sheets.filter((d) => [d.name, d.oldName].some((s) => simpleName(s) === simpleName(name)));
    if (found.length === 0) notes.add(`There is no sheet named “${name}”.`);
    else if (found.some((d) => both.includes(d))) check(own, found, ` in the sheet “${name}”`);
  }
  return [...notes];
}

/** What the options keep out of the result, in words. */
function ignoring({ ignoreCase, ignoreSpaces, tolerance }: Options): string[] {
  const out: string[] = [];
  if (ignoreCase) out.push("upper and lower case");
  if (ignoreSpaces) out.push("extra spaces");
  if (tolerance) out.push(`number differences up to ${tolerance}`);
  return out;
}

/** What the readers noticed. When it is the same for both files, it is told once. */
function readerNotes(a: Workbook, b: Workbook): string[] {
  const general = ({ name, notes = [] }: Workbook): string[] => notes.map((note) => note.replace(name, () => "both files"));
  const [old, now] = [general(a), general(b)];
  return [
    ...old.filter((note) => now.includes(note)),
    ...(a.notes ?? []).filter((_, i) => !now.includes(old[i])),
    ...(b.notes ?? []).filter((_, i) => !old.includes(now[i])),
  ];
}

/** Spaces at the ends of a title are easy to overlook and do not make it a new name, but formulas and scripts may stumble over them. */
function checkTitles(sheets: SheetDiff[], a: Workbook, b: Workbook): string[] {
  const names = sheets.flatMap((d) => {
    const [old, now] = [a.sheets[d.a]?.rows[d.headerA], b.sheets[d.b]?.rows[d.headerB]];
    if (!old || !now) return [];
    const isSpaced = ({ a, b, kind, ignored }: ColumnDiff): boolean =>
      kind === "same" && ignored !== "chosen" && typeof old[a] === "string" && typeof now[b] === "string" && old[a] !== now[b] && old[a].replace(/\s/g, "") === now[b].replace(/\s/g, "");
    return d.columns.filter(isSpaced).map((c) => quote(c.name));
  });
  if (names.length === 0) return [];
  return [names.length === 1 ? `The column title ${names[0]} differs only in spaces.` : `The column titles ${listNames(names, "titles")} differ only in spaces.`];
}

/** Compares two workbooks and says what changed, sheet by sheet. */
export function compare(a: Workbook, b: Workbook, options: Options = {}): WorkbookDiff {
  const { toA, complete, notes } = pairSheets(a, b);
  const typed = { a: a.type !== "csv", b: b.type !== "csv" };
  const sheets: SheetDiff[] = [];
  const compared: Compared[] = [];
  b.sheets.forEach((sheet, j) => {
    const i = toA.get(j);
    if (i !== undefined) {
      const found = compareSheets(a.sheets[i], sheet, options, typed);
      sheets.push(Object.assign(found.diff, { a: i, b: j }));
      compared.push(found);
    } else if (complete) sheets.push(loneSheet(sheet, "added", j));
  });
  if (complete) {
    const matched = new Set(toA.values());
    a.sheets.forEach((sheet, i) => {
      if (!matched.has(i)) sheets.push(loneSheet(sheet, "removed", i));
    });
  }
  const knowsFormulas = (book: Workbook): boolean => book.type === "xlsx" || book.type === "ods";
  if (knowsFormulas(a) && knowsFormulas(b)) explainFormulas(sheets, a, b);

  const counts = noCounts();
  let byPosition = 0;
  for (const pair of compared) {
    const d = pair.diff;
    finish(pair, a.sheets[d.a], b.sheets[d.b]);
    for (const key of Object.keys(counts) as (keyof Counts)[]) counts[key] += d.counts[key];
    byPosition += d.byPosition;
  }
  const sheetsAdded = sheets.filter((d) => d.kind === "added").length;
  const sheetsRemoved = sheets.filter((d) => d.kind === "removed").length;
  const hasNames = complete && !(a.type === "csv" && b.type === "csv");
  const sheetsRenamed = hasNames ? sheets.filter((d) => d.a >= 0 && d.b >= 0 && d.name !== d.oldName).length : 0;
  return {
    sheets,
    counts,
    byPosition,
    sheetsAdded,
    sheetsRemoved,
    sheetsRenamed,
    same: isUnchanged(counts) && sheetsAdded + sheetsRemoved + sheetsRenamed === 0 && !sheets.some((d) => d.reordered),
    ignoring: ignoring(options),
    notes: [...readerNotes(a, b), ...notes, ...(options.ignoreSpaces ? [] : checkTitles(sheets, a, b)), ...checkOptions(options, sheets)],
  };
}
