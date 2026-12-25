import type { Sheet, SheetDiff, Value } from "./types.ts";

export interface Ref {
  sheet: string | null;
  kind: "cell" | "range" | "columns" | "rows";
  /** Rows start at 1, columns at 0. */
  r1: number;
  r2: number;
  c1: number;
  c2: number;
  /** Which of row 1, column 1, row 2 and column 2 are fixed with a "$". */
  fixed: string;
}

type Part = string | Ref;

const WORD = /[\p{L}\p{N}_.$\\?]+/uy;
const CELL = /^(\$?)([A-Z]{1,3})(\$?)([1-9]\d{0,6})$/i;
const COLUMN = /^(\$?)([A-Z]{1,3})$/i;
const ROW = /^(\$?)([1-9]\d{0,6})$/;

/** Excel has no more columns. Longer names such as "YTD2025" are not cells. */
const LAST_COLUMN = 16_383;

export function columnIndex(letters: string): number {
  let n = 0;
  for (const c of letters.toUpperCase()) n = n * 26 + c.charCodeAt(0) - 64;
  return n - 1;
}

function cellAt(word: string): RegExpExecArray | null {
  const cell = CELL.exec(word);
  return cell && columnIndex(cell[2]) <= LAST_COLUMN ? cell : null;
}

function wordAt(text: string, at: number): string {
  WORD.lastIndex = at;
  return WORD.exec(text)?.[0] ?? "";
}

const parsed = new Map<string, Part[]>();

/** Splits a formula into plain text and references, so that references can be followed when rows move. */
export function parseFormula(text: string): Part[] {
  const known = parsed.get(text);
  if (known) return known;
  const parts: Part[] = [];
  let sheet: string | null = null;
  const add = (s: string): void => {
    const full = sheet === null ? s : `${sheet.toLowerCase()}!${s}`;
    sheet = null;
    const last = parts.length - 1;
    if (typeof parts[last] === "string") parts[last] += full;
    else parts.push(full);
  };
  const ref = (kind: Ref["kind"], r1: number, c1: number, r2: number, c2: number, fixed: string): void => {
    parts.push({ sheet, kind, r1: Math.min(r1, r2), r2: Math.max(r1, r2), c1: Math.min(c1, c2), c2: Math.max(c1, c2), fixed });
    sheet = null;
  };
  let i = 0;
  while (i < text.length) {
    const c = text[i];
    if (c === '"' || c === "'") {
      let end = i + 1;
      while (end < text.length && (text[end] !== c || text[end + 1] === c)) end += text[end] === c ? 2 : 1;
      if (c === "'" && text[end + 1] === "!") {
        sheet = text.slice(i + 1, end).replace(/''/g, "'");
        i = end + 2;
      } else {
        add(text.slice(i, end + 1));
        i = end + 1;
      }
      continue;
    }
    if (c === "[") {
      let depth = 0;
      let end = i;
      do {
        if (text[end] === "[") depth++;
        if (text[end] === "]") depth--;
        end++;
      } while (end < text.length && depth > 0);
      const group = text.slice(i, end);
      const word = wordAt(text, end);
      if (word && text[end + word.length] === "!") {
        sheet = group + word;
        i = end + word.length + 1;
      } else {
        add(group.toLowerCase());
        i = end;
      }
      continue;
    }
    const word = wordAt(text, i);
    if (!word) {
      if (!/\s/.test(c)) add(c);
      i++;
      continue;
    }
    const end = i + word.length;
    const next = text[end];
    if (next === "!") {
      sheet = word;
      i = end + 1;
      continue;
    }
    const second = next === ":" ? wordAt(text, end + 1) : "";
    const after = end + 1 + second.length;
    const free = second !== "" && text[after] !== "!" && text[after] !== "(";
    const cell = next === "(" || next === "[" ? null : cellAt(word);
    if (cell) {
      const other = free ? cellAt(second) : null;
      const r = Number(cell[4]);
      const col = columnIndex(cell[2]);
      if (other) {
        ref("range", r, col, Number(other[4]), columnIndex(other[2]), `${cell[3]}|${cell[1]}|${other[3]}|${other[1]}`);
        i = after;
      } else {
        ref("cell", r, col, r, col, `${cell[3]}|${cell[1]}`);
        i = end;
      }
      continue;
    }
    if (free) {
      const c1 = COLUMN.exec(word);
      const c2 = COLUMN.exec(second);
      const r1 = ROW.exec(word);
      const r2 = ROW.exec(second);
      if (c1 && c2) {
        ref("columns", 0, columnIndex(c1[2]), 0, columnIndex(c2[2]), `${c1[1]}|${c2[1]}`);
        i = after;
        continue;
      }
      if (r1 && r2) {
        ref("rows", Number(r1[2]), 0, Number(r2[2]), 0, `${r1[1]}|${r2[1]}`);
        i = after;
        continue;
      }
    }
    add(word.toUpperCase().replace(/^(_XLFN\.|_XLWS\.)+/, ""));
    i = end;
  }
  if (parsed.size > 200_000) parsed.clear();
  parsed.set(text, parts);
  return parts;
}

/**
 * A formula with positions counted from its own cell: "=B5*2" in C5 and "=B6*2" in C6 become the same text.
 * That is how a formula looks that was filled down a column.
 */
export function relativeFormula(text: string, row: number, column: number): string {
  return parseFormula(text)
    .map((part) => {
      if (typeof part === "string") return part;
      const [first, second = first, third = first, fourth = second] = part.fixed.split("|");
      const locks = part.kind === "cell" || part.kind === "range" ? [first, second, third, fourth] : [first, first, second, second];
      const at = (n: number, own: number, lock: string): string => (lock ? `$${n}` : String(n - own));
      const start = `${at(part.r1, row, locks[0])},${at(part.c1, column, locks[1])}`;
      return `{${part.sheet ?? ""}!${part.kind} ${start}:${at(part.r2, row, locks[2])},${at(part.c2, column, locks[3])}}`;
    })
    .join("");
}

/** Follows lines (rows or columns) from the old sheet to the new one. */
class LineMap {
  /** New position for each old line. -1 when it was removed. */
  private readonly to: Int32Array;
  /** 1 for old lines that held something. */
  private readonly filled: Uint8Array;
  /** For each new line: how many lines before it are new or empty. */
  private readonly fresh: Int32Array;
  /** For each old line: the nearest line that still exists, from there on and up to there. */
  private readonly next: Int32Array;
  private readonly last: Int32Array;
  /** Lowest and highest new position for each half, quarter and so on of the old lines. Only needed when lines changed their order. */
  private readonly tree: { low: Int32Array; high: Int32Array } | null;
  private readonly lastOld: number;
  private readonly lastNew: number;
  /** False when every line stayed where it was. */
  readonly moved: boolean;

  constructor(pairs: [number, number][], removed: number[], lastOld: number, lastNew: number) {
    this.lastOld = lastOld;
    this.lastNew = lastNew;
    const size = lastOld + 1;
    this.to = new Int32Array(size);
    this.filled = new Uint8Array(size);
    const isOld = new Uint8Array(lastNew + 1);
    for (const [from, to] of pairs) {
      this.to[from] = to;
      this.filled[from] = 1;
      isOld[to] = 1;
    }
    for (const from of removed) {
      this.to[from] = -1;
      this.filled[from] = 1;
    }
    let shift = 0;
    let highest = -1;
    let crossing = false;
    let moved = removed.length > 0;
    for (let i = 0; i < size; i++) {
      if (!this.filled[i]) this.to[i] = i + shift;
      else if (this.to[i] >= 0) {
        shift = this.to[i] - i;
        if (this.to[i] < highest) crossing = true;
        highest = Math.max(highest, this.to[i]);
      }
      if (shift !== 0) moved = true;
    }
    this.moved = moved;
    this.fresh = new Int32Array(lastNew + 2);
    for (let n = 0; n <= lastNew; n++) this.fresh[n + 1] = this.fresh[n] + (isOld[n] ? 0 : 1);
    this.next = new Int32Array(size + 1).fill(size);
    this.last = new Int32Array(size).fill(-1);
    for (let i = size - 1; i >= 0; i--) this.next[i] = this.to[i] >= 0 ? i : this.next[i + 1];
    for (let i = 0; i < size; i++) this.last[i] = this.to[i] >= 0 ? i : i > 0 ? this.last[i - 1] : -1;
    this.tree = crossing ? this.plant(size) : null;
  }

  private plant(size: number): { low: Int32Array; high: Int32Array } {
    const low = new Int32Array(2 * size);
    const high = new Int32Array(2 * size);
    for (let i = 0; i < size; i++) {
      low[size + i] = this.to[i] < 0 ? 0x7fffffff : this.to[i];
      high[size + i] = this.to[i];
    }
    for (let i = size - 1; i > 0; i--) {
      low[i] = Math.min(low[2 * i], low[2 * i + 1]);
      high[i] = Math.max(high[2 * i], high[2 * i + 1]);
    }
    return { low, high };
  }

  /** The lowest and the highest new position of some old lines. */
  private span(from: number, until: number): [number, number] {
    const size = this.to.length;
    let low = 0x7fffffff;
    let high = -1;
    for (let x = from + size, y = until + size + 1; this.tree && x < y; x >>= 1, y >>= 1) {
      if (x & 1) {
        low = Math.min(low, this.tree.low[x]);
        high = Math.max(high, this.tree.high[x++]);
      }
      if (y & 1) {
        low = Math.min(low, this.tree.low[--y]);
        high = Math.max(high, this.tree.high[y]);
      }
    }
    return [low, high];
  }

  /** True when these new lines did not exist before or are empty. */
  private areFresh(from: number, until: number): boolean {
    const end = Math.min(until, this.lastNew);
    return from > end || this.fresh[end + 1] - this.fresh[from] === end - from + 1;
  }

  /** True when an old line is at this position now. Empty lines may also have stayed where they were. */
  isAt(from: number, to: number): boolean {
    if (from > this.lastOld) return to === from || to === from + this.lastNew - this.lastOld;
    return this.to[from] === to || (!this.filled[from] && from === to && this.areFresh(to, to));
  }

  /** True when a stretch of lines still covers the same lines. New lines at its ends may have joined it. */
  isStretch(from: number, until: number, start: number, end: number): boolean {
    const stop = Math.min(until, this.lastOld);
    if (from > stop) return this.isAt(from, start) && this.isAt(until, end);
    if (this.next[from] > stop) return false;
    const open = until > this.lastOld && end > this.lastNew;
    const covers = (low: number, high: number): boolean =>
      start <= low && this.areFresh(start, low - 1) && (open || (end >= high && this.areFresh(high + 1, end)));
    const first = this.to[this.next[from]];
    const last = this.to[this.last[stop]];
    return covers(Math.min(first, last), Math.max(first, last)) || (this.tree !== null && covers(...this.span(from, stop)));
  }
}

/** What became of one sheet, for following references to it. */
export interface SheetMap {
  newName: string;
  rows: LineMap;
  columns: LineMap;
  /** Where the first row below the column names was, and where it is now. */
  top: [number, number];
  /** Old and new names of its columns, in small letters. */
  renamed: [string, string][];
  /** True when cells have the same values as before at the same place. */
  isUnchanged: (ref: Ref) => boolean;
}

/** Sheets by their old name in small letters. */
export type SheetMaps = Map<string, SheetMap>;

function valueReader(sheet: Sheet): (row: number, column: number) => Value {
  const index = new Map(sheet.rowNumbers.map((n, r) => [n, r]));
  return (row, column) => sheet.rows[index.get(row) ?? -1]?.[column] ?? null;
}

export function sheetMap(diff: SheetDiff, a: Sheet, b: Sheet): SheetMap {
  const rows: [number, number][] = [];
  const gone: number[] = [];
  if (diff.headerA >= 0 && diff.headerB >= 0) rows.push([a.rowNumbers[diff.headerA], b.rowNumbers[diff.headerB]]);
  for (const r of diff.rows) {
    if (r.a >= 0 && r.b >= 0) rows.push([a.rowNumbers[r.a], b.rowNumbers[r.b]]);
    else if (r.a >= 0) gone.push(a.rowNumbers[r.a]);
  }
  const both = diff.columns.filter((c) => c.a >= 0 && c.b >= 0);
  const lost = diff.columns.filter((c) => c.b < 0);
  const known = new Map<string, boolean>();
  let readers: ReturnType<typeof valueReader>[] = [];
  const isUnchanged = (ref: Ref): boolean => {
    const cells = (ref.r2 - ref.r1 + 1) * (ref.c2 - ref.c1 + 1);
    if (cells > 10_000 || (ref.kind !== "cell" && ref.kind !== "range")) return false;
    const key = [ref.r1, ref.c1, ref.r2, ref.c2].join();
    let same = known.get(key);
    if (same === undefined) {
      if (readers.length === 0) readers = [valueReader(a), valueReader(b)];
      same = true;
      for (let r = ref.r1; r <= ref.r2; r++) for (let c = ref.c1; c <= ref.c2; c++) if (readers[0](r, c) !== readers[1](r, c)) same = false;
      known.set(key, same);
    }
    return same;
  };
  return {
    newName: b.name,
    top: [a.rowNumbers[diff.headerA + 1] ?? 0, b.rowNumbers[diff.headerB + 1] ?? 0],
    rows: new LineMap(rows, gone, a.rowNumbers[a.rowNumbers.length - 1] ?? 0, b.rowNumbers[b.rowNumbers.length - 1] ?? 0),
    columns: new LineMap(both.map((c) => [c.a, c.b]), lost.map((c) => c.a), Math.max(0, a.width - 1), Math.max(0, b.width - 1)),
    renamed: diff.columns.filter((c) => c.kind === "renamed").map((c) => [c.oldName.toLowerCase(), c.name.toLowerCase()]),
    isUnchanged,
  };
}

export interface Place {
  sheet: string;
  row: number;
  column: number;
}

/** "Prices[Net]" is still the same column after "Net" was renamed. */
function followNames(text: string, maps: SheetMaps): string {
  if (!text.includes("[")) return text;
  const names = new Map([...maps.values()].flatMap((m) => m.renamed));
  return text.replace(/\[(@?)([^[\]@]+)\]/g, (whole, at: string, name: string) => (names.has(name) ? `[${at}${names.get(name)}]` : whole));
}

/**
 * True when the new formula still says the same thing. Rows and columns may have moved,
 * so B5 may now be B6 and SUM(B2:B10) may now be SUM(B2:B11).
 *
 * In a running total each cell refers to the one above it. After a row was inserted, that is another
 * cell with the same distance. This only counts as the same formula when `isFilled` says that the
 * neighbours have it as well, because otherwise it points to the wrong place.
 */
export function sameFormula(old: string, now: string, from: Place, to: Place, maps: SheetMaps, isFilled: () => boolean): boolean {
  const x = parseFormula(old);
  const y = parseFormula(now);
  if (x.length !== y.length) return false;
  let byDistance = false;
  for (let n = 0; n < x.length; n++) {
    const p = x[n];
    const q = y[n];
    if (typeof p === "string" || typeof q === "string") {
      if (p !== q && (typeof p !== "string" || followNames(p, maps) !== q)) return false;
      continue;
    }
    if (p.kind !== q.kind || p.fixed !== q.fixed) return false;
    const map = maps.get((p.sheet ?? from.sheet).toLowerCase());
    if ((map?.newName ?? p.sheet ?? from.sheet).toLowerCase() !== (q.sheet ?? to.sheet).toLowerCase()) return false;

    const locks = p.fixed.split("|");
    const [r1, c1, r2, c2] = p.kind === "cell" ? [locks[0], locks[1], locks[0], locks[1]] : p.kind === "range" ? locks : [locks[0], locks[0], locks[1], locks[1]];
    const own = p.sheet === null || p.sheet.toLowerCase() === from.sheet.toLowerCase();
    const follows = (m: LineMap | undefined, a1: number, a2: number, b1: number, b2: number): boolean => {
      if (!m) return a1 === b1 && a2 === b2;
      return p.kind === "cell" ? m.isAt(a1, b1) : m.isStretch(a1, a2, b1, b2);
    };
    const keepsDistance = (m: LineMap | undefined, a: number, b: number, here: number, there: number, lock: string): boolean =>
      (own && !lock && a - here === b - there) || (m ? m.isAt(a, b) : a === b);

    const sameRows = p.kind === "columns" || follows(map?.rows, p.r1, p.r2, q.r1, q.r2);
    const sameColumns = p.kind === "rows" || follows(map?.columns, p.c1, p.c2, q.c1, q.c2);
    if (sameRows && sameColumns) continue;
    // A running total such as SUM(B$2:B5) starts at the first row, whichever row that is after sorting.
    const isRunning = p.kind === "range" && r1 !== "" && r2 === "" && p.r1 === map?.top[0] && q.r1 === map.top[1];
    const nearRows = sameRows || ((isRunning || keepsDistance(map?.rows, p.r1, q.r1, from.row, to.row, r1)) && keepsDistance(map?.rows, p.r2, q.r2, from.row, to.row, r2));
    const nearColumns =
      sameColumns || (keepsDistance(map?.columns, p.c1, q.c1, from.column, to.column, c1) && keepsDistance(map?.columns, p.c2, q.c2, from.column, to.column, c2));
    if (nearRows && nearColumns) {
      byDistance = true;
      continue;
    }
    // A fixed address such as $H$2 beside a table that was sorted: the table moved, but this cell did not.
    const isPinned = !locks.includes("") && p.r1 === q.r1 && p.r2 === q.r2 && p.c1 === q.c1 && p.c2 === q.c2;
    if (!isPinned || !map?.isUnchanged(p)) return false;
  }
  return !byDistance || isFilled();
}

/** A shared formula in pieces: text that stays as it is, and the columns and rows that move along with the cell. */
type Piece = string | { column: number } | { row: number };

const split = new Map<string, Piece[]>();

function splitFormula(text: string): Piece[] {
  const known = split.get(text);
  if (known) return known;
  const pieces: Piece[] = [];
  const add = (piece: Piece): void => {
    const last = pieces.length - 1;
    if (typeof piece === "string" && typeof pieces[last] === "string") pieces[last] += piece;
    else pieces.push(piece);
  };
  const addColumn = (lock: string, letters: string): void => add(lock ? lock + letters : { column: columnIndex(letters) });
  const addRow = (lock: string, digits: string): void => add(lock ? lock + digits : { row: Number(digits) });
  let i = 0;
  while (i < text.length) {
    const c = text[i];
    if (c === '"' || c === "'" || c === "[") {
      const close = c === "[" ? "]" : c;
      let end = text.indexOf(close, i + 1);
      while (end >= 0 && c !== "[" && text[end + 1] === c) end = text.indexOf(c, end + 2);
      if (end < 0) end = text.length;
      add(text.slice(i, end + 1));
      i = end + 1;
      continue;
    }
    const word = wordAt(text, i);
    const next = text[i + word.length];
    const cell = next === "(" || next === "!" || next === "[" ? null : cellAt(word);
    if (cell) {
      addColumn(cell[1], cell[2]);
      addRow(cell[3], cell[4]);
      i += word.length;
      continue;
    }
    // Whole columns such as A:C and whole rows such as 1:3.
    const second = next === ":" ? wordAt(text, i + word.length + 1) : "";
    const isLast = text[i + word.length + 1 + second.length] !== "!";
    const [kind, addLine] = COLUMN.test(word) ? [COLUMN, addColumn] : [ROW, addRow];
    const [from, to] = [kind.exec(word), kind.exec(second)];
    if (from && to && isLast) {
      addLine(from[1], from[2]);
      add(":");
      addLine(to[1], to[2]);
      i += word.length + 1 + second.length;
      continue;
    }
    add(word || c);
    i += word.length || 1;
  }
  if (split.size > 10_000) split.clear();
  split.set(text, pieces);
  return pieces;
}

/** Writes a shared formula out for one of the cells that use it. */
export function shiftFormula(text: string, rows: number, columns: number, letters: (n: number) => string): string {
  let out = "";
  for (const piece of splitFormula(text)) {
    if (typeof piece === "string") out += piece;
    else if ("row" in piece) out += piece.row + rows;
    else out += letters(piece.column + columns);
  }
  return out;
}
