import { facts } from "../core/facts.ts";
import { columnLetters } from "../core/format.ts";
import { headline, rowName } from "../index.ts";
import type { CellKind, Counts, Sheet, SheetDiff, Value, Workbook, WorkbookDiff } from "../index.ts";
import { Problem } from "./problem.ts";

/**
 * What --json prints. New fields may be added at any time.
 * When a field changes its meaning or goes away, `format` goes up.
 */
export interface JsonResult {
  format: 1;
  old: JsonFile;
  new: JsonFile;
  /** True when nothing differs apart from how values are written. */
  same: boolean;
  /** The result in one sentence, such as "3 cells changed and 1 row added." */
  headline: string;
  /** More sentences for people, such as "2 formulas were replaced by a fixed value." */
  remarks: string[];
  /**
   * `cells` counts everything someone edited, so it includes `formulas` and `overwritten`.
   * `results` and `written` count on their own.
   */
  counts: Counts & { sheetsAdded: number; sheetsRemoved: number; sheetsRenamed: number };
  /** How many cells differ when both files are compared position by position. */
  byPosition: number;
  sheets: JsonSheet[];
}

export interface JsonFile {
  name: string;
  type: Workbook["type"];
}

export interface JsonSheet {
  kind: SheetDiff["kind"];
  /** The name in the new file, or null when the sheet was removed. */
  name: string | null;
  /** The name in the old file, or null when the sheet was added. */
  oldName: string | null;
  /** True when the sheet is hidden in the new file, or was hidden before it was removed. */
  hidden: boolean;
  headline: string;
  counts: Counts;
  byPosition: number;
  /** The columns that identify a row, or empty when whole rows were compared. */
  matchedBy: string[];
  /** True when nobody chose how to match the rows. */
  automatic: boolean;
  /** True when the whole sheet is in another order. Single rows are not marked as moved then. */
  reordered: boolean;
  /** Rules that explain many changes. "up 5%" holds for `cells` of the `of` changed values in this column. */
  patterns: { column: string; text: string; cells: number; of: number }[];
  /** All columns of both sheets, in the order of the new one. */
  columns: JsonColumn[];
  /** Every row that was added, removed, moved or changed, in the order of the new sheet. */
  rows: JsonRow[];
}

export interface JsonColumn {
  kind: "same" | "renamed" | "added" | "removed";
  name: string;
  oldName: string;
  /** Column letter in the new file, or null when the column was removed. */
  letter: string | null;
  /** Column letter in the old file, or null when the column was added. */
  oldLetter: string | null;
  moved: boolean;
  /** Not compared, because you asked for it ("chosen") or because it only numbers the rows ("counter"). */
  ignored: "chosen" | "counter" | null;
}

export interface JsonRow {
  /** "same" when the row only moved, or when nothing but the writing of its values differs. */
  kind: "same" | "changed" | "added" | "removed";
  /** The key, such as "A-1003", or "row 12". */
  name: string;
  /** Row number in the new file, or null when the row was removed. */
  row: number | null;
  /** Row number in the old file, or null when the row was added. */
  oldRow: number | null;
  moved: boolean;
  /** The changed cells. For added and removed rows, all cells that hold something. */
  cells: JsonCell[];
}

export interface JsonCell {
  /**
   * - value: someone typed something else
   * - formula: the calculation itself changed
   * - overwritten: a formula was replaced by a fixed value
   * - result: same formula, new result
   * - written: same value, only written differently (1.50 and 1.5)
   * - added, removed: part of an added or removed row
   */
  kind: CellKind | "added" | "removed";
  column: string;
  /** Cell address in the new file, such as "C12", or null when there is none. */
  cell: string | null;
  /** Cell address in the old file, or null when there is none. */
  oldCell: string | null;
  /** Dates are text such as "2026-01-31". Everything in CSV files is text. Empty cells are null. */
  old: Value;
  new: Value;
  /** Only for cells with a formula, such as "=B2*C2". */
  oldFormula?: string;
  newFormula?: string;
}

export function toJson(d: WorkbookDiff, a: Workbook, b: Workbook): string {
  const result: JsonResult = {
    format: 1,
    old: { name: a.name, type: a.type },
    new: { name: b.name, type: b.type },
    same: d.same,
    headline: headline(d),
    remarks: facts(d).map((fact) => fact.text),
    counts: { ...d.counts, sheetsAdded: d.sheetsAdded, sheetsRemoved: d.sheetsRemoved, sheetsRenamed: d.sheetsRenamed },
    byPosition: d.byPosition,
    sheets: d.sheets.map((s) => sheet(s, a.sheets[s.a], b.sheets[s.b])),
  };
  try {
    const text = JSON.stringify(result, null, 2);
    // Some characters are still as they were that a terminal could take as commands.
    return `${text.replace(/[\x7f-\x9f\u2028-\u202e\u2066-\u2069]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`)}\n`;
  } catch (error) {
    // JavaScript cannot hold a text with more than about 500 million characters.
    if (!(error instanceof RangeError)) throw error;
    throw new Problem("There are too many changes to print all of them as JSON. Check that these are the right two files, or leave out columns with --ignore.");
  }
}

const letter = (column: number): string | null => (column < 0 ? null : columnLetters(column));

function sheet(d: SheetDiff, a: Sheet, b: Sheet): JsonSheet {
  return {
    kind: d.kind,
    name: d.b < 0 ? null : d.name,
    oldName: d.a < 0 ? null : d.oldName,
    hidden: Boolean((b ?? a).hidden),
    headline: headline(d),
    counts: d.counts,
    byPosition: d.byPosition,
    matchedBy: d.key.map((k) => d.columns[k].name),
    automatic: d.auto,
    reordered: d.reordered,
    patterns: d.patterns.map((p) => ({ column: d.columns[p.column].name, text: p.text, cells: p.rows, of: p.of })),
    columns: d.columns.map((c) => ({
      kind: c.kind,
      name: c.name,
      oldName: c.oldName,
      letter: letter(c.b),
      oldLetter: letter(c.a),
      moved: c.moved,
      ignored: c.ignored ?? null,
    })),
    rows: rows(d, a, b),
  };
}

function rows(d: SheetDiff, a: Sheet, b: Sheet): JsonRow[] {
  const cell = (row: { a: number; b: number }, column: number, kind: JsonCell["kind"]): JsonCell => {
    const c = d.columns[column];
    const inOld = row.a >= 0 && c.a >= 0;
    const inNew = row.b >= 0 && c.b >= 0;
    const oldFormula = inOld ? a.formulas?.[row.a]?.[c.a] : "";
    const newFormula = inNew ? b.formulas?.[row.b]?.[c.b] : "";
    return {
      kind,
      column: c.name,
      cell: inNew ? `${columnLetters(c.b)}${b.rowNumbers[row.b]}` : null,
      oldCell: inOld ? `${columnLetters(c.a)}${a.rowNumbers[row.a]}` : null,
      old: inOld ? (a.rows[row.a][c.a] ?? null) : null,
      new: inNew ? (b.rows[row.b][c.b] ?? null) : null,
      ...(oldFormula ? { oldFormula: `=${oldFormula}` } : {}),
      ...(newFormula ? { newFormula: `=${newFormula}` } : {}),
    };
  };
  const isFilled = (c: JsonCell): boolean => c.old !== null || c.new !== null || Boolean(c.oldFormula ?? c.newFormula);
  return d.rows
    .filter((row) => row.kind !== "same" || row.moved || row.cells.length > 0)
    .map((row) => {
      const { kind } = row;
      return {
        kind,
        name: rowName(d, row, a, b),
        row: row.b < 0 ? null : b.rowNumbers[row.b],
        oldRow: row.a < 0 ? null : a.rowNumbers[row.a],
        moved: row.moved,
        cells:
          kind === "added" || kind === "removed"
            ? d.columns.map((_, k) => cell(row, k, kind)).filter(isFilled)
            : row.cells.map((c) => cell(row, c.column, c.kind)),
      };
    });
}
