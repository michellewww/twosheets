import type { Sheet, Value } from "../core/types.ts";
import { TOO_LARGE } from "./problems.ts";

const MOST_ROWS = 1_048_576;
const MOST_COLUMNS = 16_384;

/** What is left for the cells of a workbook. A tiny file can describe billions of cells by repeating a row. */
export interface Room {
  cells: number;
}

export const roomForCells = (): Room => ({ cells: 50_000_000 });

/** Puts a sheet together cell by cell, from top to bottom. */
export class SheetBuilder {
  private readonly sheet: Sheet;
  private readonly room: Room;
  private rowNumber = 0;
  private row: Value[] = [];
  private formulas: string[] | undefined;
  private formats: string[] | undefined;
  /** Formulas that fill several cells, by column, and how far down they reach. */
  private readonly blocks: { formula: string; lastRow: number }[] = [];
  private withResult = 0;
  private withoutResult = 0;

  constructor(name: string, room: Room) {
    this.sheet = { name, rows: [], rowNumbers: [], width: 0 };
    this.room = room;
  }

  startRow(rowNumber: number): void {
    this.rowNumber = rowNumber;
    this.row = [];
    this.formulas = undefined;
    this.formats = undefined;
  }

  /** Adds a cell to the current row. For formulas, "" is an empty result and null is a missing one. */
  add(column: number, value: Value, formula = "", format = ""): void {
    if (column >= MOST_COLUMNS) throw new Error(TOO_LARGE);
    if (formula) {
      if (value === null) this.withoutResult++;
      else this.withResult++;
    } else if (value !== null) {
      const block = this.blocks[column];
      if (block && block.lastRow >= this.rowNumber) formula = block.formula;
    }
    if (formula) {
      this.use(1 + formula.length / 8);
      (this.formulas ??= [])[column] = formula;
    }
    if (value === null || value === "") return;
    if (format && typeof value === "number") (this.formats ??= [])[column] = format;
    while (this.row.length < column) this.row.push(null);
    this.row[column] = value;
  }

  /** Array formulas fill a block of cells, although only its first cell mentions them. */
  fill(formula: string, column: number, columns: number, rows: number): void {
    this.use(Math.max(0, columns));
    const lastRow = this.rowNumber + rows - 1;
    for (let n = 0; n < columns; n++) this.blocks[column + n] = { formula, lastRow };
  }

  /** Ends the current row, which may stand for several equal rows. */
  endRow(times = 1): void {
    const { sheet, row, formulas, formats } = this;
    if (row.length === 0 && !formulas) return;
    this.use(times * (row.length + 1));
    if (this.rowNumber + times - 1 > MOST_ROWS) throw new Error(TOO_LARGE);
    for (let n = 0; n < times; n++) {
      const index = sheet.rows.push(n === 0 ? row : [...row]) - 1;
      sheet.rowNumbers.push(this.rowNumber + n);
      if (formulas) (sheet.formulas ??= [])[index] = formulas;
      if (formats) (sheet.formats ??= [])[index] = formats;
    }
    sheet.width = Math.max(sheet.width, row.length, formulas?.length ?? 0);
  }

  finish(hidden = false): Sheet {
    if (hidden) this.sheet.hidden = true;
    if (this.withoutResult > this.withResult) this.sheet.unsaved = true;
    return this.sheet;
  }

  private use(cells: number): void {
    this.room.cells -= cells;
    if (this.room.cells < 0) throw new Error(TOO_LARGE);
  }
}
