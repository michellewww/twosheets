/**
 * A cell value as it was read. Dates become ISO text ("2026-01-31"),
 * spreadsheet errors become text ("#N/A") and empty cells are null.
 */
export type Value = string | number | boolean | null;

export interface Sheet {
  name: string;
  /** Only the rows that hold a value or a formula, from top to bottom. */
  rows: Value[][];
  /** The row number people see in their spreadsheet, starting at 1, for each entry in `rows`. */
  rowNumbers: number[];
  /** Number of columns in the widest row. */
  width: number;
  /** Formula text without the "=", by index in `rows` and then by column. */
  formulas?: (string[] | undefined)[];
  /** Number format codes such as "0.00%", laid out like `formulas`. */
  formats?: (string[] | undefined)[];
  hidden?: boolean;
  /** True when formulas were saved without their results, as scripts often do. */
  unsaved?: boolean;
}

export interface Workbook {
  name: string;
  /**
   * "csv" also covers pasted cells and tables from web pages. Everything in it is plain text.
   * "xls" files, and XML files from Excel 2003, give the results of formulas, but not the formulas themselves.
   */
  type: "xlsx" | "xls" | "ods" | "csv";
  sheets: Sheet[];
  /** Things the reader should know, in plain language. */
  notes?: string[];
}

export interface SheetOptions {
  /**
   * How to recognise the same row in both files: the names of one or more columns,
   * or "content" to go by whole rows. Found automatically when left out.
   */
  key?: string[] | "content";
  /** Column names to leave out of the comparison. */
  ignoreColumns?: string[];
}

export interface Options extends SheetOptions {
  ignoreCase?: boolean;
  /** Ignore spaces at the ends and repeated spaces inside text. */
  ignoreSpaces?: boolean;
  /** Numbers closer together than this count as equal. */
  tolerance?: number;
  /** Settings for single sheets, by sheet name. They win over the general ones. */
  sheets?: Record<string, SheetOptions>;
}

/**
 * - value: someone typed something else
 * - formula: the calculation itself changed
 * - overwritten: a formula was replaced by a fixed value
 * - result: same formula, new result, because something it uses changed
 * - written: same value, only written differently (1.50 and 1.5)
 */
export type CellKind = "value" | "formula" | "overwritten" | "result" | "written";

export interface CellDiff {
  /** Index in SheetDiff.columns. */
  column: number;
  kind: CellKind;
}

export interface RowDiff {
  kind: "same" | "changed" | "added" | "removed";
  /** Index in the old sheet's rows, or -1. */
  a: number;
  /** Index in the new sheet's rows, or -1. */
  b: number;
  moved: boolean;
  /** Everything that differs. Rows that are the same can still hold values that are only written differently. Empty for added and removed rows. */
  cells: CellDiff[];
}

export interface ColumnDiff {
  kind: "same" | "renamed" | "added" | "removed";
  /** Column index in the old sheet, or -1. */
  a: number;
  /** Column index in the new sheet, or -1. */
  b: number;
  /** Names that repeat below group labels include the label ("2026 Plan"). Without a name, it is the letter. */
  name: string;
  oldName: string;
  moved: boolean;
  /** Left out because you asked ("chosen") or because it only counts rows ("counter"). */
  ignored?: "chosen" | "counter";
  /** Cells that changed in this column, not counting results and rewritten values. */
  changed: number;
}

/** Many changes that follow one rule, such as "all prices went up 5%". */
export interface Pattern {
  column: number;
  rows: number;
  /** Changed cells in the column, so you can see how many the rule covers. */
  of: number;
  text: string;
}

export interface Counts {
  cells: number;
  formulas: number;
  overwritten: number;
  results: number;
  written: number;
  rowsAdded: number;
  rowsRemoved: number;
  rowsMoved: number;
  rowsChanged: number;
  rowsSame: number;
  columnsAdded: number;
  columnsRemoved: number;
  columnsRenamed: number;
  columnsMoved: number;
}

export interface SheetDiff {
  kind: "same" | "changed" | "added" | "removed";
  name: string;
  oldName: string;
  /** Index of the sheet in the old workbook, or -1. */
  a: number;
  /** Index of the sheet in the new workbook, or -1. */
  b: number;
  /** Index of the row with the column names in each sheet's rows, or -1. */
  headerA: number;
  headerB: number;
  columns: ColumnDiff[];
  /** Every row of both sheets once, in the order of the new sheet. */
  rows: RowDiff[];
  /** Columns that identify a row (indexes in `columns`), or empty when whole rows were compared. */
  key: number[];
  /** True when the key was found automatically. */
  auto: boolean;
  /** True when the whole sheet is in another order, so single rows are not marked as moved. */
  reordered: boolean;
  /** True when some results changed that change by themselves, because their formulas use TODAY() or RAND(). */
  volatile?: boolean;
  counts: Counts;
  patterns: Pattern[];
  /** How many cells differ when the two sheets are laid on top of each other, position by position. */
  byPosition: number;
}

export interface WorkbookDiff {
  sheets: SheetDiff[];
  counts: Counts;
  byPosition: number;
  sheetsAdded: number;
  sheetsRemoved: number;
  sheetsRenamed: number;
  /** True when nothing differs apart from how values are written. */
  same: boolean;
  /** Kinds of differences that were left out because you asked, such as "upper and lower case". */
  ignoring: string[];
  notes: string[];
}
