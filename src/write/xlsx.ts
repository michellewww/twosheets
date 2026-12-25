import { columnsThat, facts, matchText, patternText } from "../core/facts.ts";
import { columnLetters, display, serialToText } from "../core/format.ts";
import { rowName, showCell, showChange } from "../core/show.ts";
import { headline, plural, remarks } from "../core/summary.ts";
import type { CellDiff, CellKind, ColumnDiff, RowDiff, Sheet, SheetDiff, Value, Workbook, WorkbookDiff } from "../core/types.ts";
import { plainNumber } from "../core/value.ts";
import {
  LIGHT,
  LONG_TEXT,
  between,
  columnMark,
  columnNames,
  fairShare,
  hasChange,
  isEdit,
  isRenamed,
  limits,
  markOf,
  pickColumns,
  pickRows,
  placeOf,
  sheetFacts,
  shorten,
  shortenBoth,
  standsRight,
} from "./report.ts";
import type { Tone } from "./report.ts";
import { BookWriter } from "./workbook.ts";
import type { Cell, Look, Run } from "./workbook.ts";

/** Enough for any list a person will read, and still quick to open. */
const MOST_CHANGES = 100_000;
/** When the sheets have more, big ones show only their changed rows, so that the file can be sent by email. */
const MOST_CELLS = 600_000;
const MOST_COLUMNS = 1000;
/** The top of the list stays in view, so it must not grow too tall. */
const MOST_PATTERNS = 3;
/** Characters that fit next to each other on a small screen. */
const LINE_LENGTH = 140;

/** Excel has no room for greater numbers. */
const MOST_NUMBER = 1e308;

type Content = Pick<Cell, "value" | "format" | "shown">;

/** Stores "12.50" as a number that still shows both decimals. */
function digits(text: string): Content | null {
  const value = plainNumber(text);
  if (value === null) return null;
  const decimals = text.includes(".") ? text.length - text.indexOf(".") - 1 : 0;
  const format = decimals > 0 ? `0.${"0".repeat(decimals)}` : "0";
  return display(value, format) === text ? { value, format, shown: text } : null;
}

function date(text: string): Content | null {
  const m = /^(\d{4}-\d\d-\d\d)(?: (\d\d:\d\d)(:\d\d)?)?$/.exec(text);
  if (!m) return null;
  const [, day, time, seconds] = m;
  const format = `yyyy-mm-dd${time ? " hh:mm" : ""}${seconds ? ":ss" : ""}`;
  const value = Date.parse(`${day}T${time ?? "00:00"}${seconds ?? ":00"}Z`) / 86_400_000 + 25_569;
  // Excel believes that February 1900 had 29 days, so earlier dates stay text.
  return value >= 61 && serialToText(value, format, false) === text ? { value, format, shown: text } : null;
}

/**
 * Keeps numbers and dates as what they are, so that they can be sorted and added up.
 * With `exact`, a number shows all its digits, so that two different numbers never look the same.
 * TRUE and FALSE become text, because previews on phones and Macs leave such cells empty.
 */
function contentOf(text: string, value: Value, format: string | undefined, isText: boolean, exact: boolean): Content {
  if (typeof value === "number" && Math.abs(value) < MOST_NUMBER) {
    if (format && /[0#?]/.test(format) && text === display(value, format)) return { value, format, shown: text };
    if (text === display(value)) return (exact && digits(text)) || { value, shown: text.slice(0, 12) };
  }
  return (isText && digits(text)) || date(text) || { value: text };
}

const LOOKS: Record<Tone, Look> = {
  old: { color: LIGHT.old, fill: LIGHT.oldTint, lines: "all" },
  new: { color: LIGHT.new, fill: LIGHT.newTint, lines: "all" },
  changed: { fill: LIGHT.changedTint, lines: "all" },
  moved: { color: LIGHT.moved, fill: LIGHT.movedTint, lines: "all" },
  quiet: { color: LIGHT.quiet },
};
const PLAIN: Look = {};
const EDITED: Look = { ...LOOKS.changed, wrap: true };
const EDITED_NUMBER: Look = { ...EDITED, align: "right" };
const FOLLOWED: Look = { wrap: true };
const FOLLOWED_NUMBER: Look = { wrap: true, align: "right" };

const HEADER: Look = { bold: true, fill: LIGHT.page, wrap: true, lines: "all" };
const HEADERS: Record<Tone, Look> = {
  old: { ...HEADER, ...LOOKS.old },
  new: { ...HEADER, ...LOOKS.new },
  changed: { ...HEADER, ...LOOKS.changed },
  moved: { ...HEADER, ...LOOKS.moved },
  quiet: { ...HEADER, color: LIGHT.quiet },
};

const LIST_HEADER: Look = { bold: true, color: LIGHT.quiet, wrap: true, lines: "below" };
const TITLE: Look = { bold: true, size: 13 };
const SUBTITLE: Look = { bold: true };
const OLD_NAME: Look = { bold: true, color: LIGHT.old };
const NEW_NAME: Look = { bold: true, color: LIGHT.new };

interface ListLooks {
  text: Look;
  number: Look;
  name: Look;
  before: Look;
  after: Look;
}

const LIST: ListLooks = {
  text: { lines: "below", wrap: true },
  number: { lines: "below", align: "left" },
  name: { lines: "below", wrap: true, align: "left" },
  before: { lines: "below", wrap: true, align: "left", color: LIGHT.old },
  after: { lines: "below", wrap: true, align: "left", color: LIGHT.new },
};
const QUIET_LIST: ListLooks = {
  text: { ...LIST.text, color: LIGHT.quiet },
  number: { ...LIST.number, color: LIGHT.quiet },
  name: { ...LIST.name, color: LIGHT.quiet },
  before: { ...LIST.before, color: LIGHT.quiet },
  after: { ...LIST.after, color: LIGHT.quiet },
};
const WHAT: Record<Tone, Look> = {
  old: { ...LIST.text, color: LIGHT.old },
  new: { ...LIST.text, color: LIGHT.new },
  changed: LIST.text,
  moved: { ...LIST.text, color: LIGHT.moved },
  quiet: QUIET_LIST.text,
};

/** One line in the list of changes. */
interface Change {
  d: SheetDiff;
  what: string;
  tone: Tone;
  row?: RowDiff;
  cell?: CellDiff;
  column?: string;
  before?: string;
  after?: string;
}

const CELL_CHANGES: Record<CellKind, string> = {
  value: "Cell changed",
  formula: "Formula changed",
  overwritten: "Formula replaced by a value",
  result: "Result changed",
  written: "Written differently",
};

/** Everything in a row, for rows that only one of the files has. */
function rowText(d: SheetDiff, row: RowDiff, a: Sheet, b: Sheet): string {
  const texts = d.columns.map((column) => {
    const place = placeOf(row, column, a, b);
    return place ? showCell(place.sheet, place.row, place.column) : "";
  });
  return shorten(texts.filter(Boolean).join(" · "), LONG_TEXT);
}

function* editsIn(w: WorkbookDiff, d: SheetDiff, a: Workbook, b: Workbook): Generator<Change> {
  const x = a.sheets[d.a];
  const y = b.sheets[d.b];
  if (d.kind === "added") yield { d, what: "Sheet added", tone: "new", after: plural(d.rows.length, "row") };
  if (d.kind === "removed") yield { d, what: "Sheet removed", tone: "old", before: plural(d.rows.length, "row") };
  if (!x || !y) return;
  if (isRenamed(w, d)) yield { d, what: "Sheet renamed", tone: "changed", before: d.oldName, after: d.name };
  if (d.reordered) yield { d, what: "Rows in a different order", tone: "moved" };
  const [added, removed] = [columnsThat(d, "added"), columnsThat(d, "removed")];
  for (const c of d.columns) {
    const column = c.name;
    if (added.includes(c)) yield { d, what: "Column added", tone: "new", column };
    if (removed.includes(c)) yield { d, what: "Column removed", tone: "old", column };
    if (c.kind === "renamed") yield { d, what: "Column renamed", tone: "changed", column, before: c.oldName, after: c.name };
    if (c.moved) yield { d, what: "Column moved", tone: "moved", column, before: `column ${columnLetters(c.a)}`, after: `column ${columnLetters(c.b)}` };
  }
  for (const row of d.rows) {
    if (row.kind === "added") yield { d, what: "Row added", tone: "new", row, after: rowText(d, row, x, y) };
    if (row.kind === "removed") yield { d, what: "Row removed", tone: "old", row, before: rowText(d, row, x, y) };
    if (row.moved) yield { d, what: "Row moved", tone: "moved", row };
    for (const cell of row.cells) {
      if (!isEdit(cell)) continue;
      const isNew = cell.kind === "formula" && !x.formulas?.[row.a]?.[d.columns[cell.column].a];
      yield { d, what: isNew ? "Formula added" : CELL_CHANGES[cell.kind], tone: "changed", row, cell };
    }
  }
}

/** What people did comes first. What only follows from it is at the end, so that nobody has to scroll past it. */
function* changesIn(w: WorkbookDiff, a: Workbook, b: Workbook): Generator<Change> {
  for (const d of w.sheets) yield* editsIn(w, d, a, b);
  for (const kind of ["result", "written"] as const) {
    for (const d of w.sheets) {
      for (const row of d.rows) {
        for (const cell of row.cells) if (cell.kind === kind) yield { d, what: CELL_CHANGES[kind], tone: "quiet", row, cell };
      }
    }
  }
}

function listCells({ d, what, tone, row, cell, column = "", before = "", after = "" }: Change, a: Workbook, b: Workbook): Cell[] {
  const x = a.sheets[d.a];
  const y = b.sheets[d.b];
  const looks = tone === "quiet" ? QUIET_LIST : LIST;
  let old: Content = { value: before };
  let now: Content = { value: after };
  if (row && cell) {
    const c = d.columns[cell.column];
    const shown = showChange(d, row, cell, x, y);
    const texts = shortenBoth(shown.old, shown.now, 32_000);
    column = c.name;
    old = contentOf(texts.old, x.rows[row.a][c.a] ?? null, x.formats?.[row.a]?.[c.a], a.type === "csv", true);
    now = contentOf(texts.now, y.rows[row.b][c.b] ?? null, y.formats?.[row.b]?.[c.b], b.type === "csv", true);
  }
  const name = row ? rowName(d, row, x, y) : "";
  return [
    { look: looks.text, value: d.name },
    { look: WHAT[tone], value: what },
    { look: looks.number, value: row && row.a >= 0 ? x.rowNumbers[row.a] : undefined },
    { look: looks.number, value: row && row.b >= 0 ? y.rowNumbers[row.b] : undefined },
    { look: looks.name, ...contentOf(name, name, undefined, true, true) },
    { look: looks.text, value: column },
    { look: looks.before, ...old },
    { look: looks.after, ...now },
  ];
}

/** Puts short sentences next to each other, because everything above the column names stays in view. */
function inLines(sentences: string[]): string[] {
  const lines: string[] = [];
  for (const text of sentences) {
    const last = lines.at(-1);
    if (last && last.length + text.length < LINE_LENGTH) lines[lines.length - 1] = `${last} ${text}`;
    else lines.push(text);
  }
  return lines;
}

/** The first sheet: what was compared, the result in words, and every change on a line of its own. */
function addList(book: BookWriter, w: WorkbookDiff, a: Workbook, b: Workbook): void {
  const changes: Change[] = [];
  let total = 0;
  for (const change of changesIn(w, a, b)) if (total++ < MOST_CHANGES) changes.push(change);

  const sheet = book.addSheet("Changes", false);
  const say = (text: string): void => sheet.addLine({ look: PLAIN, value: text });
  sheet.addLine({ look: LOOKS.quiet, value: "Old file" }, { look: OLD_NAME, value: a.name });
  sheet.addLine({ look: LOOKS.quiet, value: "New file" }, { look: NEW_NAME, value: b.name });
  sheet.addLine({ look: TITLE, value: headline(w) });
  inLines(facts(w).map((fact) => fact.text)).forEach(say);
  const patterns = w.sheets.flatMap((d) => d.patterns.map((p) => ({ d, p })));
  patterns.sort((x, y) => y.p.rows - x.p.rows);
  for (const { d, p } of patterns.slice(0, MOST_PATTERNS)) say((w.sheets.length > 1 ? `${d.name} – ` : "") + patternText(d, p));
  if (total > changes.length) say(`This list holds the first ${plural(changes.length, "change")}. ${plural(total - changes.length, "more change is", "more changes are")} left out.`);
  if (total === 0) return;

  sheet.addLine();
  sheet.addHeader(["Sheet", "What happened", "Row before", "Row after", "Row name", "Column", "Before", "After"].map((value) => ({ look: LIST_HEADER, value })));
  for (const change of changes) sheet.addRow(listCells(change, a, b));
}

function columnTitle(c: ColumnDiff): Cell {
  const mark = columnMark(c);
  const { old, now } = columnNames(c);
  const note = c.ignored ? " (not compared)" : "";
  if (!mark) return { look: c.ignored ? HEADERS.quiet : HEADER, value: now + note };
  const look = HEADERS[mark.tone];
  if (!old) return { look, value: `${mark.symbol} ${now}${note}` };
  const names: Run[] = [
    { text: old, bold: true, strike: true, color: LIGHT.old },
    { text: ` ${now}${note}`, bold: true, color: LIGHT.new },
  ];
  return { look, value: c.moved ? [{ text: `${mark.symbol} `, bold: true, color: LIGHT.moved }, ...names] : names };
}

function changedCell(d: SheetDiff, row: RowDiff, cell: CellDiff, a: Sheet, b: Sheet): Cell {
  const shown = showChange(d, row, cell, a, b);
  const { old, now } = shortenBoth(shown.old, shown.now, LONG_TEXT);
  const edited = isEdit(cell);
  const runs: Run[] = [];
  if (old) runs.push({ text: old, strike: true, color: edited ? LIGHT.old : LIGHT.quiet });
  if (now) runs.push({ text: old ? between(old, now) + now : now, color: edited ? LIGHT.new : undefined });
  const c = d.columns[cell.column];
  const right = standsRight(b.rows[row.b][c.b] ?? a.rows[row.a][c.a] ?? null);
  return { look: edited ? (right ? EDITED_NUMBER : EDITED) : right ? FOLLOWED_NUMBER : FOLLOWED, value: runs };
}

function viewCells(d: SheetDiff, row: RowDiff, columns: number[], a: Workbook, b: Workbook): (Cell | undefined)[] {
  const x = a.sheets[d.a];
  const y = b.sheets[d.b];
  const mark = markOf(row);
  const label = LOOKS[mark.tone];
  const number = mark.tone === "changed" ? LOOKS.quiet : label;
  const whole = row.a < 0 ? LOOKS.new : row.b < 0 ? LOOKS.old : undefined;
  const changes = new Map(row.cells.map((cell) => [cell.column, cell]));
  return [
    { look: label, value: `${mark.symbol} ${mark.word}`.trim() },
    { look: number, value: row.a < 0 ? undefined : x.rowNumbers[row.a] },
    { look: number, value: row.b < 0 ? undefined : y.rowNumbers[row.b] },
    ...columns.map((n) => {
      const change = changes.get(n);
      if (change) return changedCell(d, row, change, x, y);
      const place = placeOf(row, d.columns[n], x, y);
      const look = place?.tone ? LOOKS[place.tone] : whole;
      const text = place ? showCell(place.sheet, place.row, place.column) : "";
      if (!place || !text) return look && { look };
      const value = place.sheet.rows[place.row][place.column] ?? null;
      const isText = (place.sheet === x ? a : b).type === "csv";
      return {
        look: look ?? (d.columns[n].ignored ? LOOKS.quiet : PLAIN),
        ...contentOf(text, value, place.sheet.formats?.[place.row]?.[place.column], isText, false),
      };
    }),
  ];
}

/** The columns that stand before those of the sheet. */
const ROW_TITLES = ["What happened", "Row before", "Row after"];

/** One sheet as it is now, with everything that changed marked in place. */
function addView(book: BookWriter, w: WorkbookDiff, d: SheetDiff, a: Workbook, b: Workbook, mostCells: number): void {
  const columns = pickColumns(d, MOST_COLUMNS);
  const mostRows = Math.floor(mostCells / (ROW_TITLES.length + columns.length));
  const picked = d.rows.length > mostRows ? pickRows(d, mostRows) : null;
  const rows = picked ? d.rows.filter((row) => picked.has(row)) : d.rows;

  const sheet = book.addSheet(d.name, true);
  const texts = [...sheetFacts(w, d, a, b), ...remarks(d), matchText(d)].filter(Boolean);
  const unchanged = picked ? d.rows.filter((row) => !hasChange(row)).length : 0;
  if (unchanged > 0) texts.push(`To keep this file small, ${plural(unchanged, "unchanged row is", "unchanged rows are")} left out.`);
  texts.push(...limits(d, picked?.size, columns.length));
  sheet.addLine({ look: SUBTITLE, value: headline(d) });
  for (const line of inLines(texts)) sheet.addLine({ look: PLAIN, value: line });

  const titles = ROW_TITLES.map((value) => ({ look: HEADER, value }));
  sheet.addHeader([...titles, ...columns.map((n) => columnTitle(d.columns[n]))], titles.length);
  for (const row of rows) sheet.addRow(viewCells(d, row, columns, a, b));
}

/** Makes an Excel file with a list of all changes, and each changed sheet with its changes marked. */
export async function writeXlsx(w: WorkbookDiff, a: Workbook, b: Workbook): Promise<Uint8Array> {
  const book = new BookWriter();
  addList(book, w, a, b);
  const views = w.sheets.filter((d) => d.kind === "changed");
  const needs = views.map((d) => d.rows.length * (ROW_TITLES.length + Math.min(d.columns.length, MOST_COLUMNS)));
  const mostCells = fairShare(needs, MOST_CELLS);
  for (const d of views) addView(book, w, d, a, b, mostCells);
  return book.pack();
}
