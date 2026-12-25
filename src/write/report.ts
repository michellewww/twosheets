import { quote } from "../core/facts.ts";
import { plural } from "../core/summary.ts";
import type { CellDiff, ColumnDiff, RowDiff, Sheet, SheetDiff, Value, Workbook, WorkbookDiff } from "../core/types.ts";
import { tidyDate } from "../core/value.ts";

/** Each file has its colour: red for the old one, blue for the new one, violet for what moved from one to the other. */
export const LIGHT = {
  page: "eef1f4",
  surface: "ffffff",
  line: "d9dfe6",
  text: "1a2129",
  quiet: "5a6673",
  old: "b3261e",
  oldTint: "fbe9e7",
  new: "1757b8",
  newTint: "e4eefc",
  changedTint: "fff3c4",
  moved: "6a3fb5",
  movedTint: "efe8fb",
};

export type Tone = "old" | "new" | "changed" | "moved" | "quiet";

/** What happened to a row, as a symbol and in words. */
export interface Mark {
  tone: Tone;
  symbol: string;
  word: string;
}

const ADDED: Mark = { tone: "new", symbol: "+", word: "added" };
const REMOVED: Mark = { tone: "old", symbol: "−", word: "removed" };
const CHANGED: Mark = { tone: "changed", symbol: "~", word: "changed" };
const MOVED: Mark = { tone: "moved", symbol: "↕", word: "moved" };
const MOVED_AND_CHANGED: Mark = { tone: "moved", symbol: "↕ ~", word: "moved and changed" };
const RECALCULATED: Mark = { tone: "quiet", symbol: "~", word: "recalculated" };
const REWRITTEN: Mark = { tone: "quiet", symbol: "", word: "written differently" };
const UNCHANGED: Mark = { tone: "quiet", symbol: "", word: "unchanged" };

/** The symbols, for a legend. */
export const MARKS = [CHANGED, ADDED, REMOVED, MOVED];

/** True for what someone typed, false for new results and values that are only written differently. */
export const isEdit = (cell: CellDiff): boolean => cell.kind !== "result" && cell.kind !== "written";

export function markOf(row: RowDiff): Mark {
  if (row.kind === "added") return ADDED;
  if (row.kind === "removed") return REMOVED;
  const edited = row.cells.some(isEdit);
  if (row.moved) return edited ? MOVED_AND_CHANGED : MOVED;
  if (edited) return CHANGED;
  if (row.kind === "changed") return RECALCULATED;
  return row.cells.length > 0 ? REWRITTEN : UNCHANGED;
}

export function columnMark(column: ColumnDiff): Mark | null {
  if (column.kind === "added") return ADDED;
  if (column.kind === "removed") return REMOVED;
  if (column.moved) return MOVED;
  return column.kind === "renamed" ? CHANGED : null;
}

/** Where to find what a cell shows. The tone says that only one of the files has it. */
export interface Place {
  sheet: Sheet;
  row: number;
  column: number;
  tone: "old" | "new" | null;
}

/** The new file goes first, so the old one only shows what is gone. */
export function placeOf(row: RowDiff, column: ColumnDiff, a: Sheet, b: Sheet): Place | null {
  if (row.b >= 0 && column.b >= 0) return { sheet: b, row: row.b, column: column.b, tone: row.a < 0 || column.a < 0 ? "new" : null };
  if (row.a >= 0 && column.a >= 0) return { sheet: a, row: row.a, column: column.a, tone: "old" };
  return null;
}

export const isRenamed = (w: WorkbookDiff, d: SheetDiff): boolean => w.sheetsRenamed > 0 && d.a >= 0 && d.b >= 0 && d.name !== d.oldName;

/** What people should know about the sheet itself. */
export function sheetFacts(w: WorkbookDiff, d: SheetDiff, a: Workbook, b: Workbook): string[] {
  const out: string[] = [];
  if (isRenamed(w, d)) out.push(`This sheet was called ${quote(d.oldName)} before.`);
  if (b.sheets[d.b]?.hidden) out.push("This sheet is hidden in the new file.");
  else if (d.b < 0 && a.sheets[d.a].hidden) out.push("This sheet was hidden in the old file.");
  return out;
}

/** Characters that are shown of a long name. */
const LONG_NAME = 80;

/** The name of a column for its heading. The old one is empty unless the column was renamed. */
export function columnNames(c: ColumnDiff): { old: string; now: string } {
  return c.kind === "renamed" ? shortenBoth(c.oldName, c.name, LONG_NAME) : { old: "", now: shorten(c.name, LONG_NAME) };
}

export const hasChange = (row: RowDiff): boolean => row.kind !== "same" || row.moved;

/** The most that each sheet may take, so that small ones are complete and big ones share the rest. */
export function fairShare(needs: number[], room: number): number {
  let left = room;
  for (const [n, need] of [...needs].sort((x, y) => x - y).entries()) {
    const share = Math.floor(left / (needs.length - n));
    if (need > share) return share;
    left -= need;
  }
  return room;
}

/** As many changed rows as fit. When there are too many, the ones that someone edited come first. */
export function pickRows(d: SheetDiff, most: number): Set<RowDiff> {
  const changed = d.rows.filter(hasChange);
  if (changed.length <= most) return new Set(changed);
  const second = (row: RowDiff): boolean => markOf(row) === RECALCULATED;
  return new Set([...changed.filter((row) => !second(row)), ...changed.filter(second)].slice(0, most));
}

/** As many columns as fit, in their usual order. When there are too many, the ones with changes come first. */
export function pickColumns(d: SheetDiff, most: number): number[] {
  const all = d.columns.map((_, n) => n);
  if (all.length <= most) return all;
  const first = new Set([...d.key, ...all.filter((n) => columnMark(d.columns[n]))]);
  for (const row of d.rows) for (const cell of row.cells) first.add(cell.column);
  return [...first, ...all.filter((n) => !first.has(n))].slice(0, most).sort((x, y) => x - y);
}

/** Says what did not fit. Without `rows`, all changed rows are shown. */
export function limits(d: SheetDiff, rows: number | undefined, columns: number): string[] {
  const changed = d.rows.filter(hasChange).length;
  const out: string[] = [];
  if (rows !== undefined && rows < changed) out.push(`Only ${rows.toLocaleString("en-US")} of ${plural(changed, "changed row")} are shown.`);
  if (columns < d.columns.length) out.push(`Only ${columns.toLocaleString("en-US")} of ${plural(d.columns.length, "column")} are shown.`);
  return out;
}

/** Characters of a long text that are shown inside a table. */
export const LONG_TEXT = 300;

/** Takes a part of a text and says with "…" that there is more. Never leaves half of an emoji behind. */
function part(text: string, from: number, until: number): string {
  const found = text.slice(from, until).replace(/^[\udc00-\udfff]|[\ud800-\udbff]$/g, "");
  return `${from > 0 ? "…" : ""}${found}${text.length > until ? "…" : ""}`;
}

export const shorten = (text: string, most: number): string => part(text, 0, most);

/** Shortens two long texts to the part where they differ, so that they never look the same. */
export function shortenBoth(old: string, now: string, most: number): { old: string; now: string } {
  if (old.length <= most && now.length <= most) return { old, now };
  let same = 0;
  while (same < old.length && old[same] === now[same]) same++;
  const from = same < most / 2 ? 0 : same - 20;
  return { old: part(old, from, from + most), now: part(now, from, from + most) };
}

/** What stands between the old and the new text of a cell. Long texts are easier to compare on lines of their own. */
export const between = (old: string, now: string): string => (/\n/.test(old + now) || old.length + now.length > 60 ? "\n" : " ");

/** "1,200", "$12.50", "-3 %" or "(4.00 €)", but not "A-1001". */
const AMOUNT = /^[(+-]*[$€£¥]?\s?-?\d[\d.,'’\s]*[%$€£¥]?\)?$/;

/** Numbers and dates stand on the right, so that their digits line up. */
export function standsRight(value: Value): boolean {
  return typeof value === "number" || (typeof value === "string" && (AMOUNT.test(value.trim()) || tidyDate(value) !== null));
}
