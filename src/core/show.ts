import { display } from "./format.ts";
import type { CellDiff, RowDiff, Sheet, SheetDiff, Value } from "./types.ts";

/** The text of one cell, as its spreadsheet shows it. */
export function showCell(sheet: Sheet, row: number, column: number): string {
  if (row < 0 || column < 0) return "";
  const value = sheet.rows[row][column] ?? null;
  const formula = sheet.formulas?.[row]?.[column];
  // Some programs save formulas without their results. An empty result, on the other hand, is just empty.
  if (value === null && formula && sheet.unsaved) return `=${formula}`;
  return display(value, sheet.formats?.[row]?.[column]);
}

/** Characters that take no room, such as marks for the direction of a text, and unusual spaces. */
const HIDDEN = /[\p{Cc}\p{Default_Ignorable_Code_Point}\u2028\u2029]|[^\S \t\r\n\u00a0\u202f]/gu;

const bare = (s: string): string => s.replace(HIDDEN, "").replace(/\s+/g, "");

/** Greek and Cyrillic letters, and the Latin ones that look exactly like them. */
const TWINS = "АВЕКМНОРСТУХаеорсухΑΒΕΖΗΙΚΜΝΟΡΤΥΧο";
const LATIN = "ABEKMHOPCTYXaeopcyxABEZHIKMNOPTYXo";
const looks = (s: string): string => s.normalize("NFC").replace(/[\u0370-\u04ff]/g, (c) => LATIN[TWINS.indexOf(c)] ?? c);

/** Makes spaces and invisible characters visible, for texts that differ in nothing else. */
function reveal(s: string): string {
  return s
    .replace(/[\u00a0\u202f]/g, "⍽")
    .replace(/\t/g, "⇥")
    .replace(/\n/g, "↵")
    .replace(HIDDEN, (c) => `‹U+${c.codePointAt(0)!.toString(16).toUpperCase().padStart(4, "0")}›`)
    .replace(/^ +| +$| {2,}/g, (m) => "·".repeat(m.length));
}

const typeName = (v: Value): string => (typeof v === "string" ? "text" : typeof v === "number" ? "number" : "yes/no value");

/** What a changed cell held before and what it holds now. The two texts always look different. */
export function showChange(d: SheetDiff, row: RowDiff, cell: CellDiff, a: Sheet, b: Sheet): { old: string; now: string } {
  const column = d.columns[cell.column];
  const old = a.rows[row.a][column.a] ?? null;
  const now = b.rows[row.b][column.b] ?? null;
  const formatA = a.formats?.[row.a]?.[column.a];
  const formatB = b.formats?.[row.b]?.[column.b];
  const formulaA = a.formulas?.[row.a]?.[column.a];
  const formulaB = b.formulas?.[row.b]?.[column.b];
  if (cell.kind === "formula" || cell.kind === "overwritten") {
    // Rows moved, but the formula did not follow them.
    if (formulaA && formulaA === formulaB) return { old: `=${formulaA}`, now: `=${formulaB} (now points to other cells)` };
    const x = formulaA ? `=${formulaA}` : display(old, formatA);
    const y = formulaB ? `=${formulaB}` : display(now, formatB);
    // Typed into a cell that is formatted as text, a formula stays text.
    if (x === y) return { old: `${x} (${formulaA ? "formula" : "text"})`, now: `${y} (${formulaB ? "formula" : "text"})` };
    return { old: x, now: y };
  }
  // A formula that showed nothing is gone.
  if (old === null && now === null) return { old: formulaA ? `=${formulaA}` : "", now: formulaB ? `=${formulaB}` : "" };
  let x = display(old, formatA);
  let y = display(now, formatB);
  if (x === y) {
    // Rounding hides the difference, so show every digit.
    x = display(old);
    y = display(now);
  }
  if (x === y) return { old: `${x} (${typeName(old)})`, now: `${y} (${typeName(now)})` };
  if (x.trim() === y.trim()) return { old: reveal(x), now: reveal(y) };
  if (typeof old === "string" && typeof now === "string") {
    if (bare(x) === bare(y)) return { old: reveal(x), now: reveal(y) };
    if (looks(x) === looks(y)) return { old: `${x} (other character codes)`, now: y };
  }
  return { old: x, now: y };
}

/** A short name for a row that people can find in their file, such as "A-1003", "ID 7" or "row 12". */
export function rowName(d: SheetDiff, row: RowDiff, a: Sheet, b: Sheet): string {
  const inNew = row.b >= 0;
  const sheet = inNew ? b : a;
  const r = inNew ? row.b : row.a;
  const header = inNew ? d.headerB : d.headerA;
  const place = `row ${sheet.rowNumbers[r]}`;
  // Titles and notes above the column names have no key.
  if (r < header) return place;
  const parts = d.key.map((k) => ({ name: d.columns[k].name, text: showCell(sheet, r, inNew ? d.columns[k].b : d.columns[k].a).trim() })).filter((p) => p.text);
  // A bare number could be taken for the number of a row.
  if (parts.length === 1 && header >= 0 && /^\d+$/.test(parts[0].text)) return `${parts[0].name} ${parts[0].text}`;
  return parts.map((p) => p.text).join(" · ") || place;
}
