import { list, plural, remarkFacts } from "./summary.ts";
import type { Fact } from "./summary.ts";
import type { ColumnDiff, Pattern, SheetDiff, WorkbookDiff } from "./types.ts";

/** Names that are listed in one sentence, and characters that are shown of each. */
const MOST_NAMES = 20;
const LONG_NAME = 80;

/** Lists names in one sentence, as long as there are not too many. */
export function listNames(names: string[], things: string): string {
  return list(names.length > MOST_NAMES ? [...names.slice(0, MOST_NAMES), `${names.length - MOST_NAMES} more ${things}`] : names);
}

/** A name from a file as a part of our own sentences: not too long, and without marks that turn the words around. */
export function inSentence(name: string): string {
  const plain = name.replace(/[\u202a-\u202e\u2066-\u2069]/g, "");
  return plain.length > LONG_NAME ? `${plain.slice(0, LONG_NAME)}…` : plain;
}

export const quote = (name: string): string => `“${inSentence(name)}”`;

/** False when letters stand for the columns, because no row holds their names. */
export const hasNames = (d: SheetDiff): boolean => d.headerA >= 0 || d.headerB >= 0;

/** The name of a column inside a sentence: “Price”, or column J when it has no name. */
export function columnText(d: SheetDiff, column: ColumnDiff): string {
  return hasNames(d) ? quote(column.name) : `column ${column.name}`;
}

export type ColumnChange = "added" | "removed" | "renamed" | "moved";

/** The columns behind a part of the headline, such as "2 columns added". None for a whole new sheet, because that says it all. */
export function columnsThat(d: SheetDiff, were: ColumnChange): ColumnDiff[] {
  const { columnsAdded: added, columnsRemoved: removed, columnsRenamed: renamed, columnsMoved: moved } = d.counts;
  if ({ added, removed, renamed, moved }[were] === 0) return [];
  return d.columns.filter((c) => c.ignored !== "chosen" && (were === "moved" ? c.moved : c.kind === were));
}

/** How the same row was found in both files. Empty when no row has a partner. */
export function matchText(d: SheetDiff): string {
  if (d.counts.rowsSame + d.counts.rowsChanged === 0) return "";
  const names = d.key.map((k) => columnText(d, d.columns[k]));
  return `Rows were matched by ${names.length > 0 ? list(names) : "their whole content"}.`;
}

/** One sentence for a rule that explains many changes, such as "Price: up 5% in 12 of 14 changed cells". */
export function patternText(d: SheetDiff, p: Pattern): string {
  const name = inSentence(d.columns[p.column].name);
  const many = p.rows === p.of ? "all" : `${p.rows.toLocaleString("en-US")} of`;
  return `${hasNames(d) ? name : `Column ${name}`}: ${p.text}${p.text.endsWith(" in") ? "," : " in"} ${many} ${plural(p.of, "changed cell")}`;
}

/** What was not compared. Without this, "No differences" could be wrong. */
function leftOut(w: WorkbookDiff): string[] {
  const names = (why: ColumnDiff["ignored"]): string[] => [
    ...new Set(w.sheets.flatMap((d) => d.columns.filter((c) => c.ignored === why).map((c) => columnText(d, c)))),
  ];
  const chosen = names("chosen");
  const counters = names("counter");
  const out: string[] = [];
  if (w.ignoring.length > 0) out.push(`Ignored: ${list(w.ignoring)}.`);
  if (chosen.length > 0) out.push(`Not compared: ${listNames(chosen, "columns")}.`);
  if (counters.length === 1) out.push(`${upper(listNames(counters, "columns"))} only counts rows, so it was not compared.`);
  if (counters.length > 1) out.push(`${upper(listNames(counters, "columns"))} only count rows, so they were not compared.`);
  return out;
}

const upper = (text: string): string => text.charAt(0).toUpperCase() + text.slice(1);

export const WRONG_FILES = "Hardly any rows match. Are these the right two files?";

/** True when both files have many rows and hardly any of them match. */
function isUnrelated({ counts: n }: WorkbookDiff): boolean {
  const matched = n.rowsSame + n.rowsChanged;
  const alone = Math.min(n.rowsAdded, n.rowsRemoved);
  return alone > 5 && matched * 10 < alone;
}

/** Everything that is worth knowing about the whole comparison, besides the headline. */
export function facts(w: WorkbookDiff): Fact[] {
  const { counts: n } = w;
  const same = w.same && w.ignoring.length === 0 ? n.rowsSame + n.rowsChanged : 0;
  return [
    ...remarkFacts(w),
    ...(same > 0 ? [{ text: `Both files hold the same ${plural(same, "row")}${w.sheets.some(hasNames) ? ", not counting the column names" : ""}.` }] : []),
    ...leftOut(w).map((text) => ({ text })),
    ...[...new Set(w.notes)].map((text) => ({ text, isWarning: true })),
    ...(isUnrelated(w) ? [{ text: WRONG_FILES, isWarning: true }] : []),
  ];
}

/** What a tool without matching would say. Empty when it would not be much worse, or when it would cast doubt on "No differences". */
export function cellByCell(w: WorkbookDiff): string {
  if (w.same) return "";
  const different = w.sheets.reduce((sum, { counts: n, columns, rows }) => {
    const inRows = (n.rowsAdded + n.rowsRemoved) * columns.length;
    const inColumns = (n.columnsAdded + n.columnsRemoved) * (rows.length + 1);
    return sum + n.cells + n.results + n.written + n.columnsRenamed + inRows + inColumns;
  }, 0);
  return w.byPosition > different * 1.5 ? `Without matching rows and columns first, ${plural(w.byPosition, "cell")} would look changed.` : "";
}
