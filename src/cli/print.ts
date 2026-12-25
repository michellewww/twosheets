import { styleText } from "node:util";
import { cellByCell, columnsThat, facts, hasNames, matchText, patternText, WRONG_FILES } from "../core/facts.ts";
import { columnLetters } from "../core/format.ts";
import { list, plural } from "../core/summary.ts";
import { headline, headlineParts, rowName, showCell, showChange } from "../index.ts";
import type { CellDiff, CellKind, ColumnDiff, RowDiff, Sheet, SheetDiff, Workbook, WorkbookDiff } from "../index.ts";
import { clean, cut, cutPair, pad, quoted, textWidth } from "./text.ts";

type Style = Parameters<typeof styleText>[0];

export interface Look {
  color: boolean;
  /** Width of the terminal in letters, or Infinity when there is nothing to fit into. */
  width: number;
  /** List every change instead of stopping after a sensible number. */
  all: boolean;
  /** Git runs the tool, so options have to go into its settings. */
  git: boolean;
}

/** Nobody reads a longer list. The headline and the patterns say more. */
const ENOUGH = 100;
/** Names of columns that fit into one line without filling the whole screen. */
const MOST_NAMES = 20;

interface Mark {
  mark: string;
  style: Style;
}

const ADDED: Mark = { mark: "+", style: "blueBright" };
const REMOVED: Mark = { mark: "-", style: "red" };
const EDITED: Mark = { mark: "~", style: "yellow" };
const MOVED: Mark = { mark: "↕", style: "magenta" };

/** One line of the list. It is about a whole row or about a single cell. */
interface Line extends Mark {
  /** Empty when the line continues the row above it. */
  name: string;
  row?: string;
  cell?: { column: string; old: string; now: string; note: string };
}

const NOTES: Record<CellKind, string> = {
  value: "",
  formula: "",
  overwritten: " (no longer a formula)",
  result: " (calculated)",
  written: " (same value)",
};

export function paint(look: Look, style: Style, text: string): string {
  if (!look.color || text.trim() === "") return text;
  // Without this option, newer versions of Node decide for themselves whether color is welcome.
  return styleText(style, text, { validateStream: false });
}

/** The result for people: the gist first, then the changes sheet by sheet. */
export function describe(d: WorkbookDiff, a: Workbook, b: Workbook, look: Look): string {
  const changed = d.sheets.filter((s) => s.kind !== "same" || isRenamed(d, s) || (look.all && s.counts.written > 0));
  const same = d.sheets.filter((s) => !changed.includes(s) && s.counts.written === 0);
  const method = (s: SheetDiff): string => (s.kind === "same" ? "" : clean(matchText(s)));
  const methods = new Set(changed.map(method));
  const most = look.all ? Infinity : Math.max(10, Math.floor(ENOUGH / changed.length));

  const hasLooks = a.type !== "csv" || b.type !== "csv";
  const blocks = [summary(d, methods.size === 1 ? [...methods][0] : "", hasLooks, look)];
  let complete = true;
  for (const s of changed) {
    const { lines, hidden } = changes(s, a.sheets[s.a], b.sheets[s.b], most, look);
    if (methods.size > 1 && method(s)) lines.unshift(method(s));
    if (d.sheets.length > 1 || isRenamed(d, s)) lines.unshift(heading(d, s, a, b, look));
    blocks.push(lines);
    if (hidden > 0) complete = false;
  }
  if (changed.length > 0 && same.length > 0) blocks.push([`No differences in ${quoted(same.map((s) => s.name))}.`]);
  blocks.push(howToSeeMore(d, complete, look));
  return `${blocks.filter((lines) => lines.length > 0).map((lines) => lines.join("\n")).join("\n\n")}\n`;
}

function summary(d: WorkbookDiff, method: string, hasLooks: boolean, look: Look): string[] {
  const [first] = d.sheets;
  // A single new sheet can say more about itself than "1 sheet added".
  const alone = d.sheets.length === 1 && (first.a < 0 || first.b < 0);
  // Git knows that both files belong together.
  const about = facts(d).filter((fact) => !look.git || fact.text !== WRONG_FILES);
  return [
    paint(look, "bold", headline(alone ? first : d)),
    ...about.map((fact) => clean(fact.text)),
    d.same && hasLooks ? "Only contents are compared, not colors, charts or comments." : "",
    `${method} ${cellByCell(d)}`.trim(),
  ].filter(Boolean);
}

function isRenamed(d: WorkbookDiff, s: SheetDiff): boolean {
  return d.sheetsRenamed > 0 && s.name !== s.oldName;
}

function heading(d: WorkbookDiff, s: SheetDiff, a: Workbook, b: Workbook, look: Look): string {
  const sheet = b.sheets[s.b] ?? a.sheets[s.a];
  const about = [isRenamed(d, s) ? `was ${quoted([s.oldName])}` : "", sheet.hidden ? "hidden" : ""].filter(Boolean).join(", ");
  const name = paint(look, "bold", clean(s.name)) + (about ? ` (${about})` : "");
  const order = s.reordered && headlineParts(s).length > 0 ? " The rows are also in a different order." : "";
  return `${name}: ${headline(s)}${order}`;
}

/** Letters stand for the columns when a sheet has no row with names. */
function columnName(d: SheetDiff, column: ColumnDiff): string {
  return hasNames(d) ? clean(column.name) : `column ${column.name}`;
}

/** The patterns, columns and rows of one sheet, and how many changes are missing from the list. */
function changes(d: SheetDiff, a: Sheet, b: Sheet, most: number, look: Look): { lines: string[]; hidden: number } {
  const n = d.counts;
  const results = listsResults(d, look);
  const inBoth = n.cells + n.rowsAdded + n.rowsRemoved + n.rowsMoved + (results ? n.results : 0) + (look.all ? n.written : 0);
  const total = d.a < 0 || d.b < 0 ? d.rows.length : inBoth;

  // When the list gets too long, cells that follow a rule without exception make room for the others.
  const patterns = d.patterns.slice(0, 5);
  const clear = patterns.filter((p) => p.rows === p.of);
  const explained = clear.reduce((sum, p) => sum + p.rows, 0);
  const skipped = new Set(total > most && total > explained ? clear.map((p) => p.column) : []);
  const isListed = ({ kind, column }: CellDiff): boolean => {
    if (kind === "result") return results;
    if (kind === "written") return look.all;
    return kind !== "value" || !skipped.has(column);
  };

  const shown: Line[] = [];
  for (const line of rowLines(d, a, b, isListed)) {
    if (shown.length === most) break;
    shown.push(line);
  }
  const hidden = total - shown.length;
  const more = hidden - (skipped.size > 0 ? explained : 0);
  const columns = columnLines(d, look);
  const lines = [
    ...patterns.map((p) => clean(patternText(d, p)) + (skipped.has(p.column) ? " (not listed below)" : "")),
    ...columns.lines,
    ...align(shown, look),
  ];
  if (more > 0) lines.push(`  … ${plural(more, "more change")}`);
  return { lines, hidden: hidden + columns.hidden };
}

/** Results only follow from edits, so they are not listed next to them unless someone asks for everything. */
function listsResults(d: SheetDiff, look: Look): boolean {
  return look.all || d.counts.cells + d.counts.rowsAdded + d.counts.rowsRemoved === 0;
}

/** One line for each thing that happened to columns, and how many names are missing from them. */
function columnLines(d: SheetDiff, look: Look): { lines: string[]; hidden: number } {
  const lines: string[] = [];
  let hidden = 0;
  const add = ({ mark, style }: Mark, what: string, columns: ColumnDiff[], show: (c: ColumnDiff) => string): void => {
    if (columns.length === 0) return;
    const names = columns.slice(0, look.all ? Infinity : MOST_NAMES).map(show);
    const more = columns.length - names.length;
    hidden += more;
    const text = `${columns.length === 1 ? "Column" : "Columns"} ${what}: ${names.join(", ")}`;
    lines.push(`  ${paint(look, style, mark)} ${text}${more > 0 ? ` and ${plural(more, "more", "more")}` : ""}`);
  };
  // The names of all columns help to understand the rows of a new sheet, but letters would not.
  const ofKind = (kind: "added" | "removed"): ColumnDiff[] => (hasNames(d) ? d.columns.filter((c) => c.kind === kind && !c.ignored) : columnsThat(d, kind));
  add(ADDED, "added", ofKind("added"), (c) => clean(c.name));
  add(REMOVED, "removed", ofKind("removed"), (c) => clean(c.name));
  add(EDITED, "renamed", columnsThat(d, "renamed"), (c) => `${clean(c.oldName)} → ${clean(c.name)}`);
  add(MOVED, "moved", columnsThat(d, "moved"), (c) => `${clean(c.name)} (from ${columnLetters(c.a)} to ${columnLetters(c.b)})`);
  return { lines, hidden };
}

function* rowLines(d: SheetDiff, a: Sheet, b: Sheet, isListed: (cell: CellDiff) => boolean): Generator<Line> {
  for (const row of d.rows) {
    const cells = row.cells.filter(isListed);
    if (row.a >= 0 && row.b >= 0 && !row.moved && cells.length === 0) continue;
    let name = clean(rowName(d, row, a, b));
    if (row.a < 0) yield { ...ADDED, name, row: content(d, row, a, b) };
    if (row.b < 0) yield { ...REMOVED, name, row: content(d, row, a, b) };
    if (row.moved) {
      const from = `moved from row ${a.rowNumbers[row.a]} to row ${b.rowNumbers[row.b]}`;
      yield { ...MOVED, name, row: d.key.length > 0 ? from : `${from}: ${content(d, row, a, b)}` };
      name = "";
    }
    for (const [i, cell] of cells.entries()) {
      const { old, now } = showChange(d, row, cell, a, b);
      const column = columnName(d, d.columns[cell.column]);
      const mark = i === 0 ? EDITED.mark : " ";
      yield { ...EDITED, mark, name, cell: { column, old: clean(old) || "(empty)", now: clean(now) || "(empty)", note: NOTES[cell.kind] } };
      name = "";
    }
  }
}

/** The cells of a row, without the key that already names it. */
function content(d: SheetDiff, row: RowDiff, a: Sheet, b: Sheet): string {
  const cells = d.columns.map((c, k) => {
    if (c.ignored || d.key.includes(k)) return "";
    return row.b >= 0 ? showCell(b, row.b, c.b) : showCell(a, row.a, c.a);
  });
  return cells.filter(Boolean).map(clean).join(" · ");
}

/** Lines up names, columns and values, and cuts what is too long for the terminal. */
function align(lines: Line[], look: Look): string[] {
  // One very long text should not push all the others to the right, so it does not count.
  const widest = (texts: string[], most: number): number =>
    texts.map(textWidth).reduce((widest, width) => (width <= most ? Math.max(widest, width) : widest), 0);
  const names = lines.map((line) => cut(line.name, Math.max(12, Math.floor(look.width / 4))));
  const columns = lines.map((line) => cut(line.cell?.column ?? "", Math.max(12, Math.floor(look.width / 5))));
  const nameWidth = widest(names, 50);
  const columnWidth = widest(columns, 40);
  const oldWidth = widest(lines.map((line) => line.cell?.old ?? ""), 20);

  return lines.map(({ mark, style, row = "", cell }, i) => {
    const start = `  ${paint(look, style, mark)} ${paint(look, "bold", pad(names[i], nameWidth))}  `;
    const left = 6 + Math.max(nameWidth, textWidth(names[i]));
    if (!cell) return `${start}${paint(look, style, cut(row, look.width - left))}`.trimEnd();
    const room = look.width - left - Math.max(columnWidth, textWidth(columns[i])) - 5 - cell.note.length;
    const [old, now] = cutPair(pad(cell.old, oldWidth), cell.now, Math.max(20, room));
    const change = `${paint(look, REMOVED.style, old)} ${paint(look, "dim", "→")} ${paint(look, ADDED.style, now)}`;
    return `${start}${pad(columns[i], columnWidth)}  ${change}${paint(look, "dim", cell.note)}`;
  });
}

function howToSeeMore(d: WorkbookDiff, complete: boolean, look: Look): string[] {
  if (look.all) return [];
  if (look.git) return complete ? [] : ["To list every change, add --all to the git setting diff.twosheets.command."];
  const missing = [
    complete ? "" : "every change",
    d.sheets.some((s) => s.counts.results > 0 && !listsResults(s, look)) ? "the calculated results" : "",
    d.counts.written > 0 ? "the values that are only written differently" : "",
  ].filter(Boolean);
  return missing.length > 0 ? [paint(look, "dim", `Use --all to list ${list(missing)}.`)] : [];
}
