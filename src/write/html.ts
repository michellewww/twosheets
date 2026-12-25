import { columnsThat, facts, hasNames, listNames, matchText, patternText, quote } from "../core/facts.ts";
import { columnLetters } from "../core/format.ts";
import { showCell, showChange } from "../core/show.ts";
import { headline, plural, remarks } from "../core/summary.ts";
import type { CellDiff, ColumnDiff, RowDiff, Sheet, SheetDiff, Workbook, WorkbookDiff } from "../core/types.ts";
import {
  LIGHT,
  LONG_TEXT,
  MARKS,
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
import type { Mark } from "./report.ts";

/** Changed rows for one sheet, and for all of them. More would make the page slow. */
const MOST_ROWS = 2000;
const MOST_ROWS_IN_ALL = 6000;
const MOST_COLUMNS = 60;
/** Columns that fit on a sheet of paper, upright and in landscape. */
const MOST_UPRIGHT = 6;
const MOST_ON_PAPER = 12;
/** The symbol and the two row numbers stand before the columns of the sheet. */
const OWN_COLUMNS = 3;

const DARK: typeof LIGHT = {
  page: "11161b",
  surface: "181e25",
  line: "2b343e",
  text: "e7ebf0",
  quiet: "9aa7b4",
  old: "ff9c91",
  oldTint: "3a1d1b",
  new: "8fb8ff",
  newTint: "172a45",
  changedTint: "3a320f",
  moved: "c9adff",
  movedTint: "2b2140",
};

const colors = (theme: typeof LIGHT): string => Object.entries(theme).map(([name, color]) => `--${name}: #${color};`).join(" ");

const STYLE = `
:root { color-scheme: light dark; ${colors(LIGHT)} }
@media screen and (prefers-color-scheme: dark) { :root { ${colors(DARK)} } }
* { box-sizing: border-box; }
body { margin: 0; background: var(--page); color: var(--text); font: 15px/1.5 system-ui, -apple-system, "Segoe UI", Roboto, Arial, sans-serif; font-variant-numeric: tabular-nums; -webkit-text-size-adjust: 100%; text-size-adjust: 100%; }
main { width: fit-content; min-width: min(100% - 3rem, 58rem); max-width: calc(100% - 3rem); margin: 2rem auto; padding: 2.5rem 3rem; background: var(--surface); border: 1px solid var(--line); }
h1, h2, p, ul, dl { margin: 0; max-width: 48rem; overflow-wrap: anywhere; }
h1 { margin: 1.25rem 0 .5rem; font-size: 1.45rem; line-height: 1.35; font-weight: 600; text-wrap: balance; }
h2 { font-size: 1.2rem; line-height: 1.35; font-weight: 600; }
ul { padding: 0; list-style: none; }
dd { margin: 0; }
del { color: var(--old); text-decoration: line-through; }
ins { color: var(--new); text-decoration: none; }
.files { display: grid; grid-template-columns: auto 1fr; column-gap: 1rem; }
.files dt, .aside, .legend, footer { color: var(--quiet); }
.files dd { font-weight: 600; }
.files .old { color: var(--old); }
.files .new { color: var(--new); }
.legend { display: flex; flex-wrap: wrap; gap: .15rem 1.25rem; margin-top: 1rem; font-size: .85rem; }
.contents { display: grid; grid-template-columns: fit-content(16rem) 1fr; gap: .3rem 1.25rem; margin-top: 1.75rem; }
.contents a { color: inherit; font-weight: 600; text-underline-offset: .2em; text-decoration-color: var(--quiet); }
section { margin-top: 2.25rem; padding-top: 1.75rem; border-top: 1px solid var(--line); }
.facts { margin-top: .5rem; }
.symbol { display: inline-block; min-width: 1.5em; padding: 0 .3em; text-align: center; font-weight: 600; }
.symbol.new { color: var(--new); background: var(--newTint); }
.symbol.old { color: var(--old); background: var(--oldTint); }
.symbol.moved { color: var(--moved); background: var(--movedTint); }
.symbol.changed { background: var(--changedTint); }
.scroll { position: relative; margin-top: 1.25rem; overflow-x: auto; overflow-y: clip; }
.scroll:focus-visible { outline: 2px solid var(--new); outline-offset: 3px; }
table { width: max-content; border-collapse: separate; border-spacing: 0; font-size: 13px; line-height: 1.45; }
th, td { max-width: 22rem; padding: .3rem .65rem; border-bottom: 1px solid var(--line); font-weight: 400; text-align: start; vertical-align: top; white-space: pre-wrap; overflow-wrap: anywhere; }
th, td, del, ins, dd, h2 { unicode-bidi: plaintext; }
thead th { position: sticky; top: 0; z-index: 1; background: var(--surface); border-bottom-color: var(--quiet); color: var(--quiet); font-weight: 600; vertical-align: bottom; }
.n { text-align: right; }
.at { color: var(--quiet); }
.mark { width: 2.5rem; min-width: 2.5rem; padding-inline: .2rem; text-align: center; font-weight: 600; }
.mark, .pin { position: sticky; left: 0; background: var(--surface); }
.pin { left: 2.5rem; max-width: 14rem; border-right: 1px solid var(--line); }
thead .mark, thead .pin { z-index: 2; }
tr.new > *, td.new, th.new { color: var(--new); background: var(--newTint); }
tr.old > *, td.old, th.old { color: var(--old); background: var(--oldTint); }
tr.moved > .mark, tr.moved > .at, th.moved { color: var(--moved); background: var(--movedTint); }
tr.changed > .mark, th.changed, .edit { background: var(--changedTint); }
.edit ins { font-weight: 600; }
.follow del { color: var(--quiet); }
.follow ins { color: inherit; }
tr.same > * { color: var(--quiet); }
.gap td { padding-block: .1rem; background: var(--page); color: var(--quiet); font-size: 12px; }
.gap span { position: sticky; left: .65rem; }
footer { margin-top: 2.5rem; font-size: .85rem; }
.paper { display: none; }
.sr { position: absolute; width: 1px; height: 1px; overflow: hidden; clip-path: inset(50%); white-space: nowrap; user-select: none; }
@media (max-width: 40rem) {
  main { min-width: 100%; max-width: 100%; margin: 0; padding: 1.25rem 1rem 2rem; border: 0; }
  h1 { font-size: 1.3rem; }
  .contents { grid-template-columns: 1fr; gap: 0; }
  .contents dd { margin-bottom: .6rem; }
  .pin { max-width: 8rem; }
}
@media print {
  @page { margin: 14mm; }
  body { background: none; font-size: 10pt; print-color-adjust: exact; -webkit-print-color-adjust: exact; }
  main { width: auto; min-width: 0; max-width: none; margin: 0; padding: 0; border: 0; }
  section > :not(.scroll) { break-after: avoid; }
  .scroll { overflow: visible; }
  .paper { display: block; }
  table { width: auto; font-size: 8pt; }
  th, td { max-width: 14rem; padding-inline: .5rem; overflow-wrap: break-word; }
  thead th, .mark, .pin { position: static; background: none; }
  .pin { min-width: 7em; border-right: 0; }
  .n, .n del, .n ins { white-space: nowrap; }
  .n.edit, .n.follow { white-space: normal; }
  tr { break-inside: avoid; }
}
`;

const ESCAPES: Record<string, string> = { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" };

/** Characters that a page must not contain. They become signs that people can see, such as "␇". */
const FORBIDDEN = /[\x00-\x08\x0b-\x1f\x7f-\x9f\ufdd0-\ufdef\ufffe\uffff]/g;
const sign = (c: string): string => (c < " " ? String.fromCharCode(0x2400 + c.charCodeAt(0)) : "\ufffd");

/** Makes text from a file safe to put anywhere in the page. */
const escapeHtml = (text: string): string => text.replace(/[&<>"']/g, (c) => ESCAPES[c]).replace(FORBIDDEN, sign);

/** Text that only screen readers say. */
const say = (text: string): string => `<span class="sr">${text}</span>`;

const sheetId = (index: number): string => `sheet-${index + 1}`;

const symbol = (mark: Mark): string => (mark.symbol ? `<span aria-hidden="true">${mark.symbol}</span>` : "");

/** Sentences below each other. */
function bullets(texts: string[]): string {
  return texts.length > 0 ? `<ul class="facts">${texts.map((text) => `<li>${escapeHtml(text)}</li>`).join("")}</ul>` : "";
}

/** Sentences in one quiet line. */
function note(texts: string[]): string {
  return texts.length > 0 ? `<p class="aside facts">${escapeHtml(texts.join(" "))}</p>` : "";
}

/** The start of a table cell. */
function cellTag(tag: "th" | "td", scope: "row" | "col" | "", classes: (string | null | undefined | false)[]): string {
  const names = classes.filter(Boolean).join(" ");
  return `<${tag}${scope ? ` scope="${scope}"` : ""}${names ? ` class="${names}"` : ""}>`;
}

/** Rows that are not shown one by one. */
interface Gap {
  unchanged: number;
  changed: number;
}

/** The changed rows with one unchanged row around them. Everything else becomes a gap. */
function excerpt(rows: RowDiff[], picked: Set<RowDiff>): (RowDiff | Gap)[] {
  const out: (RowDiff | Gap)[] = [];
  let hidden: RowDiff[] = [];
  const close = (): void => {
    const changed = hidden.filter(hasChange).length;
    // A single row takes no more space than the line that says it is missing.
    if (hidden.length === 1 && changed === 0) out.push(hidden[0]);
    else if (hidden.length > 0) out.push({ unchanged: hidden.length - changed, changed });
    hidden = [];
  };
  rows.forEach((row, i) => {
    const near = picked.has(rows[i - 1]) || picked.has(rows[i + 1]);
    if (picked.has(row) || (near && !hasChange(row))) {
      close();
      out.push(row);
    } else hidden.push(row);
  });
  close();
  return out;
}

function gapText({ unchanged, changed }: Gap): string {
  if (changed === 0) return plural(unchanged, "unchanged row");
  const more = `${plural(changed, "changed row")} that ${changed === 1 ? "is" : "are"} not shown`;
  return unchanged === 0 ? more : `${plural(unchanged, "unchanged row")} and ${more}`;
}

function changedCell(d: SheetDiff, row: RowDiff, cell: CellDiff, a: Sheet, b: Sheet): string {
  const shown = showChange(d, row, cell, a, b);
  const { old, now } = shortenBoth(shown.old, shown.now, LONG_TEXT);
  const before = old ? `<del>${say("before ")}${escapeHtml(old)}</del>${now ? between(old, now) : ""}` : "";
  return before + (now ? `<ins>${say("now ")}${escapeHtml(now)}</ins>` : say(" now empty"));
}

function rowHtml(d: SheetDiff, row: RowDiff, columns: number[], right: Set<number>, a: Sheet, b: Sheet): string {
  const mark = markOf(row);
  const changes = new Map(row.cells.map((cell) => [cell.column, cell]));
  const inBoth = row.a >= 0 && row.b >= 0;
  const cells = columns.map((n) => {
    const change = changes.get(n);
    const place = placeOf(row, d.columns[n], a, b);
    const tag = d.key.includes(n) ? "th" : "td";
    // Rows that only one of the files has are coloured as a whole.
    const tone = change ? (isEdit(change) ? "edit" : "follow") : inBoth && place?.tone;
    const start = cellTag(tag, tag === "th" ? "row" : "", [right.has(n) && "n", n === d.key[0] && "pin", tone]);
    const text = place ? shorten(showCell(place.sheet, place.row, place.column), LONG_TEXT) : "";
    return `${start}${change ? changedCell(d, row, change, a, b) : escapeHtml(text)}</${tag}>`;
  });
  return (
    `<tr class="${hasChange(row) ? mark.tone : "same"}"><th scope="row" class="mark">${symbol(mark)}${say(mark.word)}</th>` +
    `<td class="n at">${row.a < 0 ? "" : a.rowNumbers[row.a]}</td><td class="n at">${row.b < 0 ? "" : b.rowNumbers[row.b]}</td>${cells.join("")}</tr>`
  );
}

function columnTitle(c: ColumnDiff, right: boolean, pinned: boolean): string {
  const mark = columnMark(c);
  const { old, now } = columnNames(c);
  const name = old ? `<del>${say("before ")}${escapeHtml(old)}</del> <ins>${say("now ")}${escapeHtml(now)}</ins>` : escapeHtml(now);
  const before = mark && !old ? `${symbol(mark)} ` : "";
  const more = mark ? say(` (column ${old ? "renamed" : mark.word})`) : "";
  return `${cellTag("th", "col", [right && "n", pinned && "pin", mark?.tone])}${before}${name}${c.ignored ? "\n(not compared)" : ""}${more}</th>`;
}

/** Sheets that only one of the files has are not shown row by row. */
const hasTable = (d: SheetDiff): boolean => d.a >= 0 && d.b >= 0 && d.rows.some(hasChange);

/** Rules for printing. Without them, wide tables would lose their last columns, whether these changed or not. */
function paperStyle(changed: SheetDiff[]): string {
  const hidden = changed.flatMap((d, i) => {
    if (!hasTable(d)) return [];
    const fitting = new Set(pickColumns(d, MOST_ON_PAPER));
    const places = pickColumns(d, MOST_COLUMNS).map((n, place) => (fitting.has(n) ? 0 : OWN_COLUMNS + place + 1));
    return places.filter(Boolean).map((place) => `#${sheetId(i)} tr > :nth-child(${place})`);
  });
  const isWide = changed.some((d) => hasTable(d) && d.columns.length > MOST_UPRIGHT);
  return `${isWide ? "@page { size: landscape; }\n" : ""}${hidden.length > 0 ? `@media print { ${hidden.join(", ")} { display: none; } }\n` : ""}`;
}

/** The columns that mostly hold numbers or dates. */
function rightColumns(d: SheetDiff, rows: RowDiff[], columns: number[], a: Sheet, b: Sheet): Set<number> {
  const sample = rows.slice(0, 300);
  return new Set(
    columns.filter((n) => {
      const values = sample.flatMap((row) => {
        const place = placeOf(row, d.columns[n], a, b);
        const value = place && place.sheet.rows[place.row][place.column];
        return value === null || value === undefined ? [] : [value];
      });
      return values.length > 0 && values.filter(standsRight).length >= values.length / 2;
    }),
  );
}

function table(d: SheetDiff, a: Sheet, b: Sheet, mostRows: number): string {
  const columns = pickColumns(d, MOST_COLUMNS);
  const picked = pickRows(d, mostRows);
  const lines = excerpt(d.rows, picked);
  const right = rightColumns(d, [...picked], columns, a, b);
  const body = lines.map((line) =>
    "kind" in line ? rowHtml(d, line, columns, right, a, b) : `<tr class="gap"><td colspan="${columns.length + OWN_COLUMNS}"><span>${gapText(line)}</span></td></tr>`,
  );
  return [
    note([matchText(d), ...limits(d, picked.size, columns.length)].filter(Boolean)),
    columns.length > MOST_ON_PAPER ? `<p class="aside paper">There is only room for ${MOST_ON_PAPER} columns on paper, so the ones with changes come first.</p>` : "",
    `<div class="scroll" role="region" aria-label="Changed rows in ${escapeHtml(d.name)}" tabindex="0">`,
    `<table><thead><tr><th scope="col" class="mark">${say("What happened")}</th><th scope="col" class="n">Row\nbefore</th><th scope="col" class="n">Row\nafter</th>`,
    ...columns.map((n) => columnTitle(d.columns[n], right.has(n), n === d.key[0])),
    "</tr></thead>\n<tbody>",
    body.join("\n"),
    "</tbody></table></div>",
  ].join("");
}

/** Changes to whole columns, one line for each kind. */
function columnFacts(d: SheetDiff): string[] {
  const fact = (what: string, columns: ColumnDiff[], name: (c: ColumnDiff) => string): string[] =>
    columns.length > 0 ? [`${columns.length === 1 ? "Column" : "Columns"} ${what}: ${listNames(columns.map(name), "columns")}`] : [];
  const name = (c: ColumnDiff): string => (hasNames(d) ? quote(c.name) : c.name);
  return [
    ...fact("added", columnsThat(d, "added"), name),
    ...fact("removed", columnsThat(d, "removed"), name),
    ...fact("renamed", columnsThat(d, "renamed"), (c) => `${quote(columnNames(c).old)} is now ${quote(columnNames(c).now)}`),
    ...fact("moved", columnsThat(d, "moved"), (c) => `${name(c)} from ${columnLetters(c.a)} to ${columnLetters(c.b)}`),
  ];
}

/** One changed sheet. When it is the only one, the top of the page has already said the headline. */
function section(w: WorkbookDiff, d: SheetDiff, id: string, a: Workbook, b: Workbook, only: boolean, mostRows: number): string {
  const isFile = a.type === "csv" && b.type === "csv";
  const texts = [
    ...sheetFacts(w, d, a, b),
    ...(only ? [] : remarks(d)),
    ...columnFacts(d),
    ...d.patterns.map((p) => patternText(d, p)),
  ];
  return [
    `<section id="${id}">`,
    isFile ? "" : `<h2>${escapeHtml(d.name)}</h2>`,
    only ? "" : `<p>${escapeHtml(headline(d))}</p>`,
    bullets(texts),
    hasTable(d) ? table(d, a.sheets[d.a], b.sheets[d.b], mostRows) : note([matchText(d)].filter(Boolean)),
    "</section>",
  ].join("");
}

/** Says which sheets were compared without finding anything. */
function unchanged(sheets: SheetDiff[]): string {
  const names = (found: SheetDiff[]): string => listNames(found.map((d) => quote(d.name)), "sheets");
  const same = sheets.filter((d) => d.counts.written === 0);
  const rewritten = sheets.filter((d) => d.counts.written > 0);
  return bullets([
    ...(same.length > 0 ? [`No differences in ${names(same)}.`] : []),
    ...(rewritten.length > 0 ? [`Same data, but some values are written differently in ${names(rewritten)}.`] : []),
  ]);
}

/** Makes a single web page with the changes, to send by email or keep. */
export function writeHtml(w: WorkbookDiff, a: Workbook, b: Workbook): string {
  const changed = w.sheets.filter((d) => d.kind !== "same" || isRenamed(w, d));
  const only = changed.length === 1 && headline(changed[0]) === headline(w);
  const tables = changed.filter(hasTable);
  const mostRows = Math.min(MOST_ROWS, fairShare(tables.map((d) => d.rows.filter(hasChange).length), MOST_ROWS_IN_ALL));
  const contents = changed.map((d, n) => {
    const text = [headline(d), ...sheetFacts(w, d, a, b)].join(" ");
    return `<dt><a href="#${sheetId(n)}">${escapeHtml(d.name)}</a></dt><dd>${escapeHtml(text)}</dd>`;
  });
  // A line should not end between a number and its word.
  const title = escapeHtml(headline(w)).replace(/(\d) /g, "$1\u00a0");
  const legend = MARKS.map((mark) => `<li><span class="symbol ${mark.tone}" aria-hidden="true">${mark.symbol}</span> ${mark.word}</li>`);
  return [
    "<!doctype html>",
    '<html lang="en">',
    "<head>",
    '<meta charset="utf-8">',
    `<meta http-equiv="Content-Security-Policy" content="default-src 'none'; style-src 'unsafe-inline'; base-uri 'none'; form-action 'none'">`,
    '<meta name="viewport" content="width=device-width, initial-scale=1">',
    `<title>What changed: ${escapeHtml(a.name)} → ${escapeHtml(b.name)}</title>`,
    `<style>${STYLE}${paperStyle(changed)}</style>`,
    "</head>",
    "<body>",
    "<main>",
    "<header>",
    `<dl class="files"><dt>Old file</dt><dd class="old">${escapeHtml(a.name)}</dd><dt>New file</dt><dd class="new">${escapeHtml(b.name)}</dd></dl>`,
    `<h1>${title}</h1>`,
    bullets(facts(w).map((fact) => fact.text)),
    changed.length > 1 ? `<nav aria-label="Changed sheets"><dl class="contents">${contents.join("")}</dl></nav>` : "",
    changed.length > 0 ? unchanged(w.sheets.filter((d) => !changed.includes(d))) : "",
    tables.length > 0 ? `<ul class="legend">${legend.join("")}</ul>` : "",
    "</header>",
    ...changed.map((d, n) => section(w, d, sheetId(n), a, b, only, mostRows)),
    "<footer>Made with Twosheets</footer>",
    "</main>",
    "</body>",
    "</html>",
    "",
  ].join("\n");
}
