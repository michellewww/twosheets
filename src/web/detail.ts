import { inSentence } from "../core/facts.ts";
import { plural } from "../core/summary.ts";
import { plainNumber, tidyDate, tidyNumber, writtenAmount, writtenNumber } from "../core/value.ts";
import { rowName, showCell, showChange } from "../index.ts";
import type { CellDiff, ColumnDiff, RowDiff } from "../index.ts";
import { h } from "./dom.ts";
import type { Place } from "./grid.ts";
import type { Table } from "./layout.ts";
import { shorten, wordDiff } from "./words.ts";

const percent = new Intl.NumberFormat("en-US", { maximumFractionDigits: 1 });

/** Digits after the decimal point, so that 9.90 less 9.50 reads "0.40". */
const decimals = (s: string): number => (/\.(\d+)\D*$|,(\d{1,2})\D*$/.exec(s)?.slice(1).find(Boolean) ?? "").length;

/** The number in "26 mg/l" or "$45". Codes such as "KT-101", "Room 12" and "v1.2" are no amounts, although they hold digits. */
const amountOf = (s: string): number | null => plainNumber(s) ?? (/^[\d(+−-]/.test(s) ? writtenNumber(s) : (writtenAmount(s)?.value ?? null));

const unitOf = (s: string): string => s.replace(/[\d\s.,'’()+−-]/g, "");

/** How far apart two numbers or dates are, such as "+0.40 (+4.2%)" or "7 days later". */
function difference(old: string, now: string): string {
  const x = amountOf(old);
  const y = amountOf(now);
  if (x !== null && y !== null && unitOf(old) === unitOf(now)) {
    const by = tidyNumber(y - x);
    if (by === 0) return "";
    const sign = by > 0 ? "+" : "−";
    if (old.includes("%")) return `${sign}${percent.format(Math.abs(by) * 100)} percentage points`;
    const digits = Math.min(6, Math.max(decimals(old), decimals(now)));
    const size = Math.abs(by).toLocaleString("en-US", { minimumFractionDigits: digits, maximumFractionDigits: 6 });
    const share = x === 0 ? "0" : percent.format(Math.abs(by / x) * 100);
    return `${sign}${size}${share === "0" ? "" : ` (${sign}${share}%)`}`;
  }
  const from = tidyDate(old);
  const to = tidyDate(now);
  if (!from || !to) return "";
  const days = Math.round((Date.parse(to.slice(0, 10)) - Date.parse(from.slice(0, 10))) / 86_400_000);
  return days === 0 ? "" : `${plural(Math.abs(days), "day")} ${days > 0 ? "later" : "earlier"}`;
}

const quiet = (text: string): HTMLElement => h("span", { class: "where" }, text);

/** Where a cell is, such as "Price of KT-101 (row 3, was row 2)". */
function whereIs({ d, a, b }: Table, row: RowDiff, column: ColumnDiff): HTMLElement {
  const old = row.a < 0 ? 0 : a.rowNumbers[row.a];
  const now = row.b < 0 ? 0 : b.rowNumbers[row.b];
  const name = inSentence(rowName(d, row, a, b));
  const position = old && now && old !== now ? `row ${now}, was row ${old}` : `row ${now || old}`;
  return h("span", { class: "where" }, h("strong", {}, inSentence(column.name)), name.startsWith("row ") ? ` in ${position}` : ` of ${name} (${position})`);
}

/** What a formula gave before and what it gives now. */
function results(old: string, now: string): string {
  if (old.startsWith("=") || now.startsWith("=")) return "";
  return old === now ? `Result: still ${now || "empty"}` : `Result: ${old || "empty"} → ${now || "empty"}`;
}

function changedCell({ d, a, b }: Table, row: RowDiff, column: ColumnDiff, cell: CellDiff): HTMLElement[] {
  const { old, now } = showChange(d, row, cell, a, b);
  const by = cell.kind === "written" ? "" : difference(old, now);
  const words = by ? null : wordDiff(old, now);
  const side = (which: "old" | "now", look: string, label: string, whole: string): HTMLElement => {
    const pieces = words ? shorten(words, 90, 90).map((s) => (s.same || !s[which] ? s[which] : h("mark", {}, s[which]))) : [whole || "empty"];
    return h("span", { class: `side ${look}` }, h("b", {}, label), h("span", { dir: "auto" }, ...pieces));
  };
  const before = showCell(a, row.a, column.a);
  const why = {
    value: "",
    formula: results(before, showCell(b, row.b, column.b)),
    overwritten: `The formula is gone. Its last result was ${before || "empty"}.`,
    result: "Calculated. It changed because something it uses changed.",
    written: "The same value, only written differently.",
  }[cell.kind];
  return [side("old", "was", "Before", old), side("now", "is", "After", now), ...(by ? [h("span", {}, by)] : []), ...(why ? [quiet(why)] : [])];
}

function otherCell({ a, b }: Table, row: RowDiff, column: ColumnDiff): HTMLElement[] {
  const text = column.b >= 0 && row.b >= 0 ? showCell(b, row.b, column.b) : showCell(a, row.a, column.a);
  const news =
    row.kind === "added"
      ? "This row is new."
      : row.kind === "removed"
        ? "This row was removed."
        : row.moved
          ? "This row moved."
          : column.kind === "added"
            ? "This column is new."
            : column.kind === "removed"
              ? "This column was removed."
              : "";
  return [h("span", { class: "side", dir: "auto" }, text || "empty"), ...(news ? [quiet(news)] : [])];
}

/** Says everything about one cell: where it is, what it was before and what it is now. */
export function describeCell(table: Table, { row, column: n, cell }: Place): HTMLElement[] {
  const column = table.d.columns[n];
  return [whereIs(table, row, column), ...(cell ? changedCell(table, row, column, cell) : otherCell(table, row, column))];
}
