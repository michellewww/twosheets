import { columnLetters } from "../core/format.ts";
import { showCell, showChange } from "../index.ts";
import type { ColumnDiff, RowDiff, Sheet, SheetDiff } from "../index.ts";
import { standsRight } from "../write/report.ts";

/** A compared sheet together with its old and its new version. */
export interface Table {
  d: SheetDiff;
  a: Sheet;
  b: Sheet;
}

/** Where everything stands in the grid, in pixels. */
export interface Layout {
  widths: number[];
  /** Where each column starts. */
  lefts: number[];
  /** Columns that stand on the right, so that the digits of their numbers line up. */
  right: boolean[];
  /** 1 when the first column stays in view while people scroll sideways, or else 0. */
  frozen: number;
  /** The width of a column with row numbers, and the names of both of them. */
  numberWidth: number;
  sides: string[];
}

/** The width of the column with the signs. */
export const SIGN = 28;
const WIDEST = 340;
/** Texts are measured up to this length. */
const LONGEST = 240;
/** Long names, such as the questions of a survey, are cut when the values below them are short. */
const WIDEST_NAME = 240;
/** Arabic and Hebrew start on the right. */
const RIGHT_TO_LEFT = /^[^\p{L}]*[\u0590-\u08ff]/u;

export function titleOf(column: ColumnDiff): string {
  return column.kind === "renamed" ? `${column.oldName} → ${column.name}` : column.name;
}

/** Says without color what happened to a column. */
export function signOf({ kind, moved, ignored }: ColumnDiff): string {
  return ignored ? "" : kind === "added" ? "+" : kind === "removed" ? "−" : moved ? "↔" : "";
}

/** The column of the only text in a row, such as a title above the table or the name of a group. -1 when there is more in it. */
export function loneText({ d, a, b }: Table, row: RowDiff): number {
  let lone = -1;
  if (d.columns.length < 2) return lone;
  for (const [c, column] of d.columns.entries()) {
    const texts = [showCell(a, row.a, column.a), showCell(b, row.b, column.b)].filter(Boolean);
    if (texts.length === 0) continue;
    if (lone >= 0 || texts.some(standsRight)) return -1;
    lone = c;
  }
  return lone;
}

/** Takes texts from the changes and from rows all over the sheet, to see what each column has to hold. */
function sample(table: Table): Pick<Layout, "right"> & { texts: string[][] } {
  const { d, a, b } = table;
  const step = Math.max(1, Math.floor(d.rows.length / 300));
  const texts: string[][] = d.columns.map(() => []);
  const votes = d.columns.map(() => 0);
  let changed = 0;
  d.rows.forEach((row, r) => {
    const isListed = row.cells.length > 0 && changed < 400;
    if ((!isListed && r % step !== 0) || loneText(table, row) >= 0) return;
    if (isListed) {
      changed++;
      for (const cell of row.cells) {
        const { old, now } = showChange(d, row, cell, a, b);
        texts[cell.column].push(cell.kind === "written" ? now : `${old}  →  ${now}`);
      }
    }
    if (r % step !== 0) return;
    d.columns.forEach((column, c) => {
      const [sheet, line, at] = column.b >= 0 && row.b >= 0 ? [b, row.b, column.b] : [a, row.a, column.a];
      const text = showCell(sheet, line, at);
      if (!text) return;
      texts[c].push(text);
      votes[c] += standsRight(sheet.rows[line][at]) || RIGHT_TO_LEFT.test(text) ? 1 : -1;
    });
  });
  return { texts, right: votes.map((n) => n > 0) };
}

/** Chooses the widths of the columns for a grid that is drawn inside `host`. */
export function layOut(table: Table, host: HTMLElement): Layout {
  const { d, a, b } = table;
  const { texts, right } = sample(table);
  const paint = document.createElement("canvas").getContext("2d")!;
  const style = getComputedStyle(host);
  const plain = `${style.fontSize} ${style.fontFamily}`;
  const bold = `600 ${plain}`;
  const measure = (text: string, font: string): number => {
    paint.font = font;
    return paint.measureText(text).width;
  };

  const wished = d.columns.map((column, c) => {
    const name = measure(`${signOf(column)} ${titleOf(column)} ${columnLetters(column.b < 0 ? column.a : column.b)}`, bold) + 8;
    let widest = Math.min(name, column.kind === "renamed" ? WIDEST : WIDEST_NAME);
    for (const text of texts[c].sort((x, y) => y.length - x.length).slice(0, 5)) {
      // Formulas are set in a wider typeface.
      widest = Math.max(widest, measure(text.slice(0, LONGEST), text.startsWith("=") ? `${style.fontSize} monospace` : plain) * 1.04);
    }
    return Math.round(Math.max(widest + 26, 56));
  });
  let widths = wished.map((w) => Math.min(w, WIDEST));

  const highest = Math.max(a.rowNumbers.at(-1) ?? 0, b.rowNumbers.at(-1) ?? 0);
  const sides = host.clientWidth < 500 ? ["Old", "New"] : ["Before", "After"];
  const numberWidth = Math.ceil(Math.max(...[...sides, String(highest)].map((text) => measure(text, bold)))) + 10;
  // A name for each row stays in view, if there is room for it.
  const frozen = d.key.length === 1 && d.key[0] === 0 && widths[0] < host.clientWidth * 0.35 ? 1 : 0;

  // Free room goes to long texts first. Then narrow sheets may breathe a little.
  let left = SIGN + numberWidth * 2;
  let free = host.clientWidth - left - widths.reduce((sum, w) => sum + w, 0);
  widths = widths.map((w, c) => {
    const more = Math.max(0, Math.min(wished[c] - w, free));
    free -= more;
    return w + more;
  });
  const wanted = widths.reduce((sum, w) => sum + w, 0);
  const stretch = Math.min(1.35, Math.max(1, (host.clientWidth - left) / wanted));
  // Rounding the sum instead of each width lets the last column end exactly at the border.
  let sum = 0;
  widths = widths.map((w) => {
    const start = Math.floor(sum + 0.01);
    sum += w * stretch;
    return Math.floor(sum + 0.01) - start;
  });
  const lefts = widths.map((width) => {
    left += width;
    return left - width;
  });
  return { widths, lefts, right, frozen, numberWidth, sides };
}
