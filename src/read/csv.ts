import type { Sheet, Value, Workbook } from "../core/types.ts";

/** Finds the quote that ends a quoted cell. Two quotes in a row stand for one quote in the text. */
function closingQuote(text: string, start: number): number {
  let at = text.indexOf('"', start + 1);
  while (at >= 0 && text[at + 1] === '"') at = text.indexOf('"', at + 2);
  return at;
}

/** Splits text into rows and cells. Follows quotes, so a cell may hold separators and line breaks. */
function parse(text: string, separator: string, most = Infinity): string[][] {
  const rows: string[][] = [];
  let row: string[] = [];
  let i = 0;
  while (i < text.length && rows.length < most) {
    let cell = "";
    // Without a closing quote, the opening one is just a character. Otherwise it would swallow the rest of the file.
    const close = text[i] === '"' ? closingQuote(text, i) : -1;
    if (close >= 0) {
      cell = text.slice(i + 1, close).replaceAll('""', '"').replace(/\r\n?/g, "\n");
      i = close + 1;
    }
    // Text after a closing quote belongs to the cell as well.
    const from = i;
    while (i < text.length && text[i] !== separator && text[i] !== "\n" && text[i] !== "\r") i++;
    row.push(cell + text.slice(from, i));
    if (text[i] !== separator) {
      rows.push(row);
      row = [];
      if (text[i] === "\r" && text[i + 1] === "\n") i++;
    }
    i++;
  }
  if (row.length > 0) rows.push(row);
  return rows;
}

/** How evenly a character splits the lines into cells. Zero when it splits none. */
function evenness(text: string, separator: string): number {
  if (!text.includes(separator)) return 0;
  const rows = parse(text, separator, 100);
  const counts = new Map<number, number>();
  for (const { length } of rows) if (length > 1) counts.set(length, (counts.get(length) ?? 0) + 1);
  return Math.max(0, ...[...counts].map(([cells, times]) => (times / rows.length) * (1 + Math.min(cells, 20) / 40)));
}

function findSeparator(text: string): string {
  const head = text.slice(0, 100_000);
  // In "1,50;2,75", "Lee, Ann;12" and "red | blue;7", all commas and bars belong to the text.
  const unquoted = head.replace(/"[^"]*"/g, "");
  const comma = /(^|\D),(?! )|,[^\d ]/m.test(unquoted) ? 1 : 0.5;
  const bar = /\|(?! )/.test(unquoted) ? 0.99 : 0.5;
  const weights: [string, number][] = [[",", comma], ["\t", 1.01], [";", 0.99], ["|", bar]];
  const scores = weights.map(([separator, weight]) => evenness(head, separator) * weight);
  return weights[scores.indexOf(Math.max(...scores))][0];
}

/** Excel and many shops write ="00123" to keep the zeros in front of a number. */
function withoutFormula(cell: string): string {
  return cell.startsWith('="') && closingQuote(cell, 1) === cell.length - 1 ? cell.slice(2, -1).replaceAll('""', '"') : cell;
}

/** Reads CSV, TSV or cells pasted from a spreadsheet. Everything stays text. */
export function readCsv(source: string, name: string): Workbook {
  // Programs from the days of MS-DOS mark the end of a file with "\x1a".
  let text = source.replace(/^\ufeff/, "").replace(/\x1a$/, "").replaceAll("\0", "");
  // Excel uses such a first line to choose the separator, and does not show it.
  const told = /^"?sep=([^"\r\n])"?(\r\n?|\n)/i.exec(text);
  if (told) text = text.slice(told[0].length);
  const sheet: Sheet = { name: name.replace(/\.[a-z]{1,4}$/i, ""), rows: [], rowNumbers: [], width: 0 };
  parse(text, told?.[1] ?? findSeparator(text)).forEach((cells, r) => {
    const row: Value[] = cells.map((cell) => withoutFormula(cell) || null);
    while (row.length > 0 && row[row.length - 1] === null) row.pop();
    if (row.length === 0) return;
    sheet.rows.push(row);
    sheet.rowNumbers.push(r + 1);
    sheet.width = Math.max(sheet.width, row.length);
  });
  return { name, type: "csv", sheets: [sheet] };
}
