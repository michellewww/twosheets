import { display } from "../core/format.ts";
import type { Sheet, Value, Workbook } from "../core/types.ts";
import { roomForCells, SheetBuilder } from "./builder.ts";
import { clockText, isoText } from "./dates.ts";
import { DAMAGED, NOT_A_SPREADSHEET } from "./problems.ts";
import { Xml } from "./xml.ts";
import type { Zip } from "./zip.ts";

/** Reads how often something is repeated, or how many cells it covers. */
function countOf(xml: Xml, attribute: string): number {
  const n = Number(xml.attr(attribute));
  return n >= 1 ? Math.floor(n) : 1;
}

/** Parts of a cell that are not its text: comments, pictures, footnotes and small reading aids. */
const NOT_TEXT = new Set(["annotation", "frame", "note", "ruby-text"]);

function paragraph(xml: Xml): string {
  const { name, kind } = xml;
  if (kind !== "open") return "";
  let out = "";
  do {
    if (NOT_TEXT.has(xml.name)) xml.skip();
    else if (xml.kind !== "close") {
      // Longer gaps do not matter, but a short file could ask for billions of spaces.
      if (xml.name === "s") out += " ".repeat(Math.min(countOf(xml, "c"), 255));
      else if (xml.name === "tab") out += "\t";
      else if (xml.name === "line-break") out += "\n";
    }
    out += xml.text();
  } while (xml.next() && !xml.closes(name));
  return out;
}

/** Reads the text of a cell. Every paragraph becomes a line. */
function cellText(xml: Xml): string {
  if (xml.kind !== "open") return "";
  const { name } = xml;
  const lines: string[] = [];
  while (xml.next() && !xml.closes(name)) {
    if (xml.name === "p" || xml.name === "h") lines.push(paragraph(xml));
    else xml.skip();
  }
  return lines.join("\n");
}

const digitsOf = (text: string): string => text.replace(/\D/g, "");

/** Works out a number format from what the cell shows, such as "12.50%" or "$1,200.00". */
function formatOf(value: number, shown: string): string {
  if (shown === String(value) || shown.length > 40) return "";
  const m = /^-?([^\d.,-]*)-?([\d.,'’\s]*\d)(\D*)$/.exec(shown.trim());
  if (!m) return "";
  const [, before, digits, after] = m;
  const literal = (text: string): string => (/[^()"%]/.test(text) ? `"${text.replace(/[()"%]/g, "")}"` : "");
  // "1.234" can be a bit more than one or more than a thousand, so the value has to decide.
  for (const decimals of [/[.,](\d+)$/.exec(digits)?.[1].length ?? 0, 0]) {
    const whole = decimals > 0 ? digits.slice(0, -decimals - 1) : digits;
    const number = `${/\d\D\d{3}$/.test(whole) ? "#,##0" : "0"}${decimals > 0 ? `.${"0".repeat(decimals)}` : ""}`;
    const code = `${literal(before)}${number}${after.includes("%") ? "%" : ""}${literal(after)}`;
    if (digitsOf(display(value, code)) === digitsOf(digits)) return code === "0" ? "" : code;
  }
  return "";
}

/** "PT13H45M00S" becomes "13:45". */
function durationText(text: string): string {
  const m = /^(-?)P(?:(\d+)D)?(?:T(?:(\d+)H)?(?:(\d+)M)?(?:(\d+(?:[.,]\d+)?)S)?)?$/.exec(text);
  if (!m) return text;
  const [, sign, days = "0", hours = "0", minutes = "0", seconds = "0"] = m;
  const clock = clockText(((Number(days) * 24 + Number(hours)) * 60 + Number(minutes)) * 60 + Number(seconds.replace(",", ".")));
  return clock ? sign + clock : text;
}

const REFERENCE = /^(\$?(?:'(?:[^']|'')*'(?:#\$?[^.]*)?|[^.':]*))\.([^:]+)(?::(\$?(?:'(?:[^']|'')*'|[^.':]*))\.(.+))?$/;

/** "$Prices.A1:.B2" becomes "Prices!A1:B2". */
function plainReference(text: string): string {
  const m = REFERENCE.exec(text);
  if (!m) return text;
  const [first, last] = [m[1], m[3] ?? ""].map((sheet) => sheet.replace(/^\$/, ""));
  const sheets = last && last !== first ? `${first}:${last}` : first;
  return `${sheets ? `${sheets}!` : ""}${m[2]}${m[4] ? `:${m[4]}` : ""}`;
}

/** "of:=SUM([.B2:.B10];[$Prices.A1])" becomes "SUM(B2:B10,Prices!A1)". */
export function plainFormula(text: string): string {
  // Excel writes its own kind of formulas into these files.
  if (text.startsWith("msoxl:")) return text.replace(/^msoxl:=?/, "");
  const parts = text.replace(/^(?:\w+:)?=/, "").match(/"[^"]*"?|\[[^\]]*\]?|\{[^}]*\}?|[^"[{]+/g) ?? [];
  return parts
    .map((part) => {
      if (part[0] === '"') return part;
      if (part[0] === "[") return plainReference(part.replace(/^\[|\]$/g, ""));
      // In lists of values such as {1;2|3;4}, a bar starts the next row.
      if (part[0] === "{") return part.replace(/[;|]/g, (c) => (c === ";" ? "," : ";"));
      return part.replace(/;/g, ",").replace(/\bCOM\.MICROSOFT\./g, "");
    })
    .join("");
}

/** The attributes that hold the values of cells, unless it is "value". */
const PLACES: Record<string, string> = { boolean: "boolean-value", date: "date-value", string: "string-value", time: "time-value" };

function readValue(xml: Xml): { value: Value; format?: string } {
  const type = xml.attr("value-type") ?? "";
  const written = xml.attr(PLACES[type] ?? "value");
  const shown = cellText(xml);
  if (written && type === "boolean") return { value: written === "true" };
  if (written && type === "date") return { value: isoText(written) };
  if (written && type === "time") return { value: durationText(written) };
  const n = Number(written || NaN);
  // Some programs write 0 for an error, and only the text shows what went wrong.
  const failed = n === 0 && /^(#|Err:)/.test(shown);
  if (type !== "string" && Number.isFinite(n) && !failed) return { value: n === 0 ? 0 : n, format: formatOf(n, shown) };
  return { value: (type === "string" && written) || shown || (type ? "" : null) };
}

/** True when at least one formula comes with its result. */
function hasResults(sheet: Sheet): boolean {
  return (sheet.formulas ?? []).some((row, r) => row?.some((formula, c) => formula && (sheet.rows[r][c] ?? null) !== null));
}

/** Reads the sheets from the main part of an OpenDocument file. */
export function readTables(source: string, name: string): Workbook {
  const book: Workbook = { name, type: "ods", sheets: [] };
  const xml = new Xml(source);
  const hiddenStyles = new Set<string>();
  const room = roomForCells();
  let style = "";
  while (xml.next()) {
    if (xml.kind === "close") continue;
    if (xml.name === "style") style = xml.attr("name") ?? "";
    else if (xml.name === "table-properties" && xml.attr("display") === "false") hiddenStyles.add(style);
    else if (xml.name === "tracked-changes") xml.skip();
    else if (xml.name === "table") {
      const title = xml.attr("name") ?? `Sheet${book.sheets.length + 1}`;
      const sheet = readTable(xml, new SheetBuilder(title, room), hiddenStyles.has(xml.attr("style-name") ?? ""));
      // Files also keep copies of cells from other files, which are not sheets of their own.
      if (!/^'.*'#/.test(title)) book.sheets.push(sheet);
    }
  }
  if (book.sheets.length === 0) throw new Error(NOT_A_SPREADSHEET);
  // LibreOffice says nothing about a result that is an empty text. Results are only missing when there is not a single one.
  if (book.sheets.some(hasResults)) for (const sheet of book.sheets) delete sheet.unsaved;
  return book;
}

function readTable(xml: Xml, build: SheetBuilder, hidden: boolean): Sheet {
  if (xml.kind === "empty") return build.finish(hidden);
  let row = 1;
  let times = 1;
  let column = 0;
  while (xml.next()) {
    if (xml.closes("table")) return build.finish(hidden);
    if (xml.name === "shapes" || xml.name === "forms") xml.skip();
    else if (xml.name === "table-row") {
      if (xml.kind !== "close") {
        times = countOf(xml, "number-rows-repeated");
        column = 0;
        build.startRow(row);
      }
      if (xml.kind === "open") continue;
      build.endRow(times);
      row += times;
    } else if ((xml.name === "table-cell" || xml.name === "covered-table-cell") && xml.kind !== "close") {
      const repeated = countOf(xml, "number-columns-repeated");
      const formula = plainFormula(xml.attr("formula") ?? "");
      if (formula) build.fill(formula, column, countOf(xml, "number-matrix-columns-spanned"), countOf(xml, "number-matrix-rows-spanned"));
      const { value, format } = readValue(xml);
      if (value !== null || formula) for (let n = 0; n < repeated; n++) build.add(column + n, value, formula, format);
      column += repeated;
    }
  }
  throw new Error(DAMAGED);
}

export async function readOds(zip: Zip, name: string): Promise<Workbook> {
  const manifest = await zip.text("META-INF/manifest.xml");
  if (manifest?.includes("encryption-data")) {
    throw new Error("The file is protected with a password. In LibreOffice, choose File › Save As, turn off “Save with password” and use that copy.");
  }
  const source = await zip.text("content.xml");
  if (source === null) throw new Error(DAMAGED);
  return readTables(source, name);
}
