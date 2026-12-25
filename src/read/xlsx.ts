import { columnLetters, serialToText } from "../core/format.ts";
import { shiftFormula } from "../core/formulas.ts";
import type { Sheet, Value, Workbook } from "../core/types.ts";
import { roomForCells, SheetBuilder } from "./builder.ts";
import type { Room } from "./builder.ts";
import { isoText } from "./dates.ts";
import { DAMAGED, NOT_A_SPREADSHEET } from "./problems.ts";
import { compact, Xml } from "./xml.ts";
import type { Zip } from "./zip.ts";

/** Formats that files only mention by number. */
const BUILT_IN: Record<number, string> = {
  1: "0",
  2: "0.00",
  3: "#,##0",
  4: "#,##0.00",
  5: '"$"#,##0;("$"#,##0)',
  6: '"$"#,##0;("$"#,##0)',
  7: '"$"#,##0.00;("$"#,##0.00)',
  8: '"$"#,##0.00;("$"#,##0.00)',
  9: "0%",
  10: "0.00%",
  11: "0.00E+00",
  12: "# ?/?",
  13: "# ??/??",
  14: "m/d/yyyy",
  15: "d-mmm-yy",
  16: "d-mmm",
  17: "mmm-yy",
  18: "h:mm AM/PM",
  19: "h:mm:ss AM/PM",
  20: "h:mm",
  21: "h:mm:ss",
  22: "m/d/yyyy h:mm",
  37: "#,##0;(#,##0)",
  38: "#,##0;(#,##0)",
  39: "#,##0.00;(#,##0.00)",
  40: "#,##0.00;(#,##0.00)",
  41: "#,##0;(#,##0)",
  42: '"$"#,##0;("$"#,##0)',
  43: "#,##0.00;(#,##0.00)",
  44: '"$"#,##0.00;("$"#,##0.00)',
  45: "mm:ss",
  46: "[h]:mm:ss",
  47: "mm:ss.0",
  48: "##0.0E+0",
  79: "[h]:mm:ss",
};
// Chinese, Japanese, Korean and Thai files use these for dates or times, depending on the language.
// With a time format, whole days are still read as dates, so it fits both.
for (const [first, last] of [[27, 36], [50, 58], [71, 78], [80, 81]]) for (let id = first; id <= last; id++) BUILT_IN[id] = "h:mm:ss";

/** Text in Excel files can hold control characters as "_x000D_". */
export function cleanText(s: string): string {
  const text = s.includes("_x") ? s.replace(/_x([0-9A-Fa-f]{4})_/g, (_, hex: string) => String.fromCharCode(parseInt(hex, 16))) : s;
  return text.includes("\r") ? text.replace(/\r\n?/g, "\n") : text;
}

/** Reads the text of the current element. Skips the small reading aids above Japanese text ("rPh"). */
function richText(xml: Xml): string {
  if (xml.kind !== "open") return "";
  const { name } = xml;
  let out = "";
  while (xml.next()) {
    if (xml.closes(name)) break;
    if (xml.kind !== "open") continue;
    if (xml.name === "t") out += xml.text();
    else if (xml.name === "rPh" || xml.name === "Choice") xml.skip();
  }
  return cleanText(out);
}

function readStrings(source: string | null): string[] {
  const out: string[] = [];
  const xml = new Xml(source ?? "");
  while (xml.next()) if (xml.name === "si" && xml.kind !== "close") out.push(richText(xml));
  return out;
}

/** The number format for each cell style. */
function readStyles(source: string | null): string[] {
  const out: string[] = [];
  const custom = new Map<number, string>();
  const xml = new Xml(source ?? "");
  let inCells = false;
  while (xml.next()) {
    if (xml.name === "cellXfs") inCells = xml.kind === "open";
    else if (xml.kind === "close") continue;
    // Some programs write styles twice: in a way that only they know, and in the usual one.
    else if (xml.name === "Choice") xml.skip();
    else if (xml.name === "numFmt") custom.set(Number(xml.attr("numFmtId")), xml.attr("formatCode") ?? "");
    else if (xml.name === "xf" && inCells) {
      const id = Number(xml.attr("numFmtId") ?? 0);
      out.push(custom.get(id) ?? BUILT_IN[id] ?? "");
    }
  }
  return out.map((code) => (/^(general|standard|@)$/i.test(code) ? "" : code));
}

/** What all sheets of a workbook have in common. */
interface Shared {
  strings: string[];
  styles: string[];
  date1904: boolean;
  room: Room;
}

/** Splits "AB12" into its column, counted from 0, and its row. The column is -1 when there are no letters. */
function place(ref: string): [column: number, row: number] {
  let column = 0;
  let i = 0;
  for (; i < ref.length; i++) {
    const letter = (ref.charCodeAt(i) & 0xdf) - 64;
    if (letter < 1 || letter > 26) break;
    column = column * 26 + letter;
  }
  return [column - 1, Number(ref.slice(i))];
}

function readValue(raw: string, type: string, format: string, { strings, date1904 }: Shared): Value {
  if (type === "str" || type === "e" || type === "inlineStr") return cleanText(raw);
  const text = raw.trim();
  if (text === "") return null;
  if (type === "b") return text === "1" || text.toLowerCase() === "true";
  if (type === "d") return isoText(text);
  const n = Number(text);
  if (type === "s") {
    if (strings[n] === undefined) throw new Error(DAMAGED);
    return strings[n];
  }
  if (!Number.isFinite(n)) return text;
  return (format && serialToText(n, format, date1904)) || (n === 0 ? 0 : n);
}

function readSheet(source: string, name: string, hidden: boolean, shared: Shared): Sheet {
  const build = new SheetBuilder(name, shared.room);
  const xml = new Xml(source);
  const patterns = new Map<string, { formula: string; row: number; column: number }>();
  let row = 0;
  let column = -1;

  const readFormula = (): string => {
    const text = xml.kind === "open" ? cleanText(xml.text()).replace(/^=/, "") : "";
    const type = xml.attr("t");
    if (type === "array") {
      const [right, bottom] = place((xml.attr("ref") ?? "").replace(/^.*:/, ""));
      build.fill(text, column, right - column + 1, bottom - row + 1);
    }
    if (type !== "shared") return text;
    // Cells with the same calculation share one formula, which is written for the first of them.
    const id = xml.attr("si") ?? "";
    if (text) patterns.set(id, { formula: text, row, column });
    const first = patterns.get(id);
    return first ? compact(shiftFormula(first.formula, row - first.row, column - first.column, columnLetters)) : "";
  };

  const readCell = (): void => {
    const [known] = place(xml.attr("r") ?? "");
    column = known < 0 ? column + 1 : known;
    if (xml.kind === "empty") return;
    const type = xml.attr("t") ?? "n";
    const format = shared.styles[Number(xml.attr("s") ?? -1)] ?? "";
    let value: Value = type === "str" ? "" : null;
    let formula = "";
    while (xml.next() && !xml.closes("c")) {
      if (xml.kind === "close") continue;
      if (xml.name === "f") formula = readFormula();
      else if (xml.name === "is") value = richText(xml);
      else if (xml.name === "v" && xml.kind === "open") value = readValue(xml.text(), type, format, shared);
    }
    build.add(column, value, formula, format);
  };

  let complete = !source.includes("sheetData>");
  while (!complete && xml.next()) {
    if (xml.name === "c" && xml.kind !== "close") readCell();
    else if (xml.name === "row") {
      if (xml.kind === "close") build.endRow();
      else {
        row = Number(xml.attr("r")) || row + 1;
        column = -1;
        build.startRow(row);
      }
    } else if (xml.closes("sheetData")) complete = true;
  }
  if (!complete) throw new Error(DAMAGED);
  return build.finish(hidden);
}

/** Some scripts write 0 as the result of every formula, and leave the calculation to Excel. */
function forgetZeros(sheet: Sheet): void {
  const cells = (sheet.formulas ?? []).flatMap((row, r) => Object.keys(row ?? []).map((c) => ({ row: sheet.rows[r], column: Number(c) })));
  if (cells.length === 0 || !cells.every(({ row, column }) => row[column] === 0)) return;
  for (const { row, column } of cells) row[column] = null;
  sheet.unsaved = true;
}

interface Link {
  type: string;
  target: string;
}

function readLinks(source: string | null): Map<string, Link> {
  const out = new Map<string, Link>();
  const xml = new Xml(source ?? "");
  while (xml.next()) {
    if (xml.name !== "Relationship" || xml.kind === "close") continue;
    const type = xml.attr("Type") ?? "";
    out.set(xml.attr("Id") ?? "", { type: type.slice(type.lastIndexOf("/") + 1), target: xml.attr("Target") ?? "" });
  }
  return out;
}

function resolvePath(from: string, target: string): string {
  if (target.startsWith("/")) return target.slice(1);
  const parts = from.split("/").slice(0, -1);
  for (const part of target.split("/")) {
    if (part === "..") parts.pop();
    else if (part !== "." && part !== "") parts.push(part);
  }
  return parts.join("/");
}

export async function readXlsx(zip: Zip, name: string): Promise<Workbook> {
  const start = [...readLinks(await zip.text("_rels/.rels")).values()].find((link) => link.type === "officeDocument");
  const path = start ? resolvePath("", start.target) : "xl/workbook.xml";
  const main = await zip.text(path);
  if (!main) throw new Error(DAMAGED);
  const links = readLinks(await zip.text(path.replace(/[^/]*$/, "_rels/$&.rels")));
  const part = async (type: string): Promise<string | null> => {
    const link = [...links.values()].find((l) => l.type === type);
    return link ? zip.text(resolvePath(path, link.target)) : null;
  };

  let date1904 = false;
  let recalculates = false;
  const listed: { name: string; id: string; hidden: boolean }[] = [];
  const xml = new Xml(main);
  const isOn = (attribute: string): boolean => /^(1|true|on)$/i.test(xml.attr(attribute) ?? "");
  while (xml.next()) {
    if (xml.kind === "close") continue;
    if (xml.name === "workbookPr") date1904 = isOn("date1904");
    else if (xml.name === "calcPr") recalculates = isOn("fullCalcOnLoad");
    else if (xml.name === "sheet") {
      const state = xml.attr("state") ?? "visible";
      listed.push({ name: xml.attr("name") ?? `Sheet${listed.length + 1}`, id: xml.attr("id") ?? "", hidden: state !== "visible" });
    }
  }
  if (listed.length === 0) throw new Error(NOT_A_SPREADSHEET);
  // Charts, dialogs and old macro modules, which have no file of their own, are listed like sheets.
  const wanted = listed.filter(({ id }) => id !== "" && !/^(chart|dialog)sheet$/.test(links.get(id)?.type ?? ""));
  if (wanted.length === 0) throw new Error("This workbook only holds charts, so there are no cells to compare.");
  const shared: Shared = {
    strings: readStrings(await part("sharedStrings")),
    styles: readStyles(await part("styles")),
    date1904,
    room: roomForCells(),
  };
  const book: Workbook = { name, type: "xlsx", sheets: [] };
  for (const { name: title, id, hidden } of wanted) {
    const source = await zip.text(resolvePath(path, links.get(id)?.target ?? ""));
    if (source === null) throw new Error(DAMAGED);
    const sheet = readSheet(source, title, hidden, shared);
    if (recalculates) forgetZeros(sheet);
    book.sheets.push(sheet);
  }
  return book;
}
