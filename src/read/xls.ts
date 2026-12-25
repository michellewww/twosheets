import { serialToText } from "../core/format.ts";
import type { Sheet, Value, Workbook } from "../core/types.ts";
import { openOle } from "./ole.ts";
import { DAMAGED } from "./problems.ts";

/** Kinds of records, named as in Microsoft's description of the format. */
const BOF = 0x809;
const EOF = 0x0a;
const CONTINUE = 0x3c;
const FILEPASS = 0x2f;
const CODEPAGE = 0x42;
const DATEMODE = 0x22;
const FORMAT = 0x41e;
const XF = 0xe0;
const BOUNDSHEET = 0x85;
const SST = 0xfc;
const LABELSST = 0xfd;
const LABEL = 0x204;
const RSTRING = 0xd6;
const NUMBER = 0x203;
const RK = 0x27e;
const MULRK = 0xbd;
const BOOLERR = 0x205;
/** Some programs write formulas with the numbers of older versions. */
const FORMULAS = [0x06, 0x206, 0x406];
const STRING = 0x207;

/** Records that hold one cell. They all start with its row, column and style. */
const CELLS = new Set([LABELSST, LABEL, RSTRING, NUMBER, RK, BOOLERR, ...FORMULAS]);

/** Formats that files only mention by number, as in .xlsx files. */
const BUILT_IN: Record<number, string> = {
  1: "0",
  2: "0.00",
  3: "#,##0",
  4: "#,##0.00",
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
  45: "mm:ss",
  46: "[h]:mm:ss",
  47: "mm:ss.0",
  48: "##0.0E+0",
};
for (const id of [5, 6, 42]) BUILT_IN[id] = '"$"#,##0;("$"#,##0)';
for (const id of [7, 8, 44]) BUILT_IN[id] = '"$"#,##0.00;("$"#,##0.00)';
for (const id of [37, 38, 41]) BUILT_IN[id] = "#,##0;(#,##0)";
for (const id of [39, 40, 43]) BUILT_IN[id] = "#,##0.00;(#,##0.00)";
// Date formats used in Chinese, Japanese, Korean and Thai files.
for (const id of [27, 28, 29, 30, 31, 36, 50, 51, 52, 53, 54, 57, 58, 71, 72, 73, 74]) BUILT_IN[id] = "yyyy-mm-dd";
for (const id of [32, 33, 34, 35, 55, 56, 75, 76]) BUILT_IN[id] = "h:mm:ss";

const ERRORS: Record<number, string> = { 0: "#NULL!", 7: "#DIV/0!", 15: "#VALUE!", 23: "#REF!", 29: "#NAME?", 36: "#NUM!", 42: "#N/A", 43: "#GETTING_DATA" };

const yesNoOrError = (code: number, isError: boolean): Value => (isError ? (ERRORS[code] ?? "#UNKNOWN!") : code === 1);

/** What the bytes from 128 to 159 stand for in Western files. Some versions of Node get them wrong. */
const WESTERN = "€\x81‚ƒ„…†‡ˆ‰Š‹Œ\x8dŽ\x8f\x90‘’“”•–—˜™š›œ\x9džŸ";

/** Files from before Excel 97 write letters as bytes of a local alphabet, and say which one by its number. */
function alphabet(id: number): (bytes: Uint8Array) => string {
  const others: Record<number, string> = { 874: "windows-874", 932: "shift_jis", 936: "gb18030", 949: "euc-kr", 950: "big5", 10000: "macintosh", 32768: "macintosh" };
  const name = others[id] ?? (id >= 1250 && id <= 1258 ? `windows-${id}` : "windows-1252");
  const decoder = new TextDecoder(name);
  if (name !== "windows-1252") return (bytes) => decoder.decode(bytes);
  return (bytes) => decoder.decode(bytes).replace(/[\x80-\x9f]/g, (c) => WESTERN[c.charCodeAt(0) - 128]);
}

/** Walks through a workbook record by record. Reading past the end of the workbook throws a RangeError. */
class Records {
  /** Only set for files from before Excel 97. */
  decode: ((bytes: Uint8Array) => string) | null = null;
  private readonly data: Uint8Array;
  private readonly view: DataView;
  private readonly half = new DataView(new ArrayBuffer(8));
  private at = 0;
  private end = 0;

  constructor(data: Uint8Array) {
    this.data = data;
    this.view = new DataView(data.buffer, data.byteOffset, data.byteLength);
  }

  /** Goes to the next record, or to the one at the given place. Returns its kind. */
  next(start = this.end): number {
    if (this.at > this.end) throw new Error(DAMAGED);
    this.at = start + 4;
    this.end = this.at + this.view.getUint16(start + 2, true);
    return this.view.getUint16(start, true);
  }

  /** How many bytes of the record are left. */
  get left(): number {
    return this.end - this.at;
  }

  u8(): number {
    return this.view.getUint8(this.at++);
  }

  u16(): number {
    this.at += 2;
    return this.view.getUint16(this.at - 2, true);
  }

  u32(): number {
    this.at += 4;
    return this.view.getUint32(this.at - 4, true);
  }

  double(): number {
    this.at += 8;
    return this.view.getFloat64(this.at - 8, true);
  }

  /** A number packed into four bytes: a whole number or the front half of a long one, maybe times 100. */
  packed(): number {
    const bits = this.u32();
    this.half.setInt32(4, bits & ~3, true);
    const value = bits & 2 ? bits >> 2 : this.half.getFloat64(0, true);
    return bits & 1 ? value / 100 : value;
  }

  /** The saved result of a formula. It is null when a text follows in a record of its own. */
  result(): Value {
    const { at, view } = this;
    if (view.getUint16(at + 6, true) !== 0xffff) return this.double();
    const kind = view.getUint8(at);
    if (kind === 0) return null;
    return kind === 3 ? "" : yesNoOrError(view.getUint8(at + 2), kind === 2);
  }

  /** Reads a text that starts with its length, which takes one or two bytes. */
  text(lengthBytes: 1 | 2): string {
    if (this.left === 0) this.goOn();
    const length = lengthBytes === 1 ? this.u8() : this.u16();
    const text = this.decode ? this.decode(this.take(length)) : this.letters(length);
    return text.includes("\r") ? text.replace(/\r\n?/g, "\n") : text;
  }

  /** Skips bytes, which may go on in the next record. */
  skip(count: number): void {
    let rest = count;
    while (rest > this.left) {
      rest -= this.left;
      this.goOn();
    }
    this.at += rest;
  }

  private letters(length: number): string {
    const flags = this.left > 0 ? this.u8() : 0;
    const fonts = flags & 8 ? this.u16() : 0;
    const readingAids = flags & 4 ? this.u32() : 0;
    let size = flags & 1 ? 2 : 1;
    let out = "";
    while (out.length < length) {
      const count = Math.min(length - out.length, Math.floor(this.left / size));
      if (count === 0) {
        // The text goes on in the next record, which says again whether letters take one or two bytes.
        this.goOn();
        size = this.u8() & 1 ? 2 : 1;
        continue;
      }
      const bytes = this.take(count * size);
      out += String.fromCharCode(...(size === 2 ? new Uint16Array(bytes.buffer) : bytes));
    }
    this.skip(fonts * 4 + readingAids);
    return out;
  }

  private take(count: number): Uint8Array {
    this.at += count;
    return this.data.slice(this.at - count, this.at);
  }

  private goOn(): void {
    if (this.next() !== CONTINUE) throw new Error(DAMAGED);
  }
}

/** What the sheets of a workbook have in common. */
interface Shared {
  strings: string[];
  /** The number format for each cell style. */
  styles: string[];
  date1904: boolean;
  /** How many formulas there are, and how many of them have a saved result. */
  formulas: number;
  results: number;
}

function readSheet(records: Records, start: number, name: string, shared: Shared): Sheet {
  const rows: Value[][] = [];
  const formats: string[][] = [];
  let row = 0;
  let column = 0;
  let style = 0;

  const put = (value: Value): void => {
    if (value === null || value === "") return;
    // Old Excel files have 256 columns at most.
    if (column > 255) throw new Error(DAMAGED);
    const values = (rows[row] ??= []);
    while (values.length < column) values.push(null);
    values[column] = value;
    if (typeof value !== "number") return;
    const code = shared.styles[style];
    const date = code && Number.isFinite(value) && serialToText(value, code, shared.date1904);
    // Some programs save numbers that do not exist, such as the result of 0 / 0.
    if (!Number.isFinite(value)) values[column] = "#NUM!";
    else if (date) values[column] = date;
    else if (code) (formats[row] ??= [])[column] = code;
  };

  if (records.next(start) !== BOF) throw new Error(DAMAGED);
  for (let depth = 1; depth > 0; ) {
    const type = records.next();
    if (type === BOF) depth++;
    else if (type === EOF) depth--;
    // A chart inside the sheet has records of its own, with copies of the cells it shows.
    else if (depth > 1) continue;
    else if (type === STRING) put(records.text(2)); // The result of the formula before it.
    else if (type === MULRK) {
      row = records.u16();
      for (column = records.u16(); records.left >= 6; column++) {
        style = records.u16();
        put(records.packed());
      }
    } else if (CELLS.has(type)) {
      row = records.u16();
      column = records.u16();
      style = records.u16();
      if (type === LABELSST) {
        const text = shared.strings[records.u32()];
        if (text === undefined) throw new Error(DAMAGED);
        put(text);
      } else if (type === NUMBER) put(records.double());
      else if (type === RK) put(records.packed());
      else if (type === BOOLERR) put(yesNoOrError(records.u8(), records.u8() === 1));
      else if (FORMULAS.includes(type)) {
        const result = records.result();
        put(result);
        shared.formulas++;
        if (result !== "") shared.results++;
      } else put(records.text(2));
    }
  }

  const sheet: Sheet = { name, rows: [], rowNumbers: [], width: 0 };
  rows.forEach((values, index) => {
    if (formats[index]) (sheet.formats ??= [])[sheet.rows.length] = formats[index];
    sheet.rows.push(values);
    sheet.rowNumbers.push(index + 1);
    sheet.width = Math.max(sheet.width, values.length);
  });
  return sheet;
}

function readBook(data: Uint8Array, name: string): Workbook {
  const records = new Records(data);
  if (records.next() !== BOF) throw new Error(DAMAGED);
  if (records.u16() !== 0x600) records.decode = alphabet(1252);
  const shared: Shared = { strings: [], styles: [], date1904: false, formulas: 0, results: 0 };
  const listed: { name: string; start: number; hidden: boolean }[] = [];
  const codes = new Map<number, string>();
  const formatIds: number[] = [];
  for (let type = records.next(); type !== EOF; type = records.next()) {
    if (type === FILEPASS) {
      throw new Error("The file is protected with a password. In Excel, choose File › Info › Protect Workbook, remove the password and save a copy.");
    } else if (type === CODEPAGE && records.decode) records.decode = alphabet(records.u16());
    else if (type === DATEMODE) shared.date1904 = records.u16() === 1;
    else if (type === FORMAT) codes.set(records.u16(), records.text(records.decode ? 1 : 2));
    else if (type === XF) {
      records.skip(2);
      formatIds.push(records.u16());
    } else if (type === BOUNDSHEET) {
      const start = records.u32();
      const hidden = (records.u8() & 3) !== 0;
      // Sheets of other kinds hold a chart or macros, so they have no cells to compare.
      if (records.u8() === 0) listed.push({ name: records.text(1), start, hidden });
    } else if (type === SST) {
      records.skip(4);
      for (let rest = records.u32(); rest > 0; rest--) shared.strings.push(records.text(2));
    }
  }
  const plain = (code: string): string => (/^general$/i.test(code) || code === "@" ? "" : code);
  shared.styles = formatIds.map((id) => plain(codes.get(id) ?? BUILT_IN[id] ?? ""));

  const book: Workbook = { name, type: "xls", sheets: [] };
  for (const s of listed) {
    const sheet = readSheet(records, s.start, s.name, shared);
    if (s.hidden) sheet.hidden = true;
    book.sheets.push(sheet);
  }
  if (shared.results > 0) book.notes = ["Old .xls files are compared by the results of their formulas, not by the formulas themselves."];
  else if (shared.formulas > 0) {
    book.notes = [`The formulas in ${name} were saved without their results, so those cells count as empty. Saving once in Excel or LibreOffice adds the results.`];
  }
  return book;
}

/** Reads old Excel files (.xls, Excel 5 to 2003). */
export async function readXls(bytes: Uint8Array, name: string): Promise<Workbook> {
  try {
    const file = openOle(bytes);
    const book = file.bytes("Workbook") ?? file.bytes("Book");
    if (!book) throw new Error("This does not look like an Excel file. Only spreadsheets and CSV files can be compared.");
    return readBook(book, name);
  } catch (error) {
    // Only a damaged file points to places outside of itself.
    throw error instanceof RangeError ? new Error(DAMAGED) : error;
  }
}
