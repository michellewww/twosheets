import type { Workbook } from "../core/types.ts";
import { readCsv } from "./csv.ts";
import { decodeText } from "./decode.ts";
import { readHtml } from "./html.ts";
import { readOds, readTables } from "./ods.ts";
import { DAMAGED, NOT_A_SPREADSHEET, TOO_LARGE } from "./problems.ts";
import { readXls } from "./xls.ts";
import { readXlsx } from "./xlsx.ts";
import { readXml2003 } from "./xml2003.ts";
import { isZip, openZip } from "./zip.ts";

/** Reads an Excel, LibreOffice, CSV or TSV file. Looks at the content, not at the file name. */
export async function read(data: Uint8Array | ArrayBuffer, name: string): Promise<Workbook> {
  const bytes = data instanceof Uint8Array ? data : new Uint8Array(data);
  let book: Workbook;
  try {
    book = await readAny(bytes, name);
  } catch (error) {
    // The readers explain the problems they know. Any other error means that they were led astray.
    if (error instanceof Error && error.constructor === Error) throw error;
    throw new Error(bytes.length > 100_000_000 ? TOO_LARGE : DAMAGED, { cause: error });
  }
  if (book.sheets.some((s) => s.unsaved) && book.sheets.every((s) => s.unsaved || !s.formulas)) {
    (book.notes ??= []).push(
      `The formulas in ${name} were saved without their results, so only the formulas were compared. Saving once in Excel or LibreOffice adds the results.`,
    );
  }
  return book;
}

/** Names of files that hold more than text. */
const WORKBOOK = /\.(xl\w+|f?ods|numbers)$/i;
const ARCHIVE = "This is a packed archive. Unpack it and choose a spreadsheet from it.";

const startsWith = (bytes: Uint8Array, text: string): boolean => [...text].every((c, i) => bytes[i] === c.charCodeAt(0));

async function readAny(bytes: Uint8Array, name: string): Promise<Workbook> {
  if (/(^|[\\/])~\$/.test(name)) {
    throw new Error("This is a small helper file that Excel keeps while a workbook is open. Choose the file without “~$” in its name.");
  }
  if (/\.gsheet$/i.test(name)) {
    throw new Error("This is only a link to a Google Sheet. In Google Sheets, choose File › Download › Microsoft Excel and use that file.");
  }
  if (bytes.length === 0 && WORKBOOK.test(name)) throw new Error("The file is empty. Download or copy it again.");
  if (["\x1f\x8b", "7z\xbc\xaf", "Rar!"].some((start) => startsWith(bytes, start))) throw new Error(ARCHIVE);
  if (startsWith(bytes, "%PDF")) throw new Error("This is a PDF. Only spreadsheets and CSV files can be compared.");
  if (startsWith(bytes, "\xd0\xcf\x11\xe0")) {
    if (isLocked(bytes)) {
      throw new Error("The file is protected with a password. In Excel, choose File › Info › Protect Workbook, remove the password and save a copy.");
    }
    return readXls(bytes, name);
  }
  if (/^\t[\0\x02\x04][\x04\x06]\0/.test(String.fromCharCode(...bytes.subarray(0, 4)))) {
    throw new Error("This file comes from Excel 4 or an even older version. Open it in LibreOffice and save it as .xlsx.");
  }
  return isZip(bytes) ? readPackage(bytes, name) : readText(decodeText(bytes), name);
}

/** Password-protected .xlsx files start like old .xls files, but hold one locked package. */
function isLocked(bytes: Uint8Array): boolean {
  const wanted = [..."EncryptedPackage"].flatMap((c) => [c.charCodeAt(0), 0]);
  for (let i = 0; i < bytes.length - wanted.length; i += 64) if (wanted.every((c, k) => bytes[i + k] === c)) return true;
  return false;
}

/** Modern spreadsheets are zip files with XML inside. */
async function readPackage(bytes: Uint8Array, name: string): Promise<Workbook> {
  const zip = openZip(bytes);
  if (zip.has("xl/workbook.bin")) {
    throw new Error("Binary Excel files (.xlsb) are not supported yet. In Excel, choose Save As and pick “Excel Workbook (.xlsx)”.");
  }
  if (zip.names.some((n) => n.startsWith("Index/") || n === "Index.zip")) {
    throw new Error("This is an Apple Numbers file. In Numbers, choose File › Export To › Excel and use that file.");
  }
  if (zip.has("[Content_Types].xml") || zip.has("xl/workbook.xml")) return readXlsx(zip, name);
  if (!zip.has("content.xml")) throw new Error(ARCHIVE);
  const type = (await zip.text("mimetype")) ?? "";
  if (type.includes("opendocument") && !type.includes("spreadsheet")) throw new Error(NOT_A_SPREADSHEET);
  return readOds(zip, name);
}

function readText(text: string, name: string): Workbook {
  const top = text.slice(0, 5000).trimStart();
  const isPage = /^<(!doctype html|html)/i.test(top);
  if (/^[\w-]+: /.test(top) && /^MIME-Version:/im.test(top.split(/\r?\n\r?\n/, 1)[0])) {
    throw new Error("This is a web archive, not a spreadsheet. Open it in Excel, choose Save As and pick “Excel Workbook (.xlsx)”.");
  }
  if (/<(\w+:)?Workbook\s[^>]*urn:schemas-microsoft-com:office:spreadsheet/.test(top)) return readXml2003(text, name);
  if (/<office:document\s[^>]*opendocument\.spreadsheet/.test(top)) return readTables(text, name);
  if (top.startsWith("<") || /\.(xls|html?)$/i.test(name)) {
    const book = readHtml(text, name);
    if (book) return book;
  }
  if (isPage) {
    throw new Error("This is a web page, not a spreadsheet. Perhaps the download needed a sign-in. Open the link in your browser and download the file again.");
  }
  if (top.startsWith("version https://git-lfs")) {
    throw new Error("Git LFS keeps this file in another place, and this is only a reference to it. Run “git lfs pull” to get the file.");
  }
  // On some computers, Git writes links between files as a line of text.
  const link = /^.{1,300}$/.exec(text.trim())?.[0] ?? "";
  if (WORKBOOK.test(name) && WORKBOOK.test(link)) throw new Error(`This is only a link to another file: ${link}. Open that file instead.`);
  if (top.startsWith("<?xml") || isBinary(text)) throw new Error(NOT_A_SPREADSHEET);
  return readCsv(text, name);
}

/**
 * Pictures, sounds and other files are full of different characters that never appear in text.
 * Zeros do, now and then, and so do signs between the parts of a barcode. Some files begin with text.
 */
function isBinary(text: string): boolean {
  const middle = Math.max(5000, text.length >> 1);
  const sample = (text.slice(0, 5000) + text.slice(middle, middle + 5000)).replaceAll("\0", "");
  const odd = sample.match(/[\x01-\x08\x0e-\x19\x1b-\x1f\ufffd]/g) ?? [];
  return new Set(odd).size > 5 || odd.length > sample.length * 0.2;
}
