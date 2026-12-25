import { serialToText } from "../core/format.ts";
import type { Sheet, Value, Workbook } from "../core/types.ts";
import { roomForCells, SheetBuilder } from "./builder.ts";
import { isoText } from "./dates.ts";
import { DAMAGED } from "./problems.ts";
import { Xml } from "./xml.ts";

/** Formats that files mention by name. */
const NAMED: Record<string, string> = {
  General: "",
  "General Number": "",
  "General Date": "m/d/yyyy h:mm",
  "Long Date": "m/d/yyyy",
  "Medium Date": "m/d/yyyy",
  "Short Date": "m/d/yyyy",
  "Long Time": "h:mm:ss",
  "Medium Time": "h:mm:ss",
  "Short Time": "h:mm:ss",
  Currency: '"$"#,##0.00',
  "Euro Currency": '"€"#,##0.00',
  Fixed: "0.00",
  Standard: "#,##0.00",
  Percent: "0.00%",
  Scientific: "0.00E+00",
  "Yes/No": "",
  "True/False": "",
  "On/Off": "",
  "@": "",
};

/**
 * Reads "XML Spreadsheet 2003" files. Many web systems export them with the ending .xls or .xml.
 * Like old .xls files they give the results of formulas, but not the formulas themselves.
 */
export function readXml2003(source: string, name: string): Workbook {
  const book: Workbook = { name, type: "xls", sheets: [] };
  const formats = new Map<string, string>();
  const room = roomForCells();
  const xml = new Xml(source);
  let style = "";
  while (xml.next()) {
    if (xml.kind === "close") continue;
    if (xml.name === "Style") style = xml.attr("ID") ?? "";
    else if (xml.name === "NumberFormat") {
      const format = xml.attr("Format") ?? "";
      formats.set(style, NAMED[format] ?? format);
    } else if (xml.name === "Worksheet") {
      const title = xml.attr("Name") ?? `Sheet${book.sheets.length + 1}`;
      book.sheets.push(readSheet(xml, new SheetBuilder(title, room), formats));
    }
  }
  if (book.sheets.length === 0) throw new Error(DAMAGED);
  return book;
}

function readSheet(xml: Xml, build: SheetBuilder, formats: Map<string, string>): Sheet {
  if (xml.kind === "empty") return build.finish();
  let hidden = false;
  let row = 0;
  let column = 0;
  let next = 0;
  let format = "";
  while (xml.next()) {
    if (xml.closes("Worksheet")) return build.finish(hidden);
    if (xml.closes("Row")) build.endRow();
    if (xml.kind === "close") continue;
    if (xml.name === "Row") {
      row = Number(xml.attr("Index")) || row + 1;
      next = 0;
      build.startRow(row);
      // Several empty rows that look the same are written only once.
      row += Number(xml.attr("Span")) || 0;
    } else if (xml.name === "Cell") {
      column = Number(xml.attr("Index") ?? next + 1) - 1;
      next = column + 1 + (Number(xml.attr("MergeAcross")) || 0);
      format = formats.get(xml.attr("StyleID") ?? "") ?? "";
    } else if (xml.name === "Data") build.add(column, readValue(xml, format), "", format);
    else if (xml.name === "Visible") hidden = xml.text().includes("Hidden");
    // Comments hold data as well, but it does not belong to the cell.
    else if (xml.name === "Comment") xml.skip();
  }
  throw new Error(DAMAGED);
}

function readValue(xml: Xml, format: string): Value {
  const type = xml.attr("Type");
  const text = xml.allText();
  if (type === "Boolean") return text.trim() === "1";
  // Without a date, times are written as if they belonged to the last days of 1899.
  if (type === "DateTime") return isoText(text.trim().replace(/^1899-12-3[01]T/, ""));
  const n = Number(text);
  if (type !== "Number" || text.trim() === "" || !Number.isFinite(n)) return text.replace(/\r\n?/g, "\n");
  return serialToText(n, format, false) ?? (n === 0 ? 0 : n);
}
