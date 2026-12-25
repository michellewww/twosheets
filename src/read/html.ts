import type { Workbook } from "../core/types.ts";
import { roomForCells, SheetBuilder } from "./builder.ts";
import { Xml } from "./xml.ts";

/** The names of the characters from 160 to 255, in their order. */
const NAMES =
  "nbsp iexcl cent pound curren yen brvbar sect uml copy ordf laquo not shy reg macr deg plusmn sup2 sup3 acute micro para middot cedil sup1 ordm raquo frac14 frac12 frac34 iquest Agrave Aacute Acirc Atilde Auml Aring AElig Ccedil Egrave Eacute Ecirc Euml Igrave Iacute Icirc Iuml ETH Ntilde Ograve Oacute Ocirc Otilde Ouml times Oslash Ugrave Uacute Ucirc Uuml Yacute THORN szlig agrave aacute acirc atilde auml aring aelig ccedil egrave eacute ecirc euml igrave iacute icirc iuml eth ntilde ograve oacute ocirc otilde ouml divide oslash ugrave uacute ucirc uuml yacute thorn yuml";
const CHARACTERS = new Map(NAMES.split(" ").map((name, n) => [name, String.fromCharCode(160 + n)]));
const OTHERS = "euro€ trade™ ndash– mdash— hellip… bull• lsquo‘ rsquo’ sbquo‚ ldquo“ rdquo” bdquo„";
for (const pair of OTHERS.split(" ")) CHARACTERS.set(pair.slice(0, -1), pair.slice(-1));

/** Tags that start a new line. */
const BLOCKS = new Set(["p", "div", "li"]);
/** Tags whose content is not part of the page. */
const NOT_TEXT = new Set(["script", "style", "title"]);

/** Puts text into lines and closes gaps, as a browser does. A "\v" stands between blocks. */
function pageText(text: string): string {
  const lines = (block: string): string[] => block.split("\n").map((line) => line.replace(/\s+/g, " ").trim());
  return text
    .split("\v")
    .map((block) => lines(block).join("\n").trim())
    .filter(Boolean)
    .join("\n");
}

function spanOf(tag: string, attribute: RegExp): number {
  return Math.min(Math.max(1, Number(attribute.exec(tag)?.[1] ?? 1)), 1000);
}

/**
 * Reads the tables of a web page, or returns null when there are none. Many web systems export
 * such pages with the ending .xls, because Excel opens them. All tables go into one sheet.
 */
export function readHtml(source: string, name: string): Workbook | null {
  if (!/<table[\s>]/i.test(source)) return null;
  // A lonely "<" is part of the text, as in "5 < 6".
  const clean = source.replace(/<(?![a-z/!?])/gi, "&lt;").replace(/&(\w+);/g, (all, character) => CHARACTERS.get(character) ?? all);
  const xml = new Xml(clean);
  const build = new SheetBuilder(name.replace(/\.[a-z]{1,4}$/i, ""), roomForCells());
  /** The last row that a cell from above reaches down to, for each column. */
  const reach: number[] = [];
  let row = 0;
  let column = 0;
  let inRow = false;
  let tag = "";
  let text: string | null = null;

  const endCell = (): void => {
    if (text === null) return;
    while (reach[column] >= row) column++;
    build.add(column, pageText(text));
    const columns = spanOf(tag, /\bcolspan\s*=\s*["']?(\d+)/i);
    const rows = spanOf(tag, /\browspan\s*=\s*["']?(\d+)/i);
    if (rows > 1) for (let n = 0; n < columns; n++) reach[column + n] = row + rows - 1;
    column += columns;
    text = null;
  };
  const endRow = (): void => {
    endCell();
    if (inRow) build.endRow();
    inRow = false;
  };
  const startRow = (): void => {
    endRow();
    inRow = true;
    column = 0;
    build.startRow(++row);
  };

  while (xml.next()) {
    const kind = xml.name.toLowerCase();
    const starts = xml.kind !== "close";
    if (kind === "tr" && starts) startRow();
    else if (kind === "tr" || kind === "table") endRow();
    else if (kind === "td" || kind === "th") {
      endCell();
      if (starts) {
        if (!inRow) startRow();
        tag = xml.source.slice(xml.start, xml.end);
        text = "";
      }
    } else if (NOT_TEXT.has(kind) && starts) {
      const close = new RegExp(`</${kind}`, "gi");
      close.lastIndex = xml.end;
      xml.end = close.exec(xml.source)?.index ?? xml.source.length;
      continue;
    }
    if (text === null) continue;
    if (kind === "br") text += "\n";
    else if (BLOCKS.has(kind)) text += "\v";
    text += xml.text().replace(/\s+/g, " ");
  }
  endRow();
  return { name, type: "csv", sheets: [build.finish()] };
}
