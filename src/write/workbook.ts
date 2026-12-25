import { columnLetters } from "../core/format.ts";
import { makeZip } from "./zip.ts";

/** How a cell looks. Colours are written like "1757b8". */
export interface Look {
  color?: string;
  fill?: string;
  bold?: boolean;
  size?: number;
  align?: "left" | "right" | "center";
  wrap?: boolean;
  /** Thin lines around the cell, or only below it. */
  lines?: "all" | "below";
}

/** A piece of text with its own colour. */
export interface Run {
  text: string;
  color?: string;
  bold?: boolean;
  strike?: boolean;
}

export interface Cell {
  look: Look;
  value?: string | number | Run[];
  /** For numbers: a format such as "0.00%", and the text people see, which decides how wide the column must be. */
  format?: string;
  shown?: string;
}

/** The most characters Excel keeps in one cell. */
const MOST_TEXT = 32_767;
const LINE_COLOR = "d9dfe6";
/** Every computer and phone has this font, so the file looks the same in previews. */
const FONT = "Arial";
const SIZE = 10;

/** Cuts a text without leaving half of an emoji behind. */
function cut(text: string, most: number): string {
  if (text.length <= most) return text;
  const last = text.charCodeAt(most - 1);
  return text.slice(0, last >= 0xd800 && last < 0xdc00 ? most - 1 : most);
}

/** Excel writes characters that XML does not allow as "_x0007_", so text that looks like that needs an escape too. */
function escapeXml(text: string): string {
  return text
    .replace(/_(?=x[0-9a-f]{4}_)/gi, "_x005F_")
    .replace(/[\x00-\x08\x0b-\x1f\ufffe\uffff]/g, (c) => `_x${c.charCodeAt(0).toString(16).toUpperCase().padStart(4, "0")}_`)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

/** Finds an entry in a list, or adds it, and returns its position. */
function indexIn(list: string[], entry: string): number {
  const at = list.indexOf(entry);
  return at >= 0 ? at : list.push(entry) - 1;
}

/** Texts are kept in one shared list, because previews on phones and Macs only show colours there. */
class Texts {
  private readonly ids = new Map<string, number>();
  private used = 0;

  id(value: string | Run[]): number {
    const xml = typeof value === "string" ? this.piece(cut(value, MOST_TEXT)) : this.runs(value);
    let id = this.ids.get(xml);
    if (id === undefined) {
      id = this.ids.size;
      this.ids.set(xml, id);
    }
    this.used++;
    return id;
  }

  private piece(text: string): string {
    return `<t xml:space="preserve">${escapeXml(text)}</t>`;
  }

  private runs(runs: Run[]): string {
    let left = MOST_TEXT;
    let xml = "";
    for (const { text, color, bold, strike } of runs) {
      const fitting = cut(text, left);
      left -= fitting.length;
      if (!fitting) continue;
      const style = `${bold ? "<b/>" : ""}${strike ? "<strike/>" : ""}<sz val="${SIZE}"/>${color ? `<color rgb="FF${color}"/>` : ""}`;
      xml += `<r><rPr>${style}<rFont val="${FONT}"/><family val="2"/></rPr>${this.piece(fitting)}</r>`;
    }
    return xml;
  }

  xml(): string[] {
    return [
      `<sst xmlns="${MAIN}" count="${this.used}" uniqueCount="${this.ids.size}">`,
      ...[...this.ids.keys()].map((xml) => `<si>${xml}</si>`),
      "</sst>",
    ];
  }
}

/** Only formats that Excel is sure to accept, because one odd format makes it "repair" the file. */
const SAFE_FORMAT =
  /^(?:"[^"\x00-\x1f]*"|\\[^\x00-\x1f]|[_*][^\x00-\x1f]|\[(?:\$[^[\]"\x00-\x1f]*|[<>=]{1,2}-?[\d.]+)\]|general|e[+-]|yyyy-mm-dd(?: hh:mm(?::ss)?)?|[0#?.,%/;@ $€£¥()+\-:!^&'~{}<>=])*$/i;
const MOST_FORMATS = 200;
const FIRST_OWN_FORMAT = 164;

/** Stands for a leading apostrophe, which keeps Excel from reading "=A1" as a formula when someone edits the cell. */
const AS_TYPED = "'";

class Styles {
  private readonly ids = new Map<Look, Map<string, number>>();
  private readonly formats: string[] = [];
  private readonly fonts = [this.font({})];
  private readonly fills = ['<fill><patternFill patternType="none"/></fill>', '<fill><patternFill patternType="gray125"/></fill>'];
  private readonly borders = [this.border({})];
  private readonly cells = ['<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'];

  id(look: Look, format: string): number {
    const known = this.ids.get(look) ?? new Map<string, number>();
    if (known.size === 0) this.ids.set(look, known);
    let id = known.get(format);
    if (id === undefined) {
      id = indexIn(this.cells, this.cell(look, format));
      known.set(format, id);
    }
    return id;
  }

  private font({ color, bold, size = SIZE }: Look): string {
    return `<font>${bold ? "<b/>" : ""}<sz val="${size}"/>${color ? `<color rgb="FF${color}"/>` : ""}<name val="${FONT}"/><family val="2"/></font>`;
  }

  private border({ lines }: Look): string {
    const side = (name: string, shown: boolean): string => (shown ? `<${name} style="thin"><color rgb="FF${LINE_COLOR}"/></${name}>` : `<${name}/>`);
    const around = lines === "all";
    return `<border>${side("left", around)}${side("right", around)}${side("top", around)}${side("bottom", lines !== undefined)}<diagonal/></border>`;
  }

  private numberFormat(wanted: string): number {
    // Red means old in this report, so negative numbers must not turn red on their own.
    const code = wanted.replace(/\[(?:black|blue|cyan|green|magenta|red|white|yellow|color ?\d+)\]/gi, "");
    if (!code || code === AS_TYPED || code.length > 255 || code.split(";").length > 4 || !SAFE_FORMAT.test(code)) return 0;
    if (this.formats.length >= MOST_FORMATS && !this.formats.includes(code)) return 0;
    return FIRST_OWN_FORMAT + indexIn(this.formats, code);
  }

  private cell(look: Look, format: string): string {
    const font = indexIn(this.fonts, this.font(look));
    const fill = look.fill ? indexIn(this.fills, `<fill><patternFill patternType="solid"><fgColor rgb="FF${look.fill}"/><bgColor indexed="64"/></patternFill></fill>`) : 0;
    const border = indexIn(this.borders, this.border(look));
    const alignment = `<alignment${look.align ? ` horizontal="${look.align}"` : ""} vertical="top"${look.wrap ? ' wrapText="1"' : ""}/>`;
    return (
      `<xf numFmtId="${this.numberFormat(format)}" fontId="${font}" fillId="${fill}" borderId="${border}" xfId="0"${format === AS_TYPED ? ' quotePrefix="1"' : ""}` +
      ` applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">${alignment}</xf>`
    );
  }

  xml(): string {
    const list = (name: string, entries: string[]): string => `<${name} count="${entries.length}">${entries.join("")}</${name}>`;
    const formats = this.formats.map((code, n) => `<numFmt numFmtId="${FIRST_OWN_FORMAT + n}" formatCode="${escapeXml(code)}"/>`);
    return (
      `<styleSheet xmlns="${MAIN}">${formats.length > 0 ? list("numFmts", formats) : ""}` +
      list("fonts", this.fonts) +
      list("fills", this.fills) +
      list("borders", this.borders) +
      '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
      list("cellXfs", this.cells) +
      '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>'
    );
  }
}

/** Chinese, Japanese and Korean characters are twice as wide as digits. */
const WIDE = /[\u1100-\u115f\u2e80-\ua4cf\uac00-\ud7a3\uf900-\ufaff\ufe30-\ufe4f\uff00-\uff60\uffe0-\uffe6]/g;
const NARROWEST = 7;
const WIDEST = 40;
const TALLEST = 10;
const LINE_HEIGHT = 15;

function shownText({ value, shown }: Cell): string {
  if (shown !== undefined) return shown;
  if (Array.isArray(value)) return value.map((run) => run.text).join("");
  return value === undefined ? "" : String(value);
}

/** One sheet of the file. Everything up to the header stays in view while you scroll. */
class SheetWriter {
  readonly name: string;
  private readonly texts: Texts;
  private readonly styles: Styles;
  private readonly gridLines: boolean;
  private readonly rows: string[] = [];
  private readonly widths: number[] = [];
  private columns = 1;
  private header = 0;
  private frozenColumns = 0;

  constructor(name: string, texts: Texts, styles: Styles, gridLines: boolean) {
    this.name = name;
    this.texts = texts;
    this.styles = styles;
    this.gridLines = gridLines;
  }

  /** A line above the table. Its text may run over the empty cells next to it. */
  addLine(...cells: Cell[]): void {
    this.add(cells);
  }

  /** The column names, with filter buttons. */
  addHeader(cells: Cell[], frozenColumns = 0): void {
    // Names may wrap between words. The filter button needs some room of its own.
    cells.forEach((cell, c) => {
      const longest = shownText(cell).split(/\s+/).reduce((most, word) => Math.max(most, word.length), 0);
      this.widths[c] = Math.max(NARROWEST, Math.min(longest, WIDEST) + 4);
    });
    this.add(cells);
    this.header = this.rows.length;
    this.frozenColumns = frozenColumns;
  }

  addRow(cells: (Cell | undefined)[]): void {
    let tallest = 1;
    cells.forEach((cell, c) => {
      if (!cell) return;
      const lines = shownText(cell).split("\n");
      let height = 0;
      for (const line of lines) {
        const width = line.length + (line.match(WIDE)?.length ?? 0);
        this.widths[c] = Math.max(this.widths[c], Math.min(width, WIDEST) + 2);
        height += Math.max(1, Math.ceil(width / WIDEST));
      }
      if (cell.look.wrap) tallest = Math.max(tallest, height);
    });
    this.add(cells, tallest > TALLEST ? ` ht="${TALLEST * LINE_HEIGHT}" customHeight="1"` : "");
  }

  private add(cells: (Cell | undefined)[], height = ""): void {
    this.columns = Math.max(this.columns, cells.length);
    const r = this.rows.length + 1;
    let xml = "";
    cells.forEach((cell, c) => {
      if (cell) xml += this.cell(cell, `${columnLetters(c)}${r}`);
    });
    this.rows.push(`<row r="${r}"${height}>${xml}</row>`);
  }

  private cell({ look, value, format = "" }: Cell, place: string): string {
    if (typeof value === "number") return `<c r="${place}" s="${this.styles.id(look, format)}"><v>${value}</v></c>`;
    const start = typeof value === "string" ? value : value?.[0]?.text;
    if (!value || !start) return `<c r="${place}" s="${this.styles.id(look, "")}"/>`;
    return `<c r="${place}" s="${this.styles.id(look, /^[=+\-@]/.test(start) ? AS_TYPED : "")}" t="s"><v>${this.texts.id(value)}</v></c>`;
  }

  private view(selected: boolean): string {
    const settings = `${this.gridLines ? "" : ' showGridLines="0"'}${selected ? ' tabSelected="1"' : ""} workbookViewId="0"`;
    if (!this.header) return `<sheetView${settings}/>`;
    const first = `${columnLetters(this.frozenColumns)}${this.header + 1}`;
    const pane = this.frozenColumns ? "bottomRight" : "bottomLeft";
    const split = `${this.frozenColumns ? `xSplit="${this.frozenColumns}" ` : ""}ySplit="${this.header}"`;
    const others = this.frozenColumns ? '<selection pane="topRight"/><selection pane="bottomLeft"/>' : "";
    return (
      `<sheetView${settings}><pane ${split} topLeftCell="${first}" activePane="${pane}" state="frozen"/>` +
      `${others}<selection pane="${pane}" activeCell="${first}" sqref="${first}"/></sheetView>`
    );
  }

  /** Repeats the column names on every printed page. */
  printTitle(index: number): string {
    if (!this.header) return "";
    const place = `'${this.name.replace(/'/g, "''")}'!$${this.header}:$${this.header}`;
    return `<definedName name="_xlnm.Print_Titles" localSheetId="${index}">${escapeXml(place)}</definedName>`;
  }

  xml(selected: boolean): string[] {
    const all = `A1:${columnLetters(this.columns - 1)}${this.rows.length}`;
    const widths = this.widths.map((width, c) => `<col min="${c + 1}" max="${c + 1}" width="${width}" customWidth="1"/>`);
    return [
      `<worksheet xmlns="${MAIN}"><sheetPr><pageSetUpPr fitToPage="1"/></sheetPr><dimension ref="${all}"/>`,
      `<sheetViews>${this.view(selected)}</sheetViews><sheetFormatPr defaultRowHeight="${LINE_HEIGHT}"/>`,
      widths.length > 0 ? `<cols>${widths.join("")}</cols>` : "",
      "<sheetData>",
      ...this.rows,
      "</sheetData>",
      this.header ? `<autoFilter ref="${all.replace("A1", `A${this.header}`)}"/>` : "",
      '<pageMargins left="0.5" right="0.5" top="0.6" bottom="0.6" header="0.3" footer="0.3"/><pageSetup orientation="landscape" fitToHeight="0"/>',
      `<ignoredErrors><ignoredError sqref="${all}" numberStoredAsText="1"/></ignoredErrors></worksheet>`,
    ];
  }
}

const SCHEMAS = "http://schemas.openxmlformats.org";
const MAIN = `${SCHEMAS}/spreadsheetml/2006/main`;
const LINKS = `${SCHEMAS}/officeDocument/2006/relationships`;
const PACKAGE = `${SCHEMAS}/package/2006`;
const TYPES = "application/vnd.openxmlformats-officedocument.spreadsheetml";
const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';

/** Makes Excel files. Takes care of what Excel insists on, so that it opens them without complaints. */
export class BookWriter {
  private readonly texts = new Texts();
  private readonly styles = new Styles();
  private readonly sheets: SheetWriter[] = [];
  /** Names that are taken. Excel keeps "History" for itself. */
  private readonly names = new Set(["history"]);

  addSheet(name: string, gridLines: boolean): SheetWriter {
    const sheet = new SheetWriter(this.freeName(name), this.texts, this.styles, gridLines);
    this.sheets.push(sheet);
    return sheet;
  }

  /** Sheet names have at most 31 characters, do without some of them and are never used twice. */
  private freeName(wanted: string): string {
    const shorten = (most: number): string => cut(wanted.replace(/[[\]:*?/\\\x00-\x1f\ufffe\uffff]/g, "_").replace(/^[\s']+/, ""), most).replace(/[\s']+$/, "") || "Sheet";
    let name = shorten(31);
    for (let n = 2; this.names.has(name.toLowerCase()); n++) name = `${shorten(28 - String(n).length)} (${n})`;
    this.names.add(name.toLowerCase());
    return name;
  }

  async pack(): Promise<Uint8Array> {
    const numbers = this.sheets.map((_, n) => n + 1);
    const link = (id: string, type: string, target: string): string => `<Relationship Id="${id}" Type="${LINKS}/${type}" Target="${target}"/>`;
    const type = (name: string, kind: string): string => `<Override PartName="/xl/${name}.xml" ContentType="${TYPES}.${kind}+xml"/>`;
    const listed = this.sheets.map((s, n) => `<sheet name="${escapeXml(s.name)}" sheetId="${n + 1}" r:id="rId${n + 1}"/>`);
    const titles = this.sheets.map((s, n) => s.printTitle(n)).join("");
    const parts = [
      {
        name: "[Content_Types].xml",
        text: [
          `<Types xmlns="${PACKAGE}/content-types">`,
          '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
          '<Default Extension="xml" ContentType="application/xml"/>',
          type("workbook", "sheet.main"),
          ...numbers.map((n) => type(`worksheets/sheet${n}`, "worksheet")),
          type("styles", "styles"),
          type("sharedStrings", "sharedStrings"),
          "</Types>",
        ],
      },
      { name: "_rels/.rels", text: [`<Relationships xmlns="${PACKAGE}/relationships">${link("rId1", "officeDocument", "xl/workbook.xml")}</Relationships>`] },
      {
        name: "xl/workbook.xml",
        text: [
          `<workbook xmlns="${MAIN}" xmlns:r="${LINKS}"><bookViews><workbookView xWindow="0" yWindow="0" windowWidth="28800" windowHeight="17600"/></bookViews>`,
          `<sheets>${listed.join("")}</sheets>${titles ? `<definedNames>${titles}</definedNames>` : ""}</workbook>`,
        ],
      },
      {
        name: "xl/_rels/workbook.xml.rels",
        text: [
          `<Relationships xmlns="${PACKAGE}/relationships">`,
          ...numbers.map((n) => link(`rId${n}`, "worksheet", `worksheets/sheet${n}.xml`)),
          link("rIdStyles", "styles", "styles.xml"),
          link("rIdTexts", "sharedStrings", "sharedStrings.xml"),
          "</Relationships>",
        ],
      },
      ...this.sheets.map((s, n) => ({ name: `xl/worksheets/sheet${n + 1}.xml`, text: s.xml(n === 0) })),
      { name: "xl/styles.xml", text: [this.styles.xml()] },
      { name: "xl/sharedStrings.xml", text: this.texts.xml() },
    ];
    return makeZip(parts.map((part) => ({ name: part.name, text: [XML, ...part.text] })));
  }
}
