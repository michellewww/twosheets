import assert from "node:assert/strict";
import test from "node:test";
import { crc32, deflateRawSync, gzipSync } from "node:zlib";
import { display } from "../src/core/format.ts";
import { compare } from "../src/index.ts";
import { read } from "../src/read/index.ts";
import type { Sheet, Value, Workbook } from "../src/index.ts";

type Files = Record<string, string | Uint8Array>;

interface Packing {
  /** Leaves the files as they are instead of making them smaller. */
  stored?: boolean;
  /** Writes sizes and checksums behind each file, as programs do that cannot go back. */
  streamed?: boolean;
  /** Uses the fields for files of more than 4 GB. */
  big?: boolean;
  encrypted?: boolean;
}

const bytesOf = (content: string | Uint8Array): Uint8Array => (typeof content === "string" ? new TextEncoder().encode(content) : content);

/** Packs files like the programs that make .xlsx and .ods files. */
function zip(files: Files, { stored = false, streamed = false, big = false, encrypted = false }: Packing = {}): Uint8Array {
  const parts: Buffer[] = [];
  const list: Buffer[] = [];
  let offset = 0;
  const add = (...buffers: Uint8Array[]): void => {
    for (const buffer of buffers) {
      parts.push(Buffer.from(buffer));
      offset += buffer.length;
    }
  };
  const flags = (streamed ? 8 : 0) | (encrypted ? 1 : 0) | 0x800;
  for (const [name, content] of Object.entries(files)) {
    const data = bytesOf(content);
    const packed = stored ? data : deflateRawSync(data);
    const title = Buffer.from(name);
    const sizes = Buffer.alloc(12);
    sizes.writeUInt32LE(crc32(data), 0);
    sizes.writeUInt32LE(packed.length, 4);
    sizes.writeUInt32LE(data.length, 8);
    const entry = Buffer.alloc(46);
    entry.writeUInt32LE(0x02014b50, 0);
    entry.writeUInt16LE(flags, 8);
    entry.writeUInt16LE(stored ? 0 : 8, 10);
    sizes.copy(entry, 16);
    entry.writeUInt16LE(title.length, 28);
    entry.writeUInt32LE(offset, 42);
    let extra = Buffer.alloc(0);
    if (big) {
      extra = Buffer.alloc(28);
      extra.writeUInt16LE(1, 0);
      extra.writeUInt16LE(24, 2);
      [data.length, packed.length, offset].forEach((n, i) => extra.writeBigUInt64LE(BigInt(n), 4 + i * 8));
      for (const at of [20, 24, 42]) entry.writeUInt32LE(0xffffffff, at);
      entry.writeUInt16LE(extra.length, 30);
    }
    list.push(entry, title, extra);
    const header = Buffer.alloc(30);
    header.writeUInt32LE(0x04034b50, 0);
    header.writeUInt16LE(flags, 6);
    header.writeUInt16LE(stored ? 0 : 8, 8);
    if (!streamed) sizes.copy(header, 14);
    header.writeUInt16LE(title.length, 26);
    add(header, title, packed);
    if (streamed) add(Buffer.from("PK\x07\x08", "latin1"), sizes);
  }
  const start = offset;
  add(...list);
  const count = Object.keys(files).length;
  const end = Buffer.alloc(22);
  end.writeUInt32LE(0x06054b50, 0);
  end.writeUInt16LE(big ? 0xffff : count, 10);
  end.writeUInt32LE(offset - start, 12);
  end.writeUInt32LE(big ? 0xffffffff : start, 16);
  if (big) {
    const record = Buffer.alloc(56);
    record.writeUInt32LE(0x06064b50, 0);
    record.writeBigUInt64LE(BigInt(count), 32);
    record.writeBigUInt64LE(BigInt(start), 48);
    const place = Buffer.alloc(20);
    place.writeUInt32LE(0x07064b50, 0);
    place.writeBigUInt64LE(BigInt(offset), 8);
    add(record, place);
  }
  add(end);
  return Uint8Array.from(Buffer.concat(parts));
}

const OFFICE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const MAIN = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"';

const links = (targets: Record<string, string>): string =>
  `<Relationships>${Object.entries(targets)
    .map(([id, target]) => `<Relationship Id="${id}" Type="${OFFICE}/${id.replace(/\d+$/, "")}" Target="${target}"/>`)
    .join("")}</Relationships>`;

const cells = (rows: string): string => `<worksheet ${MAIN}><sheetData>${rows}</sheetData></worksheet>`;

interface Parts {
  /** Texts that cells mention by number. */
  strings?: string;
  /** Format codes. Style 1 is the first of them. */
  formats?: string[];
  /** What the workbook says about itself. */
  settings?: string;
  /** More files, or other versions of the usual ones. */
  files?: Files;
}

/** An .xlsx file with one sheet. */
function xlsx(rows: string, { strings, formats = [], settings = "", files = {} }: Parts = {}): Files {
  const codes = formats.map((code, i) => `<numFmt numFmtId="${200 + i}" formatCode="${code.replace(/&/g, "&amp;").replace(/"/g, "&quot;")}"/>`);
  const styles = [0, ...formats.map((_, i) => 200 + i)].map((id) => `<xf numFmtId="${id}"/>`);
  return {
    "[Content_Types].xml": "<Types/>",
    "_rels/.rels": links({ officeDocument1: "xl/workbook.xml" }),
    "xl/workbook.xml": `<workbook ${MAIN} xmlns:r="${OFFICE}">${settings}<sheets><sheet name="Data" sheetId="1" r:id="worksheet1"/></sheets></workbook>`,
    "xl/_rels/workbook.xml.rels": links({ worksheet1: "worksheets/sheet1.xml", styles1: "styles.xml", ...(strings ? { sharedStrings1: "sharedStrings.xml" } : {}) }),
    "xl/styles.xml": `<styleSheet ${MAIN}><numFmts>${codes.join("")}</numFmts><cellXfs>${styles.join("")}</cellXfs></styleSheet>`,
    ...(strings ? { "xl/sharedStrings.xml": `<sst ${MAIN}>${strings}</sst>` } : {}),
    "xl/worksheets/sheet1.xml": cells(rows),
    ...files,
  };
}

/** An .ods file. */
const ods = (tables: string, styles = ""): Files => ({
  mimetype: "application/vnd.oasis.opendocument.spreadsheet",
  "content.xml": `<office:document-content><office:automatic-styles>${styles}</office:automatic-styles><office:body><office:spreadsheet>${tables}</office:spreadsheet></office:body></office:document-content>`,
});

const table = (rows: string, attributes = 'table:name="Data"'): string => `<table:table ${attributes}>${rows}</table:table>`;

const text = (source: string, name = "table.csv"): Promise<Workbook> => read(bytesOf(source), name);

const first = async (files: Files, name = "file.xlsx"): Promise<Sheet> => (await read(zip(files), name)).sheets[0];

const rowsOf = async (book: Promise<Workbook>): Promise<Value[][]> => (await book).sheets[0].rows;

/** All formulas and formats of a sheet by position, because the lists have gaps. */
function filled(lists: Sheet["formulas"]): Record<string, string> {
  const out: Record<string, string> = {};
  lists?.forEach((row, r) => row?.forEach((entry, c) => (out[`${r},${c}`] = entry)));
  return out;
}

/** Writes text in an old encoding, by looking for the bytes that stand for each character. */
function encode(source: string, encoding: string): Uint8Array {
  const known = new Map<string, number[]>();
  const learn = (...bytes: number[]): void => {
    const c = new TextDecoder(encoding).decode(Uint8Array.from(bytes));
    if ([...c].length === 1 && c !== "\ufffd" && !known.has(c)) known.set(c, bytes);
  };
  for (let a = 0; a < 256; a++) learn(a);
  for (let a = 0x81; a < 0xff; a++) for (let b = 0x40; b < 0xff; b++) learn(a, b);
  // Some versions of Node take these bytes for control characters.
  if (encoding === "windows-1252") [..."€\x81‚ƒ„…†‡ˆ‰Š‹Œ\x8dŽ\x8f\x90‘’“”•–—˜™š›œ\x9džŸ"].forEach((c, i) => known.set(c, [0x80 + i]));
  return Uint8Array.from(
    [...source].flatMap((c) => {
      const bytes = known.get(c);
      assert.ok(bytes, `${encoding} has no ${c}`);
      return bytes;
    }),
  );
}

test("reads a small workbook with every kind of cell", async () => {
  const strings = "<si><t>Name</t></si><si><t>Köln</t></si>";
  const rows = `
    <row r="1"><c r="A1" t="s"><v>0</v></c><c r="C1" t="s"><v>1</v></c></row>
    <row r="4"><c r="A4"><v>12.5</v></c><c r="B4" t="b"><v>1</v></c><c r="C4" t="e"><v>#N/A</v></c><c r="D4" t="str"><f>A1&amp;"!"</f><v>Name!</v></c></row>`;
  const book = await read(zip(xlsx(rows, { strings })), "small.xlsx");
  assert.deepEqual(book, {
    name: "small.xlsx",
    type: "xlsx",
    sheets: [
      {
        name: "Data",
        rows: [
          ["Name", null, "Köln"],
          [12.5, true, "#N/A", "Name!"],
        ],
        rowNumbers: [1, 4],
        width: 4,
        formulas: [, [, , , 'A1&"!"']],
      },
    ],
  });
});

test("reads rows and cells that do not say where they are", async () => {
  const sheet = await first(xlsx('<row><c><v>1</v></c><c/><c><v>3</v></c></row><row/><row><c r="B3"><v>4</v></c><c><v>5</v></c></row>'));
  assert.deepEqual(sheet.rows, [
    [1, null, 3],
    [null, 4, 5],
  ]);
  assert.deepEqual(sheet.rowNumbers, [1, 3]);
});

test("reads tags with a prefix", async () => {
  const sheet = `<x:worksheet xmlns:x="${MAIN}"><x:sheetData><x:row r="1"><x:c r="A1" t="s"><x:v>0</x:v></x:c><x:c r="B1"><x:f>1+1</x:f><x:v>2</x:v></x:c></x:row></x:sheetData></x:worksheet>`;
  const strings = "<x:sst><x:si><x:r><x:t>pre</x:t></x:r><x:r><x:t>fix</x:t></x:r></x:si></x:sst>";
  const { rows, formulas } = await first(xlsx("", { strings: "-", files: { "xl/worksheets/sheet1.xml": sheet, "xl/sharedStrings.xml": strings } }));
  assert.deepEqual(rows, [["prefix", 2]]);
  assert.deepEqual(filled(formulas), { "0,1": "1+1" });
});

test("reads strict workbooks, which write dates out", async () => {
  const strict = "http://purl.oclc.org/ooxml";
  const files = xlsx('<row><c t="d" s="1"><v>2026-01-31</v></c><c t="d"><v>2026-01-31T13:45:00.000Z</v></c><c t="d"><v>07:30:00</v></c><c t="d"><v>2026-02-28T23:59:59.9999</v></c></row>');
  for (const name of Object.keys(files)) files[name] = String(files[name]).replaceAll("http://schemas.openxmlformats.org", strict);
  assert.deepEqual((await first(files)).rows, [["2026-01-31", "2026-01-31 13:45", "07:30", "2026-03-01"]]);
});

test("follows links to parts with unusual names", async () => {
  const sheets = (id: string): string => `<workbook xmlns:rel="x"><sheets><sheet name="One" sheetId="7" rel:id="${id}"/></sheets></workbook>`;
  const absolute = {
    "[Content_Types].xml": "<Types/>",
    "_rels/.rels": links({ officeDocument1: "/book/Main File.xml" }),
    "book/main file.xml": sheets("worksheet1"),
    "book/_rels/main file.xml.rels": links({ worksheet1: "/data/T%C3%A4belle.xml" }),
    "data/Täbelle.xml": cells("<row><c><v>1</v></c></row>"),
  };
  assert.deepEqual((await first(absolute)).rows, [[1]]);
  const backslashes = {
    "[Content_Types].xml": "<Types/>",
    "xl\\workbook.xml": sheets("worksheet1"),
    "xl\\_rels\\workbook.xml.rels": links({ worksheet1: "../xl/./sheets/../sheet.xml" }),
    "xl\\sheet.xml": cells("<row><c><v>2</v></c></row>"),
  };
  assert.deepEqual((await first(backslashes)).rows, [[2]]);
});

test("reads XML in every encoding that it may use", async () => {
  const xml = cells('<row><c t="inlineStr"><is><t>Köln 東京</t></is></c></row>');
  const wide = Buffer.from(`\ufeff${xml}`, "utf16le");
  const versions = {
    "UTF-8 with a mark": bytesOf(`\ufeff<?xml version="1.0" encoding="UTF-8"?>${xml}`),
    "UTF-16": wide,
    "UTF-16 the other way round": Buffer.from(wide).swap16(),
    "UTF-16 without a mark": wide.subarray(2),
    "an old Japanese one": encode(`<?xml version='1.0' encoding='Shift_JIS'?>${xml.replace("ö", "&#246;")}`, "shift_jis"),
  };
  for (const [what, data] of Object.entries(versions)) {
    assert.deepEqual((await first(xlsx("", { files: { "xl/worksheets/sheet1.xml": data } }))).rows, [["Köln 東京"]], what);
  }
});

test("reads XML that is written in an unusual way", async () => {
  const rows = `<!-- <row><c><v>9</v></c></row> -->
    <row r='1' note="a > b"><c r = "A1" t='inlineStr' ><is><t xml:space="preserve"> a<![CDATA[ <b> & ]]>c<!-- no -->d &lt;&#x4E2D;&#10;</t></is></c><?skip me?>
    <c r="B1"
       ><v><!-- one -->1<!-- two -->2</v></c></row>`;
  assert.deepEqual((await first(xlsx(rows))).rows, [[" a <b> & cd <中\n", 12]]);
});

test("reads rich text, but leaves out the reading aids above Japanese text", async () => {
  const strings =
    '<si><r><t>東</t></r><r><rPr><b/></rPr><t xml:space="preserve">京 </t></r><rPh sb="0" eb="2"><t>トウキョウ</t></rPh><phoneticPr fontId="1"/></si><si/><si><t/></si><si><t>line 1_x000D_\r\nline 2 _x005F_x0041_ A_x0042_</t></si>';
  const rows = [0, 1, 2, 3].map((n) => `<c t="s"><v>${n}</v></c>`).join("");
  assert.deepEqual((await first(xlsx(`<row>${rows}</row>`, { strings }))).rows, [["東京 ", null, null, "line 1\nline 2 _x0041_ AB"]]);
});

test("reads numbers however they are written", async () => {
  const numbers = ["1E-3", "-0", " 5 ", "1.7976931348623157E+308", "0.1", "INF", "", "  ", "00012", "4.0"].map((v) => `<c><v>${v}</v></c>`).join("");
  const { rows, formats } = await first(xlsx(`<row>${numbers}<c t="inlineStr"><v>00012</v></c><c t="str"><v> </v></c></row>`));
  assert.deepEqual(rows, [[0.001, 0, 5, 1.7976931348623157e308, 0.1, "INF", null, null, 12, 4, "00012", " "]]);
  assert.equal(formats, undefined);
});

test("reads dates, times and durations", async () => {
  const formats = ["yyyy-mm-dd", "h:mm", "[h]:mm:ss", "m/d/yy h:mm", '[$-804]yyyy"年"m"月"d"日";@', "[$-F800]dddd\\,\\ mmmm\\ dd\\,\\ yyyy", "yyyy年m月d日", '[$-409]h:mm\\ AM/PM;@', "ge.m.d"];
  const dates: [value: number, style: number, text: string][] = [
    [46053, 1, "2026-01-31"],
    [46053.572916666664, 1, "2026-01-31 13:45"],
    [0.5729166666666666, 2, "13:45"],
    [0.999988425925926, 2, "23:59:59"],
    [1.5, 3, "36:00"],
    [46053.99999999999, 4, "2026-02-01"],
    [46053, 5, "2026-01-31"],
    [46053, 6, "2026-01-31"],
    [46053, 7, "2026-01-31"],
    [0.25, 8, "06:00"],
    [46053, 9, "2026-01-31"],
    [1, 1, "1900-01-01"],
    [59, 1, "1900-02-28"],
    [61, 1, "1900-03-01"],
  ];
  const row = dates.map(([value, style]) => `<c s="${style}"><v>${value}</v></c>`).join("");
  assert.deepEqual((await first(xlsx(`<row>${row}</row>`, { formats }))).rows, [dates.map(([, , shown]) => shown)]);
});

test("reads workbooks that count days from 1904", async () => {
  const row = '<row><c s="1"><v>0</v></c><c s="1"><v>44591</v></c><c><v>44591</v></c></row>';
  for (const settings of ['<workbookPr date1904="1"/>', '<workbookPr date1904="true"/>']) {
    assert.deepEqual((await first(xlsx(row, { formats: ["d-mmm-yyyy"], settings }))).rows, [["1904-01-01", "2026-01-31", 44591]]);
  }
});

test("tells dates in Asian files from times, although both use the same formats", async () => {
  const styles = [31, 32, 34, 55, 58, 72, 14, 21].map((id) => `<xf numFmtId="${id}"/>`).join("");
  const row = [46053, 0.5, 46053, 0.5, 46053, 46053, 46053.5, 0.75].map((v, s) => `<c s="${s}"><v>${v}</v></c>`).join("");
  const sheet = await first(xlsx(`<row>${row}</row>`, { files: { "xl/styles.xml": `<styleSheet><cellXfs>${styles}</cellXfs></styleSheet>` } }));
  assert.deepEqual(sheet.rows, [["2026-01-31", "12:00", "2026-01-31", "12:00", "2026-01-31", "2026-01-31", "2026-01-31 12:00", "18:00"]]);
});

test("does not take number formats for dates because of a letter", async () => {
  const formats = ['0.00"d"', "[Red]0", '#,##0\\ "days"', "[$$-409]#,##0.00", '_-* #,##0.00\\ "€"_-', "0.00E+00", "General", "Standard", "@", "[$kr-41D] 0"];
  const row = formats.map((_, i) => `<c s="${i + 1}"><v>46053</v></c>`).join("");
  const sheet = await first(xlsx(`<row>${row}<c s="11" t="s"><v>0</v></c></row>`, { formats: [...formats, "yyyy-mm-dd"], strings: "<si><t>46053</t></si>" }));
  assert.deepEqual(sheet.rows, [[...formats.map(() => 46053), "46053"]]);
  assert.deepEqual(Object.values(filled(sheet.formats)), formats.filter((code) => !/^(General|Standard|@)$/.test(code)));
});

test("finds the right format in files that list some of them twice", async () => {
  const twice = '<mc:AlternateContent><mc:Choice Requires="hs"><xf numFmtId="1"/></mc:Choice><mc:Fallback><xf numFmtId="14"/></mc:Fallback></mc:AlternateContent>';
  const files = { "xl/styles.xml": `<styleSheet><cellXfs><xf numFmtId="0"/>${twice}<xf numFmtId="10"/></cellXfs></styleSheet>` };
  const { rows, formats } = await first(xlsx('<row><c s="1"><v>46053</v></c><c s="2"><v>0.5</v></c></row>', { files }));
  assert.deepEqual(rows, [["2026-01-31", 0.5]]);
  assert.deepEqual(filled(formats), { "0,1": "0.00%" });
});

test("keeps the format of numbers, so that they can be shown as in Excel", async () => {
  const styles = [0, 2, 3, 9, 10, 44].map((id) => `<xf numFmtId="${id}"/>`).join("");
  const files = { "xl/styles.xml": `<styleSheet><cellXfs>${styles}</cellXfs><dxfs><dxf><numFmt numFmtId="2" formatCode="yyyy"/></dxf></dxfs></styleSheet>` };
  const { rows, formats } = await first(xlsx(`<row>${styles.match(/<xf/g)?.map((_, s) => `<c s="${s}"><v>1234.5</v></c>`).join("")}</row>`, { files }));
  assert.deepEqual(rows[0].map((v, c) => display(v, formats?.[0]?.[c])), ["1234.5", "1234.50", "1,235", "123450%", "123450.00%", "$1,234.50"]);
});

test("writes shared formulas out for every cell", async () => {
  const rows = `
    <row r="2"><c r="C2"><f t="shared" ref="C2:C4" si="0">A2*$B$1+SUM(A$1:A2)&amp;"A1"</f><v>1</v></c></row>
    <row r="3"><c r="C3"><f t="shared" si="0"/><v>2</v></c><c r="D3"><f t="shared" si="0"></f><v>3</v></c></row>
    <row r="4"><c r="C4"><f>=1+1</f><v>2</v></c><c r="D4"><f t="shared" si="9"/><v>7</v></c></row>`;
  const { formulas, rows: values } = await first(xlsx(rows));
  assert.deepEqual(filled(formulas), {
    "0,2": 'A2*$B$1+SUM(A$1:A2)&"A1"',
    "1,2": 'A3*$B$1+SUM(A$1:A3)&"A1"',
    "1,3": 'B3*$B$1+SUM(B$1:B3)&"A1"',
    "2,2": "1+1",
  });
  assert.deepEqual(values[2], [null, null, 2, 7]);
});

test("shows an array formula in all cells that it fills, as Excel does", async () => {
  const rows = `
    <row r="1"><c r="A1"><v>5</v></c><c r="B1"><f t="array" ref="B1:C2">A1:A2*{1,2}</f><v>5</v></c><c r="C1"><v>10</v></c></row>
    <row r="2"><c r="A2"><v>6</v></c><c r="B2"><v>6</v></c><c r="C2"><v>12</v></c><c r="D2"><f t="array" ref="D2">SUM(A1:A2)</f><v>11</v></c></row>
    <row r="3"><c r="B3"><v>1</v></c></row>`;
  assert.deepEqual(filled((await first(xlsx(rows))).formulas), {
    "0,1": "A1:A2*{1,2}",
    "0,2": "A1:A2*{1,2}",
    "1,1": "A1:A2*{1,2}",
    "1,2": "A1:A2*{1,2}",
    "1,3": "SUM(A1:A2)",
  });
});

test("LibreOffice files say nothing about results that are an empty text", async () => {
  const row = (item: string, result: string): string =>
    `<table:table-row><table:table-cell office:value-type="string"><text:p>${item}</text:p></table:table-cell><table:table-cell table:formula="of:=IF([.C1]=1;&quot;late&quot;;&quot;&quot;)"${result}/></table:table-row>`;
  const late = ' office:value-type="string" office:string-value="late"';
  const list = (...results: string[]): Files => ods(`<table:table table:name="Jobs">${results.map((r, i) => row(`Job ${i + 1}`, r)).join("")}</table:table>`);
  const old = await read(zip(list(late, "", "", "", late)), "old.ods");
  const now = await read(zip(list(late, "", "", "", "")), "new.ods");
  assert.deepEqual([old.sheets[0].unsaved, now.sheets[0].unsaved, old.notes, now.notes], [undefined, undefined, undefined, undefined]);
  assert.equal(compare(old, now).counts.results, 1);
  assert.equal((await read(zip(list("", "", "", "", "")), "script.ods")).sheets[0].unsaved, true);
});

test("says when formulas were saved without their results", async () => {
  const none = '<row><c><v>2</v></c><c><f>A1*2</f></c><c><f>A1*3</f><v></v></c><c><f>A1*4</f><v/></c></row>';
  const without = await read(zip(xlsx(none)), "script.xlsx");
  assert.equal(without.sheets[0].unsaved, true);
  assert.deepEqual(without.sheets[0].rows, [[2]]);
  assert.match(without.notes?.[0] ?? "", /^The formulas in script\.xlsx were saved without their results/);
  assert.equal(without.sheets[0].width, 4);

  const blank = await read(zip(xlsx('<row><c><f>A1&amp;""</f><v>0</v></c><c t="str"><f>IF(A1=0,"",1)</f><v></v></c><c t="str"><f>""</f></c></row>')), "saved.xlsx");
  assert.equal(blank.sheets[0].unsaved, undefined);
  assert.equal(blank.notes, undefined);
});

test("knows that some scripts write zero as the result of every formula", async () => {
  const settings = '<calcPr calcId="124519" fullCalcOnLoad="1"/>';
  const zeros = await first(xlsx("<row><c><v>2</v></c><c><f>A1*2</f><v>0</v></c><c><f>A1*3</f><v>0</v></c></row>", { settings }));
  assert.deepEqual(zeros.rows, [[2, null, null]]);
  assert.equal(zeros.unsaved, true);
  const saved = await first(xlsx("<row><c><v>2</v></c><c><f>A1*2</f><v>4</v></c><c><f>A1*0</f><v>0</v></c></row>", { settings }));
  assert.deepEqual(saved.rows, [[2, 4, 0]]);
  assert.equal(saved.unsaved, undefined);
});

test("reads hidden sheets and leaves out what has no cells", async () => {
  const sheets = ["Shown", "Chart", "Hidden", "Very hidden", "Empty", "Module"];
  const states = ["", "", 'state="hidden"', 'state="veryHidden"', 'state="visible"', ""];
  const kinds = ["worksheet1", "chartsheet2", "worksheet3", "worksheet4", "worksheet5", ""];
  const files = {
    "xl/workbook.xml": `<workbook><sheets>${sheets.map((name, i) => `<sheet name="${name}" ${states[i]} r:id="${kinds[i]}"/>`).join("")}</sheets></workbook>`,
    "xl/_rels/workbook.xml.rels": links(Object.fromEntries(kinds.filter(Boolean).map((id) => [id, `${id}.xml`]))),
    "xl/worksheet1.xml": cells("<row><c><v>1</v></c></row>"),
    "xl/chartsheet2.xml": "<chartsheet/>",
    "xl/worksheet3.xml": cells("<row><c><v>3</v></c></row>"),
    "xl/worksheet4.xml": cells("<row><c><v>4</v></c></row>"),
    "xl/worksheet5.xml": "<worksheet><sheetData/></worksheet>",
  };
  const book = await read(zip(xlsx("", { files })), "charts.xlsx");
  assert.deepEqual(
    book.sheets.map((s) => [s.name, s.hidden ?? false, s.rows]),
    [
      ["Shown", false, [[1]]],
      ["Hidden", true, [[3]]],
      ["Very hidden", true, [[4]]],
      ["Empty", false, []],
    ],
  );
});

test("opens zip files from all kinds of programs", async () => {
  const files = xlsx("<row><c><v>42</v></c></row>");
  const kinds: Packing[] = [{}, { stored: true }, { streamed: true }, { big: true }, { stored: true, streamed: true, big: true }];
  for (const packing of kinds) assert.deepEqual(await rowsOf(read(zip(files, packing), "file.xlsx")), [[42]], JSON.stringify(packing));
  const withComment = Buffer.concat([zip(files).slice(0, -2), Buffer.from([5, 0]), Buffer.from("hello")]);
  assert.deepEqual(await rowsOf(read(withComment, "file.xlsx")), [[42]]);
  // The data may be a part of a longer buffer, as Node often hands it over.
  const inside = Buffer.concat([Buffer.alloc(7), zip(files)]).subarray(7);
  assert.deepEqual(await rowsOf(read(inside, "file.xlsx")), [[42]]);
});

test("reads LibreOffice files with repeated rows and cells", async () => {
  const rows = `
    <table:table-column table:number-columns-repeated="16384"/>
    <table:table-header-rows><table:table-row><table:table-cell office:value-type="string"><text:p>Name</text:p></table:table-cell></table:table-row></table:table-header-rows>
    <table:table-row table:number-rows-repeated="3"><table:table-cell table:number-columns-repeated="16384"/></table:table-row>
    <table:table-row-group><table:table-row-group><table:table-row table:number-rows-repeated="2">
      <table:table-cell table:number-columns-repeated="2"/><table:table-cell table:number-columns-repeated="2" office:value-type="float" office:value="7"><text:p>7</text:p></table:table-cell>
      <table:table-cell table:number-columns-repeated="16380"/></table:table-row></table:table-row-group></table:table-row-group>
    <table:table-row><table:table-cell table:number-columns-spanned="2" office:value-type="string"><text:p>wide</text:p></table:table-cell><table:covered-table-cell/><table:table-cell office:value-type="string"><text:p>next</text:p></table:table-cell></table:table-row>
    <table:table-row table:number-rows-repeated="1048569"><table:table-cell table:number-columns-repeated="16384"/></table:table-row>`;
  const sheet = await first(ods(table(rows)), "file.ods");
  assert.deepEqual(sheet, {
    name: "Data",
    rows: [["Name"], [null, null, 7, 7], [null, null, 7, 7], ["wide", null, "next"]],
    rowNumbers: [1, 5, 6, 7],
    width: 4,
  });
});

/** One row of cells for an .ods file. Each has its attributes and the text it shows. */
const odsRow = (...content: [attributes: string, shown: string][]): string =>
  `<table:table-row>${content.map(([attributes, shown]) => `<table:table-cell ${attributes}><text:p>${shown}</text:p></table:table-cell>`).join("")}</table:table-row>`;

test("reads every kind of value from LibreOffice files", async () => {
  const row = odsRow(
    ['office:value-type="float" office:value="1234.5"', "1,234.50"],
    ['office:value-type="percentage" office:value="0.125"', "12.5%"],
    ['office:value-type="currency" office:currency="EUR" office:value="-1234.5"', "-1.234,50 €"],
    ['office:value-type="boolean" office:boolean-value="true"', "WAHR"],
    ['office:value-type="date" office:date-value="2026-01-31"', "31.01.26"],
    ['office:value-type="date" office:date-value="2026-01-31T13:44:59.999999999"', "31.01.26 13:45"],
    ['office:value-type="time" office:time-value="PT07H30M00S"', "07:30"],
    ['office:value-type="time" office:time-value="PT36H00M05.5S"', "36:00:05.5"],
    ['table:formula="of:=1/0" office:value-type="string" office:string-value="" calcext:value-type="error"', "#DIV/0!"],
    ['table:formula="of:=1/0" office:value-type="float" office:value="0"', "#DIV/0!"],
    ['office:value-type="string" office:string-value="kept"', "kept"],
    ['office:value-type="float" office:value="-0"', "0"],
  );
  const { rows, formats } = await first(ods(table(row)), "file.ods");
  assert.deepEqual(rows, [[1234.5, 0.125, -1234.5, true, "2026-01-31", "2026-01-31 13:45", "07:30", "36:00:05.5", "#DIV/0!", "#DIV/0!", "kept", 0]]);
  assert.deepEqual(filled(formats), { "0,0": "#,##0.00", "0,1": "0.0%", "0,2": '#,##0.00" €"' });
});

test("works out number formats from what LibreOffice shows", async () => {
  const cases: [value: string, shown: string, inOurFormat: string][] = [
    ["1.234", "1.234", "1.234"],
    ["1234", "1.234", "1,234"],
    ["1234", "1,234", "1,234"],
    ["1234567.891", "1 234 567,89", "1,234,567.89"],
    ["5", "$5.00", "$5.00"],
    ["-5", "-$5.00", "-$5.00"],
    ["12", "12 Stück", "12 Stück"],
    ["0.5", "0,5", "0.5"],
    ["0.333333333333333", "0.333", "0.333"],
    ["1200000", "1.2E+06", "1200000"],
    ["46053", "31.01.2026", "46053"],
    ["3", "3", "3"],
  ];
  const row = odsRow(...cases.map(([value, shown]): [string, string] => [`office:value-type="float" office:value="${value}"`, shown]));
  const { rows, formats } = await first(ods(table(row)), "file.ods");
  assert.deepEqual(
    rows[0].map((v, c) => display(v, formats?.[0]?.[c])),
    cases.map(([, , shown]) => shown),
  );
});

test("reads text with several lines, spaces and links from LibreOffice files", async () => {
  const cell = `<table:table-cell office:value-type="string">
      <office:annotation><dc:creator>Somebody</dc:creator><text:p>a comment</text:p></office:annotation>
      <text:p>two<text:s text:c="2"/>spaces<text:tab/>and  <text:span text:style-name="T1">more</text:span></text:p><text:p/><text:p><text:a xlink:href="https://example.org">link</text:a><text:line-break/><text:ruby><text:ruby-base>東</text:ruby-base><text:ruby-text>とう</text:ruby-text></text:ruby></text:p>
      <draw:frame><draw:text-box><text:p>a picture</text:p></draw:text-box></draw:frame></table:table-cell>`;
  assert.deepEqual((await first(ods(table(`<table:table-row>${cell}</table:table-row>`)), "file.ods")).rows, [["two  spaces\tand  more\n\nlink\n東"]]);
});

test("writes LibreOffice formulas like Excel does", async () => {
  const formulas: [theirs: string, ours: string][] = [
    ["of:=SUM([.B2:.B10];[$Prices.A1];[.$C$3])", "SUM(B2:B10,Prices!A1,$C$3)"],
    ["of:=[$'My ''best'' sheet'.B2]*2", "'My ''best'' sheet'!B2*2"],
    ["of:=SUM([$Jan.A1:.B5];[$Jan.A1:$Mar.B5])", "SUM(Jan!A1:B5,Jan:Mar!A1:B5)"],
    ['of:=IF([.A1]=&quot;a;[b]&quot;;{1;2|3;4};&quot;&quot;)', 'IF(A1="a;[b]",{1,2;3,4},"")'],
    ["of:=COM.MICROSOFT.CONCAT([.A:.A];[.1:.3])", "CONCAT(A:A,1:3)"],
    ["oooc:=[.A1]", "A1"],
    ["=[.A1]+1", "A1+1"],
    ["msoxl:=SUM(A1,Table1[Net price])", "SUM(A1,Table1[Net price])"],
    ["of:=[.#REF!]+[$Prices.#REF!#REF!]", "#REF!+Prices!#REF!#REF!"],
  ];
  const row = odsRow(...formulas.map(([theirs]): [string, string] => [`table:formula="${theirs.replace(/"/g, "&quot;")}" office:value-type="float" office:value="1"`, "1"]));
  const sheet = await first(ods(table(row)), "file.ods");
  assert.deepEqual(Object.values(filled(sheet.formulas)), formulas.map(([, ours]) => ours));
});

test("leaves out what is not part of a sheet in LibreOffice files", async () => {
  const cell = (n: number): string => `<table:table-row><table:table-cell office:value-type="float" office:value="${n}"><text:p>${n}</text:p></table:table-cell></table:table-row>`;
  const styles = '<style:style style:name="ta1"><style:table-properties table:display="true"/></style:style><style:style style:name="ta2"><style:table-properties table:display="false"/></style:style>';
  const tables = `
    <table:tracked-changes><table:cell-content-change><table:previous><table:change-track-table-cell office:value-type="float" office:value="8"><text:p>8</text:p></table:change-track-table-cell></table:previous></table:cell-content-change></table:tracked-changes>
    ${table(`<table:shapes><draw:frame><draw:object><table:table table:name="local-table">${cell(9)}</table:table></draw:object></draw:frame></table:shapes>${cell(1)}`, 'table:name="Shown" table:style-name="ta1"')}
    ${table(cell(2), 'table:name="Hidden" table:style-name="ta2"')}
    ${table(cell(3), `table:name="'file:///somewhere/else.ods'#$Sheet1" table:style-name="ta_extref"`)}
    <table:table table:name="Empty"/>`;
  const book = await read(zip(ods(tables, styles)), "file.ods");
  assert.deepEqual(
    book.sheets.map((s) => [s.name, s.hidden ?? false, s.rows]),
    [
      ["Shown", false, [[1]]],
      ["Hidden", true, [[2]]],
      ["Empty", false, []],
    ],
  );
});

test("reads LibreOffice files that are a single XML file", async () => {
  const flat = `<?xml version="1.0" encoding="UTF-8"?>\n<office:document xmlns:office="x" office:mimetype="application/vnd.oasis.opendocument.spreadsheet"><office:body>${table(odsRow(['office:value-type="string"', "flat"]))}</office:body></office:document>`;
  const book = await text(flat, "flat.fods");
  assert.equal(book.type, "ods");
  assert.deepEqual(book.sheets[0].rows, [["flat"]]);
});

const csvCases: Record<string, [source: string, rows: Value[][], rowNumbers?: number[]]> = {
  "one column": ["a\nb\nc", [["a"], ["b"], ["c"]]],
  "only a header": ["id,name", [["id", "name"]]],
  "Windows line endings": ["a,b\r\n1,2\r\n", [["a", "b"], ["1", "2"]]],
  "old Mac line endings": ["a,b\r1,2\r", [["a", "b"], ["1", "2"]]],
  "mixed line endings": ["a,b\r\n1,2\n3,4\r5,6", [["a", "b"], ["1", "2"], ["3", "4"], ["5", "6"]]],
  "blank lines, which count as rows": ["\n\na,b\n\n1,2\n\n", [["a", "b"], ["1", "2"]], [3, 5]],
  "separators at the end": ["a,b,,\n,,,\n1,2,,", [["a", "b"], ["1", "2"]], [1, 3]],
  "uneven rows": ["a,b,c\n1\n1,2,3,4\n1,2,3", [["a", "b", "c"], ["1"], ["1", "2", "3", "4"], ["1", "2", "3"]]],
  "line breaks in a cell, which is still one row": ['a,b\n"1\r\n2",x\ny,z', [["a", "b"], ["1\n2", "x"], ["y", "z"]]],
  "quotes in odd places": ['a"b",5" pipe,"x"y"z","""in"" quotes"\n"","",1', [['a"b"', '5" pipe', 'xy"z"', '"in" quotes'], [null, null, "1"]]],
  "a missing closing quote": ['a,b\n"open,1\n2,3', [["a", "b"], ['"open', "1"], ["2", "3"]]],
  "numbers that Excel should not change": ['1,="00123"\n2,"=""0045"""\n3,=A1', [["1", "00123"], ["2", "0045"], ["3", "=A1"]]],
  "zero bytes": ["a\0,b\0\n1,\0", [["a", "b"], ["1"]]],
  "signs between the parts of a barcode": ["0104912345678904\x1d10AB1\x1e\x04,5\n0104912345678911\x1d10AB2\x1e\x04,7", [["0104912345678904\x1d10AB1\x1e\x04", "5"], ["0104912345678911\x1d10AB2\x1e\x04", "7"]]],
  "a mark at the end, as in old programs": ["a,b\r\n1,2\r\n\x1a", [["a", "b"], ["1", "2"]]],
  "a mark at the start": ["\ufeffa,b\n1,2", [["a", "b"], ["1", "2"]]],
  "a line that names the separator, which Excel hides": ["sep=|\r\na|b,c\r\n1|2", [["a", "b,c"], ["1", "2"]], [1, 2]],
  "semicolons and decimal commas": ["A;1,50\nB;2,75", [["A", "1,50"], ["B", "2,75"]]],
  "semicolons and more decimal commas": ["1,50;2,75\n3,10;4,20", [["1,50", "2,75"], ["3,10", "4,20"]]],
  "semicolons and names with commas": ["Lee, Ann;12\nRay, Bo;7", [["Lee, Ann", "12"], ["Ray, Bo", "7"]]],
  "semicolons, names and quoted commas": ['"a,""b""";Lee, Ann\n{};Ray, Bo', [['a,"b"', "Lee, Ann"], ["{}", "Ray, Bo"]]],
  "commas and lists with bars": ["1,red | blue | old\n2,big | flat | new", [["1", "red | blue | old"], ["2", "big | flat | new"]]],
  "bars with spaces": ["id | name\n1 | x\n2 | y", [["id ", " name"], ["1 ", " x"], ["2 ", " y"]]],
  "commas and lists with semicolons": ["1,red;blue\n2,green;black", [["1", "red;blue"], ["2", "green;black"]]],
  "tabs and commas in numbers": ["1,234\t5,678\n9,000\t1,111", [["1,234", "5,678"], ["9,000", "1,111"]]],
  "cells copied from a spreadsheet": ['Ann\t"one\ntwo"\nBob\tthree, four', [["Ann", "one\ntwo"], ["Bob", "three, four"]]],
  "e-mails in cells": ['file,message\n1,"Subject: Hi\nMIME-Version: 1.0\n\nHello"', [["file", "message"], ["1", "Subject: Hi\nMIME-Version: 1.0\n\nHello"]]],
  "a title above the table": ["Report, May\n\nid;name\n1;x\n2;y", [["Report, May"], ["id", "name"], ["1", "x"], ["2", "y"]], [1, 3, 4, 5]],
};

for (const [what, [source, rows, rowNumbers = rows.map((_, r) => r + 1)]] of Object.entries(csvCases)) {
  test(`reads CSV with ${what}`, async () => {
    const [sheet] = (await text(source, "my.table.csv")).sheets;
    assert.deepEqual(sheet, { name: "my.table", rows, rowNumbers, width: Math.max(...rows.map((row) => row.length)) });
  });
}

test("reads an empty CSV file as an empty sheet", async () => {
  for (const source of ["", "\n", "\ufeff"]) assert.deepEqual(await text(source), { name: "table.csv", type: "csv", sheets: [{ name: "table", rows: [], rowNumbers: [], width: 0 }] });
});

const languages: [language: string, encoding: string, short: string, long: string][] = [
  ["German", "windows-1252", "Käse", "Straße;Größe;Preis\nMünchen;groß;5,00 €\nKöln;übergroß;7,50 €"],
  ["French", "windows-1252", "Été", "Société,Prénom,Payé\nHôtel de la Plage,Zoé,à moitié\nL’Épicerie,Françoise,déjà"],
  ["Spanish", "windows-1252", "Año", "Año,Dirección\n¿Cuándo?,España\nMañana,Peñíscola n.º 5"],
  ["Polish", "windows-1250", "zażółć gęślą jaźń", "Miasto;Województwo;Cena\nŁódź;łódzkie;100\nGdańsk;pomorskie;200\nKraków;małopolskie;Część"],
  ["Turkish", "windows-1254", "Iğdır", "Şehir;Fiyat;Tür\nİstanbul;100;ağaç\nDiyarbakır;200;çiçek"],
  ["Russian", "windows-1251", "Цена", "Название;Цена\nМосква;100\nСанкт-Петербург;«Нева»"],
  ["Simplified Chinese", "gb18030", "价格", "名称,价格,数量\n北京,100,5\n上海市,200,个"],
  ["Traditional Chinese", "big5", "價格", "名稱,價格,數量\n臺北市,100,5\n高雄,200,個"],
  ["Japanese", "shift_jis", "価格です", "名前,価格,メモ\n東京都,100,これはテストです\n大阪,200,ﾃｽﾄ"],
  ["Japanese with little kana", "shift_jis", "東京都", "名前,価格,数量\n東京都,100,5\n大阪府,200,個"],
  ["Korean", "euc-kr", "가격", "이름,가격,수량\n서울,100,5\n부산,200,개"],
];

for (const [language, encoding, short, long] of languages) {
  test(`recognises ${language} text in its old encoding`, async () => {
    for (const source of [short, long, `${"id,name\n".repeat(500)}${long}`]) {
      assert.deepEqual(await rowsOf(read(encode(source, encoding), "old.csv")), await rowsOf(text(source)));
    }
  });
}

test("recognises files with only one or two special characters", async () => {
  const lines = ["Café", "25 °C", "5 €", "£20", "½ cup", "±5%", "m²", "10 µL", "don’t", "2024–2026", "Zoë", "São Paulo", "MÜLLER", "Acme®", "¥100", "“so”"];
  for (const special of lines) {
    const source = `id,note\n1,plain text\n2,${special}\n3,more`;
    assert.deepEqual(await rowsOf(read(encode(source, "windows-1252"), "x.csv")), await rowsOf(text(source)), special);
  }
});

test("reads files with the same sign in many different words", async () => {
  const signs = [
    ["John’s", "Mary’s", "it’s", "don’t", "the boys’ room", "O’Neill", "rock ’n’ roll", "l’eau"],
    ["wait…", "and so on…", "more…", "Loading…", "To be continued…", "etc…"],
    ["Paris–Berlin", "cost–benefit", "2019–2020", "Mon – Fri", "a—b", "yes—no", "north–south"],
    ["“one”", "“two”", "‘three’", "„vier“", "•five", "•six", "Seven™", "Eight®", "€9", "10€"],
  ];
  for (const words of [...signs, signs.flat()]) {
    const source = `id;note\n${words.map((word, n) => `${n};${word}`).join("\n")}`;
    assert.deepEqual(await rowsOf(read(encode(source, "windows-1252"), "x.csv")), await rowsOf(text(source)));
  }
});

test("reads lists of names from many countries", async () => {
  const names = "Córdoba Peña Gómez Åsa Désirée Ångström André Jørgen Gonçalves Sánchez Þór François Málaga Søren João Bjørn Cefalù Tromsø Édouard Müller".split(" ");
  const source = `id;name\n${names.map((name, n) => `${n};${name}`).join("\n")}`;
  assert.deepEqual(await rowsOf(read(encode(source, "windows-1252"), "x.csv")), await rowsOf(text(source)));
});

test("reads files from Excel's \"CSV (MS-DOS)\" and from old Russian programs", async () => {
  const files = [
    ["Gr\x94\xe1e;Preis\nT\x81r;12\nW\x84sche;13\n\x99l f\x81r K\x94ln;14", "Größe;Preis\nTür;12\nWäsche;13\nÖl für Köln;14"],
    ["R\x82gion;Prix\nOrl\x82ans;12\nBesan\x87on;13\nN\x8cmes, \x85 c\x93t\x82;14", "Région;Prix\nOrléans;12\nBesançon;13\nNîmes, à côté;14"],
    ["Miasto;Cena\n\x9d\xa2d\xab;12\nGda\xe4sk;13\nPozna\xe4, cz\xa9\x98\x86;14", "Miasto;Cena\nŁódź;12\nGdańsk;13\nPoznań, część;14"],
    ["\x83\xae\xe0\xae\xa4;\x96\xa5\xad\xa0\n\x8c\xae\xe1\xaa\xa2\xa0;100\n\x8a\xa0\xa7\xa0\xad\xec;200", "Город;Цена\nМосква;100\nКазань;200"],
    ["\xe7\xcf\xd2\xcf\xc4;\xe3\xc5\xce\xc1\n\xed\xcf\xd3\xcb\xd7\xc1;100\n\xeb\xc1\xda\xc1\xce\xd8;200", "Город;Цена\nМосква;100\nКазань;200"],
  ];
  for (const [bytes, source] of files) assert.deepEqual(await rowsOf(read(Buffer.from(bytes, "latin1"), "old.csv")), await rowsOf(text(source)));
});

test("reads UTF-8 and UTF-16 with and without a mark", async () => {
  for (const source of ["a,Köln\n1,東京", "名前,価格\n東京,大阪", "plain,text\n1,2", "é"]) {
    const wide = Buffer.from(source, "utf16le");
    const expected = await rowsOf(text(source));
    assert.deepEqual(await rowsOf(text(`\ufeff${source}`)), expected);
    assert.deepEqual(await rowsOf(read(Buffer.concat([Buffer.from([0xff, 0xfe]), wide]), "x.csv")), expected);
    assert.deepEqual(await rowsOf(read(Buffer.concat([Buffer.from([0xfe, 0xff]), Buffer.from(wide).swap16()]), "x.csv")), expected);
    if (!source.includes("\n") || source.includes("価")) continue;
    assert.deepEqual(await rowsOf(read(wide, "x.csv")), expected);
    assert.deepEqual(await rowsOf(read(Buffer.from(wide).swap16(), "x.csv")), expected);
  }
});

test("reads UTF-8 files that were cut off or have a line in another encoding", async () => {
  const source = bytesOf("id,ort\n1,Köln\n2,Zürich\n3,Düsseldorf\n4,Fürth ü");
  assert.deepEqual((await rowsOf(read(source.slice(0, -1), "cut.csv"))).slice(0, 4), [["id", "ort"], ["1", "Köln"], ["2", "Zürich"], ["3", "Düsseldorf"]]);
  const mixed = Buffer.concat([source, Buffer.from("\n5,"), encode("Lübeck Größe Café", "windows-1252"), bytesOf("\n6,Mönchengladbach")]);
  assert.deepEqual((await rowsOf(read(mixed, "mixed.csv"))).slice(-3), [["4", "Fürth ü"], ["5", "Lübeck Größe Café"], ["6", "Mönchengladbach"]]);
});

test("reads web pages that call themselves .xls", async () => {
  const page = `<html xmlns:x="urn:schemas-microsoft-com:office:excel"><head><meta http-equiv=Content-Type content="text/html; charset=windows-1252"><style>td { color: red } <!-- <table> --></style><title>No</title></head>
    <body><h1>Report</h1><TABLE border=1><tr><th colspan=2>Name &amp; place<th rowspan='2'>Total</tr>
    <tr><td>Zo&euml; &euro;5</td><td>K\u00f6ln<br>S\u00fcd</td></tr>
    <tr><td>&nbsp;</td><td align="right" x:num>5 < 6</td><td><p>one</p><p>two</p></td>
    </table><table><tr><td><b>last</b> <i>one</i><script>if (a < b) document.write("<td>no</td>")</script></td></tr></table></body></html>`;
  const book = await read(encode(page, "windows-1252"), "export.xls");
  assert.equal(book.type, "csv");
  assert.deepEqual(book.sheets, [
    {
      name: "export",
      rows: [["Name & place", null, "Total"], ["Zoë €5", "Köln\nSüd"], [null, "5 < 6", "one\ntwo"], ["last one"]],
      rowNumbers: [1, 2, 3, 4],
      width: 3,
    },
  ]);
});

test("reads XML spreadsheets from Excel 2003 and from web systems", async () => {
  const source = `<?xml version="1.0"?><?mso-application progid="Excel.Sheet"?>
    <Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet" xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet">
    <Styles><Style ss:ID="Default"/><Style ss:ID="s1"><NumberFormat ss:Format="Percent"/></Style><Style ss:ID="s2"><NumberFormat ss:Format="yyyy\\-mm\\-dd"/></Style></Styles>
    <Worksheet ss:Name="First"><Table>
      <Row><Cell ss:MergeAcross="1"><Data ss:Type="String">Name &amp; more</Data><Comment><ss:Data><B>no</B></ss:Data></Comment></Cell><Cell><Data ss:Type="String">Third&#10;column</Data></Cell></Row>
      <Row ss:Index="3" ss:Span="2"/>
      <Row><Cell ss:Index="2" ss:StyleID="s1" ss:Formula="=1/8"><Data ss:Type="Number">0.125</Data></Cell><Cell><Data ss:Type="DateTime">2026-01-31T13:45:00.000</Data></Cell><Cell><Data ss:Type="DateTime">1899-12-31T07:30:00.000</Data></Cell>
        <Cell><Data ss:Type="Boolean">1</Data></Cell><Cell><Data ss:Type="Error">#N/A</Data></Cell><Cell><ss:Data ss:Type="String" xmlns="http://www.w3.org/TR/REC-html40"><B>rich</B><Font> text</Font></ss:Data></Cell><Cell ss:StyleID="s2"><Data ss:Type="Number">46053</Data></Cell></Row>
    </Table></Worksheet>
    <Worksheet ss:Name="Second"><Table/><WorksheetOptions><Visible>SheetHidden</Visible></WorksheetOptions></Worksheet></Workbook>`;
  assert.deepEqual(await text(source, "export.xls"), {
    name: "export.xls",
    type: "xls",
    sheets: [
      {
        name: "First",
        rows: [
          ["Name & more", null, "Third\ncolumn"],
          [null, 0.125, "2026-01-31 13:45", "07:30", true, "#N/A", "rich text", "2026-01-31"],
        ],
        rowNumbers: [1, 6],
        width: 8,
        formats: [, [, "0.00%"]],
      },
      { name: "Second", rows: [], rowNumbers: [], width: 0, hidden: true },
    ],
  });
});

test("explains files that it cannot open", async () => {
  const word = { "[Content_Types].xml": "<Types/>", "_rels/.rels": links({ officeDocument1: "word/document.xml" }), "word/document.xml": "<document><body/></document>" };
  const chart = xlsx("", { files: { "xl/_rels/workbook.xml.rels": links({ worksheet1: "x.xml" }).replace("/worksheet", "/chartsheet") } });
  const locked = Buffer.concat([Buffer.from([0xd0, 0xcf, 0x11, 0xe0]), Buffer.alloc(1020), Buffer.from("EncryptedPackage", "utf16le"), Buffer.alloc(500)]);
  const cases: [name: string, data: string | Uint8Array, message: RegExp][] = [
    ["a.xlsx", "", /^The file is empty\. Download or copy it again\.$/],
    ["a.xlsx", zip({ "[Content_Types].xml": "<Types/>", "xl/workbook.bin": "x" }), /^Binary Excel files .*choose Save As/],
    ["a.numbers", zip({ "Index/Document.iwa": "x" }), /^This is an Apple Numbers file\. .*choose File › Export To › Excel/],
    ["a.docx", zip(word), /^This is not a spreadsheet\. Only Excel, LibreOffice and CSV files can be compared\.$/],
    ["a.odt", zip({ mimetype: "application/vnd.oasis.opendocument.text", "content.xml": table("") }), /^This is not a spreadsheet\./],
    ["a.zip", zip({ "a.xlsx": "x" }), /^This is a packed archive\. Unpack it and choose a spreadsheet from it\.$/],
    ["a.csv.gz", gzipSync("id,name\n1,x"), /^This is a packed archive\. /],
    ["a.xlsx", zip(chart), /^This workbook only holds charts/],
    ["a.xlsx", zip(xlsx(""), { encrypted: true }), /^The file is protected with a password\. /],
    ["a.xlsx", locked, /^The file is protected with a password\. In Excel, choose/],
    ["a.ods", zip({ ...ods(""), "META-INF/manifest.xml": "<manifest:encryption-data/>" }), /^The file is protected with a password\. In LibreOffice, choose/],
    ["a.pdf", "%PDF-1.7", /^This is a PDF\. /],
    ["a.gsheet", '{"url": "https://example.org"}', /^This is only a link to a Google Sheet\. .*choose File › Download/],
    ["~$a.xlsx", "x", /^This is a small helper file .*Choose the file without “~\$” in its name\.$/],
    ["a.csv", "version https://git-lfs.github.com/spec/v1\noid sha256:1\nsize 5\n", /Run “git lfs pull” to get the file\.$/],
    ["a.xlsx", "../reports/May 2026.xlsx\n", /^This is only a link to another file: \.\.\/reports\/May 2026\.xlsx\. Open that file instead\.$/],
    ["a.csv", "<!DOCTYPE html>\n<html><body>Please sign in</body></html>", /^This is a web page, not a spreadsheet\. /],
    ["a.xls", 'MIME-Version: 1.0\nContent-Type: multipart/related; boundary="x"\n\n--x\n\n<table border=3D0><tr><td>K=C3=B6ln</table>', /^This is a web archive, not a spreadsheet\. /],
    ["a.xml", '<?xml version="1.0"?><note/>', /^This is not a spreadsheet\. /],
    ["a.bin", Buffer.from([1, 2, 3, ...Array(3000).fill(0), ...Buffer.from("some words")]), /^This is not a spreadsheet\. /],
    ["a.mp3", Buffer.concat([Buffer.from(`ID3 ${"<artist>Ann</artist>\n".repeat(300)}`), Buffer.from(Array.from({ length: 9000 }, (_, i) => (i * i) % 251))]), /^This is not a spreadsheet\. /],
    ["a.png", Buffer.from("89504e470d0a1a0a0000000d49484452000000010000000108060000001f15c4890000000d49444154789c6360f8cfc00000030101", "hex"), /^This is not a spreadsheet\. /],
  ];
  for (const [name, data, message] of cases) await assert.rejects(read(bytesOf(data), name), { constructor: Error, message }, `${name} ${message}`);
});

const DAMAGED = /^The file is damaged or incomplete\. Try another copy, or open it in Excel or LibreOffice and save it again\.$/;

test("says so when a workbook is not complete, instead of showing wrong cells", async () => {
  const parts = {
    "a text that does not exist": xlsx('<row><c t="s"><v>7</v></c></row>', { strings: "<si><t>x</t></si>" }),
    "a missing sheet": xlsx("", { files: { "xl/_rels/workbook.xml.rels": links({ worksheet1: "nowhere.xml" }) } }),
    "a missing link": xlsx("", { files: { "xl/_rels/workbook.xml.rels": links({}) } }),
    "a sheet without an end": xlsx("", { files: { "xl/worksheets/sheet1.xml": "<worksheet><sheetData><row><c><v>1</v></c></row>" } }),
    "a missing workbook": { "[Content_Types].xml": "<Types/>" },
    "a LibreOffice sheet without an end": ods(table("").replace("</table:table>", "")),
  };
  for (const [what, files] of Object.entries(parts)) await assert.rejects(read(zip(files), "file.xlsx"), { message: DAMAGED }, what);
});

test("notices every damaged byte in the cells of a workbook", async () => {
  for (const stored of [false, true]) {
    const rows = Array.from({ length: 30 }, (_, r) => `<row><c><v>${r * 7919}</v></c></row>`).join("");
    const data = zip(xlsx(rows), { stored });
    const start = Buffer.from(data).indexOf("xl/worksheets/sheet1.xml") + 24;
    for (let at = start; at < start + 150; at += 7) {
      const damaged = data.slice();
      damaged[at] ^= 1;
      await assert.rejects(read(damaged, "file.xlsx"), { message: DAMAGED }, `byte ${at}`);
    }
  }
});

/** The same "random" numbers in every run. */
function dice(seed: number): (most: number) => number {
  return (most) => {
    seed = (Math.imul(seed, 1664525) + 1013904223) >>> 0;
    return Math.floor((seed / 2 ** 32) * most);
  };
}

test("explains damaged files in plain words and never hangs", async () => {
  const random = dice(7);
  const rows = '<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1"><f>A1+1</f><v>2</v></c></row>'.repeat(20);
  const samples: [name: string, data: Uint8Array][] = [
    ["a.xlsx", zip(xlsx(rows, { strings: "<si><t>x</t></si>" }))],
    ["b.xlsx", zip(xlsx(rows, { strings: "<si><t>x</t></si>" }), { stored: true, big: true })],
    ["c.ods", zip(ods(table(odsRow(['office:value-type="float" office:value="1"', "1"]))))],
    ["d.xls", bytesOf("<table><tr><td>one<td>two</table>")],
    ["e.csv", encode("名稱,價格\n臺北市,100", "big5")],
  ];
  for (const [name, data] of samples) {
    for (let round = 0; round < 120; round++) {
      const damaged = round % 3 === 0 ? data.slice(0, random(data.length)) : data.slice();
      if (round % 3) for (let i = 0; i <= round % 5; i++) damaged[random(damaged.length)] = random(256);
      await read(damaged, name).catch((error: Error) => {
        assert.equal(error.constructor, Error);
        assert.match(error.message, /^[A-Z“][^\n]* [a-z][^\n]*[.]$/);
        assert.doesNotMatch(error.message, /undefined|null|NaN|offset|invalid|function|\bof\b.*properties/i);
      });
    }
  }
});

test("stops before a small file fills the memory", async () => {
  const cell = 'office:value-type="float" office:value="1"';
  const wide = `<table:table-cell table:number-columns-repeated="16384" ${cell}/>`;
  const far = Array.from({ length: 4000 }, (_, r) => `<row r="${r + 1}"><c r="XFD${r + 1}"><v>1</v></c></row>`).join("");
  const TOO_LARGE = /^The file is too large\. Try a copy that only holds the sheets, rows and columns you need\.$/;
  const cases: Record<string, Uint8Array> = {
    "a repeated row": zip(ods(table(`<table:table-row table:number-rows-repeated="1048576">${wide}</table:table-row>`))),
    "a cell that is repeated too often": zip(ods(table(`<table:table-row><table:table-cell table:number-columns-repeated="999999999999" ${cell}/></table:table-row>`))),
    "a row that is too far down": zip(xlsx('<row r="4000000000"><c><v>1</v></c></row>')),
    "a column that is too far out": zip(xlsx('<row><c r="ZZZZZZ1"><v>1</v></c></row>')),
    "many cells that are far out": zip(xlsx(far)),
    "a page of spaces that is used ten times": zip({ ...xlsx(" ".repeat(30_000_000)), "xl/workbook.xml": `<workbook><sheets>${'<sheet name="Data" r:id="worksheet1"/>'.repeat(10)}</sheets></workbook>` }),
    "a wide table on a web page": bytesOf(`<table><tr>${"<td colspan=9999>".repeat(100)}</table>`),
  };
  for (const [what, data] of Object.entries(cases)) await assert.rejects(read(data, "small.ods"), { message: TOO_LARGE }, what);
  const spaces = ods(table(`<table:table-row><table:table-cell office:value-type="string"><text:p>a<text:s text:c="999999999"/>b</text:p></table:table-cell></table:table-row>`));
  assert.equal(String((await first(spaces, "small.ods")).rows[0][0]).length, 257);
});
