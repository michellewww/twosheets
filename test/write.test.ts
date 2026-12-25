import assert from "node:assert/strict";
import { test } from "node:test";
import { crc32, inflateRawSync } from "node:zlib";
import { compare } from "../src/core/compare.ts";
import { read } from "../src/read/index.ts";
import { openZip } from "../src/read/zip.ts";
import { writeHtml } from "../src/write/html.ts";
import { fairShare, shorten, shortenBoth } from "../src/write/report.ts";
import { writeXlsx } from "../src/write/xlsx.ts";
import { book, csv, sheet } from "./helpers.ts";
import type { Cell } from "./helpers.ts";
import type { Options, Value, Workbook } from "../src/core/types.ts";

interface Reports {
  html: string;
  file: Uint8Array;
  /** The Excel report, read back. */
  report: Workbook;
  /** The lines in its list of changes. */
  list: Value[][];
}

async function reports(a: Workbook, b: Workbook, options: Options = {}): Promise<Reports> {
  const d = compare(a, b, options);
  const file = await writeXlsx(d, a, b);
  const report = await read(file, "report.xlsx");
  const { rows } = report.sheets[0];
  const header = rows.findIndex((row) => row[0] === "Sheet" && row[1] === "What happened");
  return { html: writeHtml(d, a, b), file, report, list: header < 0 ? [] : rows.slice(header + 1) };
}

const part = async (file: Uint8Array, name: string): Promise<string> => (await openZip(file).text(name)) ?? "";

/** What people see on the page, without the words that only screen readers say. */
function visible(html: string): string {
  return html
    .replace(/<style>.*?<\/style>|<span class="sr">.*?<\/span>/gs, "")
    .replace(/<[^>]*>/g, " ")
    .replace(/\s+/g, " ");
}

const PRICES: Cell[][] = [
  ["Code", "Name", "Price"],
  ["A1", "Oak shelf", 10],
  ["A2", "Pine table", 20],
  ["A3", "Desk lamp", 30],
  ["A4", "Wool rug", 40],
  ["A5", "Bench", 50],
];

test("the first sheet lists every change with its place and both values", async () => {
  const old = sheet([
    ["Code", "Name", "Stock", "Price", "Total"],
    ["A1", "Oak shelf", 5, 10, ["=C2*D2", 50]],
    ["A2", "Pine table", 6, 20, ["=C3*D3", 120]],
    ["A3", "Desk lamp", 7, 30, ["=C4*D4", 210]],
    ["A4", "Wool rug", 8, 40, ["=C5*D5", 320]],
    ["A5", "Bench", 9, 50, 450],
    ["A6", "Mirror", 4, 60, ["=C7*D7", 240]],
  ]);
  const now = sheet([
    ["Code", "Name", "In stock", "Price", "Total", "Online"],
    ["A6", "Mirror", 4, 60, ["=C2*D2", 240], "yes"],
    ["A1", "Oak shelf", 5, 11, ["=C3*D3", 55], "yes"],
    ["A2", "Pine table", 6, 20, 120, "no"],
    ["A4", "Wool rug", 8, 40, ["=C5*D5*2", 640], "yes"],
    ["A5", "Bench", 9, 50, ["=C6*D6", 450], "no"],
    ["A7", "Futon", 1, 70, ["=C7*D7", 70], "no"],
  ]);
  const { list } = await reports(book(old), book(now));
  assert.deepEqual(
    list.map((line) => line.map((value) => value ?? "")),
    [
      ["Sheet1", "Column renamed", "", "", "", "In stock", "Stock", "In stock"],
      ["Sheet1", "Column added", "", "", "", "Online"],
      ["Sheet1", "Row moved", 7, 2, "A6"],
      ["Sheet1", "Cell changed", 2, 3, "A1", "Price", 10, 11],
      ["Sheet1", "Formula replaced by a value", 3, 4, "A2", "Total", "=C3*D3", 120],
      ["Sheet1", "Row removed", 4, "", "A3", "", "A3 · Desk lamp · 7 · 30 · 210"],
      ["Sheet1", "Formula changed", 5, 5, "A4", "Total", "=C5*D5", "=C5*D5*2"],
      ["Sheet1", "Formula added", 6, 6, "A5", "Total", 450, "=C6*D6"],
      ["Sheet1", "Row added", "", 7, "A7", "", "", "A7 · Futon · 1 · 70 · 70 · no"],
      ["Sheet1", "Result changed", 2, 3, "A1", "Total", 50, 55],
    ],
  );
});

test("a changed sheet shows all its rows with what happened to them", async () => {
  const now: Cell[][] = [PRICES[0], ["A0", "Umbrella stand", 5], PRICES[1], ["A2", "Pine table", 21], PRICES[4], PRICES[5]];
  const { report } = await reports(book(sheet(PRICES, "Prices")), book(sheet(now, "Prices")));
  assert.deepEqual(
    report.sheets.map((s) => s.name),
    ["Changes", "Prices"],
  );
  assert.deepEqual(report.sheets[1].rows, [
    ["1 cell changed, 1 row added and 1 row removed."],
    ["Rows were matched by “Code”."],
    ["What happened", "Row before", "Row after", "Code", "Name", "Price"],
    ["+ added", null, 2, "A0", "Umbrella stand", 5],
    ["unchanged", 2, 3, "A1", "Oak shelf", 10],
    ["~ changed", 3, 4, "A2", "Pine table", "20 21"],
    ["− removed", 4, null, "A3", "Desk lamp", 30],
    ["unchanged", 5, 5, "A4", "Wool rug", 40],
    ["unchanged", 6, 6, "A5", "Bench", 50],
  ]);
});

test("an edited cell has the old text struck through in red and the new text in blue", async () => {
  const { file, html } = await reports(csv("code,city\nA1,Rome\nA2,Oslo\nA3,Bern"), csv("code,city\nA1,Rome\nA2,Kyiv\nA3,Bern"));
  const strings = await part(file, "xl/sharedStrings.xml");
  const edited = strings.match(/<si><r>.*?<\/si>/)?.[0] ?? "";
  const [before, after] = edited.split("</r>");
  assert.match(before, /<strike\/>.*<color rgb="FFb3261e"\/>.*>Oslo<\/t>$/);
  assert.match(after, /<color rgb="FF1757b8"\/>.*> Kyiv<\/t>$/);
  assert.doesNotMatch(after, /<strike\/>/);
  assert.match(html, /<td class="edit"><del><span class="sr">before <\/span>Oslo<\/del> <ins><span class="sr">now <\/span>Kyiv<\/ins><\/td>/);
});

test("numbers stay numbers and keep their format", async () => {
  const a = sheet(PRICES);
  const b = sheet(PRICES.map((row, r) => (r === 2 ? ["A2", "Pine table", 1234.5] : row)));
  a.formats = a.rows.map(() => ["", "", "$#,##0.00"]);
  b.formats = a.formats;
  const { report, list } = await reports(book(a), book(b));
  const [changes, view] = report.sheets;
  assert.deepEqual(list[0].slice(6), [20, 1234.5]);
  assert.deepEqual(changes.formats?.[changes.rows.length - 1]?.slice(6), ["$#,##0.00", "$#,##0.00"]);
  assert.equal(view.rows[3][5], 10);
  assert.equal(view.formats?.[3]?.[5], "$#,##0.00");
});

test("a number format that Excel might refuse is left out", async () => {
  const b = sheet([...PRICES, ["A6", "Tray", 60]]);
  b.formats = b.rows.map(() => ["", "", '0.00 "never closed']);
  const { report, file } = await reports(book(sheet(PRICES)), book(b));
  assert.doesNotMatch(await part(file, "xl/styles.xml"), /never closed/);
  assert.equal(report.sheets[1].rows[3][5], 10);
});

test("numbers that Excel has no room for are written as text", async () => {
  const rows = (value: number): Cell[][] => [["Code", "Value"], ["a", 1], ["b", value], ["c", 3]];
  const { list } = await reports(book(sheet(rows(Infinity))), book(sheet(rows(1.5e308))));
  assert.deepEqual(list[0].slice(6), ["Infinity", "1.5E+308"]);
});

test("TRUE and FALSE are written as text, because some previews leave out anything else", async () => {
  const rows = (online: boolean): Cell[][] => [["Code", "Online", "Paid"], ["A1", true, false], ["A2", online, true], ["A3", false, true]];
  const { file, report, list } = await reports(book(sheet(rows(true))), book(sheet(rows(false))));
  assert.deepEqual(list[0].slice(5), ["Online", "TRUE", "FALSE"]);
  assert.deepEqual(report.sheets[1].rows[3].slice(3), ["A1", "TRUE", "FALSE"]);
  assert.doesNotMatch((await part(file, "xl/worksheets/sheet1.xml")) + (await part(file, "xl/worksheets/sheet2.xml")), /t="b"/);
});

test("numbers and dates in CSV files become real ones only when they look the same", async () => {
  const a = csv("item,value\nprice,12.50\nhalf,.5\ncode,0012\npower,1e5\nday,2026-01-31\nlong,12345678901234567890");
  const b = csv("item,value\nprice,13.50\nhalf,.75\ncode,0013\npower,2e5\nday,2026-02-28\nlong,12345678901234567891");
  const { file, list } = await reports(a, b);
  assert.deepEqual(
    list.map((line) => line.slice(6)),
    [
      [12.5, 13.5],
      [".5", ".75"],
      ["0012", "0013"],
      ["1e5", "2e5"],
      ["2026-01-31", "2026-02-28"],
      ["12345678901234567890", "12345678901234567891"],
    ],
  );
  // Dates are read back as text either way, so look for the number that Excel keeps for 31 January 2026.
  assert.match(await part(file, "xl/worksheets/sheet1.xml"), /<v>46053<\/v>/);
});

test("text that looks like a formula never becomes one", async () => {
  const texts = ["=1+1", '=HYPERLINK("http://example.com","Click")', "+1+1", "-1+1", "@SUM(A1)"];
  const a = book(sheet([["Key", "Text"], ...texts.map((_, i) => [`k${i}`, "before"])]));
  const b = book(sheet([["Key", "Text"], ...texts.map((text, i) => [`k${i}`, text])]));
  const { report, file, list } = await reports(a, b);
  assert.deepEqual(
    list.map((line) => line[7]),
    texts,
  );
  assert.ok(report.sheets.every((s) => !s.formulas));
  assert.doesNotMatch((await part(file, "xl/worksheets/sheet1.xml")) + (await part(file, "xl/worksheets/sheet2.xml")), /<f[ >]/);
  assert.match(await part(file, "xl/styles.xml"), /quotePrefix="1"/);
});

test("unusual characters come back from the Excel report as they were", async () => {
  const texts = ["bell \x07 and null \x00", "_x0041_ is not A", "<b> &amp; \"quotes\" 'too' ]]>", "  spaces  ", "line 1\nline 2", "tab\there", "北京市", "👩‍👩‍👧 family", "\ufffe\uffff"];
  const a = book(sheet([["Key", "Text"], ...texts.map((_, i) => [`k${i}`, "before"])]));
  const b = book(sheet([["Key", "Text"], ...texts.map((text, i) => [`k${i}`, text])]));
  const { list } = await reports(a, b);
  assert.deepEqual(
    list.map((line) => line[7]),
    texts,
  );
});

test("sheet names fit the rules of Excel and are never used twice", async () => {
  const names = ["Q1/Q2 [new]", "q1_q2 _NEW_", "History", "Changes", "'quoted'", "???", "A name that is much too long for Excel 1", "A name that is much too long for Excel 2", "🎉".repeat(20), "\uffff".repeat(9)];
  const a = book(names.map((name) => sheet(PRICES, name)));
  const b = book(names.map((name) => sheet([...PRICES, ["A6", "Tray", 60]], name)));
  const { report } = await reports(a, b);
  const found = report.sheets.map((s) => s.name);
  assert.deepEqual(found.slice(0, 8), [
    "Changes",
    "Q1_Q2 _new_",
    "q1_q2 _NEW_ (2)",
    "History (2)",
    "Changes (2)",
    "quoted",
    "___",
    "A name that is much too long fo",
  ]);
  assert.equal(new Set(found.map((name) => name.toLowerCase())).size, names.length + 1);
  for (const name of found) {
    assert.ok(name.length <= 31, name);
    assert.doesNotMatch(name, /[[\]:*?/\\]|^'|'$|[\ud800-\udbff]$/);
  }
});

test("a cell never holds more text than Excel allows", async () => {
  const long = "x".repeat(40_000);
  const a = book(sheet([["Key", "Text"], ["a", `${long}1`], ["b", "same"], ["c", "same too"]]));
  const b = book(sheet([["Key", "Text"], ["a", `${long}2`], ["b", "same"], ["c", "same too"], ["d", long]]));
  const { report, html, list } = await reports(a, b);
  const texts = report.sheets.flatMap((s) => s.rows.flat()).filter((value) => typeof value === "string");
  assert.ok(texts.every((text) => text.length <= 32_767));
  assert.match(String(list[0][6]), /^…x+1$/);
  assert.match(String(list[0][7]), /^…x+2$/);
  assert.ok(html.length < 20_000);
});

test("long texts are shortened to where they differ, without cutting an emoji in half", () => {
  const long = "word ".repeat(200);
  const { old, now } = shortenBoth(`${long}old`, `${long}new`, 100);
  assert.match(old, /^….* old$/);
  assert.match(now, /^….* new$/);
  assert.deepEqual(shortenBoth("short", "texts", 100), { old: "short", now: "texts" });
  assert.equal(shorten("🎉🎉🎉", 3), "🎉…");
});

test("a very long column name is shortened, except in the list of changes", async () => {
  const name = "long ".repeat(40).trim();
  const rows = (added: boolean): Cell[][] =>
    [0, 1, 2, 3].map((r) => [...Array.from({ length: 7 }, (_, c) => (r === 0 ? `Column ${c}` : r * 10 + c)), ...(added ? [r === 0 ? name : "new"] : [])]);
  const { html, report, list } = await reports(book(sheet(rows(false))), book(sheet(rows(true))));
  const short = `${name.slice(0, 80)}…`;
  assert.ok(html.includes(`Column added: “${short}”`));
  assert.ok(!html.includes(name.slice(0, 90)));
  assert.equal(report.sheets[1].rows[2][10], `+ ${short}`);
  assert.equal(list[0][5], name);
});

test("the parts of the Excel file have the right sizes and checksums", async () => {
  const { file } = await reports(csv("id,v\n1,a\n2,b"), csv("id,v\n1,a\n2,c"));
  const view = new DataView(file.buffer, file.byteOffset, file.byteLength);
  const names: string[] = [];
  let at = 0;
  while (view.getUint32(at, true) === 0x04034b50) {
    const start = at + 30 + view.getUint16(at + 26, true);
    const end = start + view.getUint32(at + 18, true);
    const content = inflateRawSync(file.subarray(start, end));
    names.push(new TextDecoder().decode(file.subarray(at + 30, start)));
    assert.equal(view.getUint32(at + 14, true), crc32(content));
    assert.equal(view.getUint32(at + 22, true), content.length);
    at = end;
  }
  assert.deepEqual(names, openZip(file).names);
  assert.ok(names.includes("[Content_Types].xml") && names.includes("xl/workbook.xml"));
});

test("the parts of a sheet are in the order that Excel insists on", async () => {
  const { file } = await reports(book(sheet(PRICES)), book(sheet(PRICES.slice(0, 4))));
  const order = ["sheetPr", "dimension", "sheetViews", "sheetFormatPr", "cols", "sheetData", "autoFilter", "pageMargins", "pageSetup", "ignoredErrors"];
  for (const n of [1, 2]) {
    const xml = await part(file, `xl/worksheets/sheet${n}.xml`);
    const places = order.map((name) => xml.search(new RegExp(`<${name}[ >]`)));
    assert.ok(places.every((place, i) => place > (places[i - 1] ?? 0)), `sheet${n}: ${places}`);
  }
});

test("the column names stay in view and can be filtered", async () => {
  const { file } = await reports(book(sheet(PRICES)), book(sheet(PRICES.slice(0, 4))));
  const list = await part(file, "xl/worksheets/sheet1.xml");
  assert.match(list, /<pane ySplit="5" topLeftCell="A6" activePane="bottomLeft" state="frozen"\/>/);
  assert.match(list, /<autoFilter ref="A5:H7"\/>/);
  const view = await part(file, "xl/worksheets/sheet2.xml");
  assert.match(view, /<pane xSplit="3" ySplit="3" topLeftCell="D4" activePane="bottomRight" state="frozen"\/>/);
  assert.match(view, /<autoFilter ref="A3:F8"\/>/);
});

test("the same comparison always gives the same file", async () => {
  const make = async (): Promise<Uint8Array> => (await reports(csv("id,v\n1,a\n2,b"), csv("id,v\n1,a\n2,c"))).file;
  assert.deepEqual(await make(), await make());
});

test("a very big sheet leaves out unchanged rows and says so", async () => {
  const rows = (last: number): Cell[][] => [
    ["Code", ..."abcdefg"],
    ...Array.from({ length: 60_000 }, (_, r) => [`C${r}`, r, r + 1, r + 2, r + 3, r + 4, r + 5, r === 59_999 ? last : r]),
  ];
  const { report, html } = await reports(book(sheet(rows(1))), book(sheet(rows(2))));
  const view = report.sheets[1];
  assert.deepEqual(view.rows[1], ["Rows were matched by “Code”. To keep this file small, 59,999 unchanged rows are left out."]);
  assert.equal(view.rows.length, 4);
  assert.deepEqual(view.rows[3].slice(0, 4), ["~ changed", 60_001, 60_001, "C59999"]);
  assert.match(visible(html), /59,998 unchanged rows/);
});

test("the web page shows 2,000 changed rows for a sheet and says how many there are", async () => {
  const rows = (by: number): Cell[][] => [["Code", "Name", "Price"], ...Array.from({ length: 2500 }, (_, r) => [`C${r}`, `name ${r % 7}`, r + by])];
  const { html, list } = await reports(book(sheet(rows(0))), book(sheet(rows(1))));
  assert.equal(html.match(/<tr class="changed">/g)?.length, 2000);
  assert.match(visible(html), /Only 2,000 of 2,500 changed rows are shown\./);
  assert.match(visible(html), /500 changed rows that are not shown/);
  assert.equal(list.length, 2500);
});

test("many big sheets share the room, and small ones are complete", () => {
  assert.equal(fairShare([10, 200, 10, 100], 100), 40);
  assert.equal(fairShare([10, 20], 100), 100);
  assert.equal(fairShare([], 100), 100);
});

test("a very wide sheet shows the columns with changes", async () => {
  const rows = (last: string): Cell[][] => [0, 1, 2, 3].map((r) => ["", ...Array(99).fill("")].map((_, c) => (r === 0 ? `Column ${c}` : c === 99 && r === 2 ? last : `${r}-${c}`)));
  const { html } = await reports(book(sheet(rows("old"))), book(sheet(rows("new"))));
  assert.match(visible(html), /Only 60 of 100 columns are shown\./);
  assert.match(html, /Column 99<\/th>/);
  assert.match(html, /old<\/del>/);
});

test("a table that is too wide for paper prints the columns with changes and says so", async () => {
  const rows = (last: number): Cell[][] => [0, 1, 2, 3].map((r) => Array.from({ length: 20 }, (_, c) => (r === 0 ? `Column ${c + 1}` : c === 18 && r === 2 ? last : `${r}-${c}`)));
  const { html } = await reports(book(sheet(rows(1))), book(sheet(rows(2))));
  const hidden = [...html.matchAll(/#sheet-1 tr > :nth-child\((\d+)\)/g)].map((match) => Number(match[1]) - 3);
  assert.deepEqual(hidden, [12, 13, 14, 15, 16, 17, 18, 20]);
  assert.match(html, /<p class="aside paper">There is only room for 12 columns on paper, so the ones with changes come first\.<\/p>/);
  const narrow = await reports(book(sheet(PRICES)), book([sheet(PRICES.slice(0, 4)), sheet(rows(1), "Added")]));
  assert.doesNotMatch(narrow.html, /nth-child|landscape|class="aside paper"/);
});

test("nothing from a file can become part of the web page", async () => {
  const evil = ["<script>alert(1)</script>", '"><img src=x onerror=alert(1)>', "&amp;", "</style><style>*{display:none}</style>", "' onmouseover='alert(1)"];
  const rows = (word: string): Cell[][] => [["Key", ...evil], ...evil.map((text, i) => [`${text} ${i}`, ...evil.map((cell) => `${cell}${word}`)])];
  const names = (which: string): string => `${which} ${evil.join("")}`;
  const a = book([sheet(rows("1"), evil[0]), sheet([["a"]], evil[1])], "xlsx", names("old"));
  const b = book([sheet([...rows("2"), evil], evil[0]), sheet([["b"]], evil[4])], "xlsx", names("new"));
  const { html } = await reports(a, b);
  const page = html.replace(/<style>.*?<\/style>/s, "");
  const tags = page.match(/<[^>]*>/g) ?? [];
  const known = /^(?:<!doctype html>|<\/?(?:html|head|meta|title|body|main|header|nav|section|footer|dl|dt|dd|h1|h2|ul|li|p|a|div|span|table|thead|tbody|tr|th|td|del|ins)(?: [a-z-]+="[^"<>]*")*>)$/;
  for (const tag of tags) assert.match(tag, known);
  assert.doesNotMatch(tags.join(""), / (?:on\w+|src|style)=/);
  assert.match(page, /&lt;script&gt;alert\(1\)&lt;\/script&gt;/);
  assert.match(page, /&quot;&gt;&lt;img src=x onerror=alert\(1\)&gt;/);
  assert.match(page, /&amp;amp;/);
});

test("control characters become visible signs on the web page", async () => {
  const b = PRICES.map((row, r) => (r === 1 ? ["A1", "Oak\x07 shelf\x00\r\x85\ufffe", 10] : row));
  const { html } = await reports(book(sheet(PRICES)), book(sheet(b)));
  assert.ok(html.includes("Oak␇ shelf␀␍\ufffd\ufffd</ins>"));
  assert.doesNotMatch(html, /[\x00-\x08\x0b-\x1f\x7f-\x9f\ufffe]/);
});

test("the web page has no scripts and loads nothing", async () => {
  const { html } = await reports(book(sheet(PRICES)), book(sheet(PRICES.slice(0, 4))));
  assert.match(html, /<meta http-equiv="Content-Security-Policy" content="default-src 'none'; style-src 'unsafe-inline';/);
  assert.doesNotMatch(html, /<script|<link|<img|@import|url\(|https?:/i);
});

test("the web page shows one unchanged row around each change and counts the others", async () => {
  const rows = (price: number): Cell[][] => [["Code", "Price"], ...Array.from({ length: 30 }, (_, r) => [`C${r + 1}`, r === 14 ? price : 100 + r])];
  const { html } = await reports(book(sheet(rows(1))), book(sheet(rows(2))));
  const body = html.slice(html.indexOf("<tbody>"), html.indexOf("</tbody>"));
  assert.match(html, /<h1>1\u00a0cell changed\.<\/h1>/);
  assert.deepEqual(body.split("\n").map((row) => visible(row).trim()), ["13 unchanged rows", "15 15 C14 113", "~ 16 16 C15 1 2", "17 17 C16 115", "14 unchanged rows"]);
});

test("symbols and colours are also said in words", async () => {
  const { html } = await reports(book(sheet(PRICES)), book(sheet([PRICES[0], PRICES[5], ["A1", "Oak shelf", 12], PRICES[3], PRICES[4], ["A6", "Tray", 60]])));
  for (const [symbol, word] of [["~", "changed"], ["+", "added"], ["−", "removed"], ["↕", "moved"]]) {
    assert.ok(html.includes(`<th scope="row" class="mark"><span aria-hidden="true">${symbol}</span><span class="sr">${word}</span></th>`), word);
  }
  assert.match(html, /<th scope="col">Name<\/th>/);
});

test("files without differences give a short report", async () => {
  const cases: [Workbook, Workbook][] = [
    [book(sheet(PRICES)), book(sheet(PRICES))],
    [book([]), book([])],
    [book(sheet([])), book(sheet([]))],
  ];
  for (const [a, b] of cases) {
    const { html, report, list } = await reports(a, b);
    assert.match(html, /<h1>No differences\.<\/h1>/);
    assert.doesNotMatch(html, /<table|class="legend"/);
    assert.equal(report.sheets.length, 1);
    assert.deepEqual(report.sheets[0].rows[2], ["No differences."]);
    assert.deepEqual(list, []);
  }
});

test("a sheet that was only sorted has no empty part on the page", async () => {
  const rows = Array.from({ length: 12 }, (_, i) => `K${i},Name ${i}`);
  const { html } = await reports(csv(["ID,Name", ...rows].join("\n")), csv(["ID,Name", ...rows.reverse()].join("\n")));
  assert.match(html, /<h1>Same data, in a different order\.<\/h1>/);
  assert.match(html, /<section id="sheet-1"><p class="aside facts">Rows were matched by “ID”\.<\/p><\/section>/);
});

test("values that are only written differently are listed last and not called a change", async () => {
  const { html, report, list } = await reports(csv("id,price\na,1.50\nb,2.00\nc,3"), csv("id,price\na,1.5\nb,2.00\nc,3"));
  assert.match(html, /<h1>Same data\. Some values are only written differently\.<\/h1>/);
  assert.equal(report.sheets.length, 1);
  assert.deepEqual(list, [["table.csv", "Written differently", 2, 2, "a", "price", 1.5, 1.5]]);
});

test("added, removed and renamed sheets are in both reports", async () => {
  const more: Cell[][] = [["City", "People"], ["Rome", 3], ["Oslo", 1]];
  const a = book([sheet(PRICES, "Prices 2025"), sheet(more, "Old towns"), sheet([["x", "y"], [1, 2]], "Same")]);
  const b = book([sheet(PRICES, "Prices 2026"), sheet([["Q", "A"], ["why", "because"]], "Questions"), sheet([["x", "y"], [1, 2]], "Same")]);
  const { html, report, list } = await reports(a, b);
  assert.deepEqual(
    list.map((line) => line.filter((value) => value !== null)),
    [
      ["Prices 2026", "Sheet renamed", "Prices 2025", "Prices 2026"],
      ["Questions", "Sheet added", "1 row"],
      ["Old towns", "Sheet removed", "2 rows"],
    ],
  );
  assert.equal(report.sheets.length, 1);
  const text = visible(html);
  assert.match(text, /This sheet was called “Prices 2025” before\./);
  assert.match(text, /Questions This sheet is new\. It has 1 row\./);
  assert.match(text, /Old towns This sheet was removed\. It had 2 rows\./);
  assert.match(text, /No differences in “Same”\./);
});

test("both reports say when a changed sheet is hidden", async () => {
  const now = sheet(PRICES.slice(0, 5));
  now.hidden = true;
  const { html, report } = await reports(book(sheet(PRICES)), book(now));
  assert.match(visible(html), /This sheet is hidden in the new file\./);
  assert.match(String(report.sheets[1].rows[1][0]), /This sheet is hidden in the new file\./);
});

test("a sheet that was empty can be compared", async () => {
  for (const [a, b, what] of [
    [[], PRICES, "added"],
    [PRICES, [], "removed"],
  ] as const) {
    const { html, list } = await reports(book(sheet([...a])), book(sheet([...b])));
    assert.match(visible(html), new RegExp(`6 rows ${what} and 3 columns ${what}\\.`));
    assert.equal(list.filter((line) => line[1] === `Row ${what}`).length, 6);
  }
});

test("a CSV file can be compared with a workbook", async () => {
  const { html, report, list } = await reports(csv("code,price\nA1,10\nA2,20\nA3,30", "export.csv"), book(sheet([["code", "price"], ["A1", 10], ["A2", 25], ["A3", 30]], "Prices"), "xlsx", "prices.xlsx"));
  assert.deepEqual(report.sheets[0].rows.slice(0, 3), [["Old file", "export.csv"], ["New file", "prices.xlsx"], ["1 cell changed."]]);
  assert.deepEqual(list, [["Prices", "Cell changed", 3, 3, "A2", "price", 20, 25]]);
  assert.match(html, /<title>What changed: export\.csv → prices\.xlsx<\/title>/);
});

test("two CSV files do not get a heading for their only sheet", async () => {
  const { html } = await reports(csv("id,v\n1,a\n2,b", "old.csv"), csv("id,v\n1,a\n2,c", "new.csv"));
  assert.doesNotMatch(html, /<h2>/);
});

test("columns that were left out are named, even when nothing else changed", async () => {
  const a = csv("id,name,updated\na,Rome,1 May\nb,Oslo,2 May\nc,Bern,3 May");
  const b = csv("id,name,updated\na,Rome,4 May\nb,Oslo,5 May\nc,Bern,6 May");
  const { html, report } = await reports(a, b, { ignoreColumns: ["updated"] });
  const text = "Not compared: “updated”.";
  assert.ok(html.includes(text));
  assert.ok(report.sheets[0].rows.flat().some((value) => String(value).includes(text)));
});

test("many changes that follow one rule are told in one sentence", async () => {
  const rows = (by: number): Cell[][] => [["Code", "Unit\nprice"], ...Array.from({ length: 12 }, (_, r) => [`C${r}`, (r + 1) * 10 * by])];
  const { html, report } = await reports(book(sheet(rows(1))), book(sheet(rows(1.5))));
  const text = "Unit price: up 50% in all 12 changed cells";
  assert.ok(html.includes(`<li>${text}</li>`));
  assert.ok(report.sheets[0].rows.flat().includes(text));
});
