import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { test } from "node:test";
import { compare } from "../src/core/compare.ts";
import { read } from "../src/read/index.ts";
import { readXls } from "../src/read/xls.ts";
import type { Workbook } from "../src/core/types.ts";

const load = (file: string): Uint8Array => new Uint8Array(readFileSync(new URL(`./files/${file}`, import.meta.url)));
const open = (file: string): Promise<Workbook> => read(load(file), file);

test("reads every kind of value and only the rows that hold something", async () => {
  const [sheet] = (await open("xls-values.xls")).sheets;
  const far = [null, null, null, null, null, null, null, null, null, "far away"];
  assert.deepEqual(sheet.rows, [
    ["Kind", "Value"],
    ["whole", 42],
    ["negative", -7],
    ["cents", 1234.56],
    ["long", 0.1 + 0.2],
    ["tiny", 1.5e-9],
    ["huge", 1.5e300],
    ["yes", true],
    ["no", false],
    ["code", "007"],
    ["spaces", "  two  spaces "],
    ["lines", "line 1\nline 2"],
    ["Windows lines", "line 1\nline 2"],
    ["accents", "Zoë €"],
    ["Chinese", "北京市"],
    ["emoji", "party 🎉"],
    ["empty"],
    ["rich", "plain, bold and red"],
    ["#N/A", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#NULL!"],
    far,
  ]);
  assert.deepEqual(sheet.rowNumbers, [...Array.from({ length: 19 }, (_, i) => i + 1), 40]);
  assert.equal(sheet.width, 10);
  assert.equal(sheet.formulas, undefined);
});

test("turns dates into text and keeps the formats of other numbers", async () => {
  const sheet = (await open("xls-values.xls")).sheets[1];
  const shown = sheet.rows.map(([value], r) => [value, sheet.formats?.[r]?.[0]]);
  assert.deepEqual(shown, [
    ["2026-01-31", undefined],
    ["2026-01-31 13:45", undefined],
    ["2026-01-31", undefined],
    ["12:00", undefined],
    ["42:00", undefined],
    ["1900-03-01", undefined],
    [0.125, "0.0%"],
    [1234.5, '"$"#,##0.00'],
    [-1234.5, "#,##0.00"],
    [12, undefined],
    [13, undefined],
  ]);
});

test("counts dates from 1904 when the file does", async () => {
  const [sheet] = (await open("xls-1904.xls")).sheets;
  assert.deepEqual(sheet.rows, [["1904-01-01"], ["2026-01-31"], ["2026-01-31 06:00"], [44591]]);
});

test("lists all sheets and marks the hidden ones", async () => {
  const book = await open("xls-values.xls");
  assert.equal(book.type, "xls");
  assert.deepEqual(
    book.sheets.map((s) => [s.name, s.hidden ?? false, s.rows.length]),
    [
      ["Values", false, 20],
      ["Formats", false, 11],
      ["Notes 🎉", true, 1],
      ["Deeply hidden", true, 1],
      ["Nothing", false, 0],
    ],
  );
});

test("puts long texts together that are spread over several records", async () => {
  const [sheet] = (await open("xls-long.xls")).sheets;
  assert.equal(sheet.rows.length, 62);
  for (let r = 0; r < 60; r++) assert.deepEqual(sheet.rows[r], [r, ["plain ", "Zoë ", "北京 ", "🎉"][r % 4].repeat(r + 1) + r]);
  assert.equal(sheet.rows[60][1], "y".repeat(9000));
  assert.equal(sheet.rows[61][1], "名🎉".repeat(2000));
});

test("reads texts that are cut at any place, also when fonts and reading aids follow", async () => {
  const [sheet] = (await open("xls-cut.xls")).sheets;
  const texts = ["a", "Zoë", "北京市", "🎉", "x🎉y🎉z", "é".repeat(30), "名".repeat(31), "🎉".repeat(17), `${"a".repeat(33)}${"名".repeat(5)}${"b".repeat(20)}`];
  assert.deepEqual(
    sheet.rows,
    texts.map((text) => [text, text, text, text]),
  );
});

test("gives the saved results of formulas", async () => {
  const [sheet] = (await open("xls-results.xls")).sheets;
  assert.deepEqual(
    sheet.rows.map((row) => row[0]),
    ["Results", 12.5, "2026-01-31", true, "#DIV/0!", "a text", "after a shared formula", "one byte, ".repeat(800) + "北京".repeat(100)],
  );
  assert.deepEqual(sheet.rowNumbers, [1, 2, 3, 4, 5, 6, 7, 9]);
  assert.equal(sheet.formats?.[1]?.[0], '#,##0.00 "EUR"');
});

test("reads older kinds of cells, in any order, and skips charts and macros", async () => {
  const book = await open("xls-results.xls");
  assert.deepEqual(
    book.sheets[0].rows.slice(0, 5).map((row) => row.slice(1)),
    [[null, "old text", 1], [null, "old rich text"], [null, 7, 10.5, "2026-01-31"], [null, "#NUM!"], [null, 2, 3]],
  );
  assert.deepEqual(
    book.sheets.map((s) => [s.name, s.rows.length]),
    [
      ["Results", 8],
      ["After", 1],
    ],
  );
});

test("reads files from before Excel 97 in their own alphabet", async () => {
  const western = await open("xls-95.xls");
  assert.deepEqual(
    western.sheets.map((s) => [s.name, s.hidden ?? false]),
    [
      ["Bücher", false],
      ["Empty", true],
    ],
  );
  assert.deepEqual(western.sheets[0].rows, [
    ["Title", "Price"],
    ["“Zoë’s café” – 5 €", 12.345],
    ["a result", "1995-10-28"],
    ["#N/A", true],
  ]);
  assert.equal(western.sheets[0].formats?.[1]?.[1], "#,##0.00");
  const [japanese] = (await open("xls-95-japanese.xls")).sheets;
  assert.deepEqual([japanese.name, japanese.rows], ["売上", [["東京 さくら"]]]);
});

test("reads small files with scattered parts and ignores workbooks inside the workbook", async () => {
  const book = await open("xls-small.xls");
  assert.deepEqual(book.sheets, [{ name: "Data", rows: [["outside"], [1.5]], rowNumbers: [1, 2], width: 1 }]);
});

test("reads files with larger sectors", async () => {
  const [sheet] = (await open("xls-4096.xls")).sheets;
  assert.deepEqual(sheet.rows, [["large sectors"], [1.5]]);
});

test("reads large files, in which the list of tables goes on outside of the header", async () => {
  const bytes = load("xls-1904.xls");
  const small = new DataView(bytes.buffer);
  const sectors = bytes.length / 512 - 1;
  // A table covers 128 sectors. The header lists 109 tables, and two more lists have room for 127 each.
  // The workbook goes to the end, after 15 MB of unused space, so that only the very last table counts.
  const tables = 237;
  const moved = tables * 128 - sectors;
  const place = (sector: number): number => (sector + 1) * 512;
  const big = new Uint8Array(place(tables * 128)).fill(255);
  const view = new DataView(big.buffer);
  const write = (at: number, value: number): void => view.setUint32(at, value, true);
  const move = (from: number, to: number): void => {
    const sector = small.getUint32(from, true);
    write(to, sector < sectors ? sector + moved : sector);
  };
  big.set(bytes.subarray(0, 512));
  big.set(bytes.subarray(512), place(moved));

  // The tables come first, in sectors 0 to 236, and the two lists follow.
  for (let table = 0; table < 109; table++) write(76 + table * 4, table);
  for (let table = 109; table < 236; table++) write(place(237) + (table - 109) * 4, table);
  write(place(238), 236);
  // The header counts tables and lists and knows where the first list is. The first list ends with the place of the second.
  write(44, tables);
  write(72, 2);
  write(68, 237);
  write(place(237) + 508, 238);

  const oldTable = place(small.getUint32(76, true));
  for (let sector = 0; sector < sectors; sector++) move(oldTable + sector * 4, place(236) + (128 - sectors + sector) * 4);
  const folder = place(small.getUint32(48, true));
  for (let at = folder + 116; at < folder + 512; at += 128) move(at, at + moved * 512);
  move(48, 48);
  assert.deepEqual(await readXls(big, "large.xls"), await readXls(bytes, "large.xls"));
});

test("finds no differences between the same table saved as .xls and as .xlsx", async () => {
  const result = compare(await open("xls-twin.xls"), await open("xls-twin.xlsx"));
  assert.equal(result.same, true);
  assert.equal(result.sheets[0].counts.rowsSame, 30);
  assert.equal(result.counts.written, 0);
  assert.deepEqual(result.notes, []);
});

test("says so when no formula has a saved result", async () => {
  const book = await open("xls-unsaved.xls");
  assert.deepEqual(book.sheets[0].rows, [[1], [2]]);
  assert.equal(book.notes?.length, 1);
  assert.match(book.notes[0], /^The formulas in xls-unsaved\.xls were saved without their results, so those cells count as empty\. Saving once .* adds the results\.$/);
});

test("says that only the results of formulas are compared", async () => {
  const about = "Old .xls files are compared by the results of their formulas, not by the formulas themselves.";
  assert.deepEqual((await open("xls-results.xls")).notes, [about]);
  assert.equal((await open("xls-values.xls")).notes, undefined);
});

test("says so when a file is protected with a password", async () => {
  await assert.rejects(open("xls-locked.xls"), { message: /^The file is protected with a password\. In Excel, .* save a copy\.$/ });
});

test("says so when an old Office file is not a spreadsheet", async () => {
  await assert.rejects(open("xls-letter.xls"), { message: /^This does not look like an Excel file\./ });
});

const DAMAGED = /^The file is damaged or incomplete\. .*save it again\.$/;

test("never reads only a part of a file that was cut off", async () => {
  for (const file of ["xls-values.xls", "xls-results.xls", "xls-95.xls", "xls-small.xls"]) {
    const bytes = load(file);
    const whole = await readXls(bytes, file);
    let refused = 0;
    for (let length = 0; length < bytes.length; length += 61) {
      try {
        assert.deepEqual(await readXls(bytes.subarray(0, length), file), whole);
      } catch (error) {
        assert.match((error as Error).message, DAMAGED);
        refused++;
      }
    }
    assert.ok(refused > 40, `${file} was refused ${refused} times`);
  }
});

test("explains damaged files in plain words and never hangs", async () => {
  // Always the same "random" numbers, so that a failure can be repeated.
  let seed = 1;
  const random = (below: number): number => {
    seed = (seed * 48271) % 2147483647;
    return seed % below;
  };
  const friendly = /^(The file is damaged or incomplete|The file is protected with a password|This does not look like an Excel file)\./;
  for (const file of ["xls-values.xls", "xls-results.xls", "xls-95.xls", "xls-small.xls"]) {
    const bytes = load(file);
    for (let round = 0; round < 100; round++) {
      const damaged = bytes.slice();
      const from = random(bytes.length);
      for (let i = 0; i < 40; i++) damaged[round % 2 ? from + i : random(bytes.length)] = random(256);
      await readXls(damaged, file).catch((error: Error) => assert.match(error.message, friendly));
    }
  }
});

/** A copy of a file in which some bytes are replaced. */
function patch(file: string, old: number[], now: number[]): Uint8Array {
  const bytes = load(file);
  const at = bytes.findIndex((_, i) => old.every((byte, k) => bytes[i + k] === byte));
  assert.ok(at >= 0);
  bytes.set(now, at);
  return bytes;
}

test("notices when a part is missing, too short or in the wrong place", async () => {
  // A cell with a shared text: its kind, its size, row 0, column 0, style 15, text 0.
  const text = [0xfd, 0, 10, 0, 0, 0, 0, 0, 15, 0, 0, 0, 0, 0];
  // A cell with a number: its kind, its size, row 0, column 3, style 15, and eight bytes for the number 1.
  const number = [3, 2, 14, 0, 0, 0, 3, 0, 15, 0, 0, 0, 0, 0, 0, 0, 240, 63];
  // The first sheet: its kind, its size, and the place where it starts.
  const sheet = [0x85, 0, 15, 0, 104, 2];
  // From the header: the number of tables, and the sector where the folder starts.
  const folder = [1, 0, 0, 0, 20, 0, 0, 0, 0, 0, 0, 0, 0, 16];
  const damaged = {
    "column 300": patch("xls-results.xls", text, [0xfd, 0, 10, 0, 0, 0, 44, 1]),
    "text 99": patch("xls-results.xls", text, [0xfd, 0, 10, 0, 0, 0, 0, 0, 15, 0, 99]),
    "a number that takes only four bytes": patch("xls-results.xls", number, [3, 2, 10, 0, 0, 0, 3, 0, 15, 0, 0, 0, 0, 0, 0, 0, 0, 0]),
    "a sheet that starts inside a record": patch("xls-results.xls", sheet, [0x85, 0, 15, 0, 105, 2]),
    "a sheet that starts at its second record": patch("xls-results.xls", sheet, [0x85, 0, 15, 0, 124, 2]),
    "a folder in the wrong place": patch("xls-results.xls", folder, [1, 0, 0, 0, 3]),
    "a text without its second half": patch("xls-cut.xls", [0x3c, 0, 50, 0], [0x3d, 0, 50, 0]),
    "a letter without its second half": patch("xls-cut.xls", [0x3c, 0, 50, 0, 0], [0x3c, 0, 50, 0, 1]),
  };
  for (const [what, bytes] of Object.entries(damaged)) await assert.rejects(readXls(bytes, what), { message: DAMAGED }, what);
});

test("refuses files whose parts point at each other in circles", async () => {
  const bytes = load("xls-values.xls");
  const view = new DataView(bytes.buffer);
  const table = (view.getUint32(76, true) + 1) * 512;
  for (let sector = 0; sector < 128; sector++) view.setUint32(table + sector * 4, sector, true);
  await assert.rejects(readXls(bytes, "circles.xls"), { message: DAMAGED });
});
