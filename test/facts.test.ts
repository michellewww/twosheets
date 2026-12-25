import assert from "node:assert/strict";
import { test } from "node:test";
import { cellByCell, facts, matchText, patternText, quote } from "../src/core/facts.ts";
import { compare } from "../src/index.ts";
import type { Options, Value, WorkbookDiff } from "../src/index.ts";
import { book, sheet } from "./helpers.ts";

const HEAD = ["Item", "Price", "Checked"];
const LIST: Value[][] = ["Lamp", "Chair", "Table", "Shelf", "Stool", "Rug", "Vase", "Clock"].map((item, i) => [item, 10 + i * 2.5, "yes"]);

function result(old: Value[][], now: Value[][], options?: Options): WorkbookDiff {
  return compare(book(sheet(old)), book(sheet(now)), options);
}
const texts = (d: WorkbookDiff): string[] => facts(d).map((fact) => fact.text);

test("says how rows were matched", () => {
  const [found] = result([HEAD, ...LIST], [HEAD, ...LIST.slice(1), ["Mirror", 30, "yes"]]).sheets;
  assert.equal(matchText(found), "Rows were matched by “Item”.");
  const [numbers] = result([[7, 1], [8, 2], [9, 3]], [[7, 1], [8, 5], [9, 3]]).sheets;
  assert.match(matchText(numbers), /^Rows were matched by (column A|their whole content)\.$/);
  const [strangers] = result([HEAD, ...LIST], [HEAD, ...LIST.map((_, i): Value[] => [`Part ${i}`, 700 + i * 31, "open"])]).sheets;
  assert.equal(matchText(strangers), "");
});

test("names the column and the share of cells that follow a rule", () => {
  const dearer = LIST.map(([item, price, checked], i): Value[] => [item, i < 7 ? Number(price) + 5 : 1, checked]);
  const [found] = result([HEAD, ...LIST], [HEAD, ...dearer]).sheets;
  assert.deepEqual(found.patterns.map((p) => patternText(found, p)), ["Price: up 5 in 7 of 8 changed cells"]);
});

test("names from a file cannot upset a sentence", () => {
  assert.equal(quote("Price\u202eeur"), "“Priceeur”");
  assert.equal(quote("How satisfied are you? ".repeat(10)), `“${"How satisfied are you? ".repeat(10).slice(0, 80)}…”`);
});

test("says which columns were left out", () => {
  const recounted = LIST.map(([item, price], i): Value[] => [item, price, `day ${i}`]);
  assert.deepEqual(texts(result([HEAD, ...LIST], [HEAD, ...recounted], { ignoreColumns: ["Checked"] })), ["Both files hold the same 8 rows, not counting the column names.", "Not compared: “Checked”."]);
});

test("says which kinds of differences were ignored", () => {
  const louder = LIST.map(([item, price, checked]): Value[] => [String(item).toUpperCase(), price, checked]);
  const d = result([HEAD, ...LIST], [HEAD, ...louder], { ignoreCase: true, tolerance: 0.01 });
  assert.deepEqual(texts(d), ["Ignored: upper and lower case and number differences up to 0.01."]);
  assert.equal(cellByCell({ ...d, byPosition: 8 }), "");
});

test("tells a note about both files once", () => {
  const [a, b] = ["march.xlsx", "april.xlsx"].map((name) => ({ ...book(sheet([HEAD, ...LIST])), name, notes: [`${name} has no results.`, `${name} is ${name[0]}.`] }));
  assert.deepEqual(compare(a, b).notes, ["both files has no results.", "march.xlsx is m.", "april.xlsx is a."]);
});

test("says when column titles differ only in spaces", () => {
  const same = "Both files hold the same 8 rows, not counting the column names.";
  assert.deepEqual(texts(result([HEAD, ...LIST], [["Item", "Price ", "Checked"], ...LIST])), [same, "The column title “Price” differs only in spaces."]);
  assert.deepEqual(texts(result([HEAD, ...LIST], [[" Item", "Price ", "Checked"], ...LIST])), [same, "The column titles “Item” and “Price” differ only in spaces."]);
  assert.deepEqual(texts(result([HEAD, ...LIST], [["Item", "Price ", "Checked"], ...LIST], { ignoreSpaces: true })), ["Ignored: extra spaces."]);
});

test("warns when the files have next to nothing in common", () => {
  const others = LIST.map((_, i): Value[] => [`Part ${i}`, 700 + i * 31, "open"]);
  const found = facts(result([HEAD, ...LIST], [HEAD, ...others]));
  assert.ok(found.some((fact) => fact.isWarning && fact.text === "Hardly any rows match. Are these the right two files?"), JSON.stringify(found));
});

test("compares itself with a tool that goes cell by cell only when that is much worse", () => {
  assert.equal(cellByCell(result([HEAD, ...LIST], [HEAD, ["Mirror", 99, "no"], ...LIST])), "Without matching rows and columns first, 20 cells would look changed.");
  assert.equal(cellByCell(result([HEAD, ...LIST], [HEAD, ["Lamp", 11, "yes"], ...LIST.slice(1)])), "");
});
