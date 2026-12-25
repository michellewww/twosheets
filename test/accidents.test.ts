import assert from "node:assert/strict";
import { test } from "node:test";
import { accident } from "../src/core/accidents.ts";
import { compare } from "../src/index.ts";
import type { Value } from "../src/index.ts";
import { book, csv, sheet } from "./helpers.ts";

function expectAll(pairs: [old: Value, now: Value][], name: string | null): void {
  for (const [old, now] of pairs) assert.equal(accident(old, now), name, `${old} → ${now}`);
}

test("notices lost and added leading zeros", () => {
  expectAll([["01069", "1069"], ["01069", 1069], ["007", 7]], "leading zeros lost");
  expectAll([["1069", "01069"], [1069, "01069"]], "leading zeros added");
  expectAll([["01069", "1070"], ["0.5", ".5"], ["10", "100"]], null);
});

test("notices long numbers that lost their last digits", () => {
  expectAll([["1339435690044604419", 1339435690044600000], ["1339435690044604419", "1.33944E+18"], ["123456789012", "1.23457E+11"], ["4111111111111111", "4111111111111110"], ["6011222233334448", 6011222233334440]], "last digits lost");
  expectAll([["1339435690044604419", "1.33945E+18"], ["120000000000", "1.2E+11"], ["5500000000000000", "5500000000000001"]], null);
});

test("notices codes that were turned into dates", () => {
  expectAll([["MARCH1", "2026-03-01"], ["SEPT2", "2-Sep"], ["1-2", "2026-01-02"], ["10-12", "12-Oct"], ["Jan-14", "14-Jan"]], "turned into dates");
  expectAll([["Mug", "2026-03-04"], ["2026-03-01", "2026-03-04"], ["12", "2026-05-01"]], null);
});

test("notices a day and a month that were swapped", () => {
  expectAll([["2026-03-04", "2026-04-03"], ["03/04/2026", "04/03/2026"], ["2026-03-04 10:00", "2026-04-03 10:00"]], "day and month swapped");
  expectAll([["2026-03-03", "2026-03-04"], ["2026-03-04", "2025-04-03"]], null);
});

test("notices broken and repaired special letters", () => {
  expectAll([["Müller", "MÃ¼ller"], ["it’s", "itâ€™s"], ["Goldmünze", "Goldm\ufffdnze"], ["São Paulo", "S?o Paulo"]], "special letters broken");
  expectAll([["MÃ¼ller", "Müller"]], "special letters repaired");
  expectAll([["Müller", "Muller"], ["Müller", "Möller"], ["Why", "Why?"]], null);
});

test("an accident in a column is named instead of listing single changes", () => {
  const codes = ["01069", "01099", "02625", "04109", "07743"];
  const old = book(sheet([["City", "Postcode"], ...codes.map((code, i) => [`Town ${"ABCDE"[i]}`, code])]));
  const now = book(sheet([["City", "Postcode"], ...codes.map((code, i) => [`Town ${"ABCDE"[i]}`, Number(code)])]));
  const [found] = compare(old, now).sheets;
  assert.deepEqual(found.patterns.map((p) => [found.columns[p.column].name, p.text, p.rows, p.of]), [["Postcode", "leading zeros lost", 5, 5]]);
});

test("a long number that lost its last digits is a change in CSV files too", () => {
  const cards = ["4111222233334444", "5500111122223333", "6011222233334448"];
  const table = (list: string[]) => csv(["Customer,Card", ...list.map((card, i) => `C-${i},${card}`)].join("\n"));
  const [found] = compare(table(cards), table(cards.map((card) => `${card.slice(0, 15)}0`))).sheets;
  assert.deepEqual([found.counts.cells, found.patterns.map((p) => p.text)], [3, ["last digits lost"]]);
});
