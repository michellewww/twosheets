import assert from "node:assert/strict";
import { test } from "node:test";
import { patternText } from "../src/core/facts.ts";
import { compare } from "../src/index.ts";
import type { Value } from "../src/index.ts";
import { book, sheet } from "./helpers.ts";

/** The rules found for one column, when its values change from `old` to `now`. */
function rules(old: Value[], now: Value[], format?: string): string[] {
  const list = (values: Value[]) => {
    const s = sheet([["Item", "Value"], ...values.map((v, i) => [`Item ${i + 1}`, v])]);
    if (format) s.formats = s.rows.map((_, r) => (r > 0 ? ["", format] : undefined));
    return book(s);
  };
  const [d] = compare(list(old), list(now)).sheets;
  return d.patterns.map((p) => patternText(d, p));
}

test("prices that went up by the same percentage are told in one sentence, even when they were rounded", () => {
  assert.deepEqual(rules([4.2, 7.6, 31, 24.5, 15.5], [4.41, 7.98, 32.55, 25.73, 16.28], "0.00"), ["Value: up 5% in all 5 changed cells"]);
  assert.deepEqual(rules(["1.250,50 €", "10,00 €", "7,90 €"], ["1.375,55 €", "11,00 €", "8,69 €"]), ["Value: up 10% in all 3 changed cells"]);
});

test("prices that only went up by nearly the same percentage are not", () => {
  // From 9.50 to 9.90 is 4.2%, from 69.00 to 72.00 is 4.3%.
  assert.deepEqual(rules([9.5, 9.5, 69], [9.9, 9.9, 72], "0.00"), []);
  assert.deepEqual(rules([3, 4, 5, 6], [4, 5, 7, 8]), []);
});

test("cells that got the same value are told in one sentence", () => {
  assert.deepEqual(rules(["open", "waiting", "open", "late", "open"], ["closed", "closed", "closed", "closed", "closed"]), ["Value: now “closed” in all 5 changed cells"]);
  assert.deepEqual(rules(["open", "open", "open", "x"], ["closed", "closed", "closed", "y"]), ["Value: open → closed in 3 of 4 changed cells"]);
  assert.deepEqual(rules([null, null, null, 7], ["yes", "yes", "yes", 7]), ["Value: now “yes” in all 3 changed cells"]);
  assert.deepEqual(rules([null, null, null, 7], ["Ann", "Bob", "Cem", 7]), ["Value: newly filled in all 3 changed cells"]);
  assert.deepEqual(rules([12, 15, 9, 4], [0, 0, 0, 0]), ["Value: now 0 in all 4 changed cells"]);
});

test("a rule for a few of many changes is not worth a sentence", () => {
  const old = Array.from({ length: 40 }, (_, i) => (i < 4 ? "open" : `note ${i * 7}`));
  const now = Array.from({ length: 40 }, (_, i) => (i < 4 ? "closed" : `text ${i * i + 3}`));
  assert.deepEqual(rules(old, now), []);
});

test("spaces that came or went are told as such, even when nearly every cell holds the same value now", () => {
  assert.deepEqual(rules([" FL", " FL", " FL", " FL", "Miami"], ["FL", "FL", "FL", "FL", "FL"]), ["Value: only spaces differ in 4 of 5 changed cells"]);
  assert.deepEqual(rules([" Ann", "Bob ", "Cem  Aydin"], ["Ann", "Bob", "Cem Aydin"]), ["Value: only spaces differ in all 3 changed cells"]);
});
