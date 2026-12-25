import assert from "node:assert/strict";
import { test } from "node:test";
import { compare, display, showChange } from "../src/index.ts";
import { book, sheet } from "./helpers.ts";

test("numbers and formats of any length can be shown", () => {
  assert.equal(display(1.5, `0.${"0".repeat(120)}`), `1.5${"0".repeat(99)}`);
  assert.equal(display(1e19, "0.00"), "10000000000000000000.00");
  assert.equal(display(12345, `0.${"0".repeat(17)}`), `12345.${"0".repeat(17)}`);
  assert.equal(display(Infinity, "0.0E+00"), "Infinity");
  assert.equal(display(NaN, "0.0E+00"), "NaN");
});

/** What people see for a cell whose text changed. */
function shown(old: string, now: string): string {
  const [a, b] = [old, now].map((text) => sheet([["ID", "Code"], [1, text], [2, "x"], [3, "y"]]));
  const [d] = compare(book(a), book(b)).sheets;
  const row = d.rows.find((r) => r.cells.length > 0)!;
  const change = showChange(d, row, row.cells[0], a, b);
  return `${change.old} → ${change.now}`;
}

test("differences that nobody can see are made visible", () => {
  assert.equal(shown("A 1", "A\u00a01"), "A 1 → A⍽1");
  assert.equal(shown("A 1", "A\u20091"), "A 1 → A‹U+2009›1");
  assert.equal(shown("A1", "A\u202e1"), "A1 → A‹U+202E›1");
  assert.equal(shown("A1", "A\u{e0041}1"), "A1 → A‹U+E0041›1");
  assert.equal(shown("CAB-1", "САВ-1"), "CAB-1 (other character codes) → САВ-1");
});
