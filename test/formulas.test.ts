import assert from "node:assert/strict";
import { test } from "node:test";
import { shiftFormula } from "../src/core/formulas.ts";
import { columnLetters } from "../src/core/format.ts";
import { compare, headline, remarks, showChange } from "../src/index.ts";
import type { Sheet, Workbook } from "../src/index.ts";
import { book, changes, sheet } from "./helpers.ts";
import type { Cell } from "./helpers.ts";

type Rows = Cell[][];

/** The headline, the remarks, and after them every single change. */
function report(a: Workbook, b: Workbook): string[] {
  const d = compare(a, b);
  return [headline(d), ...remarks(d), ...changes(d, a, b)];
}

/** How many cells of each kind changed, without those that are zero. */
function kinds(a: Workbook, b: Workbook): Record<string, number> {
  const { cells, formulas, overwritten, results } = compare(a, b).counts;
  return Object.fromEntries(Object.entries({ cells, formulas, overwritten, results }).filter(([, n]) => n > 0));
}

type Item = [name: string, qty: number, price: number];

const GOODS: Item[] = [["Pen", 4, 1.5], ["Ink", 1, 20], ["Pad", 2, 6], ["Clip", 9, 2], ["Tape", 3, 3]];
const GLUE: Item = ["Glue", 2, 4];

/** A price list with a value for each row and totals below. It starts at row `top`. */
function order(goods: Item[], { top = 1, rate = 1.2 } = {}): Rows {
  const sum = (pick: (item: Item) => number): number => goods.reduce((n, item) => n + pick(item), 0);
  const last = top + goods.length;
  return [
    ["Item", "Qty", "Price", "Value", "Gross"],
    ...goods.map(([name, qty, price], i): Cell[] => {
      const r = top + 1 + i;
      return [name, qty, price, [`=B${r}*C${r}`, qty * price], [`=D${r}*${rate}`, qty * price * rate]];
    }),
    ["Total", [`=SUM(B${top + 1}:B${last})`, sum(([, qty]) => qty)], null, [`=SUM(D${top + 1}:D${last})`, sum(([, qty, price]) => qty * price)], null],
  ];
}

const list = (rows: Rows): Workbook => book(sheet(rows));

test("a row inserted inside a SUM range changes the total, not the formula", () => {
  const now = order([...GOODS.slice(0, 2), GLUE, ...GOODS.slice(2)]);
  assert.deepEqual(report(list(order(GOODS)), list(now)), [
    "1 row added.",
    "2 calculated results changed because of this edit.",
    "+ row 4",
    "result Qty 7→8: 19 → 21",
    "result Value 7→8: 65 → 73",
  ]);
});

test("a SUM range that grew at its start or end is the same formula", () => {
  for (const goods of [[GLUE, ...GOODS], [...GOODS, GLUE]]) {
    assert.deepEqual(kinds(list(order(GOODS)), list(order(goods))), { results: 2 });
  }
  for (const goods of [GOODS.slice(1), GOODS.slice(0, -1)]) {
    assert.deepEqual(kinds(list(order(GOODS)), list(order(goods))), { results: 2 });
  }
});

test("a SUM range that leaves out some of its rows is another formula", () => {
  const now = order(GOODS);
  now[6][1] = ["=SUM(B2:B5)", 16];
  assert.deepEqual(kinds(list(order(GOODS)), list(now)), { cells: 1, formulas: 1 });
});

test("lines inserted above the table move all formulas without changing them", () => {
  const now: Rows = [["Stock list"], [], ...order(GOODS, { top: 3 })];
  assert.deepEqual(report(list(order(GOODS)), list(now)), ["1 row added.", "+ row 1"]);
});

test("sorted rows whose formulas point to their own row are unchanged", () => {
  assert.deepEqual(report(list(order(GOODS)), list(order([...GOODS].reverse()))), ["Same data, in a different order."]);
});

test("results that changed because of an input are not edits", () => {
  const now = GOODS.map((item): Item => (item[0] === "Pad" ? ["Pad", 3, 6] : item));
  assert.deepEqual(report(list(order(GOODS)), list(order(now))), [
    "1 cell changed.",
    "4 calculated results changed because of this edit.",
    "value Qty 4→4: 2 → 3",
    "result Value 4→4: 12 → 18",
    `result Gross 4→4: 14.399999999999999 → ${18 * 1.2}`,
    "result Qty 7→7: 19 → 20",
    "result Value 7→7: 65 → 71",
  ]);
});

test("a rate that was changed in every formula is one rule", () => {
  const d = compare(list(order(GOODS)), list(order(GOODS, { rate: 1.25 })));
  assert.equal(headline(d), "5 cells changed.");
  assert.equal(d.counts.formulas, 5);
  assert.deepEqual(d.sheets[0].patterns.map((p) => [p.text, p.rows, p.of]), [["formula changed like =D2*1.2 → =D2*1.25", 5, 5]]);
});

/** Three rows with a calculated column. */
const gross = (...cells: Cell[]): Workbook => list([["Item", "Net", "Gross"], ["A", 10, cells[0]], ["B", 20, cells[1]], ["C", 30, cells[2]]]);
const FIRST: Cell = ["=B2*1.2", 12];
const SECOND: Cell = ["=B3*1.2", 24];
const THIRD: Cell = ["=B4*1.2", 36];

test("a formula that was replaced by a fixed value is noticed even when the value is the same", () => {
  assert.deepEqual(report(gross(FIRST, SECOND, THIRD), gross(FIRST, 24, THIRD)), ["1 cell changed.", "1 formula was replaced by a fixed value.", "overwritten Gross 3→3: 24 → 24"]);
  assert.deepEqual(kinds(gross(FIRST, SECOND, THIRD), gross(FIRST, 25, THIRD)), { cells: 1, overwritten: 1 });
});

test("a number that was replaced by a formula is a changed formula", () => {
  assert.deepEqual(kinds(gross(FIRST, 24, THIRD), gross(FIRST, SECOND, THIRD)), { cells: 1, formulas: 1 });
});

test("a formula that was deleted is a changed cell, not a fixed value", () => {
  assert.deepEqual(report(gross(FIRST, SECOND, THIRD), gross(FIRST, null, THIRD)), ["1 cell changed.", "value Gross 3→3: 24 → null"]);
});

test("a formula that points to the wrong row is noticed", () => {
  assert.deepEqual(kinds(gross(FIRST, SECOND, THIRD), gross(FIRST, ["=B2*1.2", 12], THIRD)), { cells: 1, formulas: 1 });
});

test("spaces and capital letters in a formula do not matter, but its texts do", () => {
  assert.deepEqual(kinds(gross(["=SUM(B2, 1)", 11], SECOND, THIRD), gross(["=sum(b2,1)", 11], SECOND, THIRD)), {});
  assert.deepEqual(kinds(gross(['=B2&"kg"', "10kg"], SECOND, THIRD), gross(['=B2&"KG"', "10KG"], SECOND, THIRD)), { cells: 1, formulas: 1 });
});

test("a text result that becomes empty is a changed result", () => {
  const notes = (net: number): Workbook => list([["Item", "Net", "Note"], ["A", net, ['=IF(B2>5,"high","")', net > 5 ? "high" : null]], ["B", 3, ['=IF(B3>5,"high","")', null]], ["C", 9, ['=IF(B4>5,"high","")', "high"]]]);
  assert.deepEqual(report(notes(10), notes(2)), ["1 cell changed.", "1 calculated result changed because of this edit.", "value Net 2→2: 10 → 2", "result Note 2→2: high → null"]);
});

test("results that a script saved without values are not called changed", () => {
  const unsaved: Sheet = { ...gross(["=B2*1.2", null], ["=B3*1.2", null], ["=B4*1.2", null]).sheets[0], unsaved: true };
  assert.deepEqual(report(gross(FIRST, SECOND, THIRD), book(unsaved)), ["No differences."]);
  assert.deepEqual(report(book(unsaved), gross(FIRST, SECOND, THIRD)), ["No differences."]);
});

test("the last digits of a result, which depend on the program, do not count", () => {
  assert.deepEqual(report(gross(["=B2*1.2", 0.1 + 0.2], SECOND, THIRD), gross(["=B2*1.2", 0.30000000000001], SECOND, THIRD)), ["No differences."]);
});

test("results that depend on today change without an edit, and the remarks say so", () => {
  const tasks = (today: number, paid: number): Workbook => list([["Task", "Paid", "Due", "Days left"], ...["2026-05-01", "2026-06-01", "2026-07-01"].map((due, i): Cell[] => [`Task ${"ABC"[i]}`, i === 1 ? paid : 10, due, [`=C${i + 2}-TODAY()`, 30 * i + 40 - today]])]);
  const why = "Some formulas use the current date or random numbers, so their results change without any edit.";
  assert.deepEqual(report(tasks(0, 20), tasks(1, 20)).slice(0, 2), ["Nothing was edited, but 3 calculated results changed.", why]);
  assert.deepEqual(report(tasks(0, 20), tasks(1, 25)).slice(0, 3), ["1 cell changed.", "3 calculated results changed too.", why]);
});

// References to other sheets

const rates = (rows: Rows, name = "Rates"): Sheet => sheet([["Currency", "Rate"], ...rows], name);

/** A sheet that uses the rate in row `row` of the other sheet in three ways. */
function uses(row: number, rate = 1.1, name = "Rates"): Sheet {
  return sheet([["Item", "Price"], ["A", [`=${name}!B${row}*2`, rate * 2]], ["B", [`=${name}!$B$${row}*3`, rate * 3]], ["C", [`=VLOOKUP("EUR",${name}!A:B,2,FALSE)`, 1.1]]], "Main");
}

test("a row inserted in another sheet moves the references to it", () => {
  const a = book([uses(2), rates([["EUR", 1.1], ["GBP", 1.3]])]);
  const b = book([uses(3), rates([["CHF", 0.9], ["EUR", 1.1], ["GBP", 1.3]])]);
  assert.deepEqual(report(a, b), ["1 row added.", "+ row 2"]);
});

test("references follow a sheet that was renamed, with or without quotes", () => {
  const a = book([uses(2), rates([["EUR", 1.1], ["GBP", 1.3]])]);
  assert.deepEqual(report(a, book([uses(2, 1.1, "'FX rates'"), rates([["EUR", 1.1], ["GBP", 1.3]], "FX rates")])), ["1 sheet renamed."]);
  assert.deepEqual(report(a, book([uses(2, 1.1, "'Rates'"), rates([["EUR", 1.1], ["GBP", 1.3]])])), ["No differences."]);
});

test("a formula that now uses another cell of the other sheet is a changed formula", () => {
  const both: Rows = [["EUR", 1.1], ["GBP", 1.3]];
  assert.deepEqual(kinds(book([uses(2), rates(both)]), book([uses(3, 1.3), rates(both)])), { cells: 2, formulas: 2 });
});

// Kinds of references

const table = (rows: Rows): Workbook => list([["Item", "Net", "Result"], ...rows]);

test("functions and names that look like cells are no references", () => {
  const rows = (top: number): Rows => [["A", 10, [`=LOG10(B${top})`, 1]], ["B", 100, [`=LOG10(B${top + 1})*TAX2024`, 2]], ["C", 1000, [`=LOG10(B${top + 2})+TAX2024`, 3]]];
  assert.deepEqual(report(table(rows(2)), table([["Z", 1, null], ...rows(3)])), ["1 row added.", "+ row 2"]);
});

test("absolute and mixed references are followed as well", () => {
  const rows = (top: number, fixed: number): Rows => [["Rate", 1.2, null], ["A", 10, [`=B${top}*$B$${fixed}`, 12]], ["B", 20, [`=$B${top + 1}*B$${fixed}`, 24]], ["C", 30, [`=B${top + 2}*$B$${fixed}`, 36]]];
  assert.deepEqual(report(table(rows(3, 2)), table([["Z", 5, null], ...rows(4, 3)])), ["1 row added.", "+ row 2"]);
  const loose = rows(3, 2);
  loose[1][2] = ["=B3*B2", 12];
  assert.deepEqual(kinds(table(rows(3, 2)), table(loose)), { cells: 1, formulas: 1 }, "a missing $ is a change");
});

test("whole columns and rows stay the same reference when rows are added", () => {
  const a = table([["A", 1, ["=SUM(B:B)", 6]], ["B", 2, ["=SUM($2:$2)", 6]], ["C", 3, null]]);
  const b = table([["Z", 4, null], ["A", 1, ["=SUM(B:B)", 10]], ["B", 2, ["=SUM($3:$3)", 6]], ["C", 3, null]]);
  assert.deepEqual(report(a, b), ["1 row added.", "1 calculated result changed because of this edit.", "+ row 2", "result Result 2→3: 6 → 10"]);
});

test("structured references follow a column that was renamed", () => {
  const sales = (name: string, rate = 1.2): Workbook => list([["Item", name, "Gross"], ["A", 10, [`=Sales[[#This Row],[${name}]]*${rate}`, 12]], ["B", 20, [`=Sales[@${name}]*${rate}`, 24]], ["Sum", [`=SUM(Sales[${name}])`, 30], null]]);
  assert.deepEqual(report(sales("Net"), sales("Net")), ["No differences."]);
  assert.deepEqual(report(sales("Net"), sales("Net price")), ["1 column renamed.", "column renamed: Net → Net price"]);
  assert.deepEqual(kinds(sales("Net"), sales("Net", 1.3)), { cells: 2, formulas: 2 });
});

test("formulas follow columns that were moved, inserted or removed", () => {
  const columns = (...names: string[]): Workbook => {
    const at = (name: string): string => columnLetters(names.indexOf(name));
    const rows = [["A", 10, 2], ["B", 20, 3], ["C", 30, 4]].map(([item, net, qty], i) => {
      const cells: Record<string, Cell> = { Item: item, Net: net, Qty: qty, Note: `n${i}`, Total: [`=${at("Net")}${i + 2}*${at("Qty")}${i + 2}`, Number(net) * Number(qty)] };
      return names.map((name) => cells[name]);
    });
    return list([names, ...rows]);
  };
  const a = columns("Item", "Net", "Qty", "Total");
  assert.equal(report(a, columns("Item", "Qty", "Net", "Total"))[0], "1 column moved.");
  assert.deepEqual(report(a, columns("Item", "Net", "Note", "Qty", "Total")), ["1 column added.", "column added: Note"]);
  assert.deepEqual(report(columns("Item", "Note", "Net", "Qty", "Total"), a), ["1 column removed.", "column removed: Note"]);
});

test("in a running balance, a row that was inserted changes only the results below it", () => {
  const balance = (amounts: number[]): Workbook => {
    let sum = 0;
    return list([["Day", "In", "Balance"], ...amounts.map((v, i): Cell[] => [`d${v}`, v, [i === 0 ? "=B2" : `=C${i + 1}+B${i + 2}`, (sum += v)]])]);
  };
  assert.deepEqual(report(balance([5, 7, 9, 11, 13]), balance([5, 7, 8, 9, 11, 13])), [
    "1 row added.",
    "3 calculated results changed because of this edit.",
    "+ row 4",
    "result Balance 4→5: 21 → 29",
    "result Balance 5→6: 32 → 40",
    "result Balance 6→7: 45 → 53",
  ]);
});

test("a running total that starts at a fixed first row is the same formula after sorting", () => {
  const totals = (items: [string, number][]): Rows => {
    let sum = 0;
    return [["Item", "In", "So far"], ...items.map(([name, v], i): Cell[] => [name, v, [`=SUM(B$2:B${i + 2})`, (sum += v)]])];
  };
  const items: [string, number][] = [["Pen", 5], ["Ink", 9], ["Pad", 2], ["Clip", 7], ["Tape", 11], ["Glue", 4], ["Card", 8]];
  const sorted = totals([...items].sort((x, y) => x[1] - y[1]));
  const a = list(totals(items));
  assert.deepEqual(report(a, list(sorted)).slice(0, 2), ["Same data, in a different order.", "7 calculated results changed because of this."]);
  assert.deepEqual(kinds(a, list(totals([...items.slice(1), items[0]]))), { results: 7 });
  sorted[4][2] = ["=SUM(B$3:B5)", 16];
  assert.deepEqual(kinds(a, list(sorted)), { cells: 1, formulas: 1, results: 6 });
});

test("a formula that was filled into the wrong place after a move is noticed", () => {
  const rows = (own: boolean): Rows => [["C", 30, [own ? "=B2*2" : "=B4*2", 60]], ["A", 10, ["=B3*2", 20]], ["B", 20, ["=B4*2", 40]]];
  const old: Rows = [["A", 10, ["=B2*2", 20]], ["B", 20, ["=B3*2", 40]], ["C", 30, ["=B4*2", 60]]];
  assert.deepEqual(kinds(table(old), table(rows(true))), {});
  const [a, b] = [table(old), table(rows(false))];
  assert.deepEqual(kinds(a, b), { cells: 1, formulas: 1 });
  const [d] = compare(a, b).sheets;
  const row = d.rows.find((r) => r.cells.length > 0)!;
  assert.deepEqual(showChange(d, row, row.cells[0], a.sheets[0], b.sheets[0]), { old: "=B4*2", now: "=B4*2 (now points to other cells)" });
});

test("a formula that was typed into a text cell looks different from a real one", () => {
  const [a, b] = [gross(FIRST, SECOND, THIRD), gross(FIRST, SECOND, THIRD)];
  b.sheets[0].rows[2][2] = "=B3*1.2";
  b.sheets[0].formulas![2]![2] = "";
  const d = compare(a, b);
  const row = d.sheets[0].rows.find((r) => r.cells.length > 0)!;
  assert.deepEqual(showChange(d.sheets[0], row, row.cells[0], a.sheets[0], b.sheets[0]), { old: "=B3*1.2 (formula)", now: "=B3*1.2 (text)" });
});

test("a file that does not tell its formulas is compared by the results alone", () => {
  const plain = book(sheet(order(GOODS).map((row) => row.map((c) => (Array.isArray(c) ? c[1] : c)))), "xls");
  assert.deepEqual(report(list(order(GOODS)), plain), ["No differences."]);
});

test("many rows with formulas are compared quickly", () => {
  const goods = Array.from({ length: 30_000 }, (_, i): Item => [`item ${i}`, i % 50, (i % 90) + 1]);
  const [a, b] = [list(order(goods)), list(order([...goods.slice(0, 3), GLUE, ...goods.slice(3)]))];
  const start = performance.now();
  const d = compare(a, b);
  assert.equal(headline(d), "1 row added.");
  assert.equal(d.counts.results, 2);
  assert.ok(performance.now() - start < 15_000);
});

test("a shared formula is written out for each cell that uses it", () => {
  const shift = (text: string, rows: number, columns: number): string => shiftFormula(text, rows, columns, columnLetters);
  assert.equal(shift("SUM(A:A)+SUM($B:C)+SUM(3:$4)", 2, 1), "SUM(B:B)+SUM($B:D)+SUM(5:$4)");
  assert.equal(shift("YTD2025*A1+Jan!B2", 1, 1), "YTD2025*B2+Jan!C3");
  assert.equal(shift("B2*$C$1+$D2+E$3", 2, 1), "C4*$C$1+$D4+F$3");
  assert.equal(shift("LOG10(A1)&\"A1\"&'A1 b'!A1&T[A1]", 1, 0), "LOG10(A2)&\"A1\"&'A1 b'!A2&T[A1]");
});
