import assert from "node:assert/strict";
import { test } from "node:test";
import { compare, headline, headlineParts, remarks, rowName, showChange } from "../src/index.ts";
import type { Options, Sheet, Workbook } from "../src/index.ts";
import { book, changes, csv, sheet } from "./helpers.ts";
import type { Cell } from "./helpers.ts";

type Rows = Cell[][];

/** The headline, and after it every single change. */
function report(a: Workbook, b: Workbook, options?: Options): string[] {
  const d = compare(a, b, options);
  return [headline(d), ...changes(d, a, b)];
}

const reportRows = (a: Rows, b: Rows, options?: Options): string[] => report(book(sheet(a)), book(sheet(b)), options);

/** The names of the columns that rows were matched by. Empty when whole rows were compared. */
function keyOf(a: Workbook, b: Workbook, options?: Options): string[] {
  const [s] = compare(a, b, options).sheets;
  return s.key.map((k) => s.columns[k].name);
}

/** How rows are called in reports, for all rows that were edited. */
function editedRows(a: Workbook, b: Workbook): string[] {
  const [s] = compare(a, b).sheets;
  return s.rows.filter((r) => r.kind === "changed").map((r) => rowName(s, r, a.sheets[0], b.sheets[0]));
}

/** A copy with some edits. */
function edit(rows: Rows, change: (rows: Rows) => void): Rows {
  const copy = structuredClone(rows);
  change(copy);
  return copy;
}

const without = (rows: Rows, n: number): Rows => rows.filter((_, i) => i !== n);
const insert = (rows: Rows, n: number, ...added: Rows): Rows => [...rows.slice(0, n), ...added, ...rows.slice(n)];

/** Text cells as a CSV file has them, also those with a comma inside. */
const texts = (rows: Rows): Workbook => book(sheet(rows), "csv", "table.csv");

/** A workbook in which each column has a number format. */
function formatted(rows: Rows, formats: string[]): Workbook {
  const s: Sheet = sheet(rows);
  s.formats = s.rows.map((_, r) => (r === 0 ? undefined : formats));
  return book(s);
}

const PRODUCTS = ["Oak shelf", "Desk lamp", "Floor lamp", "Pine table", "Wool rug", "Linen curtain", "Bar stool", "Coat rack", "Mirror round", "Mirror square", "Bookend", "Planter"];
const stock: Rows = [["Product", "Stock", "Price"], ...PRODUCTS.map((name, i) => [name, 5 + ((i * 7) % 23), 19.9 + i * 11.3])];
const people: Rows = [
  ["ID", "Name", "City", "Pay"],
  ["1001", "Ana", "Rome", 3000],
  ["1002", "Ben", "Oslo", 3100],
  ["1003", "Cid", "Bern", 2900],
  ["1004", "Dee", "Kiel", 3300],
  ["1005", "Eva", "Linz", 2800],
  ["1006", "Fay", "Bonn", 3050],
];
const day = (n: number): string => new Date(Date.UTC(2026, 0, 1 + n)).toISOString().slice(0, 10);

// Rows that were added, removed, moved or edited

test("equal tables have no differences", () => {
  const d = compare(book(sheet(stock)), book(sheet(stock)));
  assert.equal(headline(d), "No differences.");
  assert.equal(d.same, true);
  assert.deepEqual(remarks(d), []);
});

test("one inserted row is one added row, although every row below it moved", () => {
  const d = compare(book(sheet(stock)), book(sheet(insert(stock, 3, ["Glass vase", 4, 12]))));
  assert.equal(headline(d), "1 row added.");
  assert.ok(d.byPosition > 25, "a comparison cell by cell would flag nearly everything");
});

test("a block of rows that moved is reported as moved, not as removed and added", () => {
  const now = [...stock.slice(0, 2), ...stock.slice(7, 11), ...stock.slice(2, 7), ...stock.slice(11)];
  assert.equal(reportRows(stock, now)[0], "4 rows moved.");
});

test("a table that was sorted differently and edited shows only the edits", () => {
  const now = edit(stock.slice(1), (r) => {
    r[2][2] = 99;
    r[5][1] = 0;
  }).sort((x, y) => (String(x[0]) < String(y[0]) ? -1 : 1));
  const [a, b] = [book(sheet(stock)), book(sheet([stock[0], ...now]))];
  const d = compare(a, b);
  assert.equal(headline(d), "2 cells changed.");
  assert.deepEqual(remarks(d), ["The rows are also in a different order."]);
  assert.equal(d.counts.rowsMoved, 0, "single rows are not marked as moved then");
});

test("a row whose name was corrected is found again in a table that was sorted differently", () => {
  const now = edit(stock.slice(1), (r) => {
    r[7][0] = "Wardrobe";
  }).sort((x, y) => Number(x[1]) - Number(y[1]));
  const d = compare(book(sheet(stock)), book(sheet([stock[0], ...now])));
  assert.equal(headline(d), "1 cell changed.");
  assert.equal(d.sheets[0].reordered, true);
});

test("a table that was only sorted holds the same data", () => {
  const now = [stock[0], ...stock.slice(1).reverse()];
  const d = compare(book(sheet(stock)), book(sheet(now)));
  assert.equal(headline(d), "Same data, in a different order.");
  assert.equal(d.same, false);
});

test("rows are found again when the table was sorted and one column is new in every row", () => {
  const rows = (rate: number): Rows => Array.from({ length: 60 }, (_, i) => [`t${i % 12}`, `k${i % 5}`, 1 + ((i * i * rate) % 17)]);
  const sorted = rows(7).sort((x, y) => String(x[1]).localeCompare(String(y[1])) || String(x[0]).localeCompare(String(y[0])));
  const d = compare(book(sheet([["Team", "Kind", "Score"], ...rows(5)])), book(sheet([["Team", "Kind", "Score"], ...sorted])));
  assert.equal(d.counts.rowsAdded + d.counts.rowsRemoved, 0);
  assert.ok(d.sheets[0].rows.every((r) => r.cells.every((c) => d.sheets[0].columns[c.column].name === "Score")));
});

test("a column that changed in every row does not hide which row is which", () => {
  const plain = (rate: number): Rows => [["Stock", "Price", "Class"], ...stock.slice(1).map((r, i) => [r[1], Math.round(Number(r[2]) * rate * 100) / 100, "abc"[i % 3]])];
  assert.equal(reportRows(plain(1), plain(1.05))[0], "12 cells changed.");
  assert.equal(reportRows(stock, stock.map((r, i) => (i ? [r[0], Number(r[1]) + 1, Number(r[2]) * 2] : r)))[0], "24 cells changed.");
});

test("rows between the same neighbours belong together even when most of them was edited", () => {
  const now = edit(stock, (r) => {
    r[4] = ["Pine desk", 27, 53.8];
  });
  assert.deepEqual(reportRows(stock, now), ["2 cells changed.", "value Product 5→5: Pine table → Pine desk", "value Stock 5→5: 8 → 27"].map((s) => s.replace("8 →", `${stock[4][1]} →`)));
});

test("survey answers, where many rows are equal, are matched by their order", () => {
  const answers: Rows = Array.from({ length: 40 }, (_, i) => [(i * i) % 3 === 0 ? "yes" : "no", ["often", "rarely", "never"][(i * 7) % 3], 1 + ((i * 5) % 4)]);
  const survey: Rows = [["Likes it", "How often", "Rating"], ...answers];
  assert.deepEqual(reportRows(survey, without(survey, 18)), ["1 row removed.", "- row 19"]);
  const edited = edit(survey, (r) => {
    r[11][2] = 5;
    r[31][0] = "maybe";
  });
  assert.equal(reportRows(survey, edited)[0], "2 cells changed.");
});

test("when all rows are the same, only their number can change", () => {
  const same = (n: number): Rows => [["A", "B"], ...Array.from({ length: n }, () => ["x", "y"])];
  assert.equal(reportRows(same(30), same(27))[0], "3 rows removed.");
});

test("new dates at the end of a time series are added rows", () => {
  const series = (from: number, n: number): Rows => [
    ["Date", "Open", "Close"],
    ...Array.from({ length: n }, (_, i) => [day(from + i), 100 + (((from + i) * 37) % 11), 100 + (((from + i) * 53) % 13)]),
  ];
  assert.equal(reportRows(series(0, 30), series(0, 35))[0], "5 rows added.");
  assert.equal(reportRows(series(0, 30), series(7, 30))[0], "7 rows added and 7 rows removed.");
  const restated = edit(series(0, 30), (r) => r.slice(1).forEach((x, i) => (x[1] = Number(x[1]) + 0.5 + (i % 3))));
  assert.equal(reportRows(series(0, 30), restated)[0], "30 cells changed.");
});

test("a later bank statement keeps the shared days, although some amounts occur by chance in both", () => {
  const names = ["Grocer", "Rent", "Cafe", "Power", "Salary", "Bakery", "Books", "Train"];
  let balance = 1000;
  const lines: Rows = Array.from({ length: 90 }, (_, i) => {
    const amount = -(((i * 7919) % 90) + 1.5);
    balance += amount;
    return [day(i >> 1), names[(i * i + 3 * i) % 8], amount, balance];
  });
  const head = ["Date", "Payee", "Amount", "Balance"];
  assert.equal(reportRows([head, ...lines.slice(0, 70)], [head, ...lines.slice(20)])[0], "20 rows added and 20 rows removed.");
});

// Names for rows

test("an ID that was corrected in one row is one changed cell", () => {
  const now = edit(people, (r) => {
    r[3][0] = "1033";
  });
  assert.deepEqual(reportRows(people, now), ["1 cell changed.", "value ID 4→4: 1003 → 1033"]);
});

test("IDs that are text in one file and numbers in the other are the same IDs", () => {
  const now = edit(people, (r) => {
    for (const row of r.slice(1)) row[0] = Number(row[0]);
    r[5][3] = 2850;
  });
  const d = compare(book(sheet(people)), book(sheet(now)));
  assert.equal(headline(d), "1 cell changed.");
  assert.deepEqual(remarks(d), ["6 values are only written differently, like 1.50 and 1.5."]);
});

test("rows are found by IDs that lost their zeros, or gained spaces or capital letters", () => {
  const items = (id: (n: number) => Cell): Rows => Array.from({ length: 30 }, (_, i) => [id(100 + i * 7), ["in", "out", "low"][(i * i) % 3], (i * 5) % 8]);
  const head = ["SKU", "Status", "Qty"];
  const sorted = (rows: Rows): Rows => [head, ...rows.sort((x, y) => Number(x[2]) - Number(y[2]) || (String(x[0]) < String(y[0]) ? 1 : -1))];
  const pattern = (old: (n: number) => Cell, now: (n: number) => Cell): string[] => {
    const d = compare(book(sheet([head, ...items(old)])), book(sheet(sorted(items(now)))));
    return [headline(d), ...d.sheets[0].patterns.map((p) => `${p.text}: ${p.rows} of ${p.of}`)];
  };
  assert.deepEqual(pattern((n) => `000${n}`, (n) => n), ["30 cells changed.", "leading zeros lost: 30 of 30"]);
  assert.deepEqual(pattern((n) => `ab-${n}`, (n) => `ab-${n}  `), ["30 cells changed.", "only spaces differ: 30 of 30"]);
  assert.deepEqual(pattern((n) => `ab-${n}`, (n) => `AB-${n}`), ["30 cells changed.", "only capital letters differ: 30 of 30"]);
});

test("a column that only numbers the rows is not compared after an insertion", () => {
  const tasks = ["Buy paint", "Order tiles", "Call plumber", "Book van", "Pay deposit", "Pick grout"];
  const list = (names: string[]): Rows => [["No.", "Task"], ...names.map((name, i) => [i + 1, name])];
  const [a, b] = [book(sheet(list(tasks))), book(sheet(list([...tasks.slice(0, 2), "Measure wall", ...tasks.slice(2)])))];
  assert.deepEqual(report(a, b), ["1 row added.", "+ row 4"]);
  assert.equal(compare(a, b).sheets[0].columns[0].ignored, "counter");
  assert.deepEqual(reportRows(list(tasks), without(list(tasks), 3)), ["1 row removed.", "- row 4"]);
});

test("rows are called by a name that people would use, not by an amount that happens to be unique", () => {
  const now = edit(stock, (r) => {
    r[3][1] = 1;
  });
  assert.deepEqual(editedRows(book(sheet(stock)), book(sheet(now))), ["Floor lamp"]);
  const amounts = (n: number): Workbook => csv(`Paid,Kind,Done\n${[12, 7, 30, 21, 9, 14].map((v, i) => `${v},${"ab"[i % 2]},${i === n ? "yes" : "no"}`).join("\n")}`);
  assert.deepEqual(keyOf(amounts(2), amounts(4)), []);
});

test("a bare number as the name of a row says which column it comes from", () => {
  const now = edit(people, (r) => {
    r[2][3] = 1;
  });
  assert.deepEqual(editedRows(book(sheet(people)), book(sheet(now))), ["ID 1002"]);
});

test("one name that occurs twice does not keep people from being called by their names", () => {
  const names = ["Ana", "Ben", "Cid", "Dee", "Eva", "Ben", "Fay", "Gil", "Hal", "Ina"];
  const phones = (moved: number[]): Rows => names.map((name, i) => [name, `0${40 + i}-${moved.includes(i) ? 7 : 3}${i}1${i}`, moved.includes(i) ? "Paris" : ["Rome", "Oslo"][i % 2]]);
  const list = (rows: Rows): Workbook => book(sheet([["Name", "Phone", "City"], ...rows]));
  const sorted = phones([3, 7]).sort((x, y) => (String(x[2]) < String(y[2]) ? -1 : 1));
  assert.deepEqual(editedRows(list(phones([])), list(sorted)).sort(), ["Dee", "Gil"]);
  assert.equal(headline(compare(list(phones([])), list(sorted))).slice(0, 15), "4 cells changed");
});

test("two columns together can name a row when neither can alone", () => {
  const sales = (n: number): Workbook => csv(`Region,Product,Sold\n${["North", "South", "West"].flatMap((r) => ["Pen", "Ink", "Pad", "Clip"].map((p) => `${r},${p},${r === "West" && p === "Ink" ? n : 5}`)).join("\n")}`);
  assert.deepEqual(keyOf(sales(1), sales(2)), ["Region", "Product"]);
  assert.deepEqual(editedRows(sales(1), sales(2)), ["West · Ink"]);
});

// Column names

test("a year or month that was inserted among the column names is one added column", () => {
  const years = (names: number[]): Rows => [["Account", ...names], ["Rent", ...names.map((y) => y - 2000)], ["Pay", ...names.map((y) => y - 1900)], ["Travel", ...names.map((y) => y % 7)]];
  assert.deepEqual(reportRows(years([2023, 2024, 2025]), years([2023, 2024, 2025, 2026])), ["1 column added.", "column added: 2026"]);
  const months = (names: string[]): Rows => [["Team", ...names], ...["Red", "Blue", "Green"].map((team, i) => [team, ...names.map((m) => m.charCodeAt(1) + i)])];
  assert.deepEqual(reportRows(months(["Jan", "Feb", "Apr"]), months(["Jan", "Feb", "Mar", "Apr"])), ["1 column added.", "column added: Mar"]);
});

test("quarters and dates can be column names, also above numbers and next to an empty corner", () => {
  const table = (names: string[], corner: Cell): Rows => [[corner, ...names], ...["Rent", "Pay", "Travel"].map((s, r) => [s, ...names.map((_, c) => 10 * r + c)])];
  assert.deepEqual(reportRows(table(["Q1", "Q2", "Q3"], null), table(["Q1", "Q2", "Q3", "Q4"], null)), ["1 column added.", "column added: Q4"]);
  const dates = ["2026-01-01", "2026-02-01", "2026-03-01"];
  assert.deepEqual(reportRows(table(dates, "Account"), table([...dates, "2026-04-01"], "Account")), ["1 column added.", "column added: 2026-04-01"]);
});

test("long survey questions can be column names", () => {
  const question = "How satisfied were you with the way our support team handled your last request?";
  const answers = (last: number): Rows => [["Person", question], ["p1", 4], ["p2", 5], ["p3", 3], ["p4", last]];
  assert.deepEqual(reportRows(answers(2), answers(1)), ["1 cell changed.", `value ${question} 5→5: 2 → 1`]);
});

test("a column that was renamed and moved at once is still the same column", () => {
  const a = csv("ID,Name,City,Score\n1,Ana,Rome,5\n2,Ben,Oslo,7\n3,Cid,Bern,9\n4,Dee,Kiel,4\n5,Eva,Linz,8");
  const b = csv("ID,Town,Name,Score\n1,Rome,Ana,5\n2,Oslo,Ben,7\n3,Bern,Cid,9\n4,Kiel,Dee,4\n5,Linz,Eva,8");
  const d = compare(a, b);
  assert.equal(d.counts.columnsRenamed, 1);
  assert.equal(d.counts.columnsMoved, 1);
  assert.equal(headline(d), "1 column renamed and 1 column moved.");
});

test("a renamed column is recognized by its place in the rows, not by similar values alone", () => {
  const rows = (name: string, shift: number): Rows => [["ID", name], ...Array.from({ length: 12 }, (_, i) => [`x${i}`, ["red", "green", "blue"][(i + shift) % 3]])];
  assert.deepEqual(reportRows(rows("Color", 0), rows("Colour", 0)), ["1 column renamed.", "column renamed: Color → Colour"]);
  assert.deepEqual(reportRows(rows("Bag", 0), rows("Hat", 1)), ["1 column added and 1 column removed.", "column removed: Bag", "column added: Hat"]);
});

test("columns with the same name are told apart by their values", () => {
  const a = csv("ID,Amount,Amount\n1,10,99\n2,20,98\n3,30,97\n4,40,96");
  const b = csv("ID,Amount\n1,99\n2,98\n3,97\n4,96");
  assert.deepEqual(report(a, b), ["1 column removed.", "column removed: Amount"]);
  assert.equal(compare(a, b).sheets[0].columns.find((c) => c.kind === "removed")?.a, 1);
});

test("columns without a name are compared, too", () => {
  const a = csv("ID,,City\n1,x1,Rome\n2,x2,Oslo\n3,x3,Bern\n4,x4,Kiel");
  const b = csv("ID,,City\n1,x1,Rome\n2,x9,Oslo\n3,x3,Bern\n4,x4,Kiel");
  assert.deepEqual(report(a, b), ["1 cell changed.", "value B 3→3: x2 → x9"]);
});

test("a table without column names is matched by its values", () => {
  const a = csv("1,Ana,Rome\n2,Ben,Oslo\n3,Cid,Bern\n4,Dee,Kiel");
  assert.deepEqual(report(a, csv("1,Ana,34,Rome\n2,Ben,35,Oslo\n3,Cid,36,Bern\n4,Dee,37,Kiel")), ["1 column added.", "column added: C"]);
  assert.deepEqual(report(a, csv("ID,Name,City\n1,Ana,Rome\n2,Ben,Oslo\n3,Cid,Bern\n4,Dee,Kiel")), ["1 row added.", "+ row 1"]);
});

test("repeated names below group labels say which group they belong to", () => {
  const plan = (years: number[], edited?: number): Rows => [
    [null, ...years.flatMap((y) => [y, null])],
    ["Team", ...years.flatMap(() => ["Plan", "Actual"])],
    ...["Red", "Blue", "Green"].map((team, r) => [team, ...years.flatMap((y) => [y + r, y === edited && r === 1 ? 7 : y + r + 10])]),
  ];
  assert.deepEqual(reportRows(plan([2024, 2025]), plan([2025, 2026], 2025)), [
    "1 cell changed, 2 columns added and 2 columns removed.",
    "column removed: 2024 Plan",
    "column removed: 2024 Actual",
    "column added: 2026 Plan",
    "column added: 2026 Actual",
    "value 2025 Actual 4→4: 2036 → 7",
  ]);
});

test("group labels can have labels above them as well", () => {
  const plan = (years: number[]): Rows => [
    ["Team", ...years.flatMap((y) => [y, null, null, null])],
    [null, ...years.flatMap(() => ["Plan", null, "Actual", null])],
    [null, ...years.flatMap(() => ["Hours", "Cost", "Hours", "Cost"])],
    ...["Red", "Blue", "Green"].map((team, r) => [team, ...years.flatMap((y) => [y + r, 3 * y + r, y - r, 3 * y - r])]),
  ];
  const [d] = compare(book(sheet(plan([2024, 2025]))), book(sheet(plan([2025, 2026])))).sheets;
  assert.equal(headline(d), "4 columns added and 4 columns removed.");
  assert.deepEqual(d.columns.slice(0, 4).map((c) => c.name), ["Team", "2024 Plan Hours", "2024 Plan Cost", "2024 Actual Hours"]);
});

test("a title above the names is not taken for a group label", () => {
  const rows = (year: number): Rows => [[`Report ${year}`, null, "in EUR"], ["", "Jan", "Feb"], ["North", 1, 2], ["South", 3, 4]];
  assert.deepEqual(reportRows(rows(2025), rows(2026)), ["1 cell changed.", "value A 1→1: Report 2025 → Report 2026"]);
});

test("names above a list of texts are found, and a column named in the settings shows where they are", () => {
  const texts: Rows = [["key", "en", "de"], ["app.title", "Compare", "Vergleichen"], ["file.type", "Kind", "Art"], ["user.name", "Your name", "Dein Name"]];
  assert.deepEqual(reportRows(texts, edit(texts, (r) => (r[2][1] = "Type"))), ["1 cell changed.", "value en 3→3: Kind → Type"]);
  const list: Rows = [["Setting", "Current", "Remark"], ["Owner", "Ann", "since May"], ["Status", "open", "see mail"], ["Budget", "high", "in EUR"]];
  const now = edit(list, (r) => {
    r[1][2] = "since June";
    r[2][1] = "closed";
  });
  assert.deepEqual(reportRows(list, now, { ignoreColumns: ["Remark"] }), ["1 cell changed.", "value Current 3→3: open → closed"]);
  const weeks: Rows = [["Item", 1, 2], ["Tea", 5, 6], ["Milk", 7, 8]];
  assert.deepEqual(keyOf(book(sheet(weeks)), book(sheet(weeks)), { key: ["Item"] }), ["Item"]);
  assert.deepEqual(compare(book(sheet(list)), book(sheet(now)), { ignoreColumns: ["Remark"] }).notes, []);
});

test("a row in the middle of a table is not mistaken for column names", () => {
  const settings: Rows = [["Setting", "Value"], ["Owner", "Ben"], ["City", "Rome"], ["Budget", 3000], ["Limit", 40], ["Start", "2026-01-31"], ["Seats", 12]];
  const [d] = compare(book(sheet(settings)), book(sheet(settings))).sheets;
  assert.deepEqual(d.columns.map((c) => c.name), ["Setting", "Value"]);
});

// Layouts of real spreadsheets

test("titles and notes above the table do not disturb it", () => {
  const table: Rows = [["Region", "Q1", "Q2"], ["North", 120, 130], ["South", 80, 82], ["East", 60, 61], ["West", 200, 190]];
  const old: Rows = [["Sales report 2025"], ["All amounts in EUR"], [], ...table];
  const now: Rows = [["Sales report 2026"], ["All amounts in EUR"], [], ...insert(edit(table, (r) => (r[2][2] = 95)), 2, ["Central", 10, 11])];
  assert.deepEqual(reportRows(old, now), ["2 cells changed and 1 row added.", "value Region 1→1: Sales report 2025 → Sales report 2026", "+ row 6", "value Q2 6→7: 82 → 95"]);
  assert.deepEqual(editedRows(book(sheet(old)), book(sheet(now))), ["row 1", "South"]);
  assert.equal(reportRows(table, [["Sales report 2026"], [], ...table])[0], "1 row added.");
});

test("subtotals and totals change with the row that was inserted", () => {
  const rows = (extra: boolean): Rows => [
    ["Region", "Product", "Amount"],
    ["North", "Pen", 10],
    ["North", "Ink", 20],
    ...(extra ? [["North", "Pad", 4]] : []),
    ["North total", null, extra ? 34 : 30],
    ["South", "Pen", 5],
    ["South", "Ink", 7],
    ["South total", null, 12],
    ["Grand total", null, extra ? 46 : 42],
  ];
  assert.deepEqual(reportRows(rows(false), rows(true)), ["2 cells changed and 1 row added.", "+ row 4", "value Amount 4→5: 30 → 34", "value Amount 8→9: 42 → 46"]);
});

test("a line of a budget stays the same line when all its numbers change, although other labels repeat", () => {
  const budget = (rent: [number, number], power: Cell[] = ["Power", 80, 95]): Rows => [
    ["Position", "Plan", "Actual"],
    ["Staff"],
    ["Salaries", 900, 905],
    ["Training", 40, 25],
    ["Subtotal", 940, 930],
    ["Office"],
    ["Rent", ...rent],
    power,
    ["Phones", 30, 28],
    ["Subtotal", rent[0] + Number(power[1]) + 30, rent[1] + Number(power[2]) + 28],
  ];
  assert.deepEqual(reportRows(budget([500, 510]), budget([550, 560])), [
    "4 cells changed.",
    "value Plan 7→7: 500 → 550",
    "value Actual 7→7: 510 → 560",
    "value Plan 10→10: 610 → 660",
    "value Actual 10→10: 633 → 683",
  ]);
  const replaced = reportRows(budget([500, 510]), budget([500, 510], ["Heating", 120, 131]));
  assert.deepEqual(replaced.slice(0, 3), ["2 cells changed, 1 row added and 1 row removed.", "- row 8", "+ row 8"]);
});

test("a total without a label is compared with the total, and the other rows are called by their names", () => {
  const list = (rows: Rows): Workbook => book(sheet([["Name", "Team", "Hours", "Pay"], ...rows, [null, null, rows.length * 38, rows.length * 1200]]));
  const old: Rows = [["Ann", "Sales", 40, 1200], ["Bob", "IT", 38, 1300], ["Cid", "IT", 40, 1250], ["Dan", "Sales", 20, 600], ["Eve", "HR", 35, 1100]];
  const edited = edit(old, (r) => (r[3] = ["Dan", "HR", 32, 980]));
  assert.deepEqual(editedRows(list(old), list(edited)), ["Dan"]);
  assert.equal(headline(compare(list(old), list(edited))), "3 cells changed.");
  assert.deepEqual(report(list(old), list([...old, ["Fay", "HR", 30, 900]])).slice(0, 2), ["2 cells changed and 1 row added.", "+ row 7"]);
});

test("two tables below each other are both compared", () => {
  const old: Rows = [["Income"], ["Source", "Plan", "Actual"], ["Fees", 100, 90], ["Grants", 50, 55], [], ["Costs"], ["Type", "Plan", "Actual"], ["Rent", 40, 40], ["Pay", 80, 85], ["Print", 5, 4]];
  const now = insert(edit(old, (r) => (r[8][2] = 88)), 4, ["Events", 10, 12]);
  assert.deepEqual(reportRows(old, now), ["1 cell changed and 1 row added.", "+ row 5", "value Actual 9→10: 85 → 88"]);
});

test("two tables beside each other are both compared", () => {
  const old: Rows = [["Item", "Price", null, "City", "Shops"], ["Pen", 1.5, null, "Rome", 3], ["Ink", 20, null, "Oslo", 5], ["Pad", 6, null, "Bern", 1], ["Clip", 2, null, null, null]];
  assert.deepEqual(reportRows(old, edit(old, (r) => (r[2][4] = 6))), ["1 cell changed.", "value Shops 3→3: 5 → 6"]);
});

test("group labels that only stand in the first row of a group may move to a new first row", () => {
  const old: Rows = [["Region", "Store", "Sales"], ["North", "Aa", 10], [null, "Bb", 20], [null, "Cc", 30], ["South", "Dd", 5], [null, "Ee", 6]];
  const now: Rows = [["Region", "Store", "Sales"], ["North", "Zz", 1], [null, "Aa", 10], ...old.slice(2)];
  assert.deepEqual(reportRows(old, now), ["1 cell changed and 1 row added.", "+ row 2", "value Region 2→3: North → null"]);
});

test("a list with one column shows what was added, removed and misspelt", () => {
  const list = (...names: string[]): Workbook => csv(["Name", ...names].join("\n"));
  assert.deepEqual(report(list("Ana", "Ben", "Cid"), list("Ana", "Bea", "Ben", "Cid")), ["1 row added.", "+ row 3"]);
  assert.deepEqual(report(list("Ana", "Bejnamin", "Cid"), list("Ana", "Benjamin", "Cid")), ["1 cell changed.", "value Name 3→3: Bejnamin → Benjamin"]);
  assert.deepEqual(report(csv("5\n8\n13\n21"), csv("5\n8\n9\n13\n21")), ["1 row added.", "+ row 3"]);
});

test("tables with one to three rows are compared like others", () => {
  assert.deepEqual(report(csv("Name,Age,City\nAna,30,Rome"), csv("Name,Age,City\nAna,31,Rome")), ["1 cell changed.", "value Age 2→2: 30 → 31"]);
  assert.deepEqual(report(csv("Name,Age,City\nAna,30,Rome"), csv("Name,Age,City\nAnna,30,Rome")), ["1 cell changed.", "value Name 2→2: Ana → Anna"]);
  assert.deepEqual(report(csv("Name,Age\nAna,30\nBen,40"), csv("Name,Age\nBen,40\nAna,30"))[0], "1 row moved.");
  assert.deepEqual(report(csv("x,y\n1,2\n3,4\n5,6"), csv("x,y\n1,2\n3,9\n5,6")), ["1 cell changed.", "value y 3→3: 4 → 9"]);
  assert.deepEqual(report(csv("5"), csv("6")), ["1 cell changed.", "value A 1→1: 5 → 6"]);
});

test("empty sheets and sheets with nothing but names are compared", () => {
  const empty = book(sheet([]));
  const names = csv("Name,Age,City");
  assert.equal(report(empty, empty)[0], "No differences.");
  assert.equal(report(names, names)[0], "No differences.");
  assert.equal(report(names, csv("Name,Age,City\nAna,30,Rome\nBen,40,Oslo"))[0], "2 rows added.");
  assert.equal(report(csv("Name,Age,City\nAna,30,Rome\nBen,40,Oslo"), names)[0], "2 rows removed.");
  assert.deepEqual(report(names, csv("Name,Age,Town")), ["1 column renamed.", "column renamed: City → Town"]);
  assert.deepEqual(report(names, csv("Name,Age,City,Zip")), ["1 column added.", "column added: Zip"]);
});

test("a wide table with few rows is compared by its rows", () => {
  const wide = (edited: number): Rows => [["Metric", ...Array.from({ length: 60 }, (_, c) => `W${c + 1}`)], ...["Visits", "Orders", "Returns"].map((name, r) => [name, ...Array.from({ length: 60 }, (_, c) => (r === 1 && c >= 60 - edited ? 0 : 100 * r + c))])];
  assert.deepEqual(reportRows(wide(0), wide(2)), ["2 cells changed.", "value W59 3→3: 158 → 0", "value W60 3→3: 159 → 0"]);
  assert.deepEqual(reportRows(wide(0), wide(0).map((r) => r.filter((_, c) => c !== 20))), ["1 column removed.", "column removed: W20"]);
});

test("yes and no values, errors and dates are compared by their value", () => {
  const old: Rows = [["Name", "Paid", "Rate", "Due"], ["Ana", true, "#N/A", "2026-01-05"], ["Ben", false, 0.5, "2026-01-05T00:00:00"], ["Cid", true, "#DIV/0!", "2026-03-01"]];
  const now: Rows = [["Name", "Paid", "Rate", "Due"], ["Ana", false, "#N/A", "2026-01-05"], ["Ben", false, "#DIV/0!", "2026-01-05"], ["Cid", "TRUE", "#DIV/0!", "2026-03-02"]];
  assert.deepEqual(reportRows(old, now), [
    "3 cells changed.",
    "value Paid 2→2: true → false",
    "value Rate 3→3: 0.5 → #DIV/0!",
    "written Due 3→3: 2026-01-05T00:00:00 → 2026-01-05",
    "written Paid 4→4: true → TRUE",
    "value Due 4→4: 2026-03-01 → 2026-03-02",
  ]);
});

// Settings

const TABLE = "ID,Name,City,Amount,Note\n1,Ana,Rome,10.00,a\n2,Ben,Oslo,20.00,b\n3,Cid,Bern,30.00,c\n4,Dee,Kiel,40.00,d";

test("a chosen key is strict: another ID is another row", () => {
  const now = TABLE.replace("3,Cid", "7,Cid");
  assert.equal(report(csv(TABLE), csv(now))[0], "1 cell changed.");
  assert.equal(report(csv(TABLE), csv(now), { key: ["id"] })[0], "1 row added and 1 row removed.");
  assert.deepEqual(keyOf(csv(TABLE), csv(now), { key: ["City"] }), ["City"]);
  assert.deepEqual(keyOf(csv(TABLE), csv(now), { key: "content" }), []);
});

test("rows without a value in the chosen key are still matched by the rest", () => {
  const a = csv("ID,Name,Pay\n5,Ana,10\n6,Ben,20\n,Total,30");
  const b = csv("ID,Name,Pay\n5,Ana,10\n6,Ben,20\n7,Cid,5\n,Total,35");
  assert.deepEqual(report(a, b, { key: ["ID"] }), ["1 cell changed and 1 row added.", "+ row 4", "value Pay 4→5: 30 → 35"]);
});

test("rows that share the chosen key are matched by what is most alike", () => {
  const a = csv("Customer,Item,Qty\nAna,Pen,1\nAna,Ink,2\nBen,Pen,3\nBen,Pad,4\nBen,Clip,5");
  const b = csv("Customer,Item,Qty\nAna,Ink,2\nAna,Pen,1\nBen,Pen,3\nBen,Pad,9\nBen,Clip,5");
  assert.equal(report(a, b, { key: ["Customer"] })[0], "1 cell changed and 1 row moved.");
});

test("ignored columns do not count, wherever they are", () => {
  const now = TABLE.replace("20.00", "25.00").replace(",a\n", ",x\n");
  assert.deepEqual(report(csv(TABLE), csv(now), { ignoreColumns: ["Note"] }), ["1 cell changed.", "value Amount 3→3: 20.00 → 25.00"]);
  const short = TABLE.replace(/,\w*$/gm, "");
  assert.equal(report(csv(TABLE), csv(short), { ignoreColumns: ["note"] })[0], "No differences.");
  assert.equal(report(csv("Ana,5,x\nBen,6,y\nCid,7,z"), csv("Ana,5,x\nBen,9,y\nCid,7,z"), { ignoreColumns: ["b"] })[0], "No differences.");
});

test("an empty name among the ignored columns ignores nothing", () => {
  const a = csv("ID,,City\n1,x1,Rome\n2,x2,Oslo\n3,x3,Bern");
  const b = csv("ID,,City\n1,x1,Rome\n2,x9,Oslo\n3,x3,Bern");
  const d = compare(a, b, { ignoreColumns: ["", " "] });
  assert.equal(headline(d), "1 cell changed.");
  assert.deepEqual(d.notes, []);
});

test("when every column is ignored, only the number of rows is left to compare", () => {
  const all = { ignoreColumns: ["Name", "Age"] };
  assert.equal(report(csv("Name,Age\nAna,30\nBen,40"), csv("Name,Age\nEva,50\nFay,60"), all)[0], "No differences.");
  assert.equal(report(csv("Name,Age\nAna,30\nBen,40"), csv("Name,Age\nEva,50\nFay,60\nGus,70"), all)[0], "1 row added.");
});

test("capital letters, spaces and small differences can be left out", () => {
  assert.equal(report(csv("Code,Name\na1,ANA\nb2,Ben"), csv("code,Name\nA1,Ana\nb2,Ben"), { ignoreCase: true })[0], "No differences.");
  assert.equal(report(csv("Code,Name\na1,Ana  Lee\nb2,Ben "), csv("Code,Name\na1,Ana Lee\nb2,Ben"), { ignoreSpaces: true })[0], "No differences.");
  const cents = { tolerance: 0.01 };
  assert.deepEqual(report(csv("Code,Pay\na1,$10.00\nb2,$20.00\nc3,$30.00"), csv("Code,Pay\na1,$10.01\nb2,$20.05\nc3,$30.00"), cents), ["1 cell changed.", "value Pay 3→3: $20.00 → $20.05"]);
});

test("settings for one sheet win over the general ones", () => {
  const two = (one: string, other: string): Workbook => book([sheet([["ID", "Note"], ["x1", one], ["x2", "b"]], "One"), sheet([["ID", "Note"], ["x1", other], ["x2", "b"]], "Two")]);
  const d = compare(two("a", "a"), two("c", "d"), { sheets: { one: { ignoreColumns: ["Note"] } } });
  assert.deepEqual(d.sheets.map(headline), ["No differences.", "1 cell changed."]);
});

test("names in the settings that do not exist are pointed out", () => {
  const notes = (options: Options, b = TABLE): string[] => compare(csv(TABLE), csv(b), options).notes;
  assert.deepEqual(notes({ key: ["Nme"] }), ["There is no column named “Nme”."]);
  assert.deepEqual(notes({ ignoreColumns: ["Nte", "Note"] }), ["There is no column named “Nte”."]);
  assert.deepEqual(notes({ sheets: { Prices: { key: ["ID"] } } }), ["There is no sheet named “Prices”."]);
  assert.deepEqual(notes({ key: ["ID"] }, TABLE.replace(/^\w+,/gm, "")), ["The column “ID” is only in the old file, so it cannot tell which rows belong together."]);
  assert.equal(compare(csv(TABLE), csv(TABLE), { key: ["Nme"] }).sheets[0].auto, true, "the rows are matched automatically then");
});

// Several sheets

const plan = (name: string, factor: number): Sheet => sheet([["Item", "Qty"], ...Array.from({ length: 6 }, (_, i) => [`${name}-${i}`, i * factor + 3])], name);

test("sheets belong together by name, and by content after they were renamed", () => {
  const old = book([plan("Jan", 1), plan("Feb", 2)]);
  assert.equal(report(old, book([plan("Feb", 2), plan("Jan", 1)]))[0], "No differences.");
  const renamed = { ...plan("Feb", 2), name: "February" };
  renamed.rows[2][1] = 99;
  assert.deepEqual(report(old, book([plan("Jan", 1), renamed])), ["1 cell changed and 1 sheet renamed.", "value Qty 3→3: 5 → 99"]);
});

test("a sheet that was replaced by another one is removed and added", () => {
  const other = sheet([["Name", "Mail"], ["Ana", "ana@example.org"]], "People");
  const d = compare(book([plan("Jan", 1), plan("Feb", 2)]), book([plan("Jan", 1), other]));
  assert.equal(headline(d), "1 sheet added and 1 sheet removed.");
  assert.deepEqual(d.sheets.map(headline), ["No differences.", "This sheet is new. It has 1 row.", "This sheet was removed. It had 6 rows."]);
});

test("a CSV file is compared with the sheet it fits best, and a note says so", () => {
  const d = compare(book([plan("Jan", 1), plan("Feb", 2)], "xlsx", "plan.xlsx"), csv("Item,Qty\nFeb-0,3\nFeb-1,5\nFeb-2,7\nFeb-3,9\nFeb-4,11\nFeb-5,14", "feb.csv"));
  assert.equal(headline(d), "1 cell changed.");
  assert.deepEqual(d.notes, ["“feb.csv” was compared with the sheet “Feb”, which is the closest match. plan.xlsx has 2 sheets."]);
});

// A workbook against a CSV file

const shop = formatted([["Item", "Amount", "Share", "Day"], ["Pen", 1234.5, 0.125, "2026-01-31"], ["Ink", 99.999, 0.5, "2026-02-28"], ["Pad", 7, 0.3333, "2026-03-05"], ["Clip", 1.005, 0.25, "2026-04-06"]], ["", "#,##0.00", "0.0%", ""]);

test("numbers, percentages, currencies and dates as shown on screen are equal to the real ones", () => {
  const head = ["Item", "Amount", "Share", "Day"];
  const american = texts([head, ["Pen", "$1,234.50", "12.5%", "1/31/2026"], ["Ink", "$100.00", "50.0%", "2/28/2026"], ["Pad", "$7.00", "33.3%", "3/5/2026"], ["Clip", "$1.01", "25.0%", "4/6/2026"]]);
  const german = texts([head, ["Pen", "1.234,50 €", "12,5 %", "31.01.2026"], ["Ink", "100,00 €", "50,0 %", "28.02.2026"], ["Pad", "7,00 €", "33,3 %", "05.03.2026"], ["Clip", "1,01 €", "25,0 %", "06.04.2026"]]);
  const exact = texts([head, ["Pen", "1234.5", "0.125", "2026-01-31"], ["Ink", "99.999", "0.5", "2026-02-28"], ["Pad", "7", "0.3333", "2026-03-05"], ["Clip", "1.005", "0.25", "2026-04-06"]]);
  for (const text of [american, german, exact]) {
    assert.deepEqual(report(shop, text), ["No differences."]);
    assert.deepEqual(report(text, shop), ["No differences."]);
  }
});

test("real changes stay visible next to rounded and reformatted values", () => {
  const text = texts([["Item", "Amount", "Share", "Day"], ["Pen", "$1,234.60", "12.5%", "1/31/2026"], ["Ink", "$100.00", "51.0%", "2/28/2026"], ["Pad", "$7.00", "33.3%", "3/6/2026"], ["Clip", "$1.02", "25.0%", "4/6/2026"]]);
  assert.deepEqual(report(shop, text), [
    "4 cells changed.",
    "value Amount 2→2: 1234.5 → $1,234.60",
    "value Share 3→3: 0.5 → 51.0%",
    "value Day 4→4: 2026-03-05 → 3/6/2026",
    "value Amount 5→5: 1.005 → $1.02",
  ]);
});

/** Compares one cell of a workbook with the text a CSV file has for it. */
function against(value: Cell, format: string, text: string): string {
  return report(formatted([["Item", "Value"], ["Pen", value], ["Ink", 5]], ["", format]), texts([["Item", "Value"], ["Pen", text], ["Ink", "5"]]))[0];
}

test("many ways to show a number are understood", () => {
  for (const [value, format, text] of [
    [-1234.5, "#,##0.00;(#,##0.00)", "(1,234.50)"],
    [10, '0.0" kg"', "10.0 kg"],
    [1250000, "#,##0,", "1,250"],
    [1250000, "#,##0", "12,50,000"],
    [4915112345678, "", "4.91511E+12"],
    [0.333333333333333, "", "0.333333333"],
    [7, "00000", "00007"],
    [1.789, "0.000", "1,789"],
    [true, "", "True"],
    [false, "", "FALSCH"],
    ["#N/A", "", "#N/A"],
  ] as [Cell, string, string][]) {
    assert.equal(against(value, format, text), "No differences.", `${value} as ${text}`);
  }
});

test("one row with a cell too many does not become the row of column names", () => {
  const lines = (diaz: string) => `Name,City,Product\nMia Roth,Berlin,Pen\nJon Bell,Leeds,Ink\n${diaz}\nLee Wong,Oslo,Glue\nTim Cole,Rome,Tape\nEva Kern,Bonn,Chalk\nSam Hart,York,Clips`;
  const now = csv(lines("Ana Diaz,Madrid and Centro,Paper"));
  const diff = compare(csv(lines("Ana Diaz,Madrid,Centro,Paper")), now);
  assert.equal(headline(diff), "2 cells changed and 1 column removed.");
  assert.deepEqual([diff.sheets[0].headerA, diff.sheets[0].headerB], [0, 0]);
});

test("a space after every comma does not hide which columns belong together", () => {
  const old = "1, Ana Diaz, Main Street 5, Rome\n2, Jon Bell, Mill Lane 2, Oslo\n3, Lee Wong, High Street 9, Bern\n4, Tim Cole, Park Road 1, Kiel";
  const now = old.replaceAll(", ", ",").replace("Mill Lane 2", "Mill Lane 4");
  const [d] = compare(csv(old), csv(now)).sheets;
  assert.deepEqual([d.counts.columnsAdded, d.counts.columnsRemoved, d.counts.rowsAdded, d.counts.rowsRemoved], [0, 0, 0, 0]);
  assert.equal(headline(compare(csv(old), csv(now), { ignoreSpaces: true })), "1 cell changed.");
});

test("a subtotal stays with the rows above it when a whole section goes", () => {
  const rows: Cell[][] = [
    ["Position", "Plan"],
    ["Rent", 900], ["Power", 120], ["Subtotal", 1020],
    ["Trains", 340], ["Hotels", 560], ["Subtotal", 900],
    ["Total", 1920],
  ];
  const now = structuredClone(rows);
  now.splice(4, 3);
  [now[2][1], now[3][1], now[4][1]] = [150, 1050, 1050];
  const d = compare(book(sheet(rows)), book(sheet(now)));
  assert.equal(headline(d), "3 cells changed and 3 rows removed.");
  assert.deepEqual(d.sheets[0].rows.filter((r) => r.b < 0).map((r) => rows[r.a][0]), ["Trains", "Hotels", "Subtotal"]);
  const back = compare(book(sheet(now)), book(sheet(rows)));
  assert.deepEqual(back.sheets[0].rows.filter((r) => r.a < 0).map((r) => rows[r.b][0]), ["Trains", "Hotels", "Subtotal"]);
});

test("the only subtotal is found again when a new section brings another one", () => {
  const costs: Rows = [["Rent", 900, 880], ["Power", 120, 131], ["Water", 75, 71], ["Phones", 40, 38]];
  const old: Rows = [["Position", "Plan", "Actual"], ["Office"], ...costs, ["Subtotal", 1135, 1120], [null, 1135, 1120]];
  const travel: Rows = [["Travel"], ["Trains", 340, 352], ["Hotels", 560, 498], ["Flights", 215, 260], ["Subtotal", 1115, 1110]];
  const now: Rows = [["Position", "Plan", "Actual"], ["Office"], ...costs.slice(0, 3), ["Subtotal", 1095, 1082], ...travel, [null, 2210, 2192]];
  assert.deepEqual(reportRows(old, now).filter((line) => !line.startsWith("+")), [
    "4 cells changed, 5 rows added and 1 row removed.",
    "- row 6",
    "value Plan 7→6: 1135 → 1095",
    "value Actual 7→6: 1120 → 1082",
    "value Plan 8→12: 1135 → 2210",
    "value Actual 8→12: 1120 → 2192",
  ]);
});

test("an ID says more than a word that comes back in another row", () => {
  const old: Rows = [
    ["Code", "Colour", "State", "Stock", "Price", "Since"],
    ["K-10", "indigo", "hold", 583, 194.2, "2024-01-02"],
    ["K-17", "river", "closed", 761, 506.34, "2027-05-05"],
    ["K-24", "quartz", "hold", 106, 431.72, "2028-03-01"],
    ["K-31", "amber", "open", 772, 647.42, "2024-08-05"],
    ["K-38", "delta", "hold", 997, 853.19, "2028-05-20"],
    ["K-45", "linden", "closed", 734, 665.72, "2025-12-28"],
  ];
  const now = insert(old.filter((_, n) => n !== 3), 4, ["K-52", "quartz", "hold", 670, 401.71, "2021-10-25"]);
  assert.deepEqual(reportRows(old, now), ["1 row added and 1 row removed.", "- row 4", "+ row 5"]);
});

test("the last of several equal rows is the one that went", () => {
  const list = csv("City,Stop\nRome,yes\nOslo,yes\n-,-\nBern,yes\nKiel,no\n-,-\nLinz,no\nBonn,yes\n-,-");
  const shorter = csv("City,Stop\nRome,no\nOslo,yes\n-,-\nLinz,no\nBonn,yes\n-,-");
  assert.deepEqual(compare(list, shorter).sheets[0].rows.filter((r) => r.b < 0).map((r) => r.a), [4, 5, 6]);
});

test("two columns are only a key together when both help to find the rows", () => {
  const topics = ["Intro", "Loops", "Lists", "Files", "Dates", "Tests", "Plots", "Maps", null, null];
  const table = (linked: number[]): Workbook =>
    book(sheet([["Topic", "Link", "Hours"], ...topics.map((topic, n): Cell[] => [topic, linked.includes(n) ? `page ${"abcdefghij"[n]}` : null, 2 + (n % 3)])]));
  const d = compare(table([8]), table([1, 3, 5, 7, 8]));
  assert.deepEqual(d.sheets[0].key, []);
  assert.equal(headline(d), "4 cells changed.");
});

test("rows with a single text do not hide the column names, and a text is not a table", () => {
  const budget: Cell[][] = [["Budget"], ["Draft"], ["Position", "Plan"], ["Office"], ["Rent", 900], ["Travel"], ["Trains", 340], ["Food"], ["Lunch", 120], ["Other"], ["Notes"]];
  const higher = structuredClone(budget);
  higher[4][1] = 950;
  const [a, b] = [book(sheet(budget)), book(sheet(higher))];
  assert.deepEqual(changes(compare(a, b), a, b), ["value Plan 5→5: 900 → 950"]);

  const text: Cell[][] = ["List of tanks", "select all of them", "from the store", "where not empty"].map((line) => [line]);
  text.push(["order by id", "and by name"], ["limit ten"], ["end of list"], ["see below"], ["more text"], ["last line"]);
  const longer = [...text.slice(0, 9), ["one more line"], ...text.slice(9)];
  const [d] = compare(book(sheet(text)), book(sheet(longer))).sheets;
  assert.deepEqual([d.headerA, d.headerB, d.counts.rowsAdded], [-1, -1, 1]);
});

test("a small table keeps its column names when a few facts stand right above it", () => {
  const list = (paper: string): Workbook =>
    csv(`Report,Sales\nRegion,North\nAuthor,Kim\nCurrency,EUR\nItem,Unit price,VAT,Price incl. VAT\nPen,1.20,20%,1.44\n${paper}\nGlue,2.10,20%,2.52`);
  const [d] = compare(list("Paper,3.50,20%,4.20"), list("Paper,3.80,20%,4.56")).sheets;
  assert.deepEqual(d.columns.map((c) => c.name), ["Item", "Unit price", "VAT", "Price incl. VAT"]);
  assert.equal(d.counts.cells, 2);
});

test("a zero is not an empty cell, and neither is FALSE", () => {
  const old = edit(stock, (r) => ([r[2][1], r[4][1], r[6][1]] = [0, null, false]));
  const now = edit(stock, (r) => ([r[2][1], r[4][1], r[6][1]] = [null, 0, null]));
  assert.deepEqual(reportRows(old, now), ["3 cells changed.", "value Stock 3→3: 0 → null", "value Stock 5→5: null → 0", "value Stock 7→7: false → null"]);
  assert.equal(headline(compare(csv("id,n\n1,0\n2,\n3,5"), csv("id,n\n1,\n2,0\n3,5"))), "2 cells changed.");
});

test("amounts and units are equal in German and French notation, also when no single one shows which it is", () => {
  const prices = [1234, 15800, 2050, 9999, 120000, 4300];
  const list = (cells: Cell[]): Rows => [["Item", "Price"], ...cells.map((cell, i) => [PRODUCTS[i], cell])];
  const compared = (cells: number[], format: string, shown: string[]): string => headline(compare(formatted(list(cells), ["", format]), texts(list(shown))));
  const german = prices.map((v) => `${new Intl.NumberFormat("de-DE").format(v)} €`);
  assert.equal(german[0], "1.234 €");
  assert.equal(compared(prices, '#,##0\\ "€"', german), "No differences.");
  assert.equal(compared(prices, '#,##0\\ "€"', german.with(2, "2.150 €")), "1 cell changed.");
  assert.equal(compared(prices, '#,##0" kg"', german.map((s) => s.replace("€", "kg"))), "No differences.");
  assert.equal(compared([15.8, 90, 1234.5], '#,##0.0" kg"', ["15,8 kg", "90,0 kg", "1\u202f234,5 kg"]), "No differences.");
  assert.equal(compared([15.8, 90, 1234.5], '#,##0.0" kg"', ["15,8 g", "90,0 kg", "1\u202f235,5 kg"]), "2 cells changed.");
  const english = prices.map((v) => `€${new Intl.NumberFormat("en-US").format(v)}`);
  assert.equal(headline(compare(texts(list(german)), texts(list(english)))), "Same data. Some values are only written differently.");
});

test("a text that only resembles a number is a real change", () => {
  for (const [value, format, text] of [
    [0.125, "0%", "0.13"],
    [10, '0.0" kg"', "10.0 lb"],
    [10, '#,##0.00\\ "€"', "$10.00"],
    [1020, "", "10 20"],
    [1, "", "A1"],
    [5, "0.00", "-5.00"],
    [123456789.4, "", "123456789"],
    [1234567890123450, "", "1234567890123456"],
    ["007", "", "7"],
    ["2026-03-04", "", "2026-03-05"],
  ] as [Cell, string, string][]) {
    assert.equal(against(value, format, text), "1 cell changed.", `${value} against ${text}`);
  }
});

test("dates are found in the order that the whole column speaks for", () => {
  const real = (due: string[]): Workbook => book(sheet([["Name", "Due"], ...due.map((d, i) => [`n${i}`, d])]));
  const text = texts([["Name", "Due"], ["n0", "03/04/2026"], ["n1", "05/06/2026"], ["n2", "07/08/2026"], ["n3", "09/10/2026"]]);
  assert.equal(report(text, real(["2026-04-03", "2026-06-05", "2026-08-07", "2026-10-09"]))[0], "No differences.");
  assert.equal(report(text, real(["2026-03-04", "2026-05-06", "2026-07-08", "2026-09-10"]))[0], "No differences.");
  assert.equal(report(text, real(["2026-04-03", "2026-06-05", "2026-08-07", "2026-10-10"]))[0], "1 cell changed.");
});

test("months and times are found in the form that is on screen", () => {
  const months = texts([["Month", "Sales"], ["Jan-26", "5"], ["Feb-26", "6"], ["May-26", "7"]]);
  assert.deepEqual(report(book(sheet([["Month", "Sales"], ["2026-01-01", 5], ["2026-02-01", 6], ["2026-03-01", 7]])), months), ["1 cell changed.", "value Month 4→4: 2026-03-01 → May-26"]);
  const names = texts([["Account", "Jan-26", "Feb-26"], ["Rent", "10", "11"], ["Pay", "50", "52"]]);
  assert.equal(report(book(sheet([["Account", "2026-01-01", "2026-02-01"], ["Rent", 10, 11], ["Pay", 50, 52]])), names)[0], "No differences.");
  const shifts = texts([["Shift", "Start"], ["A", "6:00:00"], ["B", "2:00 PM"], ["C", "10:00 PM"]]);
  assert.equal(report(book(sheet([["Shift", "Start"], ["A", "06:00"], ["B", "14:00"], ["C", "22:00"]])), shifts)[0], "No differences.");
});

test("months as group labels are the same in a workbook and in a CSV file", () => {
  const real = book(sheet([["", "2026-01-01", null, "2026-02-01", null], ["Team", "Plan", "Actual", "Plan", "Actual"], ["Red", 1, 2, 3, 4], ["Blue", 5, 6, 7, 8]]));
  assert.equal(report(real, csv(",Jan-26,,Feb-26,\nTeam,Plan,Actual,Plan,Actual\nRed,1,2,3,4\nBlue,5,6,7,8"))[0], "No differences.");
});

test("two CSV files in different notation hold the same data", () => {
  const german = texts([["Item", "Cost", "Day"], ["Pen", "1.234,50", "31.01.2026"], ["Ink", "99,90", "03.04.2026"]]);
  const english = texts([["Item", "Cost", "Day"], ["Pen", "1,234.50", "1/31/2026"], ["Ink", "99.90", "4/3/2026"]]);
  assert.equal(report(german, english)[0], "Same data. Some values are only written differently.");
});

test("a tolerance only covers small differences, however thousands are written", () => {
  const list = (cells: string[]): Workbook => texts([["Item", "Price"], ...cells.map((cell, i) => [PRODUCTS[i], cell])]);
  const pay = list(["3.200 €", "4.100 €", "2.900 €"]);
  assert.deepEqual(report(pay, list(["3.200 €", "4.150 €", "2.900 €"]), { tolerance: 0.1 }), ["1 cell changed.", "value Price 3→3: 4.100 € → 4.150 €"]);
  assert.deepEqual(report(list(["21.375", "22.125", "19.500"]), list(["21.380", "22.125", "19.495"]), { tolerance: 0.01 }), ["No differences."]);
});

test("when only one of two files shows that months come first, the other one is read like it", () => {
  const due = (days: string[]): Workbook => texts([["Task", "Due"], ...days.map((text, i) => [`Task ${i}`, text])]);
  const old = due(["01/31/2026", "03/04/2026", "05/06/2026", "02/08/2026"]);
  assert.equal(headline(compare(old, due(["02/01/2026", "04/03/2026", "06/05/2026", "02/08/2026"]))), "3 cells changed.");
});

test("two dates with day and month swapped are changes, not another notation", () => {
  const due = (days: string[]): Workbook => texts([["Task", "Due"], ...days.map((text, i) => [PRODUCTS[i], text])]);
  const old = ["3/4/2026", "5/6/2026", "7/8/2026", "1/2/2026", "9/10/2026", "2/3/2026", "4/5/2026", "6/7/2026", "8/9/2026", "10/11/2026"];
  const now = ["4/3/2026", "6/5/2026", "7/9/2026", "1/4/2026", "9/12/2026", "2/8/2026", "4/9/2026", "6/12/2026", "8/11/2026", "10/12/2026"];
  assert.equal(headline(compare(due(old), due(now))), "10 cells changed.");
});

test("one corrected decimal point is not taken for another notation", () => {
  const weight = (text: string): Workbook => texts([["Item", "Weight"], ["Pen", "5"], ["Ink", text], ["Pad", "7"]]);
  assert.deepEqual(report(weight("1,234"), weight("1.234")), ["1 cell changed.", "value Weight 3→3: 1,234 → 1.234"]);
});

// Words

test("the headline reads the counts out, and its parts say what they count", () => {
  const now = insert(edit(without(stock, 9), (r) => (r[2][1] = 1000)), 5, ["Glass vase", 4, 12], ["Tray", 2, 8]);
  const d = compare(book(sheet(stock)), book(sheet(now)));
  assert.equal(headline(d), "1 cell changed, 2 rows added and 1 row removed.");
  assert.deepEqual(headlineParts(d), [
    { what: "cells", count: 1, text: "1 cell changed" },
    { what: "rowsAdded", count: 2, text: "2 rows added" },
    { what: "rowsRemoved", count: 1, text: "1 row removed" },
  ]);
});

test("the remark about another order names the sheet when there are several", () => {
  const mixed = { ...plan("Jan", 1), rows: [plan("Jan", 1).rows[0], ...plan("Jan", 1).rows.slice(1).reverse()] };
  const edited = plan("Feb", 2);
  edited.rows[2][1] = 99;
  const d = compare(book([plan("Jan", 1), plan("Feb", 2)]), book([mixed, edited]));
  assert.deepEqual(remarks(d), ["The rows in “Jan” are also in a different order."]);
});

/** The rules found in one column, such as "up 5%: 4 of 4". */
function patterns(old: Cell[], now: Cell[], format = ""): string[] {
  const column = (values: Cell[]): Workbook => formatted([["Key", "Value"], ...values.map((v, i) => [`k${"abcdefgh"[i]}`, v])], ["", format]);
  return compare(column(old), column(now)).sheets[0].patterns.map((p) => `${p.text}: ${p.rows} of ${p.of}`);
}

test("a rule that explains many changes is put into words", () => {
  assert.deepEqual(patterns([19.9, 31.2, 42.5, 53.8], [20.9, 32.76, 44.63, 56.49]), ["up 5%: 4 of 4"]);
  assert.deepEqual(patterns([1234, 5500, 725], [12.34, 55, 7.25]), ["divided by 100: 3 of 3"]);
  assert.deepEqual(patterns([0.05, 0.07, 0.1], [0.07, 0.09, 0.12], "0%"), ["up 2 percentage points: 3 of 3"]);
  assert.deepEqual(patterns([5, -7, 9], [-5, 7, -9]), ["plus and minus swapped: 3 of 3"]);
  assert.deepEqual(patterns(["2025-01-15", "2025-02-28", "2025-03-31"], ["2026-01-15", "2026-02-28", "2026-03-31"]), ["1 year later: 3 of 3"]);
  assert.deepEqual(patterns(["2025-01-15", "2025-02-27", "2025-03-31"], ["2025-01-22", "2025-03-06", "2025-04-07"]), ["7 days later: 3 of 3"]);
  assert.deepEqual(patterns(["open", "open", "open", "new", "new"], ["closed", "closed", "closed", "x", "y"]), ["open → closed: 3 of 5"]);
  assert.deepEqual(patterns([null, null, null, "a"], ["x", "y", "z", "b"]), ["newly filled: 3 of 4"]);
  assert.deepEqual(patterns([5, 5, 5], [6, 6, 6], '"$"0.00'), ["$5.00 → $6.00: 3 of 3"]);
});

test("a rule never claims more than the data shows", () => {
  assert.deepEqual(patterns([3, 4, 5, 6, 3], [4, 5, 6, 8, 4]), ["up 1: 4 of 5"], "whole numbers this small do not prove a percentage");
  assert.deepEqual(patterns([10, 20], [11, 22]), [], "two changes are no rule");
  assert.deepEqual(patterns(["1/5/2026", "2/3/2026", "4/5/2026"], ["1/6/2026", "2/4/2026", "4/6/2026"]), [], "nobody can tell the day from the month here");
  assert.deepEqual(patterns([1.001, 1.001, 1.001], [1.002, 1.002, 1.002], "0.00"), ["1.001 → 1.002: 3 of 3"], "both sides have to look different");
});

/** What a report shows for one changed cell. */
test("a rule reads amounts and dates the way their whole column is written", () => {
  const found = (old: Workbook, now: Workbook): string[] => compare(old, now).sheets[0].patterns.map((p) => p.text);
  const list = (cells: Cell[]): Rows => [["Item", "Value"], ...cells.map((cell, i) => [PRODUCTS[i], cell])];
  const csv = (...cells: string[]): Workbook => texts(list(cells));
  assert.deepEqual(found(csv("3.200 €", "4.100 €", "2.900 €"), csv("3.300 €", "4.200 €", "3.000 €")), ["up 100"]);
  assert.deepEqual(found(csv("920", "950", "990"), csv("1.012", "1.045", "1.089")), ["up 10%"]);
  assert.deepEqual(found(book(sheet(list([1200, 1300, 2500]))), csv("1.260", "1.365", "2.625")), ["up 5%"]);
  assert.deepEqual(found(csv("1.200 €", "1.300 €", "2.500 €"), csv("€1,260", "€1,365", "€2,625")), ["up 5%"]);
  assert.deepEqual(found(formatted(list([1.799, 1.859, 1.689]), ["", '0.000 "€"']), csv("1,819 €", "1,879 €", "1,709 €")), ["up 0.02"]);
  // These may be thousands or not. The percentage is the same, the amount is not.
  assert.deepEqual(found(csv("52,000", "61,000", "48,000"), csv("54,600", "64,050", "50,400")), ["up 5%"]);
  assert.deepEqual(found(csv("1.200", "1.300", "2.100"), csv("1.300", "1.400", "2.200")), []);

  const due = (...days: string[]): Workbook => csv(...days, "1/31/2026");
  assert.deepEqual(found(due("1/5/2026", "2/3/2026", "3/4/2026"), due("1/12/2026", "2/10/2026", "3/11/2026")), ["7 days later"]);
  assert.deepEqual(found(csv("05.01.2026", "06.02.2026", "07.03.2026"), csv("06.01.2026", "07.02.2026", "08.03.2026")), ["1 day later"], "with dots, the day comes first");
});

function shown(old: Cell, now: Cell, format = ""): string {
  const column = (value: Cell): Workbook => formatted([["Key", "Value"], ["ka", value], ["kb", "x"], ["kc", "y"]], ["", format]);
  const [a, b] = [column(old), column(now)];
  const [d] = compare(a, b).sheets;
  const row = d.rows.find((r) => r.cells.length > 0)!;
  const { old: before, now: after } = showChange(d, row, row.cells[0], a.sheets[0], b.sheets[0]);
  return `${before} → ${after}`;
}

test("a change always shows two texts that look different", () => {
  assert.equal(shown(5, 6, '"$"0.00'), "$5.00 → $6.00");
  assert.equal(shown(1.0000001, 1.0000002, "0.00"), "1.0000001 → 1.0000002");
  assert.equal(shown("5", 5), "5 (text) → 5 (number)");
  assert.equal(shown(true, "TRUE"), "TRUE (yes/no value) → TRUE (text)");
  assert.equal(shown("Main St ", "Main St"), "Main St· → Main St");
  assert.equal(shown("10 Main", "10\u00a0Main"), "10 Main → 10⍽Main");
  assert.equal(shown("Café", "Cafe\u0301"), "Café (other character codes) → Cafe\u0301");
  assert.equal(shown("x", null), "x → ");
});

// Large and difficult tables

/** Runs a comparison that would take minutes if the work grew with the square of the rows. */
function quick(a: Rows, b: Rows, options?: Options): string {
  const start = performance.now();
  const text = headline(compare(book(sheet(a)), book(sheet(b)), options));
  const seconds = (performance.now() - start) / 1000;
  assert.ok(seconds < 15, `it took ${seconds.toFixed(1)} seconds`);
  return text;
}

test("a large table without any unique row shows only what was edited and removed", () => {
  const rows: Rows = Array.from({ length: 100_000 }, (_, i) => ["yes", "no", i % 7]);
  const now = edit(rows, (r) => {
    for (let n = 0; n < 500; n++) r[n * 197 + 20][2] = "edited";
    for (let n = 199; n >= 0; n--) r.splice(n * 450 + 3, 1);
  });
  const d = compare(book(sheet([["A", "B", "C"], ...rows])), book(sheet([["A", "B", "C"], ...now])));
  assert.equal(d.counts.rowsRemoved - d.counts.rowsAdded, 200);
  assert.ok(d.counts.cells >= 490 && d.counts.cells <= 500, `${d.counts.cells} cells changed`);
  assert.ok(d.counts.rowsRemoved <= 210, `${d.counts.rowsRemoved} rows removed`);
});

test("a chosen key with the same value in every row does not freeze anything", () => {
  const rows = (shift: number): Rows => [["Kind", "Value"], ...Array.from({ length: 40_000 }, (_, i) => ["all", i * 3 + shift])];
  assert.match(quick(rows(0), rows(1), { key: ["Kind"] }), /cells changed/);
});

test("two large tables with nothing in common are compared quickly", () => {
  const rows = (word: string): Rows => Array.from({ length: 30_000 }, (_, i) => [`${word}${i}`, `${word}-${i * 7}`, `${word}/${i % 900}`]);
  assert.equal(quick(rows("a"), rows("b")), "30,000 rows added and 30,000 rows removed.");
});

test("very wide sheets with new names in every column are compared quickly", () => {
  const rows = (word: string): Rows => [Array.from({ length: 8000 }, (_, c) => `${word} ${c}`), ...[1, 2, 3].map((n) => Array.from({ length: 8000 }, (_, c) => c * 3 + n))];
  assert.equal(quick(rows("old"), rows("new")), "8,000 columns renamed.");
});

test("comparing leaves both workbooks as they were", () => {
  const a = book(sheet(stock));
  const b = book(sheet(edit(stock, (r) => (r[1][1] = 1))));
  const before = JSON.stringify([a, b]);
  compare(a, b, { key: ["Product"], ignoreColumns: ["Price"] });
  assert.equal(JSON.stringify([a, b]), before);
});
