import assert from "node:assert/strict";
import { test } from "node:test";
import { columnLetters } from "../src/core/format.ts";
import { compare, headline, remarks, rowName, showChange } from "../src/index.ts";
import type { Options, Sheet, SheetDiff, Value, Workbook } from "../src/index.ts";
import { book, sheet } from "./helpers.ts";
import type { Cell } from "./helpers.ts";

/** Numbers that look random but are the same in every run, so that a failure can be repeated. */
class Dice {
  private state: number;

  constructor(seed: number) {
    this.state = (seed * 7919 + 13) >>> 0;
  }

  chance(share: number): boolean {
    this.state = (Math.imul(this.state, 1664525) + 1013904223) >>> 0;
    return this.state / 4294967296 < share;
  }

  /** A whole number from 0 to n - 1. */
  below(n: number): number {
    this.chance(0);
    return Math.floor((this.state / 4294967296) * n);
  }

  pick<T>(list: T[]): T {
    return list[this.below(list.length)];
  }

  shuffle(list: unknown[]): void {
    for (let i = list.length - 1; i > 0; i--) {
      const j = this.below(i + 1);
      [list[i], list[j]] = [list[j], list[i]];
    }
  }
}

const WORDS = "amber birch cedar delta ember frost grove haven indigo juniper kelp linden maple north ocean pearl quartz river stone tidal umber violet willow".split(" ");
const two = (n: number): string => String(n).padStart(2, "0");
const date = (dice: Dice): string => `20${20 + dice.below(9)}-${two(1 + dice.below(12))}-${two(1 + dice.below(28))}`;

const same = (x: Set<string>, y: Set<string>): boolean => x.size === y.size && [...x].every((s) => y.has(s));

// Rows

interface Row {
  /** Says which row it is, whatever became of its cells. */
  id: number;
  cells: Value[];
}

interface Kind {
  name: string;
  rows: number;
  /** The first cell of a new row, if it says which row it is. */
  key?: (id: number, dice: Dice) => Value;
  /** The share of rows that are edited, added or removed. */
  edits: number;
  moves?: number;
  sorted?: boolean;
  hasNames?: boolean;
}

const COLUMNS: ((dice: Dice) => Value)[] = [
  (dice) => dice.pick(WORDS),
  (dice) => dice.pick(["open", "closed", "hold"]),
  (dice) => dice.below(1000),
  (dice) => dice.below(100_000) / 100,
  date,
];

function newRow(id: number, { key }: Kind, dice: Dice): Row {
  return { id, cells: [...(key ? [key(id, dice)] : []), ...COLUMNS.map((make) => make(dice))] };
}

function editRows(old: Row[], kind: Kind, dice: Dice): Row[] {
  const rows = old.map((r) => ({ id: r.id, cells: [...r.cells] }));
  let next = old.length;
  for (let n = 0; n < Math.ceil(old.length * kind.edits); n++) {
    if (dice.chance(0.5)) {
      const column = dice.below(COLUMNS.length);
      dice.pick(rows).cells[column + (kind.key ? 1 : 0)] = COLUMNS[column](dice);
    } else if (dice.chance(0.5)) rows.splice(dice.below(rows.length + 1), 0, newRow(next++, kind, dice));
    else if (rows.length > 2) rows.splice(dice.below(rows.length), 1);
  }
  for (let n = 0; n < (kind.moves ?? 0); n++) rows.splice(dice.below(rows.length), 0, ...rows.splice(dice.below(rows.length), 1));
  if (kind.sorted) dice.shuffle(rows);
  return rows;
}

/** What really changed, because every row knows which one it is. */
function truth(a: Row[], b: Row[]): Set<string> {
  const now = new Map(b.map((r) => [r.id, r]));
  const old = new Set(a.map((r) => r.id));
  return new Set([
    ...b.filter((r) => !old.has(r.id)).map((r) => `row ${r.id} added`),
    ...a.flatMap((r) => {
      const other = now.get(r.id);
      return other ? r.cells.flatMap((v, c) => (v === other.cells[c] ? [] : [`row ${r.id} column ${c}`])) : [`row ${r.id} removed`];
    }),
  ]);
}

/** What the comparison says, in the same words. */
function answer(d: SheetDiff, a: Row[], b: Row[]): Set<string> {
  const names = d.headerA + 1;
  return new Set(
    d.rows.flatMap((r) => {
      const [old, now] = [a[r.a - names]?.id, b[r.b - names]?.id];
      if (r.kind === "added") return [`row ${now} added`];
      if (r.kind === "removed") return [`row ${old} removed`];
      return old === now ? r.cells.map((cell) => `row ${old} column ${d.columns[cell.column].a}`) : [`row ${old} taken for row ${now}`];
    }),
  );
}

const KINDS: Kind[] = [
  { name: "a column of IDs", rows: 150, key: (id) => `K-${10000 + id * 7}`, edits: 0.02 },
  { name: "a column of IDs and many edits", rows: 150, key: (id) => `K-${10000 + id * 7}`, edits: 0.3, moves: 3 },
  { name: "a column of IDs, sorted differently", rows: 150, key: (id) => `K-${10000 + id * 7}`, edits: 0.1, sorted: true },
  { name: "a column of names", rows: 100, key: (id, dice) => `${dice.pick(WORDS)} ${dice.pick(WORDS)} ${id % 97}`, edits: 0.1, moves: 3 },
  { name: "groups of three rows", rows: 120, key: (id) => `G${Math.floor(id / 3)}`, edits: 0.1, moves: 2 },
  { name: "nothing that names a row", rows: 120, edits: 0.05, moves: 2 },
  { name: "nothing that names a row and many edits", rows: 120, edits: 0.25, moves: 2 },
  { name: "nothing that names a row, sorted differently", rows: 120, edits: 0.05, sorted: true },
  { name: "no column names", rows: 120, edits: 0.05, moves: 2, hasNames: false },
  { name: "eight rows with IDs", rows: 8, key: (id) => `K-${10000 + id * 7}`, edits: 0.3 },
  { name: "eight rows without IDs", rows: 8, edits: 0.25 },
];

for (const kind of KINDS) {
  test(`random edits are found exactly, in both directions, in a table with ${kind.name}`, () => {
    const names = kind.hasNames === false ? [] : [[...(kind.key ? ["Code"] : []), ..."ABCDE".split("").map((s) => `Field ${s}`)]];
    let edits = 0;
    for (let seed = 0; seed < 40; seed++) {
      const dice = new Dice(seed);
      const old = Array.from({ length: kind.rows }, (_, id) => newRow(id, kind, dice));
      const now = editRows(old, kind, dice);
      const [a, b] = [old, now].map((rows) => book(sheet([...names, ...rows.map((r) => r.cells)])));
      const forth = compare(a, b).sheets[0];
      assert.deepEqual([...answer(forth, old, now)].sort(), [...truth(old, now)].sort(), `seed ${seed}`);
      assert.ok(forth.counts.rowsMoved <= (kind.moves ?? 0), `seed ${seed}: ${forth.counts.rowsMoved} rows moved`);
      assert.ok(same(answer(compare(b, a).sheets[0], now, old), truth(now, old)), `seed ${seed}, the other way round`);
      edits += truth(old, now).size;
    }
    assert.ok(edits > 40, "there have to be enough edits to find");
  });
}

// Tables as offices make them

interface Item {
  id: string;
  name: string;
  numbers: number[];
}

interface Budget {
  titles: string[];
  hasUnits: boolean;
  sections: { id: string; name: string; items: Item[] }[];
  /** What the sums are called. Some people leave that cell empty. */
  subtotal: string | null;
  total: string | null;
  notes: string[];
}

/** Every row of the sheet, with an id that says which one it is. */
function budgetRows({ titles, hasUnits, sections, subtotal, total, notes }: Budget, width: number): [id: string, cells: Value[]][] {
  const sums = (items: Item[]): number[] => Array.from({ length: width }, (_, c) => items.reduce((sum, item) => sum + item.numbers[c], 0));
  return [
    ...titles.map((text, n): [string, Value[]] => [`title ${n}`, [text]]),
    ["names", ["Position", "Plan", "Actual", "Last year"].slice(0, width + 1)],
    ...(hasUnits ? [["units", [null, ...Array(width).fill("EUR")]] as [string, Value[]]] : []),
    ...sections.flatMap(({ id, name, items }): [string, Value[]][] => [
      [id, [name]],
      ...items.map((item): [string, Value[]] => [item.id, [item.name, ...item.numbers]]),
      [`${id} sum`, [subtotal, ...sums(items)]],
    ]),
    ["total", [total, ...sums(sections.flatMap((section) => section.items))]],
    ...notes.map((text, n): [string, Value[]] => [`note ${n}`, [text]]),
  ];
}

/** A random budget and an edited copy. With `isResized`, the copy also has a section more or less. */
function editedBudget(dice: Dice, width: number, isResized: boolean): [old: Budget, now: Budget] {
  let items = 0;
  let sections = 0;
  const newItem = (): Item => ({ id: `item ${items}`, name: `${WORDS[items++ % WORDS.length]} ${dice.pick(WORDS)}`, numbers: Array.from({ length: width }, () => dice.below(100_000)) });
  const newSection = (): Budget["sections"][number] => ({ id: `section ${sections}`, name: `Section ${"ABCDE"[sections++]}`, items: Array.from({ length: 2 + dice.below(6) }, newItem) });
  const old: Budget = {
    titles: dice.pick([[], ["Budget"], ["Budget", "in EUR, without tax"]]),
    hasUnits: dice.chance(0.2),
    sections: Array.from({ length: 1 + dice.below(4) }, newSection),
    subtotal: dice.pick(["Subtotal", null]),
    total: dice.pick(["Total", null]),
    notes: dice.pick([[], ["* provisional"]]),
  };
  const now = structuredClone(old);
  if (isResized) {
    const isRemoved = now.sections.length > 1 && dice.chance(0.5);
    now.sections.splice(dice.below(now.sections.length + (isRemoved ? 0 : 1)), isRemoved ? 1 : 0, ...(isRemoved ? [] : [newSection()]));
  }
  for (let n = 1 + dice.below(4); n > 0; n--) {
    const { items } = dice.pick(now.sections);
    const item = dice.pick(items);
    const what = dice.pick(["one number", "all numbers", "add", "remove"]);
    if (what === "one number") item.numbers[dice.below(width)] = dice.below(100_000);
    if (what === "all numbers") item.numbers = item.numbers.map(() => dice.below(100_000));
    if (what === "add") items.splice(dice.below(items.length + 1), 0, newItem());
    if (what === "remove" && items.length > 1) items.splice(items.indexOf(item), 1);
  }
  return [old, now];
}

test("rows of random budgets with sections, sums, titles and notes are never mixed up", () => {
  for (let seed = 0; seed < 600; seed++) {
    const dice = new Dice(seed);
    const width = 1 + dice.below(3);
    const isResized = seed % 3 === 0;
    const [x, y] = editedBudget(dice, width, isResized).map((budget) => budgetRows(budget, width));
    const [d] = compare(book(sheet(x.map(([, cells]) => cells))), book(sheet(y.map(([, cells]) => cells)))).sheets;
    const kept = d.rows.filter((r) => r.a >= 0 && r.b >= 0).map((r) => [x[r.a][0], y[r.b][0]]);
    // When a section came or went, nobody can tell for sure which sum without a name of its own is which.
    const isSure = ([, [name]]: [string, Value[]]): boolean => !isResized || (name !== null && x.filter(([, cells]) => cells[0] === name).length === 1);
    const sure = new Set(x.filter(isSure).map(([id]) => id));
    assert.deepEqual(kept.filter(([before, after]) => before !== after && sure.has(before)), [], `seed ${seed}: rows taken for others`);
    const inBoth = [...sure].filter((id) => id !== "names" && y.some(([other]) => other === id));
    assert.deepEqual(kept.map(([id]) => id).filter((id) => sure.has(id)).sort(), inBoth.sort(), `seed ${seed}: rows that were not found`);
  }
});

// Columns

test("random changes to columns are found exactly while cells change too", () => {
  const kinds: ((dice: Dice) => Value)[] = [
    ...COLUMNS,
    (dice) => `${dice.pick(WORDS)} ${dice.pick(WORDS)}`,
    (dice) => 2018 + dice.below(8),
    (dice) => dice.pick(["Rome", "Oslo", "Bern", "Kiel", "Linz", "Bonn", "Lima"]),
  ];
  interface Column {
    id: number;
    name: string;
    cells: Value[];
  }
  const names = ["Alpha", "Beta", "Gamma", "Delta", "Epsilon", "Zeta", "Eta"];
  for (let seed = 0; seed < 300; seed++) {
    const dice = new Dice(seed);
    const rows = dice.pick([25, 60, 120]);
    const fresh = (id: number, name: string): Column => {
      const make = dice.pick(kinds);
      return { id, name, cells: Array.from({ length: rows }, () => make(dice)) };
    };
    const old: Column[] = [{ id: 0, name: "Order ID", cells: Array.from({ length: rows }, (_, i) => 5000 + i * 3) }, ...names.map((name, n) => fresh(n + 1, name))];
    const now = old.map((c) => ({ ...c, cells: [...c.cells] }));

    const want = { columnsAdded: 0, columnsRemoved: 0, columnsRenamed: 0, columnsMoved: 0, cells: 0 };
    if (dice.chance(0.4)) {
      now.splice(1 + dice.below(now.length - 1), 1);
      want.columnsRemoved++;
    }
    if (dice.chance(0.4)) {
      dice.pick(now.slice(1)).name = "New name";
      want.columnsRenamed++;
    }
    if (dice.chance(0.4)) {
      const from = 1 + dice.below(now.length - 3);
      now.splice(from + 2, 0, ...now.splice(from, 1));
      want.columnsMoved++;
    }
    for (let n = 0; n < rows * 0.08; n++) {
      const c = 1 + dice.below(now.length - 1);
      const r = dice.below(rows);
      const value = dice.pick(old[now[c].id].cells);
      if (value === now[c].cells[r]) continue;
      if (now[c].cells[r] === old[now[c].id].cells[r]) want.cells++;
      else if (value === old[now[c].id].cells[r]) want.cells--;
      now[c].cells[r] = value;
    }
    if (dice.chance(0.4)) {
      now.splice(1 + dice.below(now.length), 0, fresh(99, "Fresh"));
      want.columnsAdded++;
    }

    const table = (columns: Column[]): Workbook => book(sheet([columns.map((c) => c.name), ...Array.from({ length: rows }, (_, r) => columns.map((c) => c.cells[r]))]));
    const { columnsAdded, columnsRemoved, columnsRenamed, columnsMoved, cells, rowsAdded, rowsRemoved } = compare(table(old), table(now)).counts;
    assert.deepEqual({ columnsAdded, columnsRemoved, columnsRenamed, columnsMoved, cells }, want, `seed ${seed}`);
    assert.equal(rowsAdded + rowsRemoved, 0, `seed ${seed}`);
  }
});

// A workbook against a CSV file

/** A kind of value: the number format it has in a workbook, and how a CSV file shows it. */
interface Shown {
  format: string;
  make: (dice: Dice) => Value;
  text: (value: never) => string;
}

const inEnglish = (options: Intl.NumberFormatOptions) => new Intl.NumberFormat("en-US", options).format;
const inGerman = (options: Intl.NumberFormatOptions) => new Intl.NumberFormat("de-DE", options).format;
const cents = { minimumFractionDigits: 2, maximumFractionDigits: 2 };
const oneDecimal = { minimumFractionDigits: 1, maximumFractionDigits: 1 };
const MONTHS = "Jan Feb Mar Apr May Jun Jul Aug Sep Oct Nov Dec".split(" ");
const parts = (iso: string): number[] => iso.split("-").map(Number);

const ENGLISH: Shown[] = [
  { format: "", make: (dice) => dice.below(100_000), text: String },
  { format: "#,##0", make: (dice) => dice.below(10_000_000), text: inEnglish({}) },
  { format: "#,##0.00", make: (dice) => dice.below(1_000_000) / 1000, text: inEnglish(cents) },
  { format: '"$"#,##0.00', make: (dice) => dice.below(10_000_000) / 100, text: inEnglish({ style: "currency", currency: "USD" }) },
  { format: "0.0%", make: (dice) => dice.below(1000) / 1000, text: (v: number) => `${inEnglish(oneDecimal)(v * 100)}%` },
  { format: "#,##0.00;(#,##0.00)", make: (dice) => (dice.below(200_000) - 100_000) / 100, text: (v: number) => (v < 0 ? `(${inEnglish(cents)(-v)})` : inEnglish(cents)(v)) },
  { format: "00000", make: (dice) => dice.below(100_000), text: (v: number) => String(v).padStart(5, "0") },
  { format: '0.0" kg"', make: (dice) => dice.below(1000) / 10, text: (v: number) => `${v.toFixed(1)} kg` },
  { format: "", make: date, text: String },
  { format: "", make: date, text: (v: string) => `${parts(v)[1]}/${parts(v)[2]}/${parts(v)[0]}` },
  { format: "", make: date, text: (v: string) => `${parts(v)[2]}-${MONTHS[parts(v)[1] - 1]}-${two(parts(v)[0] % 100)}` },
  { format: "", make: (dice) => `${two(dice.below(24))}:${two(dice.below(60))}`, text: (v: string) => `${Number(v.slice(0, 2)) % 12 || 12}:${v.slice(3)} ${v < "12" ? "AM" : "PM"}` },
  { format: "", make: (dice) => dice.chance(0.5), text: (v: boolean) => String(v).toUpperCase() },
  { format: "", make: (dice) => dice.pick(["red", "Q1", "A1", "n/a", "007", "5 kg", "Rome"]), text: String },
];

const GERMAN: Shown[] = [
  { format: "", make: (dice) => dice.below(100_000) / 100, text: (v: number) => String(v).replace(".", ",") },
  { format: "#,##0", make: (dice) => dice.below(10_000_000), text: inGerman({}) },
  { format: "#,##0.00", make: (dice) => dice.below(1_000_000) / 1000, text: inGerman(cents) },
  { format: '#,##0\\ "€"', make: (dice) => 1000 + dice.below(900_000), text: (v: number) => `${inGerman({})(v)} €` },
  { format: '#,##0.00\\ "€"', make: (dice) => dice.below(10_000_000) / 100, text: inGerman({ style: "currency", currency: "EUR" }) },
  { format: "0.0%", make: (dice) => dice.below(1000) / 1000, text: (v: number) => `${inGerman(oneDecimal)(v * 100)}%` },
  { format: '#,##0" kg"', make: (dice) => 1000 + dice.below(900_000), text: (v: number) => `${inGerman({})(v)} kg` },
  { format: '0.0" kg"', make: (dice) => dice.below(1000) / 10, text: (v: number) => `${inGerman(oneDecimal)(v)} kg` },
  { format: "", make: date, text: (v: string) => `${two(parts(v)[2])}.${two(parts(v)[1])}.${parts(v)[0]}` },
  { format: "", make: (dice) => dice.chance(0.5), text: (v: boolean) => (v ? "WAHR" : "FALSCH") },
  { format: "", make: (dice) => dice.pick(["rot", "Q1", "A1", "k. A.", "007", "5 kg", "Rom"]), text: String },
];

test("a workbook and its CSV export only differ where a cell was really edited", () => {
  let edits = 0;
  for (let seed = 0; seed < 600; seed++) {
    const dice = new Dice(seed);
    const notation = dice.pick([ENGLISH, GERMAN]);
    const [height, width] = [dice.pick([6, 12, 40]), 1 + dice.below(5)];
    // Most tables have one format for each column, reports often one for each row.
    const isReport = dice.chance(0.3);
    const kinds = Array.from({ length: isReport ? height : width }, () => dice.pick(notation));
    const kindAt = (r: number, c: number): Shown => kinds[isReport ? r : c];
    const text = (kind: Shown, value: Value): string | null => (value === null ? null : kind.text(value as never));
    const table = <T>(cell: (r: number, c: number) => T): T[][] => Array.from({ length: height }, (_, r) => Array.from({ length: width }, (_, c) => cell(r, c)));
    const values = table((r, c) => (dice.chance(0.05) ? null : kindAt(r, c).make(dice)));
    const texts = table((r, c) => text(kindAt(r, c), values[r][c]));

    const want = new Set<string>();
    for (let n = dice.below(height); n > 0; n--) {
      const [r, c] = [dice.below(height), dice.below(width)];
      const other = text(kindAt(r, c), kindAt(r, c).make(dice));
      if (other === texts[r][c] || want.has(`${r} ${c}`)) continue;
      texts[r][c] = other;
      want.add(`${r} ${c}`);
    }
    edits += want.size;

    const withNames = (cells: Value[][]): Sheet => sheet([["Item", ..."ABCDE".slice(0, width).split("").map((s) => `Field ${s}`)], ...cells.map((row, r) => [`item ${r}`, ...row])]);
    const real = withNames(values);
    real.formats = [undefined, ...table((r, c) => kindAt(r, c).format).map((row) => ["", ...row])];
    const csv = book(withNames(texts), "csv");
    const pairs: [Workbook, Workbook] = dice.chance(0.5) ? [book(real), csv] : [csv, book(real)];
    const [d] = compare(...pairs).sheets;
    const found = d.rows.flatMap((r) => r.cells.map((cell) => `${r.a - 1} ${d.columns[cell.column].a - 1}`));
    assert.deepEqual(found.sort(), [...want].sort(), `seed ${seed}, formats ${kinds.map((kind) => kind.format).join(" | ")}`);
  }
  assert.ok(edits > 1000);
});

// Formulas

type Field = "Item" | "Qty" | "Price" | "Value" | "Tax" | "Share" | "So far" | "Note";
const CALCULATED: Field[] = ["Value", "Tax", "Share", "So far"];

interface Line {
  id: number;
  qty: number;
  price: number;
  /** Fixed values that stand in the place of a formula, and changes to a formula. */
  fixed: Map<Field, number>;
  added: Map<Field, string>;
}

interface Model {
  lines: Line[];
  fields: Field[];
  titles: number;
  rates: number;
  ratesName: string;
}

/** Writes the model down the way a spreadsheet does: every formula refers to where its cells are now. */
function build({ lines, fields, titles, rates, ratesName }: Model): Workbook {
  const at = (field: Field): string => columnLetters(fields.indexOf(field));
  const top = titles + 2;
  const last = top + lines.length - 1;
  const other = /^\w+$/.test(ratesName) ? ratesName : `'${ratesName}'`;
  const body = lines.map((line, n): Cell[] => {
    const r = top + n;
    const formulas: Partial<Record<Field, string>> = {
      Value: `${at("Qty")}${r}*${at("Price")}${r}`,
      Tax: `ROUND(${at("Value")}${r}*${other}!$B$${rates + 2},2)`,
      Share: `${at("Value")}${r}/${at("Value")}$${last + 1}`,
      "So far": `SUM(${at("Value")}$${top}:${at("Value")}${r})`,
    };
    const plain: Partial<Record<Field, Value>> = { Item: `item ${line.id}`, Qty: line.qty, Price: line.price, Note: `note ${line.id % 7}` };
    return fields.map((field) => line.fixed.get(field) ?? plain[field] ?? [`=${formulas[field]}${line.added.get(field) ?? ""}`, line.qty * line.price + r / 7]);
  });
  const total = fields.map((field): Cell => (field === "Item" ? "Total" : field === "Qty" || field === "Value" ? [`=SUM(${at(field)}${top}:${at(field)}${last})`, lines.length] : null));
  return book([
    sheet([...Array.from({ length: titles }, (_, n) => [`Title ${n}`]), [...fields], ...body, total], "Main"),
    sheet([["Name", "Rate"], ...Array.from({ length: rates }, (_, n) => [`other ${n}`, n / 100]), ["Standard", 0.19]], ratesName),
    sheet([["What", "Amount"], ["All", [`=Main!${at("Value")}${last + 1}`, 1]], ["Column", [`=SUM(Main!${at("Qty")}:${at("Qty")})`, 1]], ["Rate", [`=VLOOKUP("Standard",${other}!A:B,2,FALSE)`, 0.19]]], "Overview"),
  ]);
}

test("only formulas that were really edited are reported, wherever rows, columns and sheets went", () => {
  let edits = 0;
  for (let seed = 0; seed < 300; seed++) {
    const dice = new Dice(seed);
    const newLine = (id: number): Line => ({ id, qty: 1 + dice.below(9), price: 1 + dice.below(500) / 10, fixed: new Map(), added: new Map() });
    const lines = Array.from({ length: dice.pick([5, 12, 30]) }, (_, n) => newLine(n));
    const old: Model = { lines, fields: ["Item", "Qty", "Price", "Value", "Tax", "Share", "So far"], titles: dice.pick([0, 2]), rates: dice.below(2), ratesName: "Rates" };
    const now = structuredClone(old);
    const { fields } = now;
    let [formulas, overwritten, added, removed] = [0, 0, 0, 0];
    for (const what of [0, 1, 2].map(() => dice.pick(["add", "remove", "sort", "note", "move", "title", "rate", "rename", "edit", "fix", "input"]))) {
      const line = dice.pick(now.lines);
      const field = dice.pick(CALCULATED);
      const isFree = line.id < 100 && !line.fixed.has(field) && !line.added.has(field);
      if (what === "add") now.lines.splice(dice.below(now.lines.length + 1), 0, newLine(100 + added++));
      if (what === "remove" && line.id < 100 && line.fixed.size + line.added.size === 0) {
        now.lines.splice(now.lines.indexOf(line), 1);
        removed++;
      }
      if (what === "sort") now.lines.sort((x, y) => x.price - y.price || x.id - y.id);
      if (what === "note" && !fields.includes("Note")) fields.splice(1 + dice.below(fields.length), 0, "Note");
      if (what === "move") fields.splice(1 + dice.below(fields.length - 1), 0, ...fields.splice(1 + dice.below(fields.length - 1), 1));
      if (what === "title") now.titles++;
      if (what === "rate") now.rates++;
      if (what === "rename") now.ratesName = dice.pick(["VAT", "VAT rates"]);
      if (what === "input") line.qty += 3;
      if (what === "edit" && isFree) {
        line.added.set(field, "+1");
        formulas++;
      }
      if (what === "fix" && isFree) {
        line.fixed.set(field, 12_345.5);
        overwritten++;
      }
    }
    edits += formulas + overwritten;
    const { counts } = compare(build(old), build(now));
    const got = { formulas: counts.formulas, overwritten: counts.overwritten, rowsAdded: counts.rowsAdded, rowsRemoved: counts.rowsRemoved };
    assert.deepEqual(got, { formulas, overwritten, rowsAdded: added + now.titles - old.titles + now.rates - old.rates, rowsRemoved: removed }, `seed ${seed}`);
  }
  assert.ok(edits > 100);
});

// Nonsense

const ODD: Value[] = [null, null, " ", "  x ", "x", "X", 0, -0, 1, 1.5, "1.50", "1,5", "1,234", "1.234", 1234, "007", 7, "7", true, "TRUE", "2026-01-05", "2026-01-05 00:00", "1/5/2026", "5.1.2026", "Jan-26", "12:30", "12:30 PM", "12%", 0.12, "$5", "5 €", "(5)", "-", "#N/A", "1E+05", 1e21, 1e-9, "a\u00a0b", "a b", "é", "e\u0301", "名前", "ID", "Name", "Total", "=A1", "\"", "‮x"];
const FORMATS = ["", "0.00", "0%", "$#,##0.00", '0.0" kg"', "yyyy-mm-dd", "[Red]0;;", "@", ";;;", "0.00E+00", "# ?/?", "[>=1000]0,\"k\";0", "[", '"', "\\"];
const FORMULAS = ["", "", "A1", "SUM(A1:A3)", "SUM(A:A)", "SUM(1:1)", "Sheet1!A1", "'My sheet'!B2:C3", "[1]Other!A1", "T[[#This Row],[Net]]", '"a""b"&A1', "LOG10(B2)", "$A$1", "A1:", "'", '"', "[", "#REF!"];

function nonsense(dice: Dice, name: string, isText: boolean): Sheet {
  const pool = Array.from({ length: dice.pick([2, 5, 40]) }, () => dice.pick(ODD));
  const [height, width] = [dice.pick([0, 1, 2, 3, 6, 12, 30]), dice.pick([1, 2, 3, 5, 8])];
  const rows = Array.from({ length: height }, () =>
    Array.from({ length: width }, (): Cell => {
      const v = dice.pick(pool);
      const formula = isText ? "" : dice.pick(FORMULAS);
      return formula && dice.chance(0.2) ? [`=${formula}`, v] : isText && v !== null ? String(v) : v;
    }),
  );
  const out = sheet(rows, name);
  if (!isText) out.formats = out.rows.map((row) => (dice.chance(0.3) ? row.map(() => dice.pick(FORMATS)) : undefined));
  return out;
}

/** Every row and column has to appear exactly once, and the counts have to fit the list of changes. */
function checkComplete(d: SheetDiff, a: Sheet, b: Sheet, where: string): void {
  const all = (n: number, header: number): number[] => Array.from({ length: n }, (_, i) => i).filter((i) => i !== header);
  assert.deepEqual(d.rows.map((r) => r.a).filter((r) => r >= 0).sort((x, y) => x - y), all(a.rows.length, d.headerA), where);
  assert.deepEqual(d.rows.map((r) => r.b).filter((r) => r >= 0), all(b.rows.length, d.headerB), where);
  const columns = d.columns.map((c) => c.b).filter((c) => c >= 0);
  assert.equal(new Set(columns).size, columns.length, where);
  let cells = 0;
  for (const row of d.rows) {
    assert.ok(rowName(d, row, a, b), where);
    for (const cell of row.cells) {
      const { old, now } = showChange(d, row, cell, a, b);
      assert.notEqual(old, now, `${where}: a change has to be visible`);
      if (["value", "formula", "overwritten"].includes(cell.kind)) cells++;
    }
  }
  assert.equal(d.counts.cells, cells, where);
  for (const p of d.patterns) assert.ok(p.rows >= 3 && p.rows <= p.of && p.of <= cells && p.text.trim() !== "", where);
}

test("random nonsense is compared completely, and nothing differs from itself", () => {
  for (let seed = 0; seed < 2500; seed++) {
    const dice = new Dice(seed);
    const [typeA, typeB] = [dice.pick<Workbook["type"]>(["xlsx", "ods", "csv"]), dice.pick<Workbook["type"]>(["xlsx", "xls", "csv"])];
    const a = book(nonsense(dice, "Sheet1", typeA === "csv"), typeA);
    const b = book(nonsense(dice, dice.pick(["Sheet1", "My sheet"]), typeB === "csv"), typeB);
    const options: Options = dice.pick<Options>([{}, {}, { key: ["ID"] }, { key: "content" }, { ignoreColumns: ["Name", "A"] }, { ignoreCase: true, ignoreSpaces: true, tolerance: 0.5 }]);
    const d = compare(a, b, options);
    assert.match(headline(d), /\.$/);
    assert.ok(remarks(d).every((s) => s.endsWith(".")));
    checkComplete(d.sheets[0], a.sheets[0], b.sheets[0], `seed ${seed}`);
    assert.equal(headline(compare(a, structuredClone(a), options)), "No differences.", `seed ${seed}, with itself`);
  }
});
