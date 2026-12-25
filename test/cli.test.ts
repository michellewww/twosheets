import assert from "node:assert/strict";
import { spawn, spawnSync } from "node:child_process";
import { once } from "node:events";
import { closeSync, copyFileSync, existsSync, linkSync, mkdirSync, mkdtempSync, openSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { after, test } from "node:test";
import { fileURLToPath } from "node:url";
import { toJson } from "../src/cli/json.ts";
import type { JsonColumn, JsonResult } from "../src/cli/json.ts";
import { clean, textWidth } from "../src/cli/text.ts";
import { compare } from "../src/index.ts";
import { makeZip } from "../src/write/zip.ts";
import { csv } from "./helpers.ts";
import type { Cell } from "./helpers.ts";

const TOOL = fileURLToPath(new URL("../src/cli/main.ts", import.meta.url));
// Node 22 and 23 warn that running TypeScript directly is new.
const COMMAND = [process.execPath, "--disable-warning=ExperimentalWarning", TOOL];

const folder = mkdtempSync(join(tmpdir(), "twosheets-"));
after(() => rmSync(folder, { recursive: true, force: true, maxRetries: 5 }));

/** The settings of whoever runs the tests should not change the results. The cache makes the many starts faster. */
const env: NodeJS.ProcessEnv = { ...process.env, HOME: folder, GIT_CONFIG_NOSYSTEM: "1", NODE_COMPILE_CACHE: join(folder, "cache") };
for (const name of Object.keys(env)) if (/^(COLUMNS|NO_COLOR|FORCE_COLOR|TERM|XDG_CONFIG_HOME|GIT_(?!CONFIG_NOSYSTEM).*)$/.test(name)) delete env[name];

interface Run {
  code: number | null;
  out: string;
  err: string;
}

function twosheets(args: string[], settings: NodeJS.ProcessEnv = {}, input = ""): Run {
  const { status, stdout, stderr } = spawnSync(COMMAND[0], [...COMMAND.slice(1), ...args], { cwd: folder, env: { ...env, ...settings }, input, encoding: "utf8" });
  return { code: status, out: stdout, err: stderr };
}

/** What the tool prints for people when all goes well. */
function printed(...args: string[]): string {
  const { code, out, err } = twosheets(args);
  assert.equal(err, "");
  assert.equal(code, 0);
  return out;
}

/** What the tool says when it cannot do what it should. */
function complaint(...args: string[]): string {
  const { code, out, err } = twosheets(args);
  assert.deepEqual({ code, out }, { code: 2, out: "" });
  return err;
}

function file(name: string, data: string | Uint8Array): string {
  writeFileSync(join(folder, name), data);
  return name;
}

const lines = (...text: string[]): string => `${text.join("\n")}\n`;

/** Makes a small Excel file. A sheet whose name starts with "." is hidden, and ["=B2*2", 10] is a formula with its result. */
async function workbook(name: string, sheets: Record<string, Cell[][]>): Promise<string> {
  const names = Object.keys(sheets);
  const cell = (c: Cell): string => {
    if (Array.isArray(c)) return `<c><f>${c[0].slice(1)}</f><v>${c[1]}</v></c>`;
    return typeof c === "string" ? `<c t="inlineStr"><is><t>${c}</t></is></c>` : `<c><v>${c ?? ""}</v></c>`;
  };
  const row = (cells: Cell[]): string => `<row>${cells.map(cell).join("")}</row>`;
  const list = names.map((n, i) => `<sheet name="${n.replace(/^\./, "")}" r:id="s${i}"${n.startsWith(".") ? ' state="hidden"' : ""}/>`);
  const links = names.map((_, i) => `<Relationship Id="s${i}" Type="worksheet" Target="sheet${i}.xml"/>`);
  return file(
    name,
    await makeZip([
      { name: "xl/workbook.xml", text: ["<workbook><sheets>", ...list, "</sheets></workbook>"] },
      { name: "xl/_rels/workbook.xml.rels", text: ["<Relationships>", ...links, "</Relationships>"] },
      ...names.map((n, i) => ({ name: `xl/sheet${i}.xml`, text: ["<worksheet><sheetData>", ...sheets[n].map(row), "</sheetData></worksheet>"] })),
    ]),
  );
}

const MARCH = file(
  "march.csv",
  lines("SKU,Product,Stock,Price", "A1,Oak shelf,5,19.90", "A2,Desk lamp,12,31.20", "A3,Wool rug,10,65.10", "A4,Coat rack,8,99.00", "A5,Mirror,3,45.00", "A6,Side table,7,80.00"),
);
const APRIL = file(
  "april.csv",
  lines("SKU,Product,Stock,Price", "A0,Umbrella stand,4,34.50", "A1,Oak shelf,5,19.90", "A6,Side table,7,80.00", "A2,Desk lamp,12,33.00", "A3,Wool rug,,65.10", "A5,Mirror,3,45.00"),
);

const BUDGET = await workbook("budget.xlsx", {
  Costs: [["Item", "Price", "Count", "Total"], ["Paper", 4, 10, ["=B2*C2", 40]], ["Pens", 2, 30, ["=B3*C3", 60]], ["Ink", 25, 2, ["=B4*C4", 50]]],
  Team: [["Name", "Role"], ["Ana", "Sales"], ["Ben", "Support"]],
  ".Lists": [["Unit"], ["box"], ["piece"]],
  Old: [["Name", "Year"], ["Plan", 2024], ["Goal", 2025]],
});
const REVISED = await workbook("revised.xlsx", {
  Costs: [["Item", "Price", "Count", "Total"], ["Paper", 5, 10, ["=B2*C2", 50]], ["Pens", 2, 30, 70], ["Ink", 25, 2, ["=B4*C4", 50]]],
  People: [["Name", "Role"], ["Ana", "Sales"], ["Ben", "Support"]],
  ".Lists": [["Unit"], ["box"], ["pair"]],
  Goals: [["Month", "Goal"], ["May", 10]],
});

test("lists the changes in the order of the new file", () => {
  assert.equal(
    printed(MARCH, APRIL),
    lines(
      "march.csv → april.csv",
      "",
      "2 cells changed, 1 row added, 1 row removed and 1 row moved.",
      "Rows were matched by “SKU”. Without matching rows and columns first, 24 cells would look changed.",
      "",
      "  + A0  Umbrella stand · 4 · 34.50",
      "  ↕ A6  moved from row 7 to row 4",
      "  ~ A2  Price  31.20 → 33.00",
      "  ~ A3  Stock  10    → (empty)",
      "  - A4  Coat rack · 8 · 99.00",
    ),
  );
});

test("goes through a workbook sheet by sheet", () => {
  assert.equal(
    printed(BUDGET, REVISED),
    lines(
      "budget.xlsx → revised.xlsx",
      "",
      "2 cells changed, 1 row added, 1 row removed, 1 sheet added, 1 sheet removed and 1 sheet renamed.",
      "1 formula was replaced by a fixed value.",
      "1 calculated result changed because of these edits.",
      "",
      "Costs: 2 cells changed.",
      "Rows were matched by “Item”.",
      "  ~ Paper  Price  4      → 5",
      "  ~ Pens   Total  =B3*C3 → 70 (no longer a formula)",
      "",
      "People (was “Team”): No differences.",
      "",
      "Lists (hidden): 1 row added and 1 row removed.",
      "Rows were matched by “Unit”.",
      "  - piece",
      "  + pair",
      "",
      "Goals: This sheet is new. It has 1 row.",
      "  + Columns added: Month, Goal",
      "  + row 2  May · 10",
      "",
      "Old: This sheet was removed. It had 2 rows.",
      "  - Columns removed: Name, Year",
      "  - row 2  Plan · 2024",
      "  - row 3  Goal · 2025",
      "",
      "Use --all to list the calculated results.",
    ),
  );
});

test("--all also lists calculated results and values that are only written differently", () => {
  const results = printed(BUDGET, REVISED, "--all");
  assert.match(results, /^ {2}~ Paper {2}Price {2}4 {6}→ 5\n {11}Total {2}40 {5}→ 50 \(calculated\)$/m);
  assert.doesNotMatch(results, /Use --all/);

  const a = file("written-a.csv", lines("ID,Price", "1,1.50", "2,2.00", "3,7"));
  const b = file("written-b.csv", lines("ID,Price", "1,1.5", "2,2", "3,7"));
  assert.match(printed(a, b), /^Use --all to list the values that are only written differently\.$/m);
  assert.match(printed(a, b, "--all"), /^ {2}~ ID 1 {2}Price {2}1\.50 → 1\.5 \(same value\)$/m);
});

test("says so when nothing differs", () => {
  assert.equal(printed(MARCH, MARCH, "--exit-code"), lines("march.csv → march.csv", "", "No differences.", "Both files hold the same 6 rows, not counting the column names."));
  // The files may still look different.
  assert.equal(printed(BUDGET, BUDGET), lines("budget.xlsx → budget.xlsx", "", "No differences.", "Both files hold the same 9 rows, not counting the column names.", "Only contents are compared, not colors, charts or comments."));
});

test("ends with code 1 only when asked to and when something differs", () => {
  assert.equal(twosheets([MARCH, APRIL]).code, 0);
  assert.equal(twosheets([MARCH, APRIL, "--exit-code"]).code, 1);
  assert.equal(twosheets([MARCH, APRIL, "--exit-code", "--json"]).code, 1);
  assert.equal(twosheets([MARCH, MARCH, "--exit-code", "--json"]).code, 0);
});

test("tells two files with the same name apart", () => {
  mkdirSync(join(folder, "last week"));
  file(join("last week", "march.csv"), lines("SKU,Product", "A1,Oak shelf"));
  assert.match(printed(join("last week", "march.csv"), MARCH), /^last week\/march\.csv → twosheets-\w+\/march\.csv\n/);
});

test("compares a single sheet, also by its old name", async () => {
  assert.equal(
    printed(BUDGET, REVISED, "--sheet", "lists"),
    lines("budget.xlsx → revised.xlsx", "", "1 row added and 1 row removed.", "Rows were matched by “Unit”.", "", "  - piece", "  + pair"),
  );
  assert.equal(printed(BUDGET, REVISED, "--sheet", "Team"), lines("budget.xlsx → revised.xlsx", "", "1 sheet renamed.", "", "People (was “Team”): No differences."));

  // A CSV file has no sheet names, so it is compared with the sheet that was asked for.
  const team = file("export.csv", lines("Name,Role", "Ana,Sales lead", "Ben,Support"));
  assert.match(printed(BUDGET, team, "--sheet", "Team"), /^ {2}~ Ana {2}Role {2}Sales → Sales lead$/m);
});

test("matches rows the way --key says", () => {
  const a = file("key-a.csv", lines('ID,"Last, First",City', "1,Berg Ana,Oslo", "2,Lund Ben,Bergen", "3,Moe Cato,Hamar"));
  const b = file("key-b.csv", lines('ID,"Last, First",City', "7,Berg Ana,Oslo", "8,Lund Ben,Molde", "9,Moe Cato,Hamar"));
  assert.match(printed(a, b, "--key", "Last\\, First"), /Rows were matched by “Last, First”\.[^]*^ {2}~ Lund Ben {2}ID {4}2 {6}→ 8$/m);
  assert.match(printed(a, b, "--key", "city", "--key", "last\\, first"), /Rows were matched by “Last, First” and “City”\./);
  assert.match(printed(a, b, "--key", "content"), /Rows were matched by their whole content\./);
});

test("leaves out what the options say", () => {
  const a = file("rules-a.csv", lines("ID,Name,Size,Seen", "1,Ana,1.00,Monday", "2,Ben,2.00,Monday", "3,Cleo  Dahl,3.00,Monday"));
  const b = file("rules-b.csv", lines("ID,Name,Size,Seen", "1,ANA,1.00,Friday", "2,Ben,2.004,Friday", "3,Cleo Dahl,3.00,Friday"));
  const headline = (...options: string[]): string => printed(a, b, "--key", "ID", ...options).split("\n")[2];
  assert.equal(headline(), "6 cells changed.");
  assert.equal(headline("--ignore", "Seen"), "3 cells changed.");
  assert.equal(headline("--ignore", "Seen", "--ignore-case"), "2 cells changed.");
  assert.equal(headline("--ignore", "Seen", "--ignore-case", "--ignore-spaces"), "1 cell changed.");
  assert.equal(headline("--ignore", "Seen", "--ignore-case", "--ignore-spaces", "--tolerance", "0.01"), "No differences.");

  assert.match(printed(a, b, "--ignore", "Name,Size", "--ignore", "Seen"), /^Not compared: “Name”, “Size” and “Seen”\.$/m);
  assert.match(printed(a, b, "--ignore", "Saw"), /^There is no column named “Saw”\.$/m);
});

test("--json prints the complete result and nothing else", async () => {
  const a = await workbook("json-a.xlsx", { Shop: [["ID", "Price", "Half"], ["x1", 4, ["=B2/2", 2]], ["x2", 6, ["=B3/2", 3]], ["x3", 8, ["=B4/2", 4]]] });
  const b = await workbook("json-b.xlsx", { Shop: [["ID", "Price", "Half"], ["x0", 2, ["=B2/2", 1]], ["x1", 4, ["=B3/2", 2]], ["x3", 9, ["=B4/2", 4.5]]] });
  const { code, out, err } = twosheets([a, b, "--json", "--color"]);
  assert.deepEqual({ code, err }, { code: 0, err: "" });

  const none = { formulas: 0, overwritten: 0, written: 0, rowsMoved: 0, columnsAdded: 0, columnsRemoved: 0, columnsRenamed: 0, columnsMoved: 0 };
  const counts = { ...none, cells: 1, results: 1, rowsAdded: 1, rowsRemoved: 1, rowsChanged: 1, rowsSame: 1 };
  const column = (name: string, letter: string): JsonColumn => ({ kind: "same", name, oldName: name, letter, oldLetter: letter, moved: false, ignored: null });
  const headline = "1 cell changed, 1 row added and 1 row removed.";
  const expected: JsonResult = {
    format: 1,
    old: { name: a, type: "xlsx" },
    new: { name: b, type: "xlsx" },
    same: false,
    headline,
    remarks: ["1 calculated result changed because of these edits."],
    counts: { ...counts, sheetsAdded: 0, sheetsRemoved: 0, sheetsRenamed: 0 },
    byPosition: 8,
    sheets: [
      {
        kind: "changed",
        name: "Shop",
        oldName: "Shop",
        hidden: false,
        headline,
        counts,
        byPosition: 8,
        matchedBy: ["ID"],
        automatic: true,
        reordered: false,
        patterns: [],
        columns: [column("ID", "A"), column("Price", "B"), column("Half", "C")],
        rows: [
          {
            kind: "added",
            name: "x0",
            row: 2,
            oldRow: null,
            moved: false,
            cells: [
              { kind: "added", column: "ID", cell: "A2", oldCell: null, old: null, new: "x0" },
              { kind: "added", column: "Price", cell: "B2", oldCell: null, old: null, new: 2 },
              { kind: "added", column: "Half", cell: "C2", oldCell: null, old: null, new: 1, newFormula: "=B2/2" },
            ],
          },
          {
            kind: "removed",
            name: "x2",
            row: null,
            oldRow: 3,
            moved: false,
            cells: [
              { kind: "removed", column: "ID", cell: null, oldCell: "A3", old: "x2", new: null },
              { kind: "removed", column: "Price", cell: null, oldCell: "B3", old: 6, new: null },
              { kind: "removed", column: "Half", cell: null, oldCell: "C3", old: 3, new: null, oldFormula: "=B3/2" },
            ],
          },
          {
            kind: "changed",
            name: "x3",
            row: 4,
            oldRow: 4,
            moved: false,
            cells: [
              { kind: "value", column: "Price", cell: "B4", oldCell: "B4", old: 8, new: 9 },
              { kind: "result", column: "Half", cell: "C4", oldCell: "C4", old: 4, new: 4.5, oldFormula: "=B4/2", newFormula: "=B4/2" },
            ],
          },
        ],
      },
    ],
  };
  assert.deepEqual(JSON.parse(out), expected);
});

test("--json says so when there are too many changes for one text", ({ mock }) => {
  const a = csv("ID,Name\n1,Ana\n2,Ben");
  const d = compare(a, a);
  // This is what happens after about three million changes, which would take too long here.
  mock.method(JSON, "stringify", () => {
    throw new RangeError("Invalid string length");
  });
  assert.throws(() => toJson(d, a, a), /^Error: There are too many changes to print all of them as JSON\./);
});

const NUMBERS = Array.from({ length: 300 }, (_, i) => i + 1);
const LONG = file("long-a.csv", lines("ID,Name,Price,Note", ...NUMBERS.map((n) => `K${n},Item ${n},${n * 10},old`)));
/** Every price is twice as high, and there is a new note in every second row. */
const LONGER = file("long-b.csv", lines("ID,Name,Price,Note", ...NUMBERS.map((n) => `K${n},Item ${n},${n * 20},${n % 2 ? "old" : `new ${n}`}`)));

test("stops after a sensible number of changes and says how to see the others", () => {
  const short = printed(LONG, LONGER);
  assert.match(short, /^Price: up 100% in all 300 changed cells \(not listed below\)$/m);
  assert.equal(short.match(/^ {2}~ K\d+ {2,}Note /gm)?.length, 100);
  assert.match(short, /^ {2}… 50 more changes\n\nUse --all to list every change\.\n$/m);

  const complete = printed(LONG, LONGER, "--all");
  assert.equal(complete.match(/ → /g)?.length, 451);
  assert.doesNotMatch(complete, /not listed|more change|--all/);

  const narrow = file("narrow.csv", lines("ID,Name", "1,Ana", "2,Ben"));
  const wide = file("wide.csv", lines(["ID,Name", ...NUMBERS.map((n) => `Week ${n}`)].join(","), `1,Ana${",5".repeat(300)}`, `2,Ben${",6".repeat(300)}`));
  assert.match(printed(narrow, wide), /^ {2}\+ Columns added: Week 1, .*, Week 20 and 280 more\n\nUse --all to list every change\.$/m);
  assert.match(printed(narrow, wide, "--all"), /, Week 300\n$/);
});

test("fits into the terminal and keeps the difference in view", () => {
  const start = "The same long beginning of a description that goes on and on until it";
  const a = file("wide-a.csv", lines("ID,Text,More", `1,${start} ends here,x`, "2,b,y", "3,大きい花瓶と小さい花瓶と皿,z"));
  const b = file("wide-b.csv", lines("ID,Text,More", `1,${start} stops there,x`, "2,b,y", `3,大きい花瓶と小さい花瓶と鉢,z`, `4,${start} is new,z`));
  const { out } = twosheets([a, b, "--key", "ID"], { COLUMNS: "60" });
  const changes = out.split("\n").filter((line) => /^ {2}[+~]/.test(line));
  assert.equal(changes.length, 3);
  for (const line of changes) assert.ok(textWidth(line) <= 60, line);
  assert.match(changes[0], /…[^→]*ends[^→]* → …[^→]*stops/);
  assert.match(changes[2], /^ {2}\+ ID 4 {2}The same long beginning .*…$/);

  // Without a terminal there is nothing to fit into.
  assert.ok(printed(a, b, "--key", "ID").includes(`${start} ends here → ${start} stops there\n`));
});

test("uses colors only where they are welcome", () => {
  const isColored = (args: string[], settings: NodeJS.ProcessEnv): boolean => twosheets([MARCH, APRIL, ...args], settings).out.includes("\x1b[");
  assert.equal(isColored([], {}), false);
  assert.equal(isColored(["--color"], {}), true);
  assert.equal(isColored(["--color"], { NO_COLOR: "1" }), true);
  assert.equal(isColored(["--no-color"], { FORCE_COLOR: "1" }), false);
  assert.equal(isColored([], { FORCE_COLOR: "1" }), true);
  assert.equal(isColored([], { FORCE_COLOR: "0" }), false);
  // Git says so when its output goes to a pager on the screen.
  assert.equal(isColored([], { GIT_PAGER_IN_USE: "true", TERM: "xterm" }), true);
  assert.equal(isColored([], { GIT_PAGER_IN_USE: "true", TERM: "xterm", NO_COLOR: "1" }), false);
  assert.equal(isColored([], { GIT_PAGER_IN_USE: "true", TERM: "dumb" }), false);

  const { out } = twosheets([MARCH, APRIL, "--color"]);
  const plain = out.replace(/\x1b\[\d+m/g, "");
  assert.equal(plain, printed(MARCH, APRIL));
  assert.ok(out.includes("\x1b[31m31.20\x1b[39m") && out.includes("\x1b[94m33.00\x1b[39m") && out.includes("\x1b[35m↕\x1b[39m"));
});

test("never passes control characters on to the terminal", async () => {
  const evil = "\x1b]0;title\x07\x1b[2J\x9b31m\u202e\u2028\tend";
  // A file that hardly holds anything else would not be read as text at all.
  const plain = `"4","${"plain text ".repeat(50)}"\n`;
  const a = file("evil-a.csv", `"ID","Na${evil}"\n"1","one"\n"2","two"\n"3${evil}","three"\n${plain}`);
  const b = file("evil-b.csv", `"ID","Na${evil}"\n"1","one"\n"2","two\r\n${evil}"\n"3${evil}","four"\n${plain}`);
  const raw = /[\x00-\x09\x0b-\x1f\x7f-\x9f\u2028-\u202e]/;
  const { out } = twosheets([a, b, "--key", "ID"]);
  assert.doesNotMatch(out, raw);
  assert.match(out, /two {3}→ two↵‹U\+001B›\]0;title‹U\+0007›‹U\+001B›\[2J‹U\+009B›31m‹U\+202E›‹U\+2028›⇥end/);
  assert.equal(clean("\x00\x7f"), "‹U+0000›‹U+007F›");

  const json = twosheets([a, b, "--key", "ID", "--json"]).out;
  assert.doesNotMatch(json, raw);
  assert.equal((JSON.parse(json) as JsonResult).sheets[0].rows[0].cells[0].new, `two\n${evil}`);

  for (const args of [[`no${evil}.csv`, b], [a, b, "--key", "\x1b[31m"], [a, b, "--\x1b[31m"], [a, b, "--tolerance", "\x1b[31m"]]) {
    assert.doesNotMatch(complaint(...args), raw);
  }

  // The names of sheets appear in sentences too.
  const sorted = (name: string, rows: Cell[][]): Promise<string> => workbook(name, { "&#27;[31mPrices": [["Code", "Price"], ...rows], Other: [["Unit"], ["box"]] });
  const prices = NUMBERS.slice(0, 12).map((n): Cell[] => [`K${n}`, n]);
  const text = printed(await sorted("evil-a.xlsx", prices), await sorted("evil-b.xlsx", [["K12", 99], ...prices.slice(0, 11).reverse()]));
  assert.doesNotMatch(text, raw);
  assert.match(text, /^The rows in “‹U\+001B›\[31mPrices” are also in a different order\.$/m);
});

test("reads one of the two files from standard input", () => {
  const { code, out } = twosheets(["-", APRIL], {}, readFileSync(join(folder, MARCH), "utf8"));
  assert.equal(code, 0);
  assert.equal(out, printed(MARCH, APRIL).replace("march.csv", "standard input"));
});

test("ends quietly when nobody reads on, and still saves the reports", async () => {
  const many = (last: string): string => lines("ID,Text", ...Array.from({ length: 9000 }, (_, i) => `${i},${"text ".repeat(20)}${last}`));
  const files = [file("many-a.csv", many("a")), file("many-b.csv", many("b"))];
  const child = spawn(COMMAND[0], [...COMMAND.slice(1), ...files, "--all", "--exit-code", "--html", "many.html", "--xlsx", "many.xlsx"], { cwd: folder, env });
  // The same as: twosheets … 2>&1 | head
  child.stdout.once("data", () => {
    child.stdout.destroy();
    child.stderr.destroy();
  });
  const [code] = await once(child, "close");
  assert.equal(code, 1);
  assert.match(readFileSync(join(folder, "many.html"), "utf8"), /<\/html>\s*$/);
  assert.match(printed("many.xlsx", "many.xlsx"), /^No differences\.$/m);

  const quiet = spawn(COMMAND[0], [...COMMAND.slice(1), ...files, "--json"], { cwd: folder, env });
  quiet.stdout.once("data", () => quiet.stdout.destroy());
  const [[err]] = await Promise.all([quiet.stderr.toArray(), once(quiet, "close")]);
  assert.equal(err, undefined);
  assert.equal(quiet.exitCode, 0);
});

test("saves a web page and an Excel file, also over an older report", () => {
  file("report.html", "old report");
  const { code, out, err } = twosheets([MARCH, APRIL, "--html", "report.html", "--xlsx", "report.xlsx"]);
  assert.deepEqual({ code, err }, { code: 0, err: "Saved report.html\nSaved report.xlsx\n" });
  assert.equal(out, printed(MARCH, APRIL));
  assert.match(readFileSync(join(folder, "report.html"), "utf8"), /^<!doctype html>[^]*Umbrella stand/i);
  assert.match(printed("report.xlsx", "report.xlsx"), /^No differences\.$/m);
});

test("never overwrites one of the two files", () => {
  const before = readFileSync(join(folder, MARCH), "utf8");
  linkSync(join(folder, MARCH), join(folder, "link.csv"));
  for (const target of [MARCH, `./${MARCH}`, join(folder, MARCH), "link.csv"]) {
    assert.equal(complaint(MARCH, APRIL, "--html", target), `“${target}” is one of the two files to compare, so it was not overwritten. Choose another name for the report.\n`);
  }
  // The same as: twosheets - april.csv --html march.csv < march.csv
  for (const name of ["-", "/dev/stdin"]) {
    const input = openSync(join(folder, MARCH), "r");
    const { status, stderr } = spawnSync(COMMAND[0], [...COMMAND.slice(1), name, APRIL, "--html", MARCH], { cwd: folder, env, stdio: [input, "pipe", "pipe"], encoding: "utf8" });
    closeSync(input);
    assert.equal(status, 2);
    assert.match(stderr, /^“march\.csv” is one of the two files to compare, so it was not overwritten\./);
  }
  assert.equal(readFileSync(join(folder, MARCH), "utf8"), before);
});

test("says what went wrong in plain words and ends with code 2", () => {
  mkdirSync(join(folder, "some folder"));
  const cases: [args: string[], message: string][] = [
    [[], "Two files are needed, the old one and the new one: twosheets old.xlsx new.xlsx\nTo see all options, run: twosheets --help"],
    [[MARCH], "Two files are needed, the old one and the new one: twosheets old.xlsx new.xlsx\nTo see all options, run: twosheets --help"],
    [[MARCH, "my", "file.csv"], "Two files can be compared, but there are 3: “march.csv”, “my” and “file.csv”. Put quotes around names with spaces."],
    [["-", "-"], "Only one of the two files can come from standard input."],
    [["mars.csv", APRIL], "“mars.csv” was not found. Check the name and the folder."],
    [[MARCH, "some folder"], "“some folder” is a folder. Choose a file inside it."],
    [[MARCH, APRIL, "--ignroe", "Stock"], "There is no option --ignroe. To see all options, run: twosheets --help"],
    [[MARCH, APRIL, "--key"], "The option --key needs a value. To see all options, run: twosheets --help"],
    [[MARCH, APRIL, "--html", ""], "The option --html needs a value. To see all options, run: twosheets --help"],
    [[MARCH, APRIL, "--html", "-"], "A report needs a file name. It cannot be printed, so “-” does not work here."],
    [[MARCH, APRIL, "--html", "report", "--xlsx", "./report"], "Two reports cannot have the same name, “./report”. Choose another name for one of them."],
    [[MARCH, APRIL, "--all=yes"], "The option --all does not take a value. To see all options, run: twosheets --help"],
    [[MARCH, APRIL, "--tolerance", "a lot"], "--tolerance needs a number such as 0.01, not “a lot”."],
    [[MARCH, APRIL, "--sheet", "Costs"], "CSV files have no sheets to choose from. Leave out --sheet."],
    [[BUDGET, REVISED, "--sheet", "Cost"], "There is no sheet named “Cost”. Choose one of these: “Costs”, “Team”, “Lists”, “Old”, “People” and “Goals”."],
    [
      [MARCH, APRIL, "--key", "SKU,Colour"],
      "Rows cannot be matched by “SKU” and “Colour”, because “Colour” is not in both files. Both files have “SKU”, “Product”, “Stock” and “Price”.",
    ],
    [
      [file("weeks.csv", lines("Item,1,2", "Tea,5,6", "Milk,7,8")), "weeks.csv", "--key", "Week"],
      "Rows cannot be matched by “Week”, because no row with column names was recognized. Use letters instead: “A”, “B” and “C”.",
    ],
    [
      [file("cities.csv", lines("City,People", "Rome,3", "Oslo,1")), file("years.csv", lines("Year,Total", "2024,300", "2025,310")), "--key", "City"],
      "Rows cannot be matched by “City”, because the two files have no columns in common.",
    ],
  ];
  for (const [args, message] of cases) assert.equal(complaint(...args), `${message}\n`);
  assert.equal(twosheets([MARCH, APRIL, "--xlsx", "nowhere/report.xlsx"]).err, "“nowhere/report.xlsx” cannot be saved, because this folder does not exist.\n");
});

test("names the file that cannot be read", () => {
  file("letter.pdf", "%PDF-1.7 and so on");
  assert.match(complaint(MARCH, "letter.pdf"), /^“letter\.pdf” could not be read\. This is a PDF\./);
  file("broken.xlsx", readFileSync(join(folder, BUDGET)).subarray(0, 700));
  assert.match(complaint("broken.xlsx", BUDGET), /^“broken\.xlsx” could not be read\. The file is damaged or incomplete\./);
});

test("--help and --version answer without any files", () => {
  assert.match(printed("--help"), /^Twosheets compares two spreadsheets[^]*Usage\n {2}twosheets <old file> <new file> \[options\]/);
  assert.equal(printed(MARCH, "-h"), printed("--help"));
  assert.match(printed("--version"), /^\S+\n$/);
});

test("git-diff shows what git hands over", () => {
  const changes = printed(MARCH, APRIL).split("\n").slice(2).join("\n");
  const march = [MARCH, "1111111", "100644"];
  const april = [APRIL, "2222222", "100644"];
  const nothing = ["/dev/null", ".", "."];
  assert.equal(printed("git-diff", "price lists/it's.csv", ...march, ...april), `diff price lists/it's.csv\n${changes}\n`);
  assert.equal(printed("git-diff", "a.csv", ...march, ...april, "b.csv", "similarity index 90%\n"), `diff a.csv → b.csv\n${changes}\n`);
  assert.match(printed("git-diff", "a.csv", ...nothing, ...april), /^diff a\.csv \(new file\)\nThis sheet is new\. It has 6 rows\.\n[^]* {2}\+ row 2 {2}A0 · Umbrella stand · 4 · 34\.50\n/);
  assert.match(printed("git-diff", "a.csv", ...march, ...nothing), /^diff a\.csv \(deleted file\)\nThis sheet was removed\. It had 6 rows\.\n[^]* {2}- row 5 {2}A4 · Coat rack · 8 · 99\.00\n/);
  assert.match(printed("git-diff", "a.csv", MARCH, "1111111", "100644", MARCH, "1111111", "100755"), /^diff a\.csv\nThe file mode changed from 100644 to 100755\.\nNo differences\.\n/);

  const options = printed("git-diff", "--ignore", "Stock", "--color", "a.csv", ...march, ...april);
  assert.match(options, /^Not compared: “Stock”\.$/m);
  assert.ok(options.startsWith("\x1b[1mdiff a.csv\x1b[22m\n"));
});

test("git-diff never makes git stop", () => {
  const files = [MARCH, "1111111", "100644", APRIL, "2222222", "100644"];
  file("damaged", "PK\x03\x04 and nothing else");
  assert.match(printed("git-diff", "a.xlsx", "damaged", ...files.slice(1)), /^diff a\.xlsx\nThe old version of “a\.xlsx” could not be read\. The file is damaged or incomplete\./);
  assert.match(printed("git-diff", "--ignroe", "Stock", "a.csv", ...files), /^diff a\.csv\nThere is no option --ignroe\./);
  assert.match(printed("git-diff", "--ignore", "Last", "seen", "a.csv", ...files), /^diff a\.csv\nThe git setting diff\.twosheets\.command has a part that is not an option: “seen”\./);
  assert.match(printed("git-diff", "--sheet", "Costs", "a.csv", ...files), /^diff a\.csv\nThe option --sheet does not work together with git\./);

  // Git only passes on the path when a file has a merge conflict.
  const { code, out } = twosheets(["git-diff", "a.csv"], { GIT_DIFF_PATH_COUNTER: "1" });
  assert.deepEqual({ code, out }, { code: 0, out: lines("diff a.csv", "This file has a merge conflict that is not solved yet.", "") });
});

test("git-diff tells people who start it by hand what to do", () => {
  for (const args of [[], ["--help"], [MARCH, APRIL]]) {
    assert.match(complaint("git-diff", ...args), /^Git runs this command by itself\. To set it up, run: twosheets git-setup\n/);
  }
});

test("git-setup prints the settings and changes nothing", () => {
  const text = printed("git-setup");
  for (const type of ["xlsx", "xlsm", "xls", "ods", "csv", "tsv"]) assert.ok(text.includes(`\n*.${type} diff=twosheets\n`), type);
  assert.ok(text.includes('\ngit config --global diff.twosheets.command "~/.twosheets/node_modules/.bin/twosheets git-diff"\n'));
  for (const name of [".gitattributes", ".gitconfig", ".config"]) assert.equal(existsSync(join(folder, name)), false);
});

const hasGit = spawnSync("git", ["--version"]).status === 0;

test("works in a real repository", { skip: hasGit ? false : "git is not installed" }, () => {
  const repository = join(folder, "repository");
  mkdirSync(repository);
  const save = (name: string, from: string): void => copyFileSync(join(folder, from), join(repository, name));
  const git = (...args: string[]): string => {
    const { status, stdout, stderr } = spawnSync("git", ["-c", "user.name=Test", "-c", "user.email=test@example.com", ...args], { cwd: repository, env, encoding: "utf8" });
    assert.equal(status, 0, stderr);
    return stdout;
  };
  const attributes = printed("git-setup").split("\n").filter((line) => line.endsWith(" diff=twosheets"));
  const settings = file("attributes", lines(...attributes));
  git("init", "--quiet");
  git("config", "diff.twosheets.command", `${COMMAND.map((part) => `"${part}"`).join(" ")} git-diff`);

  save(".gitattributes", settings);
  save("it's $HOME prices.csv", MARCH);
  save("budget.xlsx", BUDGET);
  save("gone.csv", MARCH);
  git("add", "--all");
  git("commit", "--quiet", "--message", "First");
  save("it's $HOME prices.csv", APRIL);
  save("budget.xlsx", REVISED);
  save("new.tsv", MARCH);
  rmSync(join(repository, "gone.csv"));
  git("add", "--all");

  const shown = git("diff", "--cached");
  assert.deepEqual(shown.match(/^diff .*$/gm), ["diff budget.xlsx", "diff it's $HOME prices.csv", "diff gone.csv → new.tsv"]);
  assert.match(shown, /^ {2}~ Pens {3}Total {2}=B3\*C3 → 70 \(no longer a formula\)$/m);
  assert.match(shown, /^ {2}~ A2 {2}Price {2}31\.20 → 33\.00$/m);
  assert.match(git("diff", "--cached", "--no-renames", "--", "gone.csv"), /^diff gone\.csv \(deleted file\)$/m);
  assert.match(git("diff", "--cached", "--stat"), /^ budget\.xlsx +\| +Bin /m);

  git("commit", "--quiet", "--message", "Second");
  assert.equal(git("show", "--ext-diff", "--format="), shown);
});
