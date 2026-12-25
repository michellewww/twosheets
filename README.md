# Twosheets

**See what really changed between two spreadsheets.**

[**Open Twosheets in your browser**](https://michellewww.github.io/twosheets/) – nothing to install, no account, and your files never leave your computer. The page is a single file that also works without internet.

In a terminal with [Node.js](https://nodejs.org) 22 or newer: `npx github:michellewww/twosheets old.xlsx new.xlsx`

Someone sends you a new version of a spreadsheet. One row was inserted near the top, and now a comparison cell by cell marks everything below it as changed. Twosheets first finds the same row in both files, even when it moved, and then shows you only what is really different.

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="docs/compare-dark.png">
  <img src="docs/compare-light.png" alt="The same two price lists compared in two ways. Cell by cell, 118 cells differ. Twosheets shows 12 changed cells, 1 added row, 1 removed row and 1 moved row.">
</picture>

The picture shows a part of two price lists. Both files are in [examples](examples).

## What you get

- **Rows stay matched when they move.** Twosheets finds out by itself which column identifies a row, such as an order number or an email address. If there is none, it goes by the whole row. You can also choose the columns yourself.
- **Formulas are understood.** A formula that only slid down one row is not a change. You see which results changed on their own, and where someone typed a fixed number over a formula.
- **Repeated changes are explained.** “Cost: up 5% in all 6 changed cells” says more than six yellow cells.
- **Typical accidents have a name.** Excel can change a CSV file just by opening and saving it. Twosheets tells you when postcodes lost their leading zeros, long numbers lost their last digits, codes like `MARCH1` turned into dates, or accents broke.
- **Many kinds of files, in any combination.** Excel (`.xlsx`, `.xlsm`, old `.xls`), LibreOffice (`.ods`, `.fods`), CSV and TSV, or cells pasted from Google Sheets. Exports that are only called `.xls` but hold a web page or plain text work too. An Excel file and its CSV export count as the same if they hold the same values.
- **Results you can pass on.** Save an Excel report, or a single web page that opens everywhere.
- **Large files are fine.** Two files with 50,000 rows each take about a second.

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="docs/demo-dark.gif">
  <img src="docs/demo-light.gif" alt="Two files are dropped on the page. The result says 12 cells changed, 1 row added, 1 row removed and 1 row moved. A click on one of these parts shows only those rows.">
</picture>

## In the terminal

You need [Node.js](https://nodejs.org) 22 or newer. The two files here are in [examples](examples).

```bash
npx github:michellewww/twosheets prices-march.xlsx prices-april.xlsx
```

```text
prices-march.xlsx → prices-april.xlsx

12 cells changed, 1 row added, 1 row removed and 1 row moved.
1 formula was replaced by a fixed value.
6 calculated results changed because of these edits.
Without matching rows and columns first, 118 cells would look changed.

Prices: 11 cells changed, 1 row added, 1 row removed and 1 row moved.
Rows were matched by “SKU”.
Cost: up 5% in all 6 changed cells
  ~ KT-101  Cost    4.20           → 4.41
            Price   9.50           → 9.90
  ~ KT-102  Cost    4.20           → 4.41
            Price   9.50           → 9.90
  + KT-125  Egg cups, set of 4 · Atelier Blanc · 60 · 9.40 · 21.00 · 55.2%
  ~ KT-150  Cost    7.60           → 7.98
  ~ LV-201  Cost    31.00          → 32.55
            Price   69.00          → 72.00
  ↕ BT-316  moved from row 21 to row 13
  ~ LV-207  Margin  =(F12-E12)/F12 → 60.0% (no longer a formula)
  - LV-210  Beeswax candles, 6 · Holm & Sons · 120 · 5.20 · 12.50 · 58.4%
  ~ LV-222  Stock   33             → 12
  ~ LV-230  Cost    24.50          → 25.73
  ~ GD-405  Cost    15.50          → 16.28

Suppliers: 1 cell changed.
Rows were matched by “Supplier”.
  ~ Casa Verde  Lead time (days)  14 → 21

Use --all to list the calculated results.
```

`--html report.html` and `--xlsx report.xlsx` save the result as a report. `--help` lists all options.

For scripts, `--json` prints everything with cell addresses, old and new values and formulas. The fields are described in [src/cli/json.ts](src/cli/json.ts). With `--exit-code`, the command ends with 1 when something differs. When something goes wrong, it always ends with 2.

### Readable `git diff` for spreadsheets

Git can show changed cells instead of “Binary files differ”, and it works for CSV files too. This prints the two short steps to set it up:

```bash
npx github:michellewww/twosheets git-setup
```

After that, `git diff` prints a spreadsheet the way you see it above.

### In your own code

```bash
npm install github:michellewww/twosheets
```

```js
import { readFile } from "node:fs/promises";
import { compare, headline, read } from "twosheets";

const before = await read(await readFile("prices-march.xlsx"), "prices-march.xlsx");
const after = await read(await readFile("prices-april.xlsx"), "prices-april.xlsx");

console.log(headline(compare(before, after)));
// 12 cells changed, 1 row added, 1 row removed and 1 row moved.
```

The library has no dependencies and also runs in browsers.

## How rows are matched

1. Columns are lined up first, by name and by content. That way a renamed or moved column does not disturb the rest.
2. Columns that could identify a row are tried, alone or, if no single one will do, in pairs. If too many differences are left, whole rows are compared as well. The result tells you which way was used, and you can choose another one.
3. Rows without a partner are compared by content, so a row whose ID was corrected is still one row with one change.
4. What remains was added or removed. A row counts as moved when it changed places with its neighbours, not when something was inserted above it.

A wrong match would hide a change, so the tests build thousands of random tables, edit them in known ways, and check that every single edit is found.

## What it does not do

- It compares contents, not looks. Colors, column widths, charts, comments and macros are left out.
- It cannot open files that are protected with a password. Binary Excel files (`.xlsb`) and Apple Numbers files have to be saved as `.xlsx` first.
- It shows differences and does not merge files.
- Old `.xls` files are compared by their results, without the text of the formulas.

## Other tools

All of these are good at something, and one of them may suit you better.

| Tool | Reads | Rows that moved down or elsewhere | Runs on |
| --- | --- | --- | --- |
| **Twosheets** | Excel, LibreOffice, CSV, pasted cells | Finds both | Any current browser, terminal with Node.js |
| [daff](https://github.com/paulfitz/daff) | CSV, SQLite, JSON | Finds both | Terminal, web pages and many programming languages. Can also merge and patch. |
| [ExcelMerge](https://github.com/skanmera/ExcelMerge) | Excel, CSV | Finds inserted rows, shows moved ones as removed and added | Windows |
| [Diff Excel](https://github.com/zbuzhi/diff-excel) | Excel (`.xlsx`) | Compares by cell position | Windows, macOS |
| [ExcelCompare](https://github.com/na-ka-na/ExcelCompare) | Excel, LibreOffice | Compares by cell position | Terminal, needs Java |
| [Spreadsheet Compare](https://support.microsoft.com/en-us/office/overview-of-spreadsheet-compare-13fafa61-62aa-451b-8674-242ce5f2c986) | Excel | Not documented | Windows, with some business editions of Office. Also compares formats and macros. |

Checked in December 2026. If something here is wrong or out of date, please open an issue.

## Contributing

The most helpful thing you can send is a pair of small tables that Twosheets compares wrong. See [CONTRIBUTING.md](CONTRIBUTING.md).

## License

[MIT](LICENSE)
