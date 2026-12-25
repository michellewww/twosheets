import { columnLetters } from "../core/format.ts";
import { simpleName } from "../core/headers.ts";
import { writeHtml, writeXlsx } from "../index.ts";
import type { Options, SheetDiff, WorkbookDiff } from "../index.ts";
import { load, protect, save, shortNames } from "./files.ts";
import { GIT_SETUP, gitDiff } from "./git.ts";
import { toJson } from "./json.ts";
import { HELP, parse, settings, terminalWidth, wantsColor } from "./options.ts";
import type { Values } from "./options.ts";
import { describe, paint } from "./print.ts";
import type { Look } from "./print.ts";
import { explain, Problem } from "./problem.ts";
import { compareSheets } from "./sheet.ts";
import { clean, quoted } from "./text.ts";

/** Filled in by the build. */
declare const VERSION: string | undefined;

/** Returns the exit code: 0 when all is well, or 1 when that was asked for and something differs. */
async function run(args: string[]): Promise<number> {
  if (args[0] === "git-diff") {
    process.stdout.write(await gitDiff(args.slice(1)));
    return 0;
  }
  const { values, positionals } = parse(args);
  const answer = information(values, positionals[0]);
  if (answer) {
    process.stdout.write(answer);
    return 0;
  }
  // On a Mac, /dev/stdin would hide which file is behind it.
  const files = positionals.map((path) => (path === "/dev/stdin" ? "-" : path));
  checkFiles(files);
  const options = settings(values);
  await protect(files, [values.html, values.xlsx].filter((path) => path !== undefined));

  const [oldFile, newFile] = files;
  const [oldName, newName] = shortNames(oldFile, newFile);
  const books = await Promise.all([load(oldFile, oldName), load(newFile, newName)]);
  const { d, a, b } = compareSheets(...books, values.sheet, options);
  checkKey(d, options.key);

  if (values.json) process.stdout.write(toJson(d, a, b));
  else {
    const look: Look = { color: wantsColor(values), width: terminalWidth(), all: Boolean(values.all), git: false };
    process.stdout.write(`${paint(look, "red", clean(a.name))} → ${paint(look, "blueBright", clean(b.name))}\n\n${describe(d, a, b, look)}`);
  }
  if (values.html !== undefined) await report(values.html, writeHtml(d, a, b));
  if (values.xlsx !== undefined) await report(values.xlsx, await writeXlsx(d, a, b));
  return values["exit-code"] && !d.same ? 1 : 0;
}

/** The text for options and commands that need no files. */
function information(values: Values, command: string | undefined): string | undefined {
  if (values.help) return HELP;
  if (values.version) return `${typeof VERSION === "string" ? VERSION : "development"}\n`;
  if (command === "git-setup") return GIT_SETUP;
}

/** Saves a report and says so, but not in the output, which may go to another program. */
async function report(path: string, data: string | Uint8Array): Promise<void> {
  await save(path, data);
  process.stderr.write(`Saved ${clean(path)}\n`);
}

function checkFiles(files: string[]): void {
  if (files.length < 2) throw new Problem("Two files are needed, the old one and the new one: twosheets old.xlsx new.xlsx\nTo see all options, run: twosheets --help");
  if (files.length > 2) throw new Problem(`Two files can be compared, but there are ${files.length}: ${quoted(files)}. Put quotes around names with spaces.`);
  if (files[0] === "-" && files[1] === "-") throw new Problem("Only one of the two files can come from standard input.");
}

/** Without this check, rows would quietly be matched by another column. */
function checkKey(d: WorkbookDiff, key: Options["key"]): void {
  const compared = d.sheets.filter((s) => s.a >= 0 && s.b >= 0);
  if (!Array.isArray(key) || compared.length === 0 || compared.some((s) => !s.auto)) return;
  throw new Problem(`Rows cannot be matched by ${quoted(key)}, because ${whyNot(compared, key)}.`);
}

function whyNot(sheets: SheetDiff[], key: string[]): string {
  const shared = sheets.flatMap((s) => s.columns.filter((c) => c.a >= 0 && c.b >= 0));
  if (shared.length === 0) return "the two files have no columns in common";
  const names = quoted([...new Set(shared.map((c) => c.name))]);
  if (sheets.every((s) => s.headerA < 0 && s.headerB < 0)) return `no row with column names was recognized. Use letters instead: ${names}`;

  const known = new Set(shared.flatMap((c) => [c.name, c.oldName, columnLetters(c.b)].map(simpleName)));
  const missing = key.filter((name) => !known.has(simpleName(name)));
  const why = missing.length > 0 ? `${quoted(missing)} ${missing.length === 1 ? "is" : "are"} not in both files` : "no sheet has all of these columns";
  return `${why}. Both files have ${names}`;
}

/** What the different systems say when nobody reads the output any more. */
const READER_IS_GONE = ["EPIPE", "ECONNRESET", "ENOTCONN", "EOF"];

// Programs like "head" stop reading when they have seen enough. The rest, such as saving a report, goes on.
process.stdout.on("error", ({ code = "" }: NodeJS.ErrnoException) => {
  if (READER_IS_GONE.includes(code)) return;
  process.stderr.write(`The result could not be written (${code}).\n`);
  process.exit(2);
});
process.stderr.on("error", () => {});

try {
  process.exitCode = await run(process.argv.slice(2));
} catch (error) {
  process.exitCode = 2;
  process.stderr.write(explain(error));
}
