import { parseArgs } from "node:util";
import type { Options } from "../core/types.ts";
import { Problem } from "./problem.ts";
import { clean } from "./text.ts";

export const HELP = `Twosheets compares two spreadsheets and shows what really changed.
Rows are matched even when they moved.
It reads .xlsx, .xlsm, .xls, .ods, .fods, .csv and .tsv files.

Usage
  twosheets <old file> <new file> [options]

Examples
  twosheets prices-march.xlsx prices-april.xlsx
  twosheets old.csv new.csv --key "Order ID" --ignore "Last login"
  twosheets old.xlsx new.xlsx --html changes.html

What to compare
  --key <column,...>     Match rows by these columns
  --key content          Match rows by everything they hold
  --ignore <column,...>  Leave out these columns
  --sheet <name>         Compare only this sheet
  --ignore-case          Ignore capital and small letters
  --ignore-spaces        Ignore extra spaces inside and around texts
  --tolerance <number>   Ignore number changes up to this size, such as 0.01

What to show
  --all                  List every change, and calculated results too
  --html <file>          Also save the changes as a web page
  --xlsx <file>          Also save the changes as an Excel file
  --json                 Print the complete result as JSON instead
  --exit-code            End with code 1 when something differs, 0 when not
  --color, --no-color    Turn colors on or off

  -h, --help             Show this help
  -v, --version          Show the version

A comma that belongs to a column name needs a backslash: --key "Last\\, First"
The file name - stands for standard input.
Long lines are cut to fit the terminal, but not in a file or a pipe.
When something goes wrong, Twosheets ends with code 2.
For readable changes in "git diff", run: twosheets git-setup
`;

const OPTIONS = {
  key: { type: "string", multiple: true },
  ignore: { type: "string", multiple: true },
  sheet: { type: "string" },
  "ignore-case": { type: "boolean" },
  "ignore-spaces": { type: "boolean" },
  tolerance: { type: "string" },
  all: { type: "boolean" },
  html: { type: "string" },
  xlsx: { type: "string" },
  json: { type: "boolean" },
  "exit-code": { type: "boolean" },
  color: { type: "boolean" },
  "no-color": { type: "boolean" },
  help: { type: "boolean", short: "h" },
  version: { type: "boolean", short: "v" },
} as const;

export type Values = ReturnType<typeof parse>["values"];

const HINT = "To see all options, run: twosheets --help";

export function parse(args: string[]) {
  let parsed;
  try {
    parsed = parseArgs({ args, options: OPTIONS, allowPositionals: true });
  } catch (error) {
    throw new Problem(`${explain(error as NodeJS.ErrnoException)} ${HINT}`);
  }
  const [empty] = Object.entries(parsed.values).find(([, value]) => [value].flat().includes("")) ?? [];
  if (empty) throw new Problem(`The option --${empty} needs a value. ${HINT}`);
  return parsed;
}

/** Says in plain words what parseArgs did not like. */
function explain(error: NodeJS.ErrnoException): string {
  const option = clean(/--?[^\s'=]+/.exec(error.message)?.[0] ?? "");
  if (error.code === "ERR_PARSE_ARGS_UNKNOWN_OPTION") return `There is no option ${option}.`;
  if (error.message.includes("does not take an argument")) return `The option ${option} does not take a value.`;
  return `The option ${option} needs a value.`;
}

/** Splits "First name,Last name". A comma inside a name is written as "\,". */
function columnNames(lists: string[] = []): string[] {
  return lists
    .flatMap((text) => text.split(/(?<!\\),/))
    .map((name) => name.replaceAll("\\,", ",").trim())
    .filter(Boolean);
}

function readTolerance(text: string | undefined): number | undefined {
  if (text === undefined) return undefined;
  const size = text.trim() === "" ? NaN : Number(text);
  if (!Number.isFinite(size) || size < 0) throw new Problem(`--tolerance needs a number such as 0.01, not “${clean(text)}”.`);
  return size;
}

export function settings(values: Values): Options {
  const key = columnNames(values.key);
  return {
    key: key.length === 1 && key[0] === "content" ? "content" : key.length > 0 ? key : undefined,
    ignoreColumns: columnNames(values.ignore),
    ignoreCase: values["ignore-case"],
    ignoreSpaces: values["ignore-spaces"],
    tolerance: readTolerance(values.tolerance),
  };
}

/** An option counts most, then FORCE_COLOR, then NO_COLOR, then where the output goes. */
export function wantsColor(values: Values): boolean {
  if (values["no-color"]) return false;
  if (values.color) return true;
  const { FORCE_COLOR, NO_COLOR, TERM, GIT_PAGER_IN_USE } = process.env;
  if (FORCE_COLOR !== undefined) return FORCE_COLOR !== "0" && FORCE_COLOR !== "false";
  if (NO_COLOR || TERM === "dumb") return false;
  return Boolean(process.stdout.isTTY) || GIT_PAGER_IN_USE === "true";
}

/** Without a terminal there is nothing to fit into, so nothing has to be cut. Git passes the width on in COLUMNS. */
export function terminalWidth(): number {
  return process.stdout.columns || Number(process.env.COLUMNS) || Infinity;
}
