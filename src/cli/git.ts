import { compare } from "../index.ts";
import type { Workbook } from "../index.ts";
import { load } from "./files.ts";
import { parse, settings, terminalWidth, wantsColor } from "./options.ts";
import type { Values } from "./options.ts";
import { describe, paint } from "./print.ts";
import type { Look } from "./print.ts";
import { explain, Problem } from "./problem.ts";
import { clean, quoted } from "./text.ts";

export const GIT_SETUP = `To see readable changes of spreadsheets in "git diff":

1. Add these lines to the file .gitattributes in your repository,
   or to ~/.config/git/attributes for all your repositories:

*.xlsx diff=twosheets
*.xlsm diff=twosheets
*.xls diff=twosheets
*.ods diff=twosheets
*.fods diff=twosheets
*.csv diff=twosheets
*.tsv diff=twosheets

2. Install Twosheets and tell git about it, once on every computer:

npm install --global twosheets
git config --global diff.twosheets.command "twosheets git-diff"

   Without installing, this works as well, only slower:

git config --global diff.twosheets.command "npx --yes --prefix ~ twosheets git-diff"

   (--prefix ~ keeps npx from running a program that came with a repository.)

Nothing has been changed yet. Good to know for later:

- "git show" and "git log -p" need --ext-diff to show spreadsheets this way.
- "git diff --no-ext-diff" shows the usual output, for example to make a patch.
- Options go behind git-diff: "twosheets git-diff --ignore Updated"
- To undo step 2: git config --global --remove-section diff.twosheets
`;

/**
 * Git adds seven arguments for every changed file: its path, then a file, a hash and a mode for the
 * old version and the same for the new one. A renamed file has two more: the new path and a remark.
 * A file with a merge conflict has only its path.
 */
interface Call {
  /** Options from the git setting, which stand in front of what git adds. */
  own: string[];
  path: string;
  newPath: string;
  oldFile?: string;
  oldMode?: string;
  newFile?: string;
  newMode?: string;
}

function readCall(args: string[]): Call {
  const isMode = (text = ""): boolean => /^(\d{6}|\.)$/.test(text);
  const count = isMode(args.at(-1)) && isMode(args.at(-4)) ? 7 : isMode(args.at(-3)) && isMode(args.at(-6)) ? 9 : 1;
  // Someone who tries this command by hand should not read about a merge conflict.
  if (count === 1 && !process.env.GIT_DIFF_PATH_COUNTER) {
    throw new Problem("Git runs this command by itself. To set it up, run: twosheets git-setup\nTo compare two files, run: twosheets old.xlsx new.xlsx");
  }
  const [path, oldFile, , oldMode, newFile, , newMode, newPath = path] = args.slice(-count);
  return { own: args.slice(0, -count), path, newPath, oldFile, oldMode, newFile, newMode };
}

/** Git stops at the first file when this fails, so every problem becomes part of the text. */
export async function gitDiff(args: string[]): Promise<string> {
  const call = readCall(args);
  let look = lookFor({});
  let body: string;
  try {
    const setting = parse(call.own);
    checkSetting(setting);
    look = lookFor(setting.values);
    body = await compareVersions(call, setting.values, look);
  } catch (error) {
    body = explain(error);
  }
  return `${paint(look, "bold", title(call))}\n${body}\n`;
}

/** Options that only make sense for two files that someone compares by hand. */
const NOT_IN_GIT = ["sheet", "json", "html", "xlsx", "exit-code"] as const;

function checkSetting({ values, positionals }: ReturnType<typeof parse>): void {
  if (positionals.length > 0) {
    throw new Problem(`The git setting diff.twosheets.command has a part that is not an option: ${quoted(positionals)}. Put quotes around names with spaces.`);
  }
  const useless = NOT_IN_GIT.find((name) => values[name] !== undefined);
  if (useless) throw new Problem(`The option --${useless} does not work together with git. Remove it from the git setting diff.twosheets.command.`);
}

function lookFor(values: Values): Look {
  return { color: wantsColor(values), width: terminalWidth(), all: Boolean(values.all), git: true };
}

/** Git says /dev/null where a file does not exist. On Windows this can arrive as "nul". */
const isMissing = (file: string): boolean => file === "/dev/null" || file.toLowerCase() === "nul";

function title({ path, newPath, oldFile, newFile }: Call): string {
  if (path !== newPath) return `diff ${clean(path)} → ${clean(newPath)}`;
  if (oldFile && isMissing(oldFile)) return `diff ${clean(path)} (new file)`;
  if (newFile && isMissing(newFile)) return `diff ${clean(path)} (deleted file)`;
  return `diff ${clean(path)}`;
}

async function compareVersions({ path, newPath, oldFile, oldMode, newFile, newMode }: Call, values: Values, look: Look): Promise<string> {
  if (!oldFile || !newFile) return "This file has a merge conflict that is not solved yet.\n";
  const open = (file: string, name: string, version: string): Promise<Workbook> | null =>
    isMissing(file) ? null : load(file, name, `The ${version} version of “${clean(name)}”`);
  const [old, now] = await Promise.all([open(oldFile, path, "old"), open(newFile, newPath, "new")]);
  const nothing: Workbook = { name: path, type: (old ?? now)?.type ?? "csv", sheets: [] };
  const a = old ?? nothing;
  const b = now ?? nothing;
  const text = describe(compare(a, b, settings(values)), a, b, look);
  return old && now && oldMode !== newMode ? `The file mode changed from ${oldMode} to ${newMode}.\n${text}` : text;
}
