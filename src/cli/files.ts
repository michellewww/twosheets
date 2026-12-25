import { fstatSync } from "node:fs";
import { readFile, stat, writeFile } from "node:fs/promises";
import { basename, resolve, sep } from "node:path";
import { buffer } from "node:stream/consumers";
import type { Workbook } from "../core/types.ts";
import { read } from "../read/index.ts";
import { Problem } from "./problem.ts";
import { clean } from "./text.ts";

const IN_USE = "is in use by another program. Close it there and try again.";
const TOO_LARGE = "is too large. Files of up to 500 MB can be compared.";
/** JavaScript cannot hold a much longer text. */
const MOST_BYTES = 500_000_000;

const CANNOT_OPEN: Record<string, string> = {
  ENOENT: "was not found. Check the name and the folder.",
  ENOTDIR: "was not found. Check the name and the folder.",
  EISDIR: "is a folder. Choose a file inside it.",
  EACCES: "cannot be opened, because you are not allowed to read it.",
  EPERM: "cannot be opened, because you are not allowed to read it.",
  EBUSY: IN_USE,
  ERR_FS_FILE_TOO_LARGE: TOO_LARGE,
};

const CANNOT_SAVE: Record<string, string> = {
  ENOENT: "cannot be saved, because this folder does not exist.",
  ENOTDIR: "cannot be saved, because this folder does not exist.",
  EISDIR: "is a folder. Add a name for the file.",
  EACCES: "cannot be saved, because you are not allowed to write there.",
  EPERM: "cannot be saved, because you are not allowed to write there.",
  EROFS: "cannot be saved, because you are not allowed to write there.",
  EBUSY: IN_USE,
};

/** Opens a spreadsheet. Git hands over files with strange names, so messages can use a better `title`. */
export async function load(path: string, name: string, title = `“${clean(path)}”`): Promise<Workbook> {
  let data: Uint8Array;
  try {
    data = path === "-" ? await buffer(process.stdin) : await readFile(path);
  } catch (error) {
    const { code = "" } = error as NodeJS.ErrnoException;
    throw new Problem(`${title} ${CANNOT_OPEN[code] ?? `could not be opened (${code}).`}`);
  }
  if (data.length > MOST_BYTES) throw new Problem(`${title} ${TOO_LARGE}`);
  try {
    return await read(data, name);
  } catch (error) {
    throw new Problem(`${title} could not be read. ${clean((error as Error).message)}`);
  }
}

export async function save(path: string, data: string | Uint8Array): Promise<void> {
  try {
    await writeFile(path, data);
  } catch (error) {
    const { code = "" } = error as NodeJS.ErrnoException;
    throw new Problem(`“${clean(path)}” ${CANNOT_SAVE[code] ?? `could not be saved (${code}).`}`);
  }
}

/** Reports may replace older reports, but never each other or one of the two files that are being compared. */
export async function protect(inputs: string[], reports: string[]): Promise<void> {
  if (reports.includes("-")) throw new Problem("A report needs a file name. It cannot be printed, so “-” does not work here.");
  const used = await Promise.all(inputs.map(identity));
  const taken: string[] = [];
  for (const report of reports) {
    const file = await identity(report);
    if (used.includes(file)) throw new Problem(`“${clean(report)}” is one of the two files to compare, so it was not overwritten. Choose another name for the report.`);
    if (taken.includes(file)) throw new Problem(`Two reports cannot have the same name, “${clean(report)}”. Choose another name for one of them.`);
    taken.push(file);
  }
}

/** Tells files apart, because two paths can lead to the same one: through links, capital letters or standard input. */
async function identity(path: string): Promise<string> {
  try {
    const { dev, ino } = path === "-" ? fstatSync(process.stdin.fd, { bigint: true }) : await stat(path, { bigint: true });
    return `${dev}:${ino}`;
  } catch {
    return resolve(path);
  }
}

/** The shortest names that tell two files apart: "old.xlsx", or "march/prices.xlsx" when both have the same name. */
export function shortNames(old: string, now: string): [string, string] {
  const parts = [old, now].map((path) => (path === "-" ? ["standard input"] : resolve(path).split(sep)));
  if (parts[0].join() === parts[1].join()) return [basename(old), basename(now)];
  const last = (side: 0 | 1, count: number): string => parts[side].slice(-count).join("/");
  let count = 1;
  while (last(0, count) === last(1, count)) count++;
  return [last(0, count), last(1, count)];
}
