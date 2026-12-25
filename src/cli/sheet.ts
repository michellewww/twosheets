import { compare } from "../index.ts";
import type { Options, Sheet, Workbook, WorkbookDiff } from "../index.ts";
import { Problem } from "./problem.ts";
import { quoted } from "./text.ts";

export interface Comparison {
  d: WorkbookDiff;
  a: Workbook;
  b: Workbook;
}

/** Compares all sheets, or only the wanted one, which may have another name in one of the files. */
export function compareSheets(a: Workbook, b: Workbook, wanted: string | undefined, options: Options): Comparison {
  if (wanted === undefined) return { d: compare(a, b, options), a, b };
  const isWanted = (name: string): boolean => name.toLowerCase() === wanted.toLowerCase();
  const unknown = (sheets: Sheet[]): Problem =>
    new Problem(`There is no sheet named ${quoted([wanted])}. Choose one of these: ${quoted([...new Set(sheets.map((s) => s.name))])}.`);

  if (a.type === "csv" && b.type === "csv") throw new Problem("CSV files have no sheets to choose from. Leave out --sheet.");
  if (a.type === "csv" || b.type === "csv") {
    // The CSV file has no sheet names, so it is compared with the sheet that was asked for.
    const only = (book: Workbook): Workbook => {
      if (book.type === "csv") return book;
      const sheets = book.sheets.filter((s) => isWanted(s.name));
      if (sheets.length === 0) throw unknown(book.sheets);
      return { ...book, sheets };
    };
    const [x, y] = [only(a), only(b)];
    return { d: compare(x, y, options), a: x, b: y };
  }

  // Formulas can point to other sheets, so everything has to be compared before the rest is left out.
  const d = compare(a, b, options);
  const sheet = d.sheets.find((s) => isWanted(s.name)) ?? d.sheets.find((s) => isWanted(s.oldName));
  if (!sheet) throw unknown([...a.sheets, ...b.sheets]);
  const renamed = sheet.name !== sheet.oldName;
  const one: WorkbookDiff = {
    ...d,
    sheets: [sheet],
    counts: sheet.counts,
    byPosition: sheet.byPosition,
    sheetsAdded: sheet.kind === "added" ? 1 : 0,
    sheetsRemoved: sheet.kind === "removed" ? 1 : 0,
    sheetsRenamed: renamed ? 1 : 0,
    same: sheet.kind === "same" && !renamed,
  };
  return { d: one, a, b };
}
