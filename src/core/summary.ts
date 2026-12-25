import type { Counts, SheetDiff, WorkbookDiff } from "./types.ts";

const number = new Intl.NumberFormat("en-US");

export function plural(n: number, one: string, many = `${one}s`): string {
  return `${number.format(n)} ${n === 1 ? one : many}`;
}

export function list(parts: string[]): string {
  return parts.length < 2 ? parts.join("") : `${parts.slice(0, -1).join(", ")} and ${parts[parts.length - 1]}`;
}

/** One part of the headline, such as "3 cells changed", and what it counts. */
export interface HeadlinePart {
  what: keyof Counts | "sheetsAdded" | "sheetsRemoved" | "sheetsRenamed";
  count: number;
  text: string;
}

const PARTS: [HeadlinePart["what"], string, string][] = [
  ["cells", "cell", "changed"],
  ["rowsAdded", "row", "added"],
  ["rowsRemoved", "row", "removed"],
  ["rowsMoved", "row", "moved"],
  ["columnsAdded", "column", "added"],
  ["columnsRemoved", "column", "removed"],
  ["columnsRenamed", "column", "renamed"],
  ["columnsMoved", "column", "moved"],
  ["sheetsAdded", "sheet", "added"],
  ["sheetsRemoved", "sheet", "removed"],
  ["sheetsRenamed", "sheet", "renamed"],
];

/** The counts behind the headline, in the order they are read out. Empty when nothing was edited. */
export function headlineParts(d: WorkbookDiff | SheetDiff): HeadlinePart[] {
  const all: Partial<Record<HeadlinePart["what"], number>> = { ...d.counts };
  if ("sheets" in d) Object.assign(all, { sheetsAdded: d.sheetsAdded, sheetsRemoved: d.sheetsRemoved, sheetsRenamed: d.sheetsRenamed });
  return PARTS.flatMap(([what, thing, done]) => {
    const count = all[what] ?? 0;
    return count > 0 ? [{ what, count, text: `${plural(count, thing)} ${done}` }] : [];
  });
}

/** The whole result in one sentence. */
export function headline(d: WorkbookDiff | SheetDiff): string {
  const book = "sheets" in d;
  const rows = book ? 0 : d.rows.length;
  if (!book && d.kind === "added") return rows > 0 ? `This sheet is new. It has ${plural(rows, "row")}.` : "This sheet is new. It has no rows.";
  if (!book && d.kind === "removed") return rows > 0 ? `This sheet was removed. It had ${plural(rows, "row")}.` : "This sheet was removed. It had no rows.";
  const parts = headlineParts(d).map((p) => p.text);
  if (parts.length > 0) return `${list(parts)}.`;
  if (sortedSheets(d).length > 0) return "Same data, in a different order.";
  if (d.counts.results) return `Nothing was edited, but ${plural(d.counts.results, "calculated result")} changed.`;
  if (d.counts.written) return "Same data. Some values are only written differently.";
  return "No differences.";
}

function sortedSheets(d: WorkbookDiff | SheetDiff): SheetDiff[] {
  return ("sheets" in d ? d.sheets : [d]).filter((s) => s.reordered);
}

/** One sentence that people should read next to the headline. */
export interface Fact {
  text: string;
  /** The changes it is about, so that they can be shown. */
  what?: "overwritten" | "results" | "written";
  /** The result may say less than it seems to, or the files may be the wrong ones. */
  isWarning?: boolean;
}

/** Tells why calculated results changed, when an edit or a new order explains it. */
function causeOf(parts: HeadlinePart[], isSorted: boolean): string {
  const edits = parts.filter((p) => p.what !== "columnsRenamed" && p.what !== "sheetsRenamed").reduce((sum, p) => sum + p.count, 0);
  if (edits === 0) return isSorted ? "because of this" : "too";
  return edits === 1 ? "because of this edit" : "because of these edits";
}

/** What else is worth knowing about the changes. */
export function remarkFacts(d: WorkbookDiff | SheetDiff): Fact[] {
  const n = d.counts;
  const out: Fact[] = [];
  const parts = headlineParts(d);
  const sorted = sortedSheets(d);
  const isVolatile = ("sheets" in d ? d.sheets : [d]).some((s) => s.volatile);
  if (n.overwritten) out.push({ what: "overwritten", text: `${plural(n.overwritten, "formula was", "formulas were")} replaced by a fixed value.` });
  if (n.results && parts.length + sorted.length > 0) {
    out.push({ what: "results", text: `${plural(n.results, "calculated result")} changed ${isVolatile ? "too" : causeOf(parts, sorted.length > 0)}.` });
  }
  if (isVolatile) out.push({ text: "Some formulas use the current date or random numbers, so their results change without any edit." });
  if (sorted.length > 0 && parts.length > 0) {
    const where = "sheets" in d && d.sheets.length > 1 ? ` in ${list(sorted.map((s) => `“${s.name}”`))}` : "";
    out.push({ text: `The rows${where} are also in a different order.` });
  }
  if (n.written) out.push({ what: "written", text: `${plural(n.written, "value is", "values are")} only written differently, like 1.50 and 1.5.` });
  return out;
}

/** The same as plain sentences. */
export const remarks = (d: WorkbookDiff | SheetDiff): string[] => remarkFacts(d).map((fact) => fact.text);
