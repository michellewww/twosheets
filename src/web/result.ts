import { cellByCell, columnsThat, facts, matchText, patternText, quote } from "../core/facts.ts";
import type { ColumnChange } from "../core/facts.ts";
import { headlineParts, plural } from "../core/summary.ts";
import type { HeadlinePart } from "../core/summary.ts";
import { headline, showCell } from "../index.ts";
import type { CellDiff, CellKind, RowDiff, SheetDiff, Workbook, WorkbookDiff } from "../index.ts";
import { describeCell } from "./detail.ts";
import { announce, byId, h, refill } from "./dom.ts";
import { Grid, isEdit } from "./grid.ts";
import type { Line, Place } from "./grid.ts";
import type { Side } from "./jobs.ts";
import type { Table } from "./layout.ts";

/** A finished comparison with the two files that it is about. */
export interface Comparison {
  diff: WorkbookDiff;
  pair: Record<Side, Workbook>;
}

/** A kind of change that can be shown on its own. */
type Filter = HeadlinePart["what"] | "overwritten" | "results" | "written";

/** These filters are about cells of one kind, and "next change" goes from one of them to the next. */
const CELLS: Partial<Record<Filter, CellKind>> = { overwritten: "overwritten", results: "result", written: "written" };

const LOOKS: Record<string, string> = { Added: "added", Removed: "removed", Moved: "moved" };

const isChange = (row: RowDiff): boolean => row.kind !== "same" || row.moved;

/** How much of one kind of change a sheet has. */
function countOf(s: SheetDiff, what: Filter): number {
  if (what === "sheetsAdded") return Number(s.kind === "added");
  if (what === "sheetsRemoved") return Number(s.kind === "removed");
  if (what === "sheetsRenamed") return Number(s.a >= 0 && s.b >= 0 && s.name !== s.oldName);
  return s.counts[what];
}

const edits = (s: SheetDiff): number =>
  s.kind === "added" || s.kind === "removed" ? 0 : headlineParts(s).reduce((sum, part) => sum + part.count, 0);

/** Shows the changes: the headline, the sheets and their rows. `opened` hears about every sheet that comes into view. */
export function createResult(opened: (sheet: SheetDiff) => void) {
  let shown: Comparison | null = null;
  let sheetIndex = 0;
  let onlyChanges = true;
  let filter: Filter | null = null;
  let query = "";
  /** Rows that were folded away and are open now. */
  let unfolded = new Set<RowDiff>();
  let lines: Line[] = [];

  const search = byId<HTMLInputElement>("search");
  const grid = new Grid(byId("grid"), { select: describe, follow, bottom, unfold, step: goThrough });

  const sheets = (): SheetDiff[] => shown?.diff.sheets ?? [];
  const current = (): SheetDiff | undefined => sheets()[sheetIndex];

  function tableOf(sheet: SheetDiff): Table {
    const nothing = { name: "", rows: [], rowNumbers: [], width: 0 };
    const { old, new: now } = shown!.pair;
    return { d: sheet, a: old.sheets[sheet.a] ?? nothing, b: now.sheets[sheet.b] ?? nothing };
  }

  /** Shows a comparison. `fresh` means that it is about other files than the last one. */
  function show(comparison: Comparison, fresh: boolean): void {
    shown = comparison;
    byId("result").hidden = false;
    byId("result").inert = false;
    if (fresh) {
      sheetIndex = Math.max(0, sheets().findIndex((s) => s.kind !== "same"));
      onlyChanges = true;
      query = search.value = "";
    }
    filter = null;
    unfolded = new Set();
    showHeadline();
    showFacts();
    showTabs();
    showSheet();
    if (!fresh) announce(headline(comparison.diff));
  }

  // What stands above the table

  function showHeadline(): void {
    const { diff } = shown!;
    const parts = headlineParts(diff);
    const box = byId("headline");
    if (parts.length === 0) {
      box.textContent = headline(diff);
      return;
    }
    refill(
      box,
      ...parts.flatMap(({ what, text }, i) => {
        const look = LOOKS[/[A-Z][a-z]+$/.exec(what)?.[0] ?? ""] ?? "edit";
        const button = h("button", { type: "button", class: `part ${look}`, "aria-pressed": filter === what, click: () => focusOn(what) }, text);
        const left = parts.length - 1 - i;
        // A comma or full stop never starts a new line.
        return [h("span", { class: "whole" }, button, [".", "", ","][Math.min(left, 2)]), ["", " and ", " "][Math.min(left, 2)]];
      }),
    );
  }

  function showFacts(): void {
    const { diff } = shown!;
    // The number stands out, because it shows what matching the rows is good for.
    const [before, cells, after] = cellByCell(diff).split(/(\d[\d,]* cells?)/);
    const naive = cells ? [h("p", {}, before, h("strong", {}, cells), after)] : [];
    const list = facts(diff).map(({ text, what, isWarning }) => {
      if (!what) return h("p", { class: isWarning ? "warning" : undefined }, text);
      return h("p", {}, h("button", { type: "button", class: "fact-link", "aria-pressed": filter === what, click: () => focusOn(what) }, text));
    });
    refill(byId("facts"), ...naive, ...list);
  }

  function showTabs(): void {
    const tabs = byId("tabs");
    tabs.hidden = sheets().length < 2;
    byId("result").classList.toggle("single", sheets().length < 2);
    refill(
      tabs,
      ...sheets().map((s, i) => {
        const tab = h(
          "button",
          { type: "button", role: "tab", class: "tab", "aria-selected": i === sheetIndex, tabindex: i === sheetIndex ? 0 : -1, click: () => openSheet(i) },
          h("span", {}, s.name),
        );
        if (s.kind === "added" || s.kind === "removed") tab.append(h("span", { class: `count ${s.kind}` }, s.kind === "added" ? "new" : "removed"));
        else if (edits(s) > 0) tab.append(h("span", { class: "count edit" }, edits(s).toLocaleString("en-US"), h("span", { class: "unseen" }, edits(s) === 1 ? " change" : " changes")));
        else if (s.reordered) tab.append(h("span", { class: "count moved" }, "reordered"));
        return tab;
      }),
    );
    hintAtMoreTabs();
  }

  /** Lets the last tabs fade out while there are more of them to the right. */
  function hintAtMoreTabs(): void {
    const tabs = byId("tabs");
    tabs.classList.toggle("more", tabs.scrollLeft + tabs.clientWidth < tabs.scrollWidth - 8);
  }

  function openSheet(index: number): void {
    sheetIndex = index;
    // A filter that leaves nothing of this sheet would hide its changes.
    if (filter && countOf(sheets()[index], filter) === 0) {
      filter = null;
      showHeadline();
      showFacts();
    }
    showTabs();
    showSheet();
    byId("tabs").children[index].scrollIntoView({ block: "nearest", inline: "nearest" });
  }

  function showSheet(): void {
    const sheet = current();
    if (!sheet) return;
    showCaption(sheet);
    opened(sheet);
    showRows();
  }

  function showCaption(sheet: SheetDiff): void {
    const { old, new: now } = shown!.pair;
    const box = byId("caption");
    const parts: (Node | string)[] = [];
    if (sheet.kind === "added" || sheet.kind === "removed") parts.push(h("span", {}, headline(sheet)));
    else {
      if (matchText(sheet)) parts.push(h("span", {}, matchText(sheet)));
      if (sheet.reordered) parts.push(h("span", {}, "The rows are in a different order now."));
      if (sheet.name !== sheet.oldName && old.type !== "csv" && now.type !== "csv") parts.push(h("span", {}, `This sheet was called ${quote(sheet.oldName)} before.`));
      for (const p of sheet.patterns.slice(0, 4)) parts.push(h("span", { class: "pattern" }, patternText(sheet, p)));
    }
    box.replaceChildren(...parts);
    box.hidden = parts.length === 0;
  }

  // Rows and filters

  function matches(row: RowDiff): boolean {
    if (filter === "rowsAdded") return row.kind === "added";
    if (filter === "rowsRemoved") return row.kind === "removed";
    if (filter === "rowsMoved") return row.moved;
    if (filter === "cells") return row.cells.some((c) => c.kind === "value" || c.kind === "formula" || c.kind === "overwritten");
    return filter && CELLS[filter] ? row.cells.some(isAskedFor) : isChange(row);
  }

  function isAskedFor(cell: CellDiff): boolean {
    const kind = filter && CELLS[filter];
    return kind ? cell.kind === kind : isEdit(cell);
  }

  /** Decides which rows to show. `still` is a line that should stay where it is. */
  function showRows(still?: number): void {
    const sheet = current();
    if (!sheet) return;
    const table = tableOf(sheet);
    const anything = sheet.rows.some(matches);
    const some = onlyChanges && anything;
    lines = query ? hits(table, some) : withFolds(sheet.rows, some);
    byId("view-changes").setAttribute("aria-pressed", String(some));
    byId("view-all").setAttribute("aria-pressed", String(!some));
    byId<HTMLButtonElement>("view-changes").disabled = !anything;
    const isBare = sheet.headerA < 0 && sheet.headerB < 0;
    const empty = query ? `No row contains ${quote(query)}.` : isBare ? "This sheet is empty." : "There are no rows below the column names.";
    grid.show(table, lines, empty, isAskedFor, still);
    fitTable();
  }

  /** All rows, or only `some` of them with the others folded away in between. */
  function withFolds(rows: RowDiff[], some: boolean): Line[] {
    const out: Line[] = [];
    let from = 0;
    const fold = (to: number): void => {
      // A single row takes no more room than the note that it is folded away.
      if (to - from === 1) out.push({ row: from });
      else if (to > from) out.push({ from, to, others: rows.slice(from, to).some(isChange) });
    };
    rows.forEach((row, r) => {
      if (some && !matches(row) && !unfolded.has(row)) return;
      fold(r);
      out.push({ row: r });
      from = r + 1;
    });
    fold(rows.length);
    return out;
  }

  /** The rows that contain the text in the search box. */
  function hits({ d, a, b }: Table, some: boolean): Line[] {
    const words = query.toLowerCase();
    const has = (row: RowDiff): boolean =>
      d.columns.some((c) => showCell(a, row.a, c.a).toLowerCase().includes(words) || showCell(b, row.b, c.b).toLowerCase().includes(words));
    const out: Line[] = [];
    const missed: RowDiff[] = [];
    d.rows.forEach((row, r) => {
      if (!has(row)) return;
      if (!some || matches(row)) out.push({ row: r });
      else missed.push(row);
    });
    if (missed.length > 0) {
      const rows = plural(missed.length, missed.some(isChange) ? "other row" : "unchanged row");
      out.push({ more: `${rows} ${missed.length === 1 ? "contains" : "contain"} ${quote(query)}` });
    }
    return out;
  }

  function unfold(at: number): void {
    const line = lines[at];
    if ("more" in line) {
      onlyChanges = false;
      showRows();
    } else if ("from" in line) {
      for (const row of current()!.rows.slice(line.from, line.to)) unfolded.add(row);
      showRows(at);
    }
  }

  function focusOn(what: Filter): void {
    if (filter === what) {
      filter = null;
      showHeadline();
      showFacts();
      showRows();
      return;
    }
    const has = (s: SheetDiff): boolean => countOf(s, what) > 0;
    if (!has(current()!)) openSheet(Math.max(0, sheets().findIndex(has)));
    const sheet = current()!;
    if (what.startsWith("columns")) {
      const [column] = columnsThat(sheet, what.slice("columns".length).toLowerCase() as ColumnChange);
      grid.goToColumn(sheet.columns.indexOf(column));
      return;
    }
    if (what.startsWith("sheets")) return;
    filter = what;
    onlyChanges = true;
    showHeadline();
    showFacts();
    showRows();
    stepOn(1, true);
  }

  // Moving around

  /** Goes to the next change, or to the one before. After the last one in a sheet comes the next sheet. */
  function stepOn(by: 1 | -1, over = false): void {
    if (grid.step(by, over)) return;
    const all = sheets();
    const here = (s: SheetDiff): boolean => s.kind === "changed" && (filter ? countOf(s, filter) > 0 : s.rows.some(isChange));
    for (let k = 1; k <= all.length; k++) {
      const at = (sheetIndex + by * k + all.length * k) % all.length;
      if (!here(all[at])) continue;
      if (at !== sheetIndex) openSheet(at);
      if (grid.step(by, true)) return;
    }
  }

  /** What the buttons and keys for the next change do. The buttons stay where they are, unless only a few rows would be in view. */
  function goThrough(by: 1 | -1): void {
    stepOn(by);
    if (grid.isInView()) return;
    const above = byId("tools").getBoundingClientRect().top - 8;
    const below = byId("frame").getBoundingClientRect().bottom + 8 - innerHeight;
    scrollPage(above < 0 ? above : Math.max(0, Math.min(above, below)));
  }

  function describe(place: Place | null): void {
    const box = byId("detail");
    box.hidden = !place;
    if (place) box.replaceChildren(...describeCell(tableOf(current()!), place));
  }

  /** Where the visible part of the table ends: at the edge of the window, or at the line about the selected cell. */
  function bottom(): number {
    const detail = byId("detail");
    return detail.hidden ? innerHeight : Math.min(innerHeight, detail.getBoundingClientRect().top);
  }

  /** Scrolls the page along when the table alone cannot bring the selected cell into view. */
  function follow(): void {
    const cell = document.getElementById("active-cell")?.getBoundingClientRect();
    if (!cell) return;
    scrollPage(cell.bottom > bottom() ? cell.bottom - bottom() : Math.min(0, cell.top - 40));
  }

  function scrollPage(by: number): void {
    if (Math.abs(by) < 1) return;
    // Safari would add a distance to a scroll that is still going on.
    scrollTo({ top: scrollY + by, behavior: matchMedia("(prefers-reduced-motion: reduce)").matches ? "auto" : "smooth" });
  }

  /** Lets the table use the height that is left on the screen, but never more than fits there together with its buttons. */
  function fitTable(): void {
    const frame = byId("frame");
    const { top } = frame.getBoundingClientRect();
    const buttons = top - byId("tools").getBoundingClientRect().top;
    const left = innerHeight - Math.min(top + scrollY, innerHeight * 0.55) - 24;
    frame.style.maxHeight = `${Math.round(Math.max(240, Math.min(innerHeight - buttons - 16, Math.max(620, left))))}px`;
  }

  byId("view-changes").addEventListener("click", () => {
    onlyChanges = true;
    showRows();
  });
  byId("view-all").addEventListener("click", () => {
    onlyChanges = false;
    showRows();
  });
  byId("next").addEventListener("click", () => goThrough(1));
  byId("previous").addEventListener("click", () => goThrough(-1));
  let typing = 0;
  search.addEventListener("input", () => {
    clearTimeout(typing);
    typing = window.setTimeout(() => {
      query = search.value.trim();
      showRows();
      if (query) byId("grid").scrollTop = 0;
      const count = lines.filter((line) => "row" in line).length;
      const more = lines.map((line) => ("more" in line ? ` ${line.more}.` : "")).join("");
      announce(query ? `${plural(count, "row")} found.${more}` : "");
    }, 150);
  });
  byId("tabs").addEventListener("keydown", (e) => {
    const by = { ArrowRight: 1, ArrowLeft: -1 }[e.key];
    const many = sheets().length;
    if (!by || many === 0) return;
    openSheet((sheetIndex + by + many) % many);
    byId("tabs").querySelector<HTMLElement>('[aria-selected="true"]')?.focus();
  });
  byId("tabs").addEventListener("scroll", hintAtMoreTabs, { passive: true });
  addEventListener("resize", () => {
    fitTable();
    hintAtMoreTabs();
  });

  return { show, current, comparison: () => shown };
}
