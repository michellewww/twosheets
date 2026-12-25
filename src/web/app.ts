import { plural } from "../core/summary.ts";
import type { Options, Workbook } from "../index.ts";
import { byId, hint } from "./dom.ts";
import { exampleBooks } from "./example.ts";
import { listenForInput, SIDES } from "./inputs.ts";
import type { Input } from "./inputs.ts";
import { runHere, runInBackground, serve } from "./jobs.ts";
import type { Run, Side } from "./jobs.ts";
import { clearOptions, readOptions, showOptions } from "./options.ts";
import { createResult } from "./result.ts";
import { listenForSaving } from "./save.ts";

const KINDS = { xlsx: "Excel", xls: "Old Excel", ods: "LibreOffice", csv: "CSV" };
const PASTED = "Pasted cells";

function describeBook(book: Workbook): string {
  const rows = book.sheets.reduce((n, s) => n + s.rows.length, 0);
  const size = book.sheets.length > 1 ? `${plural(book.sheets.length, "sheet")}, ${plural(rows, "row")}` : plural(rows, "row");
  if (book.name === PASTED) return size;
  // Many web systems call a web page with a table ".xls".
  const kind = book.type === "csv" && /\.(xls|html?)$/i.test(book.name) ? "Web table" : KINDS[book.type];
  return `${kind}, ${size}`;
}

const askForFile = (side: Side): string => `Choose or drop the ${side === "old" ? "older" : "newer"} file`;

function bytesOf(file: File): Promise<ArrayBuffer> {
  return file.arrayBuffer().catch(() => {
    throw new Error("The browser cannot open this. Perhaps it is a folder, or the file was moved or changed in the meantime.");
  });
}

function startPage(script: string): void {
  // Start with an example, so that the first look already shows what this does.
  let isExample = true;
  const books: Partial<Record<Side, Workbook>> = exampleBooks();
  /** Marks the file that is being read for each side. */
  const reading: Partial<Record<Side, object>> = {};
  let settings: Options = {};
  let run: Run = runHere();
  let background: Run | null = null;
  const title = document.title;
  /** Counts the comparisons, so that a slow one cannot replace a newer one. */
  let turn = 0;
  const result = createResult((sheet) => showOptions(settings, sheet));

  // Files

  function showSlot(side: Side, info: string, name = books[side]?.name ?? "No file yet", failed = false): void {
    byId(`name-${side}`).textContent = name;
    byId(`name-${side}`).title = name;
    byId(`info-${side}`).textContent = info;
    byId(`info-${side}`).classList.toggle("error", failed);
  }

  function showBook(side: Side): void {
    const book = books[side];
    showSlot(side, book ? `${isExample ? "Example, " : ""}${describeBook(book)}` : askForFile(side));
  }

  /** Says what to do while there is nothing to compare. */
  function wait(): void {
    byId("result").hidden = true;
    document.title = title;
    hint(books.old || books.new ? `Now add the ${books.old ? "newer" : "older"} file.` : "");
  }

  async function load(inputs: Partial<Record<Side, Input>>): Promise<void> {
    if (isExample) {
      isExample = false;
      delete books.old;
      delete books.new;
      background ??= startBackground();
      run = background;
      byId("result").hidden = true;
      byId("intro").hidden = true;
      SIDES.forEach(showBook);
    }
    // What the page shows now is about other files, and so is a comparison that is still running.
    turn++;
    hint("");
    byId("result").inert = true;
    for (const menu of ["options", "save"]) byId(menu).hidePopover();
    await Promise.all(SIDES.map((side) => inputs[side] !== undefined && readInput(side, inputs[side])));
    // When several files are on their way, the last one to arrive goes on.
    if (reading.old || reading.new) return;
    settings = { ...settings, sheets: undefined };
    if (books.old && books.new) await compareNow(true);
    else wait();
  }

  async function readInput(side: Side, input: Input): Promise<void> {
    const name = typeof input === "string" ? PASTED : input.name;
    const mine = {};
    reading[side] = mine;
    delete books[side];
    showSlot(side, "Reading…", name);
    try {
      const data = typeof input === "string" ? input : await bytesOf(input);
      // Another file may have been chosen in the meantime. It must also be the last one the reader gets.
      if (reading[side] !== mine) return;
      const book = await run("read", side, name, data);
      if (reading[side] !== mine) return;
      books[side] = book;
      showBook(side);
    } catch (e) {
      if (reading[side] !== mine) return;
      showSlot(side, (e as Error).message, name, true);
    }
    delete reading[side];
  }

  function startBackground(): Run {
    try {
      return runInBackground(script);
    } catch {
      return runHere();
    }
  }

  async function compareNow(fresh: boolean): Promise<void> {
    const { old, new: now } = books;
    if (!old || !now) return;
    const mine = ++turn;
    byId("result").inert = true;
    const slow = setTimeout(() => hint("Comparing…"), 300);
    const diff = await run("compare", settings).catch((e: Error) => e.message);
    clearTimeout(slow);
    if (mine !== turn) return;
    if (typeof diff === "string") {
      wait();
      hint(diff);
      return;
    }
    hint(isExample ? "This is an example. Drop your own two files anywhere on this page, in any order." : "");
    if (!isExample) document.title = `${old.name} → ${now.name} – Twosheets`;
    result.show({ diff, pair: { old, new: now } }, fresh);
    if (fresh && !isExample) byId("headline").focus({ preventScroll: true });
  }

  // Buttons and menus

  listenForInput((inputs) => void load(inputs), () => (isExample || !books.old ? "old" : books.new ? null : "new"));
  listenForSaving((kind) => run("report", kind), result.comparison);
  byId("swap").addEventListener("click", () => {
    if (reading.old || reading.new || (!books.old && !books.new)) return;
    [books.old, books.new] = [books.new, books.old];
    // When this fails, the comparison says why.
    run("swap").catch(() => {});
    SIDES.forEach(showBook);
    if (books.old && books.new) void compareNow(true);
    else wait();
  });
  byId("options").addEventListener("change", () => {
    const sheet = result.current();
    if (!sheet) return;
    settings = readOptions(settings, sheet);
    void compareNow(false);
  });
  byId("options").addEventListener("submit", (e) => e.preventDefault());
  byId("reset").addEventListener("click", () => {
    clearOptions();
    settings = {};
    void compareNow(false);
  });
  for (const id of ["options", "save"]) {
    byId(id).addEventListener("toggle", () => {
      const button = byId(`${id}-button`).getBoundingClientRect();
      const menu = byId(id);
      menu.style.left = `${Math.max(16, Math.min(button.right - menu.offsetWidth, innerWidth - menu.offsetWidth - 16))}px`;
      menu.style.top = `${Math.max(16, Math.min(button.bottom + 6, innerHeight - menu.offsetHeight - 16))}px`;
    });
  }
  // Someone who opened it from a folder has the page already.
  byId("keep").hidden = location.protocol === "file:";

  for (const side of SIDES) {
    void run("use", side, books[side]!);
    showBook(side);
  }
  void compareNow(true);
}

// The same script runs twice: as the page, and in the background to do the work.
if (typeof document === "undefined") serve(self as never);
else startPage(document.currentScript?.textContent ?? "");
