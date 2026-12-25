import { showCell, showChange } from "../index.ts";
import type { CellDiff, RowDiff } from "../index.ts";
import { columnLetters } from "../core/format.ts";
import { plural } from "../core/summary.ts";
import { h } from "./dom.ts";
import { layOut, loneText, SIGN, signOf, titleOf } from "./layout.ts";
import type { Layout, Table } from "./layout.ts";
import { shorten, wordDiff } from "./words.ts";
import type { Stretch } from "./words.ts";

/** One line of the grid: a row, rows that are folded away, a hint at more rows, or the number of lines that do not fit. */
export type Line = { row: number } | Fold | { more: string } | { rest: number };

interface Fold {
  from: number;
  to: number;
  /** There are changes among these rows, but not of the kind that was asked for. */
  others: boolean;
}

/** A cell of the grid. */
export interface Place {
  row: RowDiff;
  column: number;
  cell?: CellDiff;
}

const ROW = 30;
const EXTRA_ROWS = 6;
/** With fewer rows than this in the window, the page has to move as well. */
const ENOUGH_ROWS = 7;
const EXTRA_WIDTH = 300;
/** A column counts as seen when at least this much of it is in view. */
const SEEN = 40;
/** Up to this many characters, a cell has room for the old and the new text next to each other. */
const FITS_TWICE = 48;
/** Browsers cannot lay out taller elements. On sharp or zoomed screens the limit is reached earlier. */
const mostLines = (): number => Math.min(500_000, Math.floor(33_000_000 / (ROW * devicePixelRatio)));

interface Events {
  select(place: Place | null): void;
  /** The selected cell is in view now, as far as the grid itself is. */
  follow(): void;
  /** Where the visible part of the page ends: at the lower edge of the window, or above something that covers it. */
  bottom(): number;
  /** Someone wants to see the rows that this line stands for. */
  unfold(line: number): void;
  /** Someone asked for the next change (1) or the one before (-1). */
  step(direction: 1 | -1): void;
}

/** The room a text needs, in letters. Chinese, Japanese and Korean characters are twice as wide. */
const room = (text: string): number => text.length + (text.match(/[\u1100-\u11ff\u2e80-\ud7ff\uf900-\ufaff\uff00-\uff60]/g)?.length ?? 0);

export const isEdit = (cell: CellDiff): boolean => cell.kind !== "written" && cell.kind !== "result";

/** True when a cell is wide enough to show the first new word behind the text before it. */
function showsNew(words: Stretch[]): boolean {
  const first = words.findIndex((s) => !s.same);
  const before = words.slice(0, first + 1).reduce((sum, s) => sum + room(s.old), 0);
  return words[first].now === "" || before < FITS_TWICE * 0.8;
}

/** Shows a compared sheet. Only the visible part exists in the page, so size does not matter. */
export class Grid {
  private readonly host: HTMLElement;
  private readonly on: Events;
  private readonly head = h("div", { class: "head", role: "row", "aria-rowindex": 1 });
  private readonly body = h("div", { role: "rowgroup" });
  private readonly shown = new Map<number, HTMLElement>();
  private table: Table | null = null;
  private lines: Line[] = [];
  /** Tells which cells "next change" goes to. */
  private isStop = isEdit;
  /** The width of the grid when the columns got theirs. */
  private fittedTo = 0;
  private layout: Layout = { widths: [], lefts: [], right: [], frozen: 0, numberWidth: 0, sides: [] };
  private range = [0, 0];
  private active = { line: -1, column: 0 };
  private queued = false;
  private readonly words = new WeakMap<CellDiff, Stretch[] | null>();

  constructor(host: HTMLElement, on: Events) {
    this.host = host;
    this.on = on;
    host.style.setProperty("--row", `${ROW}px`);
    host.tabIndex = 0;
    host.setAttribute("role", "grid");
    host.setAttribute("aria-label", "Changes");
    this.body.style.position = "relative";
    host.addEventListener("scroll", () => this.queue(), { passive: true });
    host.addEventListener("keydown", (e) => this.key(e));
    host.addEventListener("click", (e) => this.click(e));
    new ResizeObserver(() => this.refit()).observe(host);
  }

  /** Shows a sheet. When only the lines changed, one of them stays where it is: the selected one or the first row in view. */
  show(table: Table, lines: Line[], empty: string, isStop = isEdit, still = this.lineInView()): void {
    const fresh = this.table?.d !== table.d;
    const [stillRow, activeRow] = [this.rowOf(still), this.rowOf(this.active.line)];
    const offset = still * ROW - this.host.scrollTop;
    this.table = table;
    this.isStop = isStop;
    const most = mostLines();
    this.lines = lines.length > most ? [...lines.slice(0, most - 1), { rest: lines.length - most + 1 }] : lines;
    if (fresh) {
      this.fit(table);
      this.active = { line: -1, column: 0 };
    } else {
      const line = this.lineOf(activeRow);
      this.active.line = this.rowOf(line) === activeRow ? line : -1;
    }
    this.host.setAttribute("aria-rowcount", String(this.lines.length + 1));
    this.host.setAttribute("aria-colcount", String(table.d.columns.length + 1));
    this.clear();
    if (this.lines.length === 0) {
      this.host.replaceChildren(h("p", { class: "empty" }, empty));
      this.body.style.height = "0";
    } else {
      this.body.style.height = `${this.lines.length * ROW}px`;
      this.host.replaceChildren(this.head, this.body);
    }
    if (fresh) this.host.scrollTo(0, 0);
    else this.host.scrollTop = this.lineOf(stillRow) * ROW - offset;
    this.render();
    this.on.select(this.current());
  }

  private fit(table: Table): void {
    this.layout = layOut(table, this.host);
    this.fittedTo = this.host.clientWidth;
  }

  /** Gives the columns new widths when there is clearly more or less room, such as on a phone that was turned. */
  private refit(): void {
    if (this.table && Math.abs(this.host.clientWidth - this.fittedTo) > 40) {
      this.fit(this.table);
      this.clear();
    }
    this.queue();
  }

  /**
   * Goes to the next change in reading order, or to the one before. Returns false when there is none left.
   * Without a selected cell it starts from what is in view, and with `over` from the first or last line.
   */
  step(direction: 1 | -1, over = false): boolean {
    if (!this.table || this.lines.length === 0) return false;
    let { line, column } = this.active;
    if (over || line < 0) {
      const [first, last] = over ? [0, this.lines.length - 1] : this.visible();
      line = direction > 0 ? first : last;
      column = direction > 0 ? -1 : Infinity;
    }
    while (line >= 0 && line < this.lines.length) {
      const stops = this.stops(line);
      const next = direction > 0 ? stops.find((c) => c > column) : stops.findLast((c) => c < column);
      if (next !== undefined) {
        this.select(line, next);
        return true;
      }
      line += direction;
      column = direction > 0 ? -1 : Infinity;
    }
    return false;
  }

  /** Brings a column into view, for columns that were added, removed, renamed or moved. */
  goToColumn(column: number): void {
    this.select(Math.max(0, this.active.line, this.lines.findIndex((l) => "row" in l)), column);
  }

  private current(): Place | null {
    const line = this.lines[this.active.line];
    if (!this.table || !line || !("row" in line)) return null;
    const row = this.table.d.rows[line.row];
    const { column } = this.active;
    return { row, column, cell: row.cells.find((c) => c.column === column) };
  }

  /** The part of the grid that shows rows in the window, measured from its upper edge. When that is too small, the whole grid. */
  private view(): { top: number; bottom: number; isEnough: boolean } {
    const { clientHeight } = this.host;
    const edge = this.host.getBoundingClientRect().top;
    const top = Math.max(ROW, -edge);
    const bottom = Math.min(clientHeight, this.on.bottom() - edge);
    const isEnough = bottom - top >= Math.min(ENOUGH_ROWS * ROW, clientHeight - ROW);
    return isEnough ? { top, bottom, isEnough } : { top: ROW, bottom: clientHeight, isEnough };
  }

  /** False when the window shows only a few rows, or none. */
  isInView(): boolean {
    return this.view().isEnough;
  }

  /** The first and the last line that can be seen completely. */
  private visible(): [number, number] {
    const { top, bottom } = this.view();
    const { scrollTop } = this.host;
    const first = Math.ceil((scrollTop + top) / ROW) - 1;
    return [first, Math.min(this.lines.length - 1, Math.max(first, Math.floor((scrollTop + bottom) / ROW) - 2))];
  }

  /** The line to look at when others come or go: the selected one, or else the first row that can be seen. */
  private lineInView(): number {
    const [first, last] = this.visible();
    const { line } = this.active;
    if (line >= first && line <= last) return line;
    const row = this.lines.findIndex((l, i) => i >= first && i <= last && "row" in l);
    return row < 0 ? first : row;
  }

  /** The row that a line shows, or the first one that is folded away there. */
  private rowOf(line: number): number {
    const item = this.lines[line];
    if (!item) return -1;
    return "row" in item ? item.row : "from" in item ? item.from : -1;
  }

  /** The line that shows a row or stands for it. When the row is left out, the next one. */
  private lineOf(row: number): number {
    const line = this.lines.findIndex((l) => ("row" in l ? l.row >= row : "from" in l ? l.to > row : true));
    return line < 0 ? this.lines.length - 1 : line;
  }

  /** The columns worth stopping at in this line. */
  private stops(line: number): number[] {
    const item = this.lines[line];
    if (!this.table || !("row" in item)) return [];
    const row = this.table.d.rows[item.row];
    if (row.kind === "added" || row.kind === "removed") return [0];
    const cells = row.cells.filter(this.isStop).map((c) => c.column);
    return cells.length === 0 && row.moved ? [0] : cells;
  }

  select(line: number, column: number): void {
    if (!this.table) return;
    this.active = {
      line: Math.min(Math.max(line, 0), this.lines.length - 1),
      column: Math.min(Math.max(column, 0), this.table.d.columns.length - 1),
    };
    this.scrollToActive();
    this.clear();
    this.render();
    this.on.select(this.current());
    // The line about the cell takes its room from the grid.
    this.scrollToActive();
    this.on.follow();
  }

  private scrollToActive(): void {
    const { line, column } = this.active;
    if (line < 0) return;
    const { host } = this;
    const view = this.view();
    const top = (line + 1) * ROW - host.scrollTop;
    if (top < view.top) host.scrollTop -= view.top - top;
    else if (top + ROW > view.bottom) host.scrollTop += top + ROW - view.bottom;
    const { widths, lefts, frozen, numberWidth } = this.layout;
    if (column < frozen) return;
    const fixed = SIGN + numberWidth * 2 + (frozen ? widths[0] : 0);
    const left = lefts[column] - fixed;
    const width = host.clientWidth - fixed;
    if (left < host.scrollLeft) host.scrollLeft = left;
    else if (left + widths[column] > host.scrollLeft + width) host.scrollLeft = Math.min(left, left + widths[column] - width);
  }

  private key(e: KeyboardEvent): void {
    if (e.target !== this.host || e.ctrlKey || e.metaKey || e.altKey) {
      if (e.target !== this.host || !(e.ctrlKey || e.metaKey) || !["Home", "End"].includes(e.key)) return;
    }
    const { line, column } = this.active;
    const [first, until] = this.visible();
    const page = Math.max(1, until - first);
    const far = e.ctrlKey || e.metaKey;
    const last = this.layout.widths.length - 1;
    const moves: Record<string, () => void> = {
      ArrowDown: () => this.select(line + 1, column),
      ArrowUp: () => this.select(line - 1, column),
      ArrowRight: () => this.select(line, column + 1),
      ArrowLeft: () => this.select(line, column - 1),
      PageDown: () => this.select(line + page, column),
      PageUp: () => this.select(line - page, column),
      Home: () => this.select(far ? 0 : line, 0),
      End: () => this.select(far ? this.lines.length - 1 : line, last),
      n: () => this.on.step(1),
      p: () => this.on.step(-1),
      Enter: () => {
        if (line >= 0 && !("row" in this.lines[line])) this.on.unfold(line);
      },
    };
    const move = moves[e.key];
    if (!move) return;
    e.preventDefault();
    move();
  }

  private click(e: Event): void {
    const target = e.target as HTMLElement;
    const line = target.closest<HTMLElement>(".line");
    if (!line) return;
    const at = Number(line.dataset.line);
    if (!("row" in this.lines[at])) {
      if (target.closest("button")) this.on.unfold(at);
      this.host.focus({ preventScroll: true });
      return;
    }
    if (target.closest(".later")) return this.select(at, this.beyond(at)[0]);
    if (String(getSelection())) return;
    const cell = target.closest<HTMLElement>(".cell");
    this.select(at, cell ? Number(cell.dataset.column) : 0);
  }

  private queue(): void {
    if (this.queued) return;
    this.queued = true;
    requestAnimationFrame(() => {
      this.queued = false;
      this.render();
    });
  }

  private clear(): void {
    this.shown.clear();
    this.body.replaceChildren();
    this.range = [-1, -1];
  }

  /** The changes in a line that are too far to the right to be seen. */
  private beyond(line: number): number[] {
    const edge = this.host.scrollLeft + this.host.clientWidth - SEEN;
    return this.stops(line).filter((c) => this.layout.lefts[c] > edge);
  }

  /** Says how many changes each row has further to the right, because nothing else would show them. */
  private pointRight(): void {
    for (const [line, el] of this.shown) {
      const count = this.beyond(line).length;
      const text = count > 0 ? `${count} more ›` : "";
      const old = el.querySelector(".later");
      if ((old?.textContent ?? "") === text) continue;
      old?.remove();
      if (text) el.append(h("button", { type: "button", class: "later", tabindex: -1, "aria-hidden": true, title: "Show the next change in this row" }, text));
    }
  }

  private render(): void {
    if (!this.table || this.lines.length === 0) return;
    const { host } = this;
    const { widths, lefts, frozen } = this.layout;
    const from = host.scrollLeft - EXTRA_WIDTH;
    const until = host.scrollLeft + host.clientWidth + EXTRA_WIDTH;
    let first = frozen;
    while (first < widths.length && lefts[first] + widths[first] < from) first++;
    let last = first;
    while (last < widths.length && lefts[last] < until) last++;
    // Coarse steps, so that small sideways moves do not redraw everything.
    first -= (first - frozen) % 4;
    last = Math.min(widths.length, last + ((4 - (last % 4)) % 4));
    if (first !== this.range[0] || last !== this.range[1]) {
      this.clear();
      this.range = [first, last];
      this.drawHead();
    }
    const top = Math.max(0, Math.floor(host.scrollTop / ROW) - EXTRA_ROWS);
    const bottom = Math.min(this.lines.length, Math.ceil((host.scrollTop + host.clientHeight) / ROW) + EXTRA_ROWS);
    for (const [line, el] of this.shown) {
      if (line >= top && line < bottom) continue;
      el.remove();
      this.shown.delete(line);
    }
    for (let line = top; line < bottom; line++) {
      if (this.shown.has(line)) continue;
      const el = this.draw(line);
      this.shown.set(line, el);
      this.body.append(el);
    }
    this.pointRight();
    if (this.active.line >= 0) host.setAttribute("aria-activedescendant", "active-cell");
    else host.removeAttribute("aria-activedescendant");
  }

  private get total(): string {
    const { widths, lefts } = this.layout;
    return widths.length === 0 ? "100%" : `max(100%, ${lefts.at(-1)! + widths.at(-1)!}px)`;
  }

  private drawHead(): void {
    const { d } = this.table!;
    const [was, is] = this.layout.sides;
    const numbers = h("div", { class: "numbers", role: "columnheader", "aria-colindex": 1 }, h("span", { class: "sign" }), this.number(was, "was"), this.number(is, "is"));
    const fixed = h("div", { class: "fixed", role: "presentation" }, numbers);
    const cells = this.columns().map((c) => {
      const column = d.columns[c];
      const cell = h("div", { class: "cell", role: "columnheader", "aria-colindex": c + 2, title: titleOf(column) });
      this.place(cell, c);
      const letter = columnLetters(column.b < 0 ? column.a : column.b);
      // A column without a name is called by its letter, which need not stand there twice.
      if (column.name !== letter) cell.append(h("span", { class: "letter", "aria-hidden": true }, letter));
      if (column.kind === "renamed") {
        cell.classList.add("renamed");
        cell.append(h("del", {}, column.oldName), h("span", { class: "arrow" }, "→"), h("ins", {}, column.name));
      } else cell.append(column.name);
      const state = column.ignored ? "left out" : column.kind === "added" ? "added" : column.kind === "removed" ? "removed" : column.moved ? "moved" : "";
      if (column.kind === "added" || column.kind === "removed") cell.classList.add(column.kind);
      else if (column.moved) cell.classList.add("moved");
      if (column.ignored) cell.classList.add("ignored");
      if (state) cell.append(h("span", { class: "unseen" }, ` (${state})`));
      if (signOf(column)) cell.prepend(h("span", { "aria-hidden": true }, `${signOf(column)} `));
      return cell;
    });
    if (this.layout.frozen) fixed.append(cells.shift()!);
    this.head.style.width = this.total;
    this.head.replaceChildren(fixed, ...cells);
    this.body.style.width = this.total;
  }

  private number(text: string, kind = ""): HTMLElement {
    const el = h("span", { class: `number ${kind}` }, text);
    el.style.width = `${this.layout.numberWidth}px`;
    return el;
  }

  private columns(): number[] {
    const [first, last] = this.range;
    const out = this.layout.frozen ? [0] : [];
    for (let c = first; c < last; c++) out.push(c);
    return out;
  }

  private place(cell: HTMLElement, c: number): void {
    const { widths, lefts, right, frozen } = this.layout;
    cell.style.width = `${widths[c]}px`;
    if (c >= frozen) cell.style.left = `${lefts[c]}px`;
    if (right[c]) cell.classList.add("right");
  }

  private draw(at: number): HTMLElement {
    const line = this.lines[at];
    const el = h("div", { class: "line", role: "row", "aria-rowindex": at + 2, "data-line": at });
    el.style.transform = `translateY(${at * ROW}px)`;
    el.style.width = "100%";
    if (!("row" in line)) {
      el.classList.add("gap");
      if ("rest" in line) {
        el.append(h("div", { role: "gridcell", "aria-colspan": this.layout.widths.length + 1 }, h("span", { class: "rest" }, `${plural(line.rest, "more line")}. Browsers cannot show such a long list, so please use Find to get to them.`)));
        return el;
      }
      const text = "more" in line ? line.more : plural(line.to - line.from, line.others ? "other row" : "unchanged row");
      const button = h("button", { type: "button", tabindex: -1, title: "Show these rows" }, h("span", {}, text));
      const cell = h("div", { role: "gridcell", "aria-colspan": this.layout.widths.length + 1 }, button);
      if (at === this.active.line) {
        cell.id = "active-cell";
        button.classList.add("active");
      }
      el.append(cell);
      return el;
    }
    const { d, a, b } = this.table!;
    const row = d.rows[line.row];
    const [sign, words] =
      row.kind === "added" ? ["+", "Row added"] : row.kind === "removed" ? ["−", "Row removed"] : row.moved ? ["↕", "Row moved"] : row.kind === "changed" ? ["~", "Row changed"] : ["", ""];
    if (row.kind === "added" || row.kind === "removed") el.classList.add(row.kind);
    else if (row.moved) el.classList.add("moved");
    const numbers = h("div", { class: "numbers", role: "rowheader", "aria-colindex": 1 }, h("span", { class: "sign", "aria-hidden": true, title: words }, sign));
    if (words) numbers.append(h("span", { class: "unseen" }, `${words}, `));
    numbers.append(this.number(row.a < 0 ? "" : String(a.rowNumbers[row.a])), " ", this.number(row.b < 0 ? "" : String(b.rowNumbers[row.b])));
    const fixed = h("div", { class: "fixed", role: "presentation" }, numbers);
    const lone = loneText(this.table!, row);
    const cells = this.columns().map((c) => {
      const cell = this.drawCell(row, c, at);
      if (c === lone) {
        // It may run on over the empty cells next to it, as it does in a spreadsheet.
        cell.classList.add("lone");
        cell.style.minWidth = cell.style.width;
        cell.style.width = "max-content";
      }
      return cell;
    });
    if (this.layout.frozen) fixed.append(cells.shift()!);
    el.append(fixed, ...cells);
    return el;
  }

  private drawCell(row: RowDiff, c: number, line: number): HTMLElement {
    const { d, a, b } = this.table!;
    const column = d.columns[c];
    const el = h("div", { class: "cell", role: "gridcell", "aria-colindex": c + 2, "data-column": c });
    this.place(el, c);
    if (line === this.active.line && c === this.active.column) {
      el.id = "active-cell";
      el.classList.add("active");
      el.setAttribute("aria-selected", "true");
    }
    if (column.ignored) el.classList.add("ignored");
    const change = row.cells.find((x) => x.column === c);
    if (change && change.kind !== "written") {
      const { old, now } = showChange(d, row, change, a, b);
      const code = (text: string): string => (text.startsWith("=") && change.kind !== "result" ? "code" : "");
      const piece = (tag: "del" | "ins", text: string, look = ""): Node[] =>
        text ? [h("span", { class: "unseen" }, tag === "del" ? " was " : " now "), h(tag, { class: look, dir: "auto" }, text)] : [];
      el.classList.add(change.kind === "result" ? "calculated" : "edit");
      const words = change.kind === "result" ? null : this.wordsOf(change, old, now);
      if (words) {
        // Most of the text is the same, so show it once and mark the words that differ.
        el.dir = "auto";
        el.append(...words.flatMap((s) => (s.same ? [h("span", { class: code(now) }, s.now)] : [...piece("del", s.old, code(old)), ...piece("ins", s.now, code(now))])));
      } else {
        if (old && now && room(old) + room(now) > FITS_TWICE * 0.75) el.classList.add("pair");
        el.append(
          ...piece("del", old, code(old)),
          old && now ? h("span", { class: "arrow", "aria-hidden": true }, "→") : "",
          ...(now ? piece("ins", now, code(now)) : [h("span", { class: "unseen" }, " now empty")]),
        );
      }
      el.title = `${old || "empty"} → ${now || "empty"}`;
      return el;
    }
    const inNew = column.b >= 0 && row.b >= 0;
    const text = inNew ? showCell(b, row.b, column.b) : showCell(a, row.a, column.a);
    el.textContent = text;
    el.dir = "auto";
    if (text.length > 30) el.title = text;
    if (column.kind !== "same" && column.kind !== "renamed" && row.kind !== "added" && row.kind !== "removed" && text) el.classList.add(column.kind);
    if (change) {
      const { old, now } = showChange(d, row, change, a, b);
      el.classList.add("written");
      el.title = `Same value, written differently: ${old} and ${now}`;
    }
    return el;
  }

  private wordsOf(change: CellDiff, old: string, now: string): Stretch[] | null {
    let words = this.words.get(change);
    if (words === undefined) {
      const all = room(old) + room(now) > FITS_TWICE ? wordDiff(old, now) : null;
      const whole = all?.reduce((sum, s) => sum + room(s.old) + (s.same ? 0 : room(s.now)), 0) ?? 0;
      // A changed space or comma is easier to see in two whole texts.
      words = all?.some((s) => !s.same && /[\p{L}\p{N}]/u.test(s.old + s.now)) ? (whole > FITS_TWICE ? shorten(all, 14, 40) : all) : null;
      if (words && !showsNew(words)) words = null;
      this.words.set(change, words);
    }
    return words;
  }
}
