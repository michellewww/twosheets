import { plainNumber, readDate, tidyDate, tidyTime, writtenAmount } from "./value.ts";
import type { Sheet, Value } from "./types.ts";

/** Words that often name a column. They only help to decide unclear cases. */
const COLUMN_WORDS =
  /(^|[^\p{L}])(id|name|first|last|date|day|month|year|amount|price|cost|total|qty|quantity|e-?mail|phone|address|city|country|state|zip|postcode|status|type|category|description|title|notes?|comments?|sku|code|number|no\.|product|item|customer|company|department|role|unit|currency|url|created|updated|value|score|rate|region|team|owner|due|datum|preis|menge|betrag|nom|prix|quantit|fecha|precio|cantidad|nombre)([^\p{L}]|$)|名称|姓名|日期|价格|数量|编号|状态|金额|日付|価格|氏名/iu;

/** The word that makes a short text look like the name of a column. */
function columnWord(v: Value | undefined): string | undefined {
  return typeof v === "string" && v.trim().split(/\s+/).length <= 3 ? COLUMN_WORDS.exec(v)?.[0].toLowerCase() : undefined;
}

/** Texts such as "menu.title" and "form_name", which programs use as keys. */
const CODE = /\p{L}[._/]\p{L}/u;

/** Letters and digits only, so that "Order_ID" and "order id" look the same. */
export function simpleName(text: string): string {
  return text.toLowerCase().normalize("NFKC").replace(/[^\p{L}\p{N}]+/gu, "") || text.trim();
}

/** What a cell looks like. "code" is text with digits, "long" is a whole sentence, "link" is a web or mail address. */
type Kind = "none" | "number" | "date" | "flag" | "code" | "word" | "long" | "link";

/** Texts that only say that something is missing. */
const NOTHING = /^(n\/?a|none|null|nil|tbd|tba|unknown|[-–—?.]+)$/i;

function kindOf(v: Value | undefined): Kind {
  if (v === null || v === undefined) return "none";
  if (typeof v === "number") return "number";
  if (typeof v === "boolean") return "flag";
  const s = v.trim();
  if (s === "" || NOTHING.test(s)) return "none";
  if (/^(true|false)$/i.test(s)) return "flag";
  if (/^https?:|^\S+@\S+\.\S+$/.test(s)) return "link";
  if (s.length > 60) return "long";
  // An error such as #DIV/0! stands where a result should be.
  if (writtenAmount(s) || /^#[A-Z/0]+[!?]?$/.test(s)) return "number";
  if (!/\d/.test(s)) return "word";
  return tidyDate(s) || tidyTime(s) || readDate(s, "day") || readDate(s, "month") ? "date" : "code";
}

function numberOf(v: Value | undefined): number | null {
  return typeof v === "number" ? v : typeof v === "string" ? plainNumber(v.trim()) : null;
}

/** True when the numbers in a row only count, such as the years 2024, 2025, 2026 or the days 1, 2, 3. */
function countsUp(row: Value[]): boolean {
  const numbers = row.map(numberOf).filter((n) => n !== null);
  const steps = numbers.slice(1).map((n, k) => n - numbers[k]);
  if (steps.length === 0) return false;
  if (numbers.every((n) => Number.isInteger(n) && n >= 1900 && n <= 2100)) {
    return steps.every((d) => Math.abs(d) <= 1) && steps.some((d) => d !== 0);
  }
  return steps.every((d) => d === 1) && (numbers.length >= 5 || (numbers.length >= 3 && numbers[0] <= 1));
}

interface Candidate {
  row: number;
  /** How many cells below look different from their name. A row with the most of them is the best header. */
  support: number;
  /** False when nothing but its place speaks for the row. */
  strong: boolean;
}

/** Rows at the top that may hold the names, rows below that are looked at, and columns that are looked at. */
const TOP = 30;
const BELOW = 50;
const ACROSS = 200;

const median = (numbers: number[]): number => [...numbers].sort((x, y) => x - y)[numbers.length >> 1] ?? 0;

/** Finds rows that may hold the column names, at most one for each block between blank lines. */
function candidates(sheet: Sheet): Candidate[] {
  const rows = sheet.rows.slice(0, TOP + BELOW).map((row) => row.slice(0, ACROSS));
  const kinds = rows.map((row) => row.map(kindOf));
  const filled = kinds.map((row) => row.filter((k) => k !== "none").length);
  const wide = filled.filter((n) => n > 1);
  // Titles, sections and notes with a single text can outnumber the rows that show how wide the table is.
  const typical = median(filled) === 1 && wide.length >= filled.length * 0.25 ? median(wide) : median(filled);
  const out: Candidate[] = [];
  let widest = 0;
  let found = 0;
  let full = 0;

  for (let i = 0; i < Math.min(TOP, rows.length); i++) {
    const above = widest;
    const wideAbove = above >= filled[i];
    widest = Math.max(above, filled[i]);
    if (i > 0 && sheet.rowNumbers[i] - sheet.rowNumbers[i - 1] > 1) found = full = 0;
    // Below two full rows there is only data. But rows of two cells can also be facts above a table, such as "Region, North".
    const endsFacts = above === 2 && filled[i] > 2 && filled[i + 1] >= filled[i];
    const isData = full > 1 && !endsFacts;
    if (filled[i] >= typical) full++;
    // Until the next blank line, everything below a possible header is its data as well.
    if (isData || found >= filled[i]) continue;
    if (filled[i] === 0 || filled[i] < typical * 0.5 || (typical > 1 && filled[i] < 2)) continue;
    const counts = countsUp(rows[i]) && rows.slice(i + 1, i + 6).filter(countsUp).length < 2;
    const isName = (c: number): boolean => ["word", "code", "date", "long"].includes(kinds[i][c]) || (counts && kinds[i][c] === "number");
    const names = [...rows[i].keys()].filter(isName);
    const hasText = names.some((c) => kinds[i][c] !== "number") || kinds[i][0] === "none";
    if (names.length < filled[i] * 0.85 || !hasText) continue;

    // The rows that belong to this one end at a blank line, or where the same names come again.
    const below: number[] = [];
    for (let r = i + 1; r < Math.min(rows.length, i + 1 + BELOW); r++) {
      if (below.length > 0 && sheet.rowNumbers[r] - sheet.rowNumbers[r - 1] > 1) break;
      if (names.filter((c) => rows[r][c] === rows[i][c]).length >= Math.max(2, filled[i] * 0.5)) break;
      below.push(r);
    }

    let support = 0;
    let repeated = 0;
    let words = 0;
    // "Budget, Owner, Status" below each other on the left are the names in a form. "Item 1, Item 2" and "menu.title" are not.
    let isForm = false;
    for (const c of names) {
      const top = kinds[i][c];
      const cells = below.filter((r) => (kinds[r][c] ?? "none") !== "none");
      if (cells.some((r) => rows[r][c] === rows[i][c])) repeated++;
      const others = ["number", "date", "flag"].filter((kind) => kind !== top || counts);
      const ofKind = others.map((kind) => cells.filter((r) => kinds[r][c] === kind).length);
      const unlike = Math.max(...ofKind);
      if (unlike > 0 && unlike >= cells.length * 0.7) support += unlike + (others.includes(kinds[cells[0]][c]) ? 1 : 0);
      else if (["word", "long"].includes(top) && cells.length >= 3 && cells.every((r) => kinds[r][c] !== top)) support += cells.length * 0.5;
      if (c === names[0]) {
        const labels = cells.filter((r) => !CODE.test(String(rows[r][c]))).map((r) => columnWord(rows[r][c])).filter((word) => word !== undefined);
        const distinct = new Set(labels).size;
        isForm = distinct >= Math.max(1, cells.length * 0.3) && distinct >= labels.length * 0.5;
        if (isForm) continue;
      }
      if (columnWord(rows[i][c])) words++;
    }
    if (repeated > names.length * 0.2) continue;

    // Without a difference in kind, only the first full row can hold the names, and only short ones.
    const isFirst = !wideAbove && names.length === filled[i] && names.every((c) => kinds[i][c] !== "long");
    const alone = rows.length === 1;
    const strong = support > 0 || (isFirst && words >= Math.max(alone ? 2 : 1, filled[i] * 0.3));
    const isFull = filled[i] >= (kinds[i][0] === "none" ? typical - 1 : typical);
    const weak = isFirst && isFull && !alone && filled[i] > 1 && !isForm && new Set(rows[i]).size >= filled[i] * 0.5;
    if (!strong && !weak) continue;
    found = filled[i];
    out.push({ row: i, support, strong });
  }
  return out;
}

/** How much of one row's text also appears in the other row, from 0 to 1. */
function agreement(x: Value[], y: Value[]): number {
  const nameOf = (v: Value): string => {
    const text = String(v);
    return readDate(text, "day")?.text.slice(0, 7) ?? simpleName(text);
  };
  const names = (row: Value[]): Set<string> => new Set(row.filter((v) => kindOf(v) !== "none").map(nameOf));
  const a = names(x);
  const b = names(y);
  let shared = 0;
  for (const s of a) if (b.has(s)) shared++;
  return shared / Math.max(1, Math.min(a.size, b.size));
}

/** Finds the row near the top that agrees most with a header, or -1. */
function findRow(header: Value[], sheet: Sheet): number {
  let best = -1;
  let most = 0;
  sheet.rows.slice(0, TOP).forEach((row, i) => {
    const agree = agreement(header, row);
    if (agree >= 0.5 && agree > most) {
      most = agree;
      best = i;
    }
  });
  return best;
}

/** Finds the row with the column names in both sheets by what the cells look like. */
function guessHeaders(a: Sheet, b: Sheet): [number, number] {
  const x = candidates(a);
  const y = candidates(b);
  let best: { rows: [number, number]; score: number } | null = null;
  // With two tables below each other, both sheets have to take the names from the same one.
  for (const p of x) {
    for (const q of y) {
      const agree = agreement(a.rows[p.row], b.rows[q.row]);
      const score = agree * (1 + p.support + q.support);
      if (agree >= 0.5 && score > (best?.score ?? 0)) best = { rows: [p.row, q.row], score };
    }
  }
  if (best) return best.rows;

  const strongest = (list: Candidate[]): Candidate | undefined => list.filter((c) => c.strong).sort((p, q) => q.support - p.support)[0];
  const [old, now] = [strongest(x), strongest(y)];
  // One sheet may have extra lines on top, or data that hides its header. The other sheet can tell.
  const found: [number, number, number][] = [];
  if (old) found.push([old.row, findRow(a.rows[old.row], b), old.support]);
  if (now) found.push([findRow(b.rows[now.row], a), now.row, now.support]);
  const [other] = found.filter(([i, j]) => i >= 0 && j >= 0).sort((p, q) => q[2] - p[2]);
  if (other) return [other[0], other[1]];
  return old && now ? [old.row, now.row] : [-1, -1];
}

/**
 * Finds the row with the column names in both sheets. Returns -1 for both when there is none.
 * When the cells do not show it, columns that someone named in the settings (`wanted`) do.
 */
export function findHeaders(a: Sheet, b: Sheet, wanted: string[] = []): [number, number] {
  const guess = guessHeaders(a, b);
  if (guess[0] >= 0 || wanted.length === 0) return guess;
  const names = new Set(wanted.map(simpleName));
  const find = (sheet: Sheet): number => sheet.rows.slice(0, TOP).findIndex((row) => row.some((v) => v !== null && names.has(simpleName(String(v)))));
  const told: [number, number] = [find(a), find(b)];
  return Math.min(...told) >= 0 ? told : guess;
}
