import { currencyOf, tidyNumber } from "./value.ts";
import type { Value } from "./types.ts";

/** What is left of a format code without quoted text, colours and escapes. */
function bareCode(code: string): string {
  return code
    .replace(/"[^"]*"/g, "")
    .replace(/\\./g, "")
    .replace(/[_*]./g, "")
    .replace(/\[(?!h+\]|m+\]|s+\])[^\]]*\]/gi, "");
}

const dateFormats = new Map<string, { date: boolean; time: boolean; elapsed: boolean } | null>();

/** Says whether a number format shows a date, a time, both or neither. */
export function dateFormat(code: string): { date: boolean; time: boolean; elapsed: boolean } | null {
  let found = dateFormats.get(code);
  if (found === undefined) {
    const bare = bareCode(code.split(";")[0]);
    const elapsed = /\[(h+|m+|s+)\]/i.test(bare);
    const date = /[dy]/i.test(bare) || (/m/i.test(bare) && !/[hs]/i.test(bare));
    const time = /[hs]/i.test(bare);
    found = !/general/i.test(bare) && (date || time) ? { date, time, elapsed } : null;
    dateFormats.set(code, found);
  }
  return found;
}

const two = (n: number): string => String(n).padStart(2, "0");

/** Turns a spreadsheet's day count into ISO text. Returns null when it is not a real date. */
export function serialToText(serial: number, code: string, date1904: boolean): string | null {
  const shows = dateFormat(code);
  if (!shows || serial < 0 || serial > 2958466) return null;
  let ms = Math.round(serial * 86400000);
  const seconds = Math.round(ms / 1000) * 1000;
  // Day counts are not exact, so 13:45:00 may arrive as 13:44:59.9999.
  if (Math.abs(ms - seconds) <= 5) ms = seconds;
  const day = Math.floor(ms / 86400000);
  const inDay = ms - day * 86400000;
  const s = Math.floor(inDay / 1000) % 60;
  const minutes = Math.floor(inDay / 60000) % 60;
  const hours = Math.floor(inDay / 3600000);
  const fraction = inDay % 1000;
  const tail = (s || fraction ? `:${two(s)}` : "") + (fraction ? `.${String(fraction).padStart(3, "0").replace(/0+$/, "")}` : "");
  if (shows.elapsed) return `${two(day * 24 + hours)}:${two(minutes)}${tail}`;
  if (!shows.date && day === 0) return `${two(hours)}:${two(minutes)}${tail}`;
  // 1900 was not a leap year, but spreadsheets pretend it was.
  const offset = date1904 ? 24107 : day < 60 ? 25568 : 25569;
  const date = new Date((day - offset) * 86400000).toISOString().slice(0, 10);
  return inDay === 0 ? date : `${date} ${two(hours)}:${two(minutes)}${tail}`;
}

/** One part of a number format: "#,##0.00;(#,##0.00)" has one for positive and one for negative numbers. */
interface Section {
  /** [>=1000] in front of a part limits it to such numbers. */
  condition: ((v: number) => boolean) | null;
  prefix: string;
  suffix: string;
  /** What stands before the decimal point. Null marks a digit, text stands for itself, as in "000-0000". */
  whole: (string | null)[];
  /** Digits before the decimal point that are always shown, as in "00000". */
  least: number;
  /** Digits after the decimal point that are always shown. */
  fixed: number;
  /** Digits after the decimal point that are shown when needed. */
  most: number;
  thousands: boolean;
  scale: number;
  percent: boolean;
  /** Digits of the power of ten in "0.00E+00". */
  exponent: number;
}

const COMPARE: Record<string, (v: number, limit: number) => boolean> = {
  "<": (v, limit) => v < limit,
  "<=": (v, limit) => v <= limit,
  ">": (v, limit) => v > limit,
  ">=": (v, limit) => v >= limit,
  "=": (v, limit) => v === limit,
  "<>": (v, limit) => v !== limit,
};

/** Returns null for codes that show something else than a plain number, such as fractions. */
function parseSection(code: string): Section | null {
  const out: Section = {
    condition: null,
    prefix: "",
    suffix: "",
    whole: [],
    least: 0,
    fixed: 0,
    most: 0,
    thousands: false,
    scale: 1,
    percent: false,
    exponent: 0,
  };
  let afterDot = false;
  let commas = 0;
  const literal = (s: string): void => {
    if (out.whole.length > 0 || afterDot) out.suffix += s;
    else out.prefix += s;
  };
  for (let i = 0; i < code.length; i++) {
    const c = code[i];
    if (c === '"') {
      const end = code.indexOf('"', i + 1);
      literal(code.slice(i + 1, end < 0 ? code.length : end));
      i = end < 0 ? code.length : end;
    } else if (c === "\\") {
      literal(code[++i] ?? "");
    } else if (c === "_" || c === "*") {
      i++;
    } else if (c === "[") {
      const end = code.indexOf("]", i);
      if (end < 0) return null;
      const inside = code.slice(i + 1, end);
      const limit = /^([<>=]+)\s*(-?[\d.]+)$/.exec(inside);
      if (inside.startsWith("$")) literal(inside.slice(1).split("-")[0]);
      else if (limit && COMPARE[limit[1]]) out.condition = (v) => COMPARE[limit[1]](v, Number(limit[2]));
      i = end;
    } else if (c === "0" || c === "#" || c === "?") {
      if (commas) out.thousands = true;
      commas = 0;
      if (afterDot) {
        if (out.suffix) return null;
        out.most++;
        if (c === "0") out.fixed = out.most;
      } else {
        out.whole.push(...out.suffix, null);
        out.suffix = "";
        if (c === "0") out.least++;
      }
    } else if (c === "," && (out.whole.length > 0 || afterDot)) {
      commas++;
    } else if (c === ".") {
      if (afterDot) return null;
      afterDot = true;
    } else if (c === "%") {
      out.scale *= 100;
      out.percent = true;
      literal("%");
    } else if (c === "E" && /^E[+-]0+/.test(code.slice(i))) {
      out.exponent = /0+/.exec(code.slice(i))![0].length;
      i += out.exponent + 1;
    } else if (/[a-z/@]/i.test(c)) {
      return null;
    } else {
      literal(c);
    }
  }
  for (; commas > 0; commas--) out.scale /= 1000;
  // JavaScript cannot write more decimals.
  out.most = Math.min(out.most, 100);
  out.fixed = Math.min(out.fixed, 100);
  return out;
}

const sectionCache = new Map<string, (Section | null)[]>();

function sections(code: string): (Section | null)[] {
  let found = sectionCache.get(code);
  if (!found) {
    const parts: string[] = [];
    let start = 0;
    let quoted = false;
    for (let i = 0; i < code.length; i++) {
      if (code[i] === '"') quoted = !quoted;
      else if (code[i] === "\\") i++;
      else if (code[i] === ";" && !quoted) {
        parts.push(code.slice(start, i));
        start = i + 1;
      }
    }
    parts.push(code.slice(start));
    found = parts.map(parseSection);
    sectionCache.set(code, found);
  }
  return found;
}

/** Picks the part of a format that applies to a number, and says whether a minus is needed. */
function sectionFor(v: number, code: string): { section: Section | null; sign: string } {
  const all = sections(code);
  const minus = v < 0 ? "-" : "";
  if (all.some((s) => s?.condition)) return { section: all.find((s) => !s?.condition || s.condition(v)) ?? null, sign: minus };
  if (v < 0 && all.length > 1) return { section: all[1], sign: "" };
  if (v === 0 && all.length > 2) return { section: all[2], sign: "" };
  return { section: all[0], sign: minus };
}

const hasDigits = (s: Section): boolean => s.whole.length > 0 || s.most > 0;

/** Rounds halves away from zero, like spreadsheets do. */
function round(v: number, digits: number): number {
  const shifted = Number(`${tidyNumber(v)}e${digits}`);
  // Numbers as long as this have no digits left to round.
  if (!(Math.abs(shifted) < 1e21)) return v;
  return Number(`${Math.sign(shifted) * Math.round(Math.abs(shifted))}e${-digits}`);
}

function general(v: number): string {
  return String(tidyNumber(v)).replace("e", "E");
}

function scientific(v: number, section: Section): string {
  const [digits, power] = Math.abs(v).toExponential(section.most).split("e");
  return `${digits}E${power[0]}${power.slice(1).padStart(section.exponent, "0")}`;
}

/** Puts digits into a pattern like "000-0000", from right to left. */
function fillPattern(digits: string, pattern: (string | null)[]): string {
  let left = digits.length;
  let out = "";
  for (let n = pattern.length - 1; n >= 0; n--) {
    const text = pattern[n];
    if (text !== null) out = text + out;
    else if (left > 0) out = digits[--left] + out;
  }
  return digits.slice(0, left) + out;
}

/** Shows a number the way its spreadsheet does, for the common formats. */
export function formatNumber(v: number, code?: string): string {
  if (!code || code === "General" || !Number.isFinite(v)) return general(v);
  const { section, sign } = sectionFor(v, code);
  if (!section) return general(v);
  if (!hasDigits(section)) return section.prefix.trim() || general(v);
  if (section.exponent > 0) return (sign + section.prefix + scientific(v, section) + section.suffix).trim();
  let [whole, decimals = ""] = Math.abs(round(v * section.scale, section.most)).toFixed(section.most).split(".");
  while (decimals.length > section.fixed && decimals.endsWith("0")) decimals = decimals.slice(0, -1);
  if (whole === "0" && section.least === 0) whole = "";
  whole = whole.padStart(section.least, "0");
  if (section.whole.some((text) => text !== null)) whole = fillPattern(whole, section.whole);
  else if (section.thousands) whole = whole.replace(/\B(?=(\d{3})+$)/g, ",");
  const text = section.prefix + whole + (decimals && `.${decimals}`) + section.suffix;
  return (sign + text).trim() || general(v);
}

/** The text to show for a cell. */
export function display(value: Value, code?: string): string {
  if (value === null) return "";
  if (typeof value === "number") return formatNumber(value, code);
  if (typeof value === "boolean") return value ? "TRUE" : "FALSE";
  return value;
}

/** The number that people read on their screen: 99.999 shown as "100.00" is 100. */
export function shownNumber(v: number, code?: string): number {
  if (!code || code === "General") return v;
  const { section } = sectionFor(v, code);
  if (!section || !hasDigits(section)) return v;
  if (section.exponent > 0) return Number(v.toExponential(section.most));
  return tidyNumber(round(v * section.scale, section.most) / (section.percent ? 100 : 1));
}

/** The currency in a number format, or "" when it names none. */
export function formatCurrency(code?: string): string {
  const section = code ? sections(code)[0] : null;
  return section ? currencyOf(section.prefix) || currencyOf(section.suffix) || "" : "";
}

/** Column letters for a zero-based index: 0 is A, 26 is AA. */
export function columnLetters(index: number): string {
  let s = "";
  for (let n = index + 1; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
  return s;
}
