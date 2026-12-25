import { display, formatCurrency, shownNumber } from "./format.ts";
import { dateOrderHint, decimalHint, decimalsOf, isUnclear, isUnclearDate, plainNumber, readDate, splitNumber, tidyDate, tidyNumber, tidyTime, writtenAmount } from "./value.ts";
import type { DateOrder, DecimalMark } from "./value.ts";
import type { Value } from "./types.ts";

export type Reader = (value: Value, format?: string) => Value;

/** One column in one of the two files. */
export interface Side {
  values: Value[];
  /** The number format that belongs to each entry in `values`. */
  format: (n: number) => string | undefined;
  /** False for CSV files, which only hold what was on screen: "$1,234.50" or "1/31/2026". */
  typed: boolean;
}

/** Something about the old and the new file. */
export type Pair<T> = [a: T, b: T];

export interface Reading {
  /** How to read each side, so that equal values also look equal. */
  a?: Reader;
  b?: Reader;
  /** How each side writes decimals and dates. */
  marks: Pair<DecimalMark>;
  orders: Pair<DateOrder>;
  /** True when that is only a guess, because nothing tells whether "1,234" is a thousand or "03/04/2026" is in March. */
  isOpen: boolean;
  /** True when two different values say the same thing, as far as people can see. */
  agree: (x: Value, formatX: string | undefined, y: Value, formatY: string | undefined) => boolean;
}

interface Profile {
  numbers: number;
  dates: number;
  /** Texts that need reading, such as "$1,200.00", "12%", "1.234" or "31 Jan 2026". */
  written: number;
  currencies: number;
}

function profile(side: Side): Profile {
  const p: Profile = { numbers: 0, dates: 0, written: 0, currencies: 0 };
  const step = Math.max(1, Math.floor(side.values.length / 500));
  for (let n = 0; n < side.values.length; n += step) {
    const v = side.values[n];
    if (typeof v === "number") {
      p.numbers++;
      if (formatCurrency(side.format(n))) p.currencies++;
    }
    if (typeof v !== "string") continue;
    const amount = writtenAmount(v);
    if (amount) {
      p.numbers++;
      if (amount.currency) p.currencies++;
      if (plainNumber(v) === null || isUnclear(v)) p.written++;
    } else if (readDate(v, "day") || readDate(v, "month")) {
      p.dates++;
      if (!tidyDate(v)) p.written++;
    }
  }
  return p;
}

const LOOK_AT = 2000;

const comparable = (v: Value): Value => (typeof v === "number" ? tidyNumber(v) : v);

/** Counts how many values of one side also turn up on the other side. */
function hits(side: Side, read: Reader, known: Set<Value>): number {
  let n = 0;
  for (let i = 0; i < Math.min(side.values.length, LOOK_AT / 4); i++) {
    const v = read(side.values[i], side.format(i));
    if (v !== null && known.has(comparable(v))) n++;
  }
  return n;
}

/** Picks the way of reading that finds most values on the other side. The first one is the usual way and wins a tie. */
function bestWay(side: Side, ways: Reader[], known: Set<Value>): Reader {
  const found = ways.map((way) => hits(side, way, known));
  return ways[found.indexOf(Math.max(...found))];
}

function textReader(mark: DecimalMark, order: DateOrder, withCurrency: boolean): Reader {
  return (v) => {
    if (typeof v !== "string") return v;
    const amount = writtenAmount(v, mark);
    if (amount) return withCurrency && amount.currency ? `${amount.currency} ${amount.value}` : amount.value;
    return readDate(v, order)?.text ?? v;
  };
}

/** Everything the values of one side may mean when their texts are read in this way. */
function meanings(side: Side, read: Reader): Set<Value> {
  const known = new Set<Value>();
  side.values.slice(0, LOOK_AT).forEach((v, n) => {
    if (typeof v === "number") known.add(tidyNumber(v)).add(shownNumber(v, side.format(n)));
    else known.add(comparable(read(v)));
    if (typeof v === "string" && tidyDate(v)) known.add(v.slice(0, 10));
  });
  return known;
}

const both = <T, U>([a, b]: Pair<T>, f: (one: T) => U): Pair<U> => [f(a), f(b)];

/** The way that most texts speak for, if any. */
function majority<T>(hints: (T | null)[], ways: Pair<T>): T | undefined {
  const [x, y] = both(ways, (way) => hints.filter((hint) => hint === way).length);
  return x === y ? undefined : ways[x > y ? 0 : 1];
}

/**
 * Decides between two ways to read a column. Always for a whole column, never cell by cell: some texts leave
 * no doubt ("12,5", "31/01/2026"). When a file has none of them, the way that makes most values equal is right.
 */
function decide<T>([a, b]: Pair<Side>, ways: Pair<T>, hints: Pair<T | undefined>, expected: Pair<T>, reader: (way: T) => Reader): Pair<T> {
  const score = ([x, y]: Pair<T>): number => (a.typed ? hits(b, reader(y), meanings(a, reader(x))) : hits(a, reader(x), meanings(b, reader(y))));
  // That both files are written in different ways needs proof, because a few equal values may be a coincidence.
  const proof = 1 + Math.min(a.values.length, b.values.length, LOOK_AT / 4) * 0.1;
  let best = expected;
  let most = score(expected);
  for (const x of hints[0] ? [hints[0]] : ways) {
    for (const y of hints[1] ? [hints[1]] : ways) {
      const found = score([x, y]) - (x === y ? 0 : proof);
      if (found > most) [best, most] = [[x, y], found];
    }
  }
  return best;
}

/** The decision for both files. It stays open when nothing but habit speaks for it. */
interface Decision<T> {
  ways: Pair<T>;
  isOpen: boolean;
}

/** The number of decimals in a column. Undefined when it varies, or when all numbers look like "1,234". */
function fixedDecimals(sides: Pair<Side>, texts: string[]): number | undefined {
  const shown = sides.flatMap(({ values, format }) => values.slice(0, LOOK_AT).flatMap((v, n) => (typeof v === "number" ? [display(v, format(n))] : [])));
  const counts = new Set([...shown.map((s) => /\.(\d+)/.exec(s)?.[1].length ?? 0), ...texts.map(decimalsOf).filter((n) => n !== null)]);
  return counts.size === 1 ? [...counts][0] : undefined;
}

/** Decides whether 1,234 is a thousand or a bit more than one. */
function decimalMarks(sides: Pair<Side>, texts: Pair<string[]>): Decision<DecimalMark> {
  const numbers = both(texts, (list) => list.filter((s) => splitNumber(s, ".")));
  const ways: Pair<DecimalMark> = [".", ","];
  const hints = both(numbers, (list) => majority(list.map(decimalHint), ways));
  // Most people compare files from the same program, which writes both in the same way.
  const known = hints[0] ?? hints[1];
  const unclear = both(numbers, (list) => list.filter(isUnclear));
  const all = unclear.flat();
  if (all.length === 0) return { ways: [hints[0] ?? known ?? ".", hints[1] ?? known ?? "."], isOpen: false };

  const isMoney = all.some((s) => writtenAmount(s)?.currency);
  // "1.234 €" and "$1,234" are thousands. In "$1.234" the sign speaks for decimals, but money hardly ever has three.
  const isClearMoney = isMoney && all.every((s) => /^\D*\d+,/.test(s) === /^-?[^\d-]/.test(s));
  const useDots = (list: string[]): boolean => list.filter((s) => s.includes(".")).length > list.length / 2;
  // One number alone does not show how its file is written. Someone may have corrected it.
  const dots = isClearMoney || unclear.every((list) => list.length > 1) ? both(unclear, useDots) : both(unclear, () => useDots(all));
  // The numbers of a column have the same decimals. So next to "950", a "1.234" is a thousand, and next to "0.125" it is not.
  const decimals = fixedDecimals(sides, numbers.flat());
  const areThousands = decimals === 0 || (!known && (isMoney || dots[0] !== dots[1]));
  const guess = (hasDots: boolean): DecimalMark => {
    if (decimals === 3) return hasDots ? "." : ",";
    if (areThousands) return hasDots ? "," : ".";
    return known ?? ".";
  };
  const expected: Pair<DecimalMark> = [hints[0] ?? guess(dots[0]), hints[1] ?? guess(dots[1])];
  const reader = (mark: DecimalMark): Reader => (v) => (typeof v === "string" ? (splitNumber(v, mark)?.value ?? null) : v);
  return { ways: decide(sides, ways, hints, expected, reader), isOpen: !known && decimals !== 0 && decimals !== 3 && !isClearMoney };
}

/** Decides whether 03/04/2026 is in March or in April. */
function dateOrders(sides: Pair<Side>, texts: Pair<string[]>): Decision<DateOrder> {
  const ways: Pair<DateOrder> = ["day", "month"];
  const hints = both(texts, (list) => majority(list.map(dateOrderHint), ways));
  const known = hints[0] ?? hints[1];
  const expected: Pair<DateOrder> = [hints[0] ?? known ?? "day", hints[1] ?? known ?? "day"];
  if (!texts.flat().some(isUnclearDate)) return { ways: expected, isOpen: false };
  const reader = (order: DateOrder): Reader => (v) => (typeof v === "string" ? (readDate(v, order)?.text ?? null) : v);
  return { ways: decide(sides, ways, hints, expected, reader), isOpen: !known };
}

/** "1,234.5 kg" in the notation of the other file: "1.234,5 kg". */
const inNotation = (shown: string, mark: DecimalMark): string => (mark === "." ? shown : shown.replace(/[.,](?=\d)/g, (c) => (c === "." ? "," : ".")));

/**
 * A workbook knows more than a CSV file shows: hidden decimals, seconds, the year of "5-Jan".
 * This reads its values the way they look in the CSV file, which writes decimals with `mark`.
 */
function typedReader(side: Side, other: Side, readText: Reader, withCurrency: boolean, mark: DecimalMark): Reader {
  const known = new Set(other.values.slice(0, LOOK_AT).map((v) => comparable(readText(v))));
  const named = (v: number, format?: string): Value => {
    const currency = withCurrency ? formatCurrency(format) : "";
    return currency ? `${currency} ${v}` : v;
  };
  const onNumbers = (read: (v: number, format?: string) => Value): Reader => (v, format) => (typeof v === "number" ? read(v, format) : v);
  const number = bestWay(
    side,
    [
      onNumbers((v, format) => named(tidyNumber(v), format)),
      onNumbers((v, format) => named(shownNumber(v, format), format)),
      onNumbers((v, format) => inNotation(display(v, format), mark)),
    ],
    known,
  );
  const cut = (from: number, to: number): Reader => (v) => (typeof v === "string" && tidyDate(v) ? v.slice(from, to) : v);
  const date = bestWay(side, [cut(0, 30), cut(0, 10), cut(0, 16), cut(0, 7), cut(5, 10)], known);
  return (v, format) => (typeof v === "number" ? number(v, format) : date(readText(v)));
}

const SCIENTIFIC = /^-?\d(?:\.(\d+))?E[+-]\d{2,3}$/i;

/** "5.0 kg" and "5.0kg" are the same, but "10 20" is not 1020. */
const withoutSpaces = (s: string): string => s.trim().replace(/(\D)\s+|\s+(?=\D)/g, "$1").replace(/\s+/g, " ");

/** True when a file that only holds what was on screen could show this number as this text. */
function showsNumber(v: number, format: string | undefined, text: string, mark: DecimalMark): boolean {
  const amount = writtenAmount(text, mark);
  if (!amount) {
    const power = SCIENTIFIC.exec(text.trim().replace(",", "."));
    if (power) return Number(v.toPrecision((power[1]?.length ?? 0) + 1)) === Number(power[0]);
    const shown = display(v, format);
    const [expected, found] = [splitNumber(shown, "."), splitNumber(text, mark)];
    if (expected && found) return expected.value === found.value && expected.unit === found.unit;
    return withoutSpaces(shown) === withoutSpaces(text);
  }
  const currency = formatCurrency(format);
  if (currency && amount.currency && currency !== amount.currency) return false;
  if (tidyNumber(v) === amount.value) return true;
  // 0.125 is shown as "13%", but 0.13 without a percent sign is another number.
  if (shownNumber(v, format) === amount.value && text.includes("%") === (format ?? "").includes("%")) return true;
  // Without a format, spreadsheets cut long numbers off after 10 or 11 characters.
  const digits = text.replace(/\D/g, "").replace(/^0+/, "").length;
  return text.trim().length >= 10 && digits >= 9 && digits <= 15 && Number(v.toPrecision(digits)) === amount.value;
}

/** TRUE and FALSE, as spreadsheets write them in English, German, French, Spanish, Italian, Portuguese and Dutch. */
const YES = /^(true|wahr|vrai|verdadero|vero|verdadeiro|waar)$/i;
const NO = /^(false|falsch|faux|falso|onwaar)$/i;

const showsFlag = (v: boolean, text: string): boolean => (v ? YES : NO).test(text.trim());

/** True when the text shows this date or time, or at least the part of it that people see. */
function showsDate(full: string, text: string, order: DateOrder): boolean {
  const date = readDate(text, order);
  if (date) return tidyDate(full) !== null && full.startsWith(date.text, date.from);
  const time = tidyTime(text.trim());
  return time !== null && (tidyTime(full)?.startsWith(time) ?? false);
}

/**
 * A CSV file holds what was on screen ("$1,234.50", "1/31/2026") while a workbook holds the
 * real number or date. This finds out how to read both sides of a column, so that equal
 * values compare as equal and all others do not.
 */
export function harmonise(a: Side, b: Side): Reading {
  const p = profile(a);
  const q = profile(b);
  const mixed = a.typed !== b.typed;
  const inBoth = (p.numbers > 0 && q.numbers > 0) || (p.dates > 0 && q.dates > 0);
  const readTexts = inBoth && p.written + q.written > 0;
  const sides: Pair<Side> = [a, b];
  const texts = both(sides, ({ values }) => (readTexts || mixed ? values.slice(0, LOOK_AT).filter((v) => typeof v === "string") : []));
  const numbers = decimalMarks(sides, texts);
  const dates = dateOrders(sides, texts);
  const [marks, orders] = [numbers.ways, dates.ways];

  const agree: Reading["agree"] = (x, formatX, y, formatY) => {
    if (typeof x === "number" && typeof y === "string") return showsNumber(x, formatX, y, marks[1]);
    if (typeof y === "number" && typeof x === "string") return showsNumber(y, formatY, x, marks[0]);
    if (typeof x === "boolean" && typeof y === "string") return showsFlag(x, y);
    if (typeof y === "boolean" && typeof x === "string") return showsFlag(y, x);
    if (typeof x !== "string" || typeof y !== "string") return false;
    const m = writtenAmount(x, marks[0]);
    const n = writtenAmount(y, marks[1]);
    if (m && n) return m.value === n.value && (!m.currency || !n.currency || m.currency === n.currency);
    if (mixed) return a.typed ? showsDate(x, y, orders[1]) : showsDate(y, x, orders[0]);
    const from = readDate(x, orders[0]);
    const to = readDate(y, orders[1]);
    return from !== null && to !== null && from.text === to.text;
  };

  const reading: Reading = { marks, orders, isOpen: numbers.isOpen || dates.isOpen, agree };
  const withCurrency = p.currencies > 0 && q.currencies > 0;
  if (readTexts) {
    reading.a = textReader(marks[0], orders[0], withCurrency);
    reading.b = textReader(marks[1], orders[1], withCurrency);
  }
  const asIs: Reader = (v) => v;
  if (mixed && a.typed && p.numbers + p.dates > 0) reading.a = typedReader(a, b, reading.b ?? asIs, withCurrency, marks[1]);
  if (mixed && b.typed && q.numbers + q.dates > 0) reading.b = typedReader(b, a, reading.a ?? asIs, withCurrency, marks[0]);
  return reading;
}
