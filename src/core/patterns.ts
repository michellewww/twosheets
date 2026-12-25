import { accident } from "./accidents.ts";
import { display } from "./format.ts";
import { relativeFormula } from "./formulas.ts";
import type { Reading } from "./harmonise.ts";
import { isUnclear, isUnclearDate, tidyDate, tidyNumber, writtenAmount, writtenDate } from "./value.ts";
import type { DateOrder, DecimalMark } from "./value.ts";
import type { Pattern, Sheet, SheetDiff, Value } from "./types.ts";

interface Change {
  old: Value;
  now: Value;
  formatOld?: string;
  formatNow?: string;
}

/** What many changes have in common, and how many of them follow it. */
interface Rule {
  text: string;
  rows: number;
}

/** A rule has to explain at least this many changes, and this share of all changes in its column. */
const FEW = 3;
const SHARE = 0.2;

const upTo2 = new Intl.NumberFormat("en-US", { maximumFractionDigits: 2 });
const upTo6 = new Intl.NumberFormat("en-US", { maximumFractionDigits: 6 });

const times = (n: number, unit: string): string => `${upTo6.format(n)} ${unit}${n === 1 ? "" : "s"}`;

/** The value that occurs most often, and how often. */
function mostCommon<T>(list: T[]): [value: T | null, count: number] {
  const counts = new Map<T, number>();
  for (const v of list) counts.set(v, (counts.get(v) ?? 0) + 1);
  let best: [T | null, number] = [null, 0];
  for (const [v, n] of counts) if (n > best[1]) best = [v, n];
  return best;
}

function decimals(v: number): number {
  return /\.(\d+)$/.exec(String(tidyNumber(v)))?.[1].length ?? 0;
}

/** Decimals as people see them, so that 9.90 has two. */
function shownDecimals(v: Value, format: string | undefined, mark: DecimalMark): number {
  if (typeof v !== "number") return (mark === "." ? /\.(\d+)/ : /,(\d+)/).exec(String(v))?.[1].length ?? 0;
  return Math.max(/\.(\d+)/.exec(display(v, format))?.[1].length ?? 0, decimals(v));
}

interface Step {
  old: number;
  now: number;
  /** Decimals that the new number shows. */
  digits: number;
  isPercent: boolean;
  /** True when nobody can tell whether these are thousands or a bit more than one. */
  isGuess: boolean;
}

function toStep({ old, now, formatOld, formatNow }: Change, { marks, isOpen }: Reading): Step | null {
  const isGuess = (v: Value): boolean => isOpen && typeof v === "string" && isUnclear(v);
  // When all guesses are read as thousands, at least the percentages between them are right.
  const markOf = (v: Value, mark: DecimalMark): DecimalMark => (!isGuess(v) ? mark : String(v).includes(".") ? "," : ".");
  const read = (v: Value, mark: DecimalMark): number | null => {
    if (typeof v !== "string") return typeof v === "number" ? tidyNumber(v) : null;
    return writtenAmount(v, markOf(v, mark))?.value ?? null;
  };
  const x = read(old, marks[0]);
  const y = read(now, marks[1]);
  if (x === null || y === null || isGuess(old) !== isGuess(now)) return null;
  const isPercent = [`${formatOld}${old}`, `${formatNow}${now}`].every((s) => s.includes("%"));
  return { old: x, now: y, digits: shownDecimals(now, formatNow, markOf(now, marks[1])), isPercent, isGuess: isGuess(old) };
}

/** The same amount more or less everywhere, such as "up 5". */
function amountRule(steps: Step[]): Rule | null {
  const [step, rows] = mostCommon(steps.map((s) => Number((s.now - s.old).toFixed(Math.min(12, Math.max(decimals(s.old), decimals(s.now)))))));
  if (!step) return null;
  const size = Math.abs(step);
  const text = steps.every((s) => s.isPercent) ? times(tidyNumber(size * 100), "percentage point") : upTo6.format(size);
  return Number(size.toFixed(6)) === size ? { text: `${step > 0 ? "up" : "down"} ${text}`, rows } : null;
}

/** The same percentage or factor everywhere, such as "up 5%". New numbers may be off by `slack`, because they were rounded. */
function rateRule(steps: Step[], slack: number): Rule | null {
  const usable = steps.filter((s) => s.old > 0 && s.now > 0 && !s.isPercent);
  if (usable.length < FEW) return null;
  // The largest numbers show the exact percentage best.
  const largest = [...usable].sort((x, y) => y.old - x.old).slice(0, 25);
  const guess = largest.map((s) => s.now / s.old).sort((x, y) => x - y)[largest.length >> 1];
  const isDivided = guess <= 0.1;
  let rate = 1;
  let hits: Step[] = [];
  for (const digits of [2, 3, 4]) {
    const rounded = isDivided ? 1 / Number((1 / guess).toFixed(digits - 2)) : Number(guess.toFixed(digits));
    const found = usable.filter((s) => Math.abs(s.old * rounded - s.now) <= slack);
    if (found.length > hits.length) {
      rate = rounded;
      hits = found;
    }
  }
  // From 3 to 4 could be anything between 17% and 50%. Such rows may follow the rule, but they do not prove it.
  const proof = hits.filter((s) => Math.abs(s.now - s.old) >= 5 * slack).length;
  if (rate === 1 || proof < FEW || proof < hits.length * 0.5) return null;
  const by = upTo2.format(Math.abs(rate - 1) * 100);
  const text = isDivided ? `divided by ${upTo2.format(1 / rate)}` : rate >= 10 ? `multiplied by ${upTo2.format(rate)}` : `${rate > 1 ? "up" : "down"} ${by}%`;
  return { text, rows: hits.length };
}

function signRule(steps: Step[]): Rule {
  return { text: "plus and minus swapped", rows: steps.filter((s) => s.old !== 0 && s.now === -s.old).length };
}

/** The same number of days, months or years everywhere, such as "7 days later". */
function dateRule(changes: Change[], { orders, isOpen }: Reading): Rule | null {
  const read = (v: Value, order: DateOrder): string | null => {
    // Without a day after the 12th, nobody can tell 3 April from 4 March.
    if (typeof v !== "string" || (isOpen && isUnclearDate(v))) return null;
    return tidyDate(v) ?? writtenDate(v, order);
  };
  const days: number[] = [];
  const months: number[] = [];
  for (const { old, now } of changes) {
    const x = read(old, orders[0]);
    const y = read(now, orders[1]);
    if (!x || !y || x.slice(10) !== y.slice(10)) continue;
    days.push(Math.round((Date.parse(y.slice(0, 10)) - Date.parse(x.slice(0, 10))) / 86400000));
    if (x.slice(8, 10) === y.slice(8, 10)) months.push((Number(y.slice(0, 4)) - Number(x.slice(0, 4))) * 12 + Number(y.slice(5, 7)) - Number(x.slice(5, 7)));
  }
  const [day, sameDays] = mostCommon(days);
  const [month, sameMonths] = mostCommon(months);
  const direction = (n: number): string => (n > 0 ? "later" : "earlier");
  if (month && sameMonths >= sameDays) {
    const n = Math.abs(month);
    return { text: `${n % 12 === 0 ? times(n / 12, "year") : times(n, "month")} ${direction(month)}`, rows: sameMonths };
  }
  return day ? { text: `${times(Math.abs(day), "day")} ${direction(day)}`, rows: sameDays } : null;
}

/** A value that fits into a sentence. */
function short(text: string): string {
  const line = text.replace(/\s+/g, " ").trim();
  return line.length > 40 ? `${line.slice(0, 39)}…` : line;
}

/** Changes that lead to the same value, such as "open → closed", or "now closed" when the old values differ. */
function swapRules(changes: Change[]): Rule[] {
  const targets = new Map<string, { rows: number; from: Map<string, { change: Change; rows: number }> }>();
  for (const change of changes) {
    if (change.now === null) continue;
    const to = JSON.stringify(change.now);
    const target = targets.get(to) ?? { rows: 0, from: new Map() };
    targets.set(to, target);
    target.rows++;
    const swap = target.from.get(JSON.stringify(change.old)) ?? { change, rows: 0 };
    target.from.set(JSON.stringify(change.old), swap);
    swap.rows++;
  }
  const rules = [...targets.values()].flatMap(({ rows, from }) => {
    const [{ change }] = from.values();
    const now = short(display(change.now, change.formatNow));
    const isFilled = from.size === 1 && change.old === null;
    if (isFilled || (from.size > 1 && rows >= changes.length * 0.5)) return now ? [{ text: `now ${typeof change.now === "string" ? `“${now}”` : now}`, rows }] : [];
    return [...from.values()].flatMap(({ change: { old, now, formatOld, formatNow }, rows }) => {
      const shown = [short(display(old, formatOld)), short(display(now, formatNow))];
      const [x, y] = shown[0] === shown[1] ? [short(display(old)), short(display(now))] : shown;
      return x === y || !x || !y ? [] : [{ text: `${x} → ${y}`, rows }];
    });
  });
  return rules.sort((x, y) => y.rows - x.rows).slice(0, 3);
}

/** Changes that a program made by accident, each kind on its own, and the changes that remain. */
function splitAccidents(changes: Change[], all: number): [accidents: Rule[], rest: Change[]] {
  const kinds = changes.map((c) => accident(c.old, c.now));
  const counts = new Map<string, number>();
  for (const kind of kinds) if (kind) counts.set(kind, (counts.get(kind) ?? 0) + 1);
  const found = [...counts].filter(([, rows]) => rows >= FEW && rows >= all * SHARE);
  const names = new Set(found.map(([text]) => text));
  return [found.map(([text, rows]) => ({ text, rows })), changes.filter((_, i) => !names.has(kinds[i] ?? ""))];
}

/** The rules behind the new values of one column, the best one first. */
function valueRules(changes: Change[], all: number, reading: Reading): Rule[] {
  const isCommon = (rule: Rule | null): rule is Rule => rule !== null && rule.rows >= FEW && rule.rows >= all * 0.5;
  const swaps = swapRules(changes);
  const steps = changes.map((change) => toStep(change, reading)).filter((s) => s !== null);
  const digits = steps.reduce((most, s) => Math.max(most, s.digits), 0);
  const texts = changes.filter((c) => typeof c.old === "string" && typeof c.now === "string") as { old: string; now: string }[];
  const rules = [
    amountRule(steps.filter((s) => !s.isGuess)),
    rateRule(steps, 0.51 * 10 ** -digits),
    signRule(steps),
    dateRule(changes, reading),
    { text: "only capital letters differ", rows: texts.filter((c) => c.old.toLowerCase() === c.now.toLowerCase()).length },
  ].filter(isCommon);
  const best = rules.sort((x, y) => y.rows - x.rows)[0];
  // "19% → 21%" says more than "up 2 percentage points" when it covers the same cells.
  if (best && best.rows > (swaps[0]?.rows ?? 0)) return [best];
  const others = [
    { text: "newly filled", rows: changes.filter((c) => c.old === null).length },
    { text: "cleared", rows: changes.filter((c) => c.now === null).length },
  ];
  // "now yes" says more than "newly filled".
  return [...others.filter((rule) => isCommon(rule) && rule.rows > (swaps[0]?.rows ?? 0)), ...swaps];
}

/** Finds rules that explain many changes at once, so nobody has to read them one by one. `readings` says how to read each column. */
export function findPatterns(diff: SheetDiff, a: Sheet, b: Sheet, readings: (Reading | undefined)[]): Pattern[] {
  const values = new Map<number, Change[]>();
  const others = new Map<number, Map<string, Rule>>();
  for (const row of diff.rows) {
    for (const { kind, column } of row.cells) {
      if (kind === "result" || kind === "written" || diff.columns[column].changed < FEW) continue;
      const { a: ca, b: cb } = diff.columns[column];
      if (kind === "value") {
        const list = values.get(column) ?? [];
        if (list.length === 0) values.set(column, list);
        list.push({
          old: a.rows[row.a][ca] ?? null,
          now: b.rows[row.b][cb] ?? null,
          formatOld: a.formats?.[row.a]?.[ca],
          formatNow: b.formats?.[row.b]?.[cb],
        });
        continue;
      }
      const old = a.formulas?.[row.a]?.[ca];
      const now = b.formulas?.[row.b]?.[cb];
      let key: string = kind;
      let text = kind === "overwritten" ? "formula replaced by a fixed value" : "now a formula";
      if (old && now) {
        key = `${relativeFormula(old, a.rowNumbers[row.a], ca)} → ${relativeFormula(now, b.rowNumbers[row.b], cb)}`;
        text = old === now || old.length + now.length > 80 ? "same change to the formula" : `formula changed like =${old} → =${now}`;
      }
      const rules = others.get(column) ?? new Map<string, Rule>();
      others.set(column, rules);
      const rule = rules.get(key);
      if (rule) rule.rows++;
      else rules.set(key, { text, rows: 1 });
    }
  }
  const out: Pattern[] = [];
  diff.columns.forEach(({ changed }, column) => {
    const reading = readings[column];
    const [accidents, rest] = splitAccidents(values.get(column) ?? [], changed);
    const rules = [...accidents, ...(reading ? valueRules(rest, changed, reading) : []), ...(others.get(column)?.values() ?? [])];
    for (const rule of rules) if (rule.rows >= FEW && rule.rows >= changed * SHARE) out.push({ column, of: changed, ...rule });
  });
  return out.sort((x, y) => y.rows - x.rows);
}
