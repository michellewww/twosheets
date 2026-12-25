import { tidyDate, writtenDate, writtenNumber } from "../core/value.ts";

/** A stretch of text that both versions share, or one that was replaced. */
export interface Stretch {
  same: boolean;
  old: string;
  now: string;
}

const MOST_WORDS = 800;
// Chinese, Japanese and Thai do not put spaces between words, so there each character counts as one.
const NO_SPACES = "\\p{Script=Han}\\p{Script=Hiragana}\\p{Script=Katakana}\\p{Script=Thai}";
const WORDS = new RegExp(`\\s+|[${NO_SPACES}]\\p{M}*|[\\p{L}\\p{N}\\p{M}]+|.`, "gsu");
const IS_TEXT = new RegExp(`\\s|^=|[${NO_SPACES}]`, "u");

/**
 * Finds the words that differ between two versions of a text. Returns null when there is
 * nothing to gain: for numbers, dates and codes, or when the texts have too little in common.
 */
export function wordDiff(old: string, now: string): Stretch[] | null {
  const isText = (s: string): boolean => IS_TEXT.test(s) && writtenNumber(s) === null && !tidyDate(s) && !writtenDate(s, "day");
  if (!isText(old) || !isText(now)) return null;
  const x = old.match(WORDS) ?? [];
  const y = now.match(WORDS) ?? [];
  const shorter = Math.min(x.length, y.length);
  let start = 0;
  while (start < shorter && x[start] === y[start]) start++;
  let end = 0;
  while (end < shorter - start && x[x.length - 1 - end] === y[y.length - 1 - end]) end++;
  const pairs = sharedWords(x.slice(start, x.length - end), y.slice(start, y.length - end));
  if (!pairs) return null;
  const shared = [...x.slice(0, start), ...pairs.map(([p]) => x[p + start]), ...x.slice(x.length - end)];
  if (letters(shared) * 2.5 < Math.max(letters(x), letters(y))) return null;

  const out: Stretch[] = [];
  const add = (same: boolean, from: string, to: string): void => {
    if (!from && !to) return;
    const last = out.at(-1);
    if (last?.same === same) {
      last.old += from;
      last.now += to;
    } else out.push({ same, old: from, now: to });
  };
  const text = (words: string[], from: number, to: number): string => words.slice(from, to).join("");
  let i = 0;
  let j = 0;
  for (const [p, q] of [...Array.from({ length: start }, (_, k) => [k, k]), ...pairs.map(([p, q]) => [p + start, q + start]), ...Array.from({ length: end }, (_, k) => [x.length - end + k, y.length - end + k])]) {
    add(false, text(x, i, p), text(y, j, q));
    add(true, x[p], y[q]);
    i = p + 1;
    j = q + 1;
  }
  add(false, text(x, i, x.length), text(y, j, y.length));
  return joinSmallGaps(out);
}

/** How many of these words are more than a space. */
const letters = (words: string[]): number => words.reduce((n, w) => (/\S/.test(w) ? n + 1 : n), 0);

/** The longest list of words that both texts have in the same order, as pairs of positions. */
function sharedWords(x: string[], y: string[]): [number, number][] | null {
  if (x.length > MOST_WORDS || y.length > MOST_WORDS) return null;
  const wide = y.length + 1;
  const best = new Uint16Array((x.length + 1) * wide);
  for (let i = x.length - 1; i >= 0; i--) {
    for (let j = y.length - 1; j >= 0; j--) {
      best[i * wide + j] = x[i] === y[j] ? best[(i + 1) * wide + j + 1] + 1 : Math.max(best[(i + 1) * wide + j], best[i * wide + j + 1]);
    }
  }
  const pairs: [number, number][] = [];
  for (let i = 0, j = 0; i < x.length && j < y.length; ) {
    if (x[i] === y[j]) pairs.push([i++, j++]);
    else if (best[(i + 1) * wide + j] >= best[i * wide + j + 1]) i++;
    else j++;
  }
  return pairs;
}

/** Two changed words with only a space between them read better as one change. */
function joinSmallGaps(all: Stretch[]): Stretch[] {
  const out: Stretch[] = [];
  all.forEach((s, i) => {
    const last = out.at(-1);
    const gap = s.same && i > 0 && i < all.length - 1 && !/[\p{L}\p{N}]/u.test(s.now);
    if (last && !last.same && (gap || !s.same)) {
      last.old += s.old;
      last.now += s.now;
    } else out.push({ ...s });
  });
  return out;
}

/** Cuts long unchanged stretches, so that the changes and the words around them stay in view. */
export function shorten(all: Stretch[], before: number, after: number): Stretch[] {
  return all.map((s, i) => {
    if (!s.same) return s;
    const lead = i === 0 ? "" : s.now.slice(0, after);
    const tail = i === all.length - 1 ? "" : s.now.slice(-before);
    if (lead.length + tail.length + 12 >= s.now.length) return s;
    const text = `${lead}…${tail}`;
    return { same: true, old: text, now: text };
  });
}
