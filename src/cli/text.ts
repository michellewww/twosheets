import { list } from "../core/summary.ts";

/** Control characters, and marks that turn the reading direction around. */
const UNSAFE = /[\x00-\x1f\x7f-\x9f\u2028\u2029\u202a-\u202e\u2066-\u2069]/g;

/** Text from a file on one line, without anything a terminal would take as a command. */
export function clean(text: string): string {
  return text
    .replace(/\r\n?|\n/g, "↵")
    .replace(/\t/g, "⇥")
    .replace(UNSAFE, (c) => `‹U+${c.charCodeAt(0).toString(16).toUpperCase().padStart(4, "0")}›`);
}

const letters = new Intl.Segmenter(undefined, { granularity: "grapheme" });

/** Chinese, Japanese and Korean characters and emoji, which take the room of two letters. */
const WIDE =
  /[\u1100-\u115f\u2e80-\ua4cf\uac00-\ud7a3\uf900-\ufaff\ufe30-\ufe6f\uff00-\uff60\uffe0-\uffe6\u{20000}-\u{3fffd}\ufe0f]|\p{Emoji_Presentation}/u;

/** How many columns of the terminal a text fills. */
export function textWidth(text: string): number {
  if (/^[\x20-\x7e]*$/.test(text)) return text.length;
  let total = 0;
  for (const { segment } of letters.segment(text)) total += WIDE.test(segment) ? 2 : 1;
  return total;
}

export function pad(text: string, width: number): string {
  return text + " ".repeat(Math.max(0, width - textWidth(text)));
}

export function cut(text: string, most: number): string {
  if (textWidth(text) <= most) return text;
  let out = "";
  let room = most - 1;
  for (const { segment } of letters.segment(text)) {
    room -= textWidth(segment);
    if (room < 0) break;
    out += segment;
  }
  return `${out}…`;
}

/** Shortens an old and a new text so that both fit on one line and the first difference stays in view. */
export function cutPair(old: string, now: string, most: number): [string, string] {
  const oldWidth = textWidth(old);
  const nowWidth = textWidth(now);
  if (oldWidth + nowWidth <= most) return [old, now];
  // A short text leaves its room to the other one.
  const half = Math.floor(most / 2);
  const oldRoom = Math.max(half, most - nowWidth);
  const nowRoom = Math.max(half, most - oldWidth);
  const room = Math.min(oldRoom, nowRoom);

  const a = [...old];
  const b = [...now];
  let same = 0;
  while (same < a.length && a[same] === b[same]) same++;
  const start = textWidth(a.slice(0, same).join("")) < room * 0.6 ? 0 : same - Math.floor(room / 4);
  const view = (all: string[], columns: number): string => cut(start > 0 ? `…${all.slice(start).join("")}` : all.join(""), columns);
  return [view(a, oldRoom), view(b, nowRoom)];
}

/** Names for a sentence: “A”, “B” and 3 more. */
export function quoted(names: string[], most = 10): string {
  const shown = names.slice(0, names.length > most ? most - 1 : most).map((name) => `“${clean(name)}”`);
  const rest = names.length - shown.length;
  return list(rest > 0 ? [...shown, `${rest} more`] : shown);
}
