import { LATIN, OTHERS } from "./languages.ts";

/** Turns the bytes of a text file into text. Most files do not say how they were saved. */
export function decodeText(data: Uint8Array): string {
  if (data[0] === 0xff && data[1] === 0xfe) return decodeAs("utf-16le", data);
  if (data[0] === 0xfe && data[1] === 0xff) return decodeAs("utf-16be", data);
  const wide = wideEncoding(data.subarray(0, 4096));
  if (wide) return decodeAs(wide, data);
  const text = decodeUtf8(data);
  if (text !== null) return text;
  const named = namedEncoding(data.subarray(0, 1024));
  if (named) return decodeAs(named, data);
  const words = specialWords(data);
  const good = words.filter((word) => decodeUtf8(word) !== null).length;
  return good >= words.length / 2 ? decodeLines(data) : decodeAs(guessEncoding(words), data);
}

/**
 * The characters for the bytes from 0x80. Some versions of Node read the usual Western files wrongly.
 * Browsers do not know the other two, which come from old programs and from "CSV (MS-DOS)" in Excel.
 */
const TABLES: Record<string, string> = {
  "windows-1252": "€\x81‚ƒ„…†‡ˆ‰Š‹Œ\x8dŽ\x8f\x90‘’“”•–—˜™š›œ\x9džŸ",
  ibm850: "ÇüéâäàåçêëèïîìÄÅÉæÆôöòûùÿÖÜø£Ø×ƒáíóúñÑªº¿®¬½¼¡«»░▒▓│┤ÁÂÀ©╣║╗╝¢¥┐└┴┬├─┼ãÃ╚╔╩╦╠═╬¤ðÐÊËÈıÍÎÏ┘┌█▄¦Ì▀ÓßÔÒõÕµþÞÚÛÙýÝ¯´\xad±‗¾¶§÷¸°¨·¹³²■\xa0",
  ibm852: "ÇüéâäůćçłëŐőîŹÄĆÉĹĺôöĽľŚśÖÜŤťŁ×čáíóúĄąŽžĘę¬źČş«»░▒▓│┤ÁÂĚŞ╣║╗╝Żż┐└┴┬├─┼Ăă╚╔╩╦╠═╬¤đĐĎËďŇÍÎě┘┌█▄ŢŮ▀ÓßÔŃńňŠšŔÚŕŰýÝţ´\xad˝˛ˇ˘§÷¸°¨˙űŘř■\xa0",
};

function decodeAs(encoding: string, data: Uint8Array): string {
  const table = TABLES[encoding];
  if (!table) return new TextDecoder(encoding).decode(data);
  const codes = Uint16Array.from(data);
  for (let i = 0; i < data.length; i++) if (data[i] >= 0x80) codes[i] = table.charCodeAt(data[i] - 0x80) || data[i];
  return new TextDecoder("utf-16le").decode(codes);
}

function decodeUtf8(data: Uint8Array): string | null {
  try {
    return new TextDecoder("utf-8", { fatal: true }).decode(data);
  } catch {
    return null;
  }
}

/** Recognises text with two bytes per character, because one of the two is zero for plain characters. */
function wideEncoding(sample: Uint8Array): string | null {
  let even = 0;
  let odd = 0;
  for (let i = 0; i < sample.length; i++) {
    // With two bytes per character, a line break would have a zero in the middle.
    if (sample[i] === 13 && sample[i + 1] === 10) return null;
    if (sample[i] !== 0) continue;
    if (i % 2 === 0) even++;
    else odd++;
  }
  const most = Math.max(even, odd);
  if (most < sample.length * 0.05 || Math.min(even, odd) > most * 0.2) return null;
  return odd > even ? "utf-16le" : "utf-16be";
}

/** Web pages and XML files often name their encoding at the top. */
function namedEncoding(top: Uint8Array): string | null {
  const name = /^\s*<[^]*?(?:encoding|charset)\s*=\s*["']?\s*([\w-]+)/i.exec(new TextDecoder().decode(top))?.[1];
  try {
    const { encoding } = new TextDecoder(name);
    return encoding.startsWith("utf") ? null : encoding;
  } catch {
    return null;
  }
}

/** Reads UTF-8 files that were cut off, or to which another program added lines in an older encoding. */
function decodeLines(data: Uint8Array): string {
  const lines: string[] = [];
  for (let start = 0; start < data.length; ) {
    const end = data.indexOf(10, start) + 1 || data.length;
    const line = data.subarray(start, end);
    lines.push(decodeUtf8(line) ?? decodeAs(end === data.length ? "utf-8" : "windows-1252", line));
    start = end;
  }
  return lines.join("");
}

/** Collects different words with special characters. The numbers next to them do not make them different. */
function specialWords(data: Uint8Array): Uint8Array[] {
  const words = new Map<string, Uint8Array>();
  let start = 0;
  let special = false;
  for (let i = 0; i <= data.length && words.size < 500; i++) {
    if (data[i] >= 0x80) special = true;
    // The second byte of a character is never below 0x30, so nothing is cut in half here.
    if (data[i] >= 0x30 && i - start < 100) continue;
    if (special) {
      const word = data.subarray(start, i);
      const key = decodeAs("windows-1252", word).replace(/\d+/g, "0");
      if (!words.has(key)) words.set(key, word);
    }
    start = i + 1;
    special = false;
  }
  return [...words.values()];
}

/** Finds the encoding that makes these words look least strange. */
function guessEncoding(words: Uint8Array[]): string {
  // "John’s" and "Mary’s" say the same about the encoding, so one word of each kind is enough.
  const kinds = new Map(words.map((word) => [decodeAs("windows-1252", word).replace(/[a-z\d]+/gi, "a"), word]));
  const samples = [...kinds.values()];
  const texts = new Map<string, string>();
  let best = "windows-1252";
  let least = Infinity;
  for (const languages of [LATIN, OTHERS]) {
    for (const [encodings, characters, rare] of languages) {
      const ranks = new Map([...characters].map((c, rank) => [c, rank]));
      for (const encoding of encodings) {
        const text = texts.get(encoding) ?? samples.map((word) => decodeAs(encoding, word)).join(" ");
        texts.set(encoding, text);
        // Files with only a few special characters are mostly Western, so the others need stronger signs.
        const start = encoding === "windows-1252" && !rare ? 0 : 5;
        const total = start + strangeness(text, ranks, languages === LATIN);
        if (total >= least) continue;
        least = total;
        best = encoding;
      }
    }
  }
  return best;
}

/** Signs from common to rare, and those of them that often stand between two letters. */
const SIGNS = "’–“”…•€®™‘—„，、。：（）°£©·²½×「」！？・\u00a0«»§³±µ¼¾´¥¢÷¹№¶†‡‰ƒ";
const INNER_SIGNS = "’–—·\u00a0";

const isPlainLetter = (c: string): boolean => /[a-z]/i.test(c);

/**
 * Adds up how unlikely the characters are in a language. The numbers are logarithms, tried out on
 * short texts in more than 30 languages: the character in place n of a list is about n times as rare as the first.
 */
function strangeness(text: string, ranks: Map<string, number>, latin: boolean): number {
  let sum = 0;
  let before = " ";
  let earlier = " ";
  for (const c of text) {
    const small = c.toLowerCase();
    const rank = ranks.get(small) ?? ranks.get(c);
    if (rank !== undefined) sum += Math.log(rank + 3) + (latin ? 2.5 : 1) + (c === small ? 0 : 2);
    else if (c < "\x80") sum += 3;
    else if (SIGNS.includes(c)) sum += Math.log(SIGNS.indexOf(c) + 3) + 2.5;
    else sum += c < "\xa0" || c === "\ufffd" ? 20 : 11;
    // In "W„sche", the sign must be a letter from another encoding.
    if (isPlainLetter(earlier) && isPlainLetter(c) && SIGNS.includes(before) && !INNER_SIGNS.includes(before)) sum += 8;
    // Hardly anyone writes a Russian or Chinese character right next to a plain letter.
    if (!latin && (rank === undefined ? isPlainLetter(c) && ranks.has(before.toLowerCase()) : isPlainLetter(before))) sum += 5;
    earlier = before;
    before = c;
  }
  return sum;
}
