import { decodeText } from "./decode.ts";
import { DAMAGED, TOO_LARGE, TOO_OLD } from "./problems.ts";

/** Reads zip files, which is what .xlsx and .ods files are. */
export interface Zip {
  names: string[];
  has(name: string): boolean;
  /** The text of a file, or null when there is no such file. */
  text(name: string): Promise<string | null>;
}

interface Entry {
  name: string;
  /** Where the file starts, and its size there. */
  offset: number;
  packed: number;
  /** The size and the checksum after unpacking. */
  size: number;
  sum: number;
  method: number;
  locked: boolean;
}

export function isZip(data: Uint8Array): boolean {
  return data[0] === 0x50 && data[1] === 0x4b && (data[2] === 3 || data[2] === 5 || data[2] === 7);
}

/** Longer texts do not fit into a string in every browser. */
const LONGEST_TEXT = 2 ** 29 - 24;

/** Spreadsheets shrink a lot when they are packed, but a big one hardly ever shrinks more than this. */
const MOST_GROWTH = 250;
const ALWAYS_FINE = 200_000_000;

export function openZip(data: Uint8Array): Zip {
  const entries = readEntries(data);
  let total = 0;
  return {
    names: [...entries.values()].map((entry) => entry.name),
    has: (name) => entries.has(plainName(name)),
    text: async (name) => {
      const entry = entries.get(plainName(name));
      if (!entry) return null;
      // Opening a file takes time, even when it is small.
      total += entry.size + 50_000;
      if (entry.size > LONGEST_TEXT || total > Math.max(ALWAYS_FINE, data.length * MOST_GROWTH)) throw new Error(TOO_LARGE);
      return decodeText(await unpack(data, entry));
    },
  };
}

/** Programs disagree about slashes, capitals and special characters in these names. */
function plainName(name: string): string {
  const path = name.replace(/\\/g, "/").replace(/^(\.?\/)+/, "").toLowerCase();
  try {
    return decodeURIComponent(path);
  } catch {
    return path;
  }
}

function readEntries(data: Uint8Array): Map<string, Entry> {
  const view = new DataView(data.buffer, data.byteOffset, data.byteLength);
  const big = (at: number): number => Number(view.getBigUint64(at, true));
  // The list of files is announced at the very end, before an optional comment.
  let end = data.length - 22;
  const stop = Math.max(0, end - 65535);
  while (end >= stop && view.getUint32(end, true) !== 0x06054b50) end--;
  if (end < stop) throw new Error(DAMAGED);
  let count = view.getUint16(end + 10, true);
  let at = view.getUint32(end + 16, true);
  // Very large files keep these numbers in another place, and leave a note right before.
  if (end >= 20 && view.getUint32(end - 20, true) === 0x07064b50) {
    const place = big(end - 12);
    count = big(place + 32);
    at = big(place + 48);
  }
  const entries = new Map<string, Entry>();
  for (let n = 0; n < count; n++) {
    if (view.getUint32(at, true) !== 0x02014b50) throw new Error(DAMAGED);
    const nameEnd = at + 46 + view.getUint16(at + 28, true);
    const extraEnd = nameEnd + view.getUint16(at + 30, true);
    const entry: Entry = {
      name: new TextDecoder().decode(data.subarray(at + 46, nameEnd)),
      locked: (view.getUint16(at + 8, true) & 1) === 1,
      method: view.getUint16(at + 10, true),
      sum: view.getUint32(at + 16, true),
      packed: view.getUint32(at + 20, true),
      size: view.getUint32(at + 24, true),
      offset: view.getUint32(at + 42, true),
    };
    for (let extra = nameEnd; extra + 4 <= extraEnd; extra += 4 + view.getUint16(extra + 2, true)) {
      if (view.getUint16(extra, true) !== 1) continue;
      let next = extra - 4;
      if (entry.size === 0xffffffff) entry.size = big((next += 8));
      if (entry.packed === 0xffffffff) entry.packed = big((next += 8));
      if (entry.offset === 0xffffffff) entry.offset = big((next += 8));
    }
    entries.set(plainName(entry.name), entry);
    at = extraEnd + view.getUint16(at + 32, true);
  }
  return entries;
}

async function unpack(data: Uint8Array, entry: Entry): Promise<Uint8Array> {
  if (entry.locked) throw new Error("The file is protected with a password. Remove the password and save a copy.");
  if (entry.method !== 0 && entry.method !== 8) {
    throw new Error("The file is packed in an unusual way. Open it in Excel or LibreOffice and save it again.");
  }
  const view = new DataView(data.buffer, data.byteOffset, data.byteLength);
  if (view.getUint32(entry.offset, true) !== 0x04034b50) throw new Error(DAMAGED);
  const start = entry.offset + 30 + view.getUint16(entry.offset + 26, true) + view.getUint16(entry.offset + 28, true);
  const packed = data.subarray(start, start + entry.packed);
  if (entry.method === 8) return inflate(packed, entry);
  if (packed.length !== entry.size || checksum(packed) !== entry.sum) throw new Error(DAMAGED);
  return packed;
}

function checksum(data: Uint8Array): number {
  let sum = -1;
  for (const byte of data) {
    sum ^= byte;
    for (let k = 0; k < 8; k++) sum = (sum >>> 1) ^ (sum & 1 ? 0xedb88320 : 0);
  }
  return ~sum >>> 0;
}

/** Packed data never grows more than this. */
const HIGHEST_RATIO = 1032;

/** Unpacks data by dressing it up as a gzip file, because then the browser checks the size and the checksum. */
async function inflate(packed: Uint8Array, { size, sum }: Entry): Promise<Uint8Array> {
  if (typeof DecompressionStream === "undefined") throw new Error(TOO_OLD);
  if (size > packed.length * HIGHEST_RATIO) throw new Error(DAMAGED);
  const head = Uint8Array.of(0x1f, 0x8b, 8, 0, 0, 0, 0, 0, 0, 255);
  const tail = new DataView(new ArrayBuffer(8));
  tail.setUint32(0, sum, true);
  tail.setUint32(4, size, true);
  const gzip = new Blob([head, packed as Uint8Array<ArrayBuffer>, tail]);
  const reader = gzip.stream().pipeThrough(new DecompressionStream("gzip")).getReader();
  const out = new Uint8Array(size);
  let at = 0;
  try {
    for (let part = await reader.read(); !part.done; part = await reader.read()) {
      out.set(part.value, at);
      at += part.value.length;
    }
  } catch {
    reader.cancel().catch(() => {});
    throw new Error(DAMAGED);
  }
  return out;
}
