import { DAMAGED } from "./problems.ts";

/** Reads the container of old Office files. It works like a small disk: a folder, and files cut into sectors. */
export interface Ole {
  /** The file with this name at the top level, or null when there is none. */
  bytes(name: string): Uint8Array | null;
}

const ENTRY = 128;
const SMALL_SECTOR = 64;
/** Comes after the last sector of a file. */
const END = 0xfffffffe;

/** Puts a file together from its sectors. `next` says which sector follows each one. */
function join(sectors: Uint8Array, size: number, next: Uint32Array, start: number, length = sectors.length): Uint8Array {
  // The limit also ends chains that run in circles, as they can in a damaged file.
  const out = new Uint8Array(Math.min(length, sectors.length));
  let sector = start;
  let at = 0;
  for (; at < out.length && sector !== END; at += size) {
    const wanted = Math.min(size, out.length - at);
    const piece = sectors.subarray(sector * size, sector * size + wanted);
    if (piece.length < wanted) throw new Error(DAMAGED);
    out.set(piece, at);
    sector = next[sector];
  }
  return out.slice(0, at);
}

export function openOle(data: Uint8Array): Ole {
  const header = new DataView(data.buffer, data.byteOffset, data.byteLength);
  const number = (at: number): number => header.getUint32(at, true);
  const size = 1 << header.getUint16(30, true);
  if (size !== 512 && size !== 4096) throw new Error(DAMAGED);
  // The header takes the place of one sector, and sector 0 comes right after it.
  const sectors = data.subarray(size);
  const count = Math.ceil(sectors.length / size);

  // The table that says which sector follows is cut into sectors too.
  // The header lists the first 109 of them, and in big files the list goes on elsewhere.
  const needed = Math.ceil(count / (size / 4));
  const parts: number[] = [];
  for (let at = 76; at < 512; at += 4) parts.push(number(at));
  for (let list = number(68); list < count && parts.length < needed; ) {
    const last = (list + 2) * size - 4;
    for (let at = (list + 1) * size; at < last; at += 4) parts.push(number(at));
    list = number(last);
  }
  const table = new Uint8Array(needed * size).fill(255);
  parts.slice(0, needed).forEach((sector, n) => table.set(sectors.subarray(sector * size, (sector + 1) * size), n * size));
  const next = new Uint32Array(table.buffer);

  const folder = join(sectors, size, next, number(48));
  if (folder[66] !== 5) throw new Error(DAMAGED);
  const entries = new DataView(folder.buffer);
  const files = new Map<string, { start: number; length: number }>();
  // The folder is a tree. Only its top level counts, because charts and other things in a workbook can hold
  // workbooks of their own. A set visits every entry once, even when a damaged tree runs in circles.
  const ids = new Set([entries.getUint32(76, true)]);
  for (const id of ids) {
    const at = id * ENTRY;
    if (at >= folder.length) continue;
    const name = new TextDecoder("utf-16le").decode(folder.subarray(at, at + 64)).split("\0")[0];
    files.set(name.toLowerCase(), { start: entries.getUint32(at + 116, true), length: entries.getUint32(at + 120, true) });
    ids.add(entries.getUint32(at + 68, true)).add(entries.getUint32(at + 72, true));
  }

  return {
    bytes: (name) => {
      const file = files.get(name.toLowerCase());
      if (!file) return null;
      if (file.length >= number(56)) return join(sectors, size, next, file.start, file.length);
      // Small files are packed together into one big file, which has a table of its own.
      const pack = join(sectors, size, next, entries.getUint32(116, true), entries.getUint32(120, true));
      const nextSmall = new Uint32Array(join(sectors, size, next, number(60)).buffer);
      return join(pack, SMALL_SECTOR, nextSmall, file.start, file.length);
    },
  };
}
