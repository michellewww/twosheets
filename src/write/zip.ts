/** Makes zip files, which is what .xlsx files are. */
export interface ZipPart {
  name: string;
  /** The text of the file, in as many pieces as you like. */
  text: string[];
}

const CRC_TABLE = new Uint32Array(256).map((_, n) => {
  let c = n;
  for (let k = 0; k < 8; k++) c = c & 1 ? (c >>> 1) ^ 0xedb88320 : c >>> 1;
  return c;
});

function checksum(chunks: Uint8Array[]): number {
  let c = 0xffffffff;
  for (const chunk of chunks) {
    for (let i = 0; i < chunk.length; i++) c = (c >>> 8) ^ CRC_TABLE[(c ^ chunk[i]) & 0xff];
  }
  return (c ^ 0xffffffff) >>> 0;
}

const encoder = new TextEncoder();

/** Works in blocks, because a very long text does not fit into a single string. */
function encode(text: string[]): Uint8Array<ArrayBuffer>[] {
  const out: Uint8Array<ArrayBuffer>[] = [];
  let block = "";
  for (const piece of text) {
    block += piece;
    if (block.length < 1_000_000) continue;
    out.push(encoder.encode(block));
    block = "";
  }
  out.push(encoder.encode(block));
  return out;
}

async function deflate(chunks: Uint8Array<ArrayBuffer>[]): Promise<Uint8Array<ArrayBuffer>> {
  const stream = new Blob(chunks).stream().pipeThrough(new CompressionStream("deflate-raw"));
  return new Uint8Array(await new Response(stream).arrayBuffer());
}

/** Writes numbers one after the other, each with its size in bytes. */
function record(...fields: [size: 2 | 4, value: number][]): Uint8Array<ArrayBuffer> {
  const view = new DataView(new ArrayBuffer(fields.reduce((sum, [size]) => sum + size, 0)));
  let at = 0;
  for (const [size, value] of fields) {
    if (size === 2) view.setUint16(at, value, true);
    else view.setUint32(at, value, true);
    at += size;
  }
  return new Uint8Array(view.buffer);
}

const NAMES_ARE_UTF8 = 0x0800;
const DEFLATED = 8;
/** 1 January 1980. A fixed date makes the same report the same file every time. */
const DATE = 0x0021;

export async function makeZip(parts: ZipPart[]): Promise<Uint8Array> {
  const files: Uint8Array[] = [];
  const directory: Uint8Array[] = [];
  let offset = 0;
  for (const part of parts) {
    const name = encoder.encode(part.name);
    const chunks = encode(part.text);
    const size = chunks.reduce((sum, chunk) => sum + chunk.length, 0);
    const packed = await deflate(chunks);
    const facts = record(
      [2, 20],
      [2, NAMES_ARE_UTF8],
      [2, DEFLATED],
      [2, 0],
      [2, DATE],
      [4, checksum(chunks)],
      [4, packed.length],
      [4, size],
      [2, name.length],
      [2, 0],
    );
    files.push(record([4, 0x04034b50]), facts, name, packed);
    directory.push(record([4, 0x02014b50], [2, 20]), facts, record([2, 0], [2, 0], [2, 0], [4, 0], [4, offset]), name);
    offset += 4 + facts.length + name.length + packed.length;
  }
  const length = directory.reduce((sum, piece) => sum + piece.length, 0);
  const end = record([4, 0x06054b50], [2, 0], [2, 0], [2, parts.length], [2, parts.length], [4, length], [4, offset], [2, 0]);

  const out = new Uint8Array(offset + length + end.length);
  let at = 0;
  for (const piece of [...files, ...directory, end]) {
    out.set(piece, at);
    at += piece.length;
  }
  return out;
}
