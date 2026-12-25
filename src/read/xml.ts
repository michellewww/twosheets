const NAMED: Record<string, string> = { lt: "<", gt: ">", amp: "&", quot: '"', apos: "'" };

/** Turns "&lt;" and "&#10;" back into the characters they stand for. All line breaks become "\n". */
export function unescapeXml(s: string): string {
  if (!/[&\r]/.test(s)) return s;
  return s.replace(/\r\n?|&(?:#x([0-9a-f]+)|#(\d+)|([a-z]+));/gi, (all, hex, dec, name) => {
    if (all[0] === "\r") return "\n";
    if (name) return NAMED[name.toLowerCase()] ?? all;
    const code = hex ? parseInt(hex, 16) : Number(dec);
    return code > 0 && code <= 0x10ffff ? String.fromCodePoint(code) : "";
  });
}

/** Pieces of a long text, and texts made of many pieces, take up a lot of memory. This makes a copy that does not. */
export const compact = (text: string): string => ` ${text}`.slice(1);

export type Tag = "open" | "close" | "empty";

/** Where the name and the value of an attribute start and end. */
interface Attribute {
  from: number;
  until: number;
  value: number;
  end: number;
}

/**
 * Walks through XML tag by tag without building a tree, which keeps big sheets fast.
 * Names are given without their prefix, because some programs write <x:row> for <row>.
 */
export class Xml {
  readonly source: string;
  name = "";
  kind: Tag = "open";
  /** Where the current tag starts and ends. */
  start = 0;
  end = 0;
  /** Where the name of the current tag ends, and where its attributes are, as soon as someone asks. */
  private nameEnd = 0;
  private attributes: Attribute[] | null = null;

  constructor(source: string) {
    this.source = source;
  }

  /** Moves to the next tag. Returns false at the end. */
  next(): boolean {
    const s = this.source;
    for (;;) {
      const start = s.indexOf("<", this.end);
      if (start < 0) return false;
      const first = s.charCodeAt(start + 1);
      if (first === 33 || first === 63) {
        this.end = this.markupEnd(start);
        continue;
      }
      this.start = start;
      let i = first === 47 ? start + 2 : start + 1;
      let from = i;
      let c = s.charCodeAt(i);
      while (c > 32 && c !== 62 && c !== 47) {
        if (c === 58) from = i + 1;
        c = s.charCodeAt(++i);
      }
      this.name = s.slice(from, i);
      this.nameEnd = i;
      this.attributes = null;
      let quote = 0;
      while (i < s.length) {
        c = s.charCodeAt(i);
        if (quote !== 0) {
          if (c === quote) quote = 0;
        } else if (c === 34 || c === 39) quote = c;
        else if (c === 62) break;
        i++;
      }
      this.end = i + 1;
      this.kind = first === 47 ? "close" : s.charCodeAt(i - 1) === 47 ? "empty" : "open";
      return true;
    }
  }

  /** True at the closing tag with this name. */
  closes(name: string): boolean {
    return this.kind === "close" && this.name === name;
  }

  /** The value of an attribute, by its name without a prefix. */
  attr(name: string): string | undefined {
    const s = this.source;
    this.attributes ??= this.findAttributes();
    for (const { from, until, value, end } of this.attributes) {
      if (until - from === name.length && s.startsWith(name, from)) return unescapeXml(s.slice(value, end));
    }
    return undefined;
  }

  private findAttributes(): Attribute[] {
    const s = this.source;
    const last = this.end - 1;
    const out: Attribute[] = [];
    let i = this.nameEnd;
    while (i < last) {
      let c = s.charCodeAt(i);
      if (c <= 32 || c === 47) {
        i++;
        continue;
      }
      let from = i;
      while (i < last && c !== 61 && c > 32) {
        if (c === 58) from = i + 1;
        c = s.charCodeAt(++i);
      }
      const until = i;
      while (i < last && s.charCodeAt(i) !== 34 && s.charCodeAt(i) !== 39) i++;
      const end = s.indexOf(s[i], i + 1);
      if (end < 0) break;
      out.push({ from, until, value: i + 1, end });
      i = end + 1;
    }
    return out;
  }

  /** The plain text between this tag and the next one. */
  text(): string {
    const s = this.source;
    let out = "";
    for (let at = this.end; ; at = this.markupEnd(at)) {
      const next = s.indexOf("<", at);
      out += unescapeXml(s.slice(at, next < 0 ? s.length : next));
      const first = next < 0 ? 0 : s.charCodeAt(next + 1);
      if (first !== 33 && first !== 63) return compact(out);
      at = next;
      if (s.startsWith("<![CDATA[", at)) out += s.slice(at + 9, this.markupEnd(at) - 3);
    }
  }

  /** The text of the current element and of everything inside it. */
  allText(): string {
    const { name, kind } = this;
    if (kind !== "open") return "";
    let out = this.text();
    while (this.next() && !this.closes(name)) out += this.text();
    return out;
  }

  /** Where a comment, an instruction or a piece of raw text ends. */
  private markupEnd(start: number): number {
    const s = this.source;
    const close = s.startsWith("<!--", start) ? "-->" : s.startsWith("<![CDATA[", start) ? "]]>" : s.startsWith("<?", start) ? "?>" : ">";
    const at = s.indexOf(close, start + 2);
    return at < 0 ? s.length : at + close.length;
  }

  /** Skips everything inside the current element. */
  skip(): void {
    if (this.kind !== "open") return;
    const { name } = this;
    for (let depth = 1; depth > 0 && this.next(); ) {
      if (this.name !== name) continue;
      if (this.kind === "open") depth++;
      else if (this.kind === "close") depth--;
    }
  }
}
