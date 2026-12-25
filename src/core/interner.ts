import { plainNumber, tidyDate, tidyNumber, tidyTime } from "./value.ts";
import type { Value } from "./types.ts";

export interface TextRules {
  ignoreCase?: boolean;
  ignoreSpaces?: boolean;
}

/** True for texts such as "9:30" and "10:30", where a colon follows one to three characters. */
function mayBeTime(s: string): boolean {
  return s.charCodeAt(1) === 58 || s.charCodeAt(2) === 58 || s.charCodeAt(3) === 58;
}

/**
 * Gives equal values the same small number, so that rows can be compared quickly.
 * Zero always means empty.
 */
export class Interner {
  /** One example value for each id. */
  readonly values: Value[] = [null];
  private readonly numbers = new Map<number, number>();
  private readonly texts = new Map<string, number>();
  private readonly rules: TextRules;

  constructor(rules: TextRules = {}) {
    this.rules = rules;
  }

  id(value: Value): number {
    if (value === null) return 0;
    if (typeof value === "number") return this.numberId(value);
    if (typeof value === "boolean") return this.textId(value ? "TRUE" : "FALSE", value);
    let s = value;
    if (this.rules.ignoreSpaces) s = s.replace(/\s+/g, " ").trim();
    if (s === "") return 0;
    const n = plainNumber(s);
    if (n !== null) return this.numberId(n);
    const tidy = tidyDate(s) ?? (mayBeTime(s) ? tidyTime(s) : null);
    if (tidy) return this.textId(tidy, value);
    if (s.length === 4 || s.length === 5) {
      const upper = s.toUpperCase();
      if (upper === "TRUE" || upper === "FALSE") return this.textId(upper, value);
    }
    return this.textId(s, value);
  }

  private numberId(v: number): number {
    const tidy = tidyNumber(v);
    let id = this.numbers.get(tidy);
    if (id === undefined) {
      id = this.values.push(v) - 1;
      this.numbers.set(tidy, id);
    }
    return id;
  }

  private textId(s: string, value: Value): number {
    let key = s;
    if (/[^\x00-\x7f]/.test(key)) key = key.normalize("NFC");
    if (this.rules.ignoreCase) key = key.toLowerCase();
    let id = this.texts.get(key);
    if (id === undefined) {
      id = this.values.push(value) - 1;
      this.texts.set(key, id);
    }
    return id;
  }
}
