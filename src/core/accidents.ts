import { tidyDate, writtenDate } from "./value.ts";
import type { Value } from "./types.ts";

const MONTH = "(?:jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*";
/** Short codes that look like a day and a month: "MARCH1", "1-2", "10/12". */
const LIKE_DATE = new RegExp(`^(?:${MONTH}[ -]?\\d{1,2}|\\d{1,2}[ -]?${MONTH}|\\d{1,2}([/.-])\\d{1,2})$`, "i");
/** How spreadsheets show a date without its year: "1-Mar", "Mar-01". */
const SHORT_DATE = new RegExp(`^(?:\\d{1,2}-${MONTH}|${MONTH}-\\d{2})$`, "i");
/** What accents and quotes look like after UTF-8 text was opened as Western text: "Ã¼", "â€“". */
const BROKEN = /[ÂÃ][\u0080-\u00bf€‚ƒ„…†‡ˆ‰Š‹ŒŽ‘’“”•–—˜™š›œžŸ]|â€|\ufffd/;

const isDate = (s: string): boolean => tidyDate(s) !== null || writtenDate(s, "day") !== null || writtenDate(s, "month") !== null;

function lostZeros(old: string, now: string): boolean {
  return /^0\d/.test(old) && /^\d+$/.test(old) && now === old.replace(/^0+(?=\d)/, "");
}

/** "1339435690044604419" became 1339435690044600000 or 1.33944E+18. Excel cuts the digits off, other programs round. */
function lostDigits(old: string, now: string): boolean {
  if (!/^\d{10,}$/.test(old) || !/^\d(\.\d+)?e\+\d+$|^\d{16,}$/i.test(now)) return false;
  if (old.length > 15 && now === old.slice(0, 15).padEnd(old.length, "0")) return now !== old;
  const kept = now.replace(/e.*$/i, "").replace(".", "").replace(/0+$/, "").length;
  return kept < old.replace(/0+$/, "").length && Number(old).toPrecision(Math.max(1, kept)) === Number(now).toPrecision(Math.max(1, kept));
}

function becameDate(old: string, now: string): boolean {
  return LIKE_DATE.test(old) && !isDate(old) && (tidyDate(now) !== null || SHORT_DATE.test(now));
}

function swappedDate(old: string, now: string): boolean {
  const x = tidyDate(old) ?? writtenDate(old, "day");
  const y = tidyDate(now) ?? writtenDate(now, "day");
  if (!x || !y || x === y) return false;
  return `${x.slice(0, 5)}${x.slice(8, 10)}-${x.slice(5, 7)}${x.slice(10)}` === y;
}

function brokenLetters(old: string, now: string): boolean {
  const plain = (s: string, instead: string): string => s.replace(/[^\x00-\x7f]/g, instead);
  if (plain(old, "") === old || BROKEN.test(old)) return false;
  return BROKEN.test(now) ? plain(old, "") === plain(now, "") : plain(old, "?") === now;
}

/**
 * Names a change that nobody made on purpose. Programs cause them when they guess what a text means,
 * for example when Excel opens a CSV file.
 */
export function accident(old: Value, now: Value): string | null {
  if (old === null || now === null || typeof old === "boolean" || typeof now === "boolean") return null;
  if (typeof old === "string" && typeof now === "string" && old.replace(/\s+/g, "") === now.replace(/\s+/g, "")) return "only spaces differ";
  const x = String(old).trim();
  const y = String(now).trim();
  if (lostZeros(x, y)) return "leading zeros lost";
  if (lostZeros(y, x)) return "leading zeros added";
  if (lostDigits(x, y)) return "last digits lost";
  if (becameDate(x, y)) return "turned into dates";
  if (swappedDate(x, y)) return "day and month swapped";
  if (brokenLetters(x, y)) return "special letters broken";
  if (brokenLetters(y, x)) return "special letters repaired";
  return null;
}
