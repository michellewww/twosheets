/**
 * Reads "1200", "-3.50" or ".5" as a number. Anything that may be a code stays text,
 * because losing a digit there would hide a real change: "007", "1E5", "+49151…",
 * and numbers with more than 15 digits, such as card numbers.
 */
export function plainNumber(s: string): number | null {
  const n = s.length;
  if (n === 0 || n > 24) return null;
  const start = s.charCodeAt(0) === 45 ? 1 : 0;
  let digits = 0;
  let significant = 0;
  let dot = false;
  for (let i = start; i < n; i++) {
    const c = s.charCodeAt(i);
    if (c === 46) {
      if (dot) return null;
      dot = true;
    } else if (c >= 48 && c <= 57) {
      digits++;
      if (significant > 0 || c !== 48) significant++;
    } else {
      return null;
    }
  }
  if (digits === 0 || significant > 15) return null;
  if (s.charCodeAt(start) === 48 && start + 1 < n && s.charCodeAt(start + 1) !== 46) return null;
  return Number(s) || 0;
}

/** Spreadsheets keep 15 digits, so 0.1 + 0.2 and 0.3 are the same number to them. */
export function tidyNumber(v: number): number {
  if (Number.isInteger(v) && v > -1e15 && v < 1e15) return v === 0 ? 0 : v;
  return Number(v.toPrecision(15));
}

const ISO_DATE = /^(\d{4}-\d{2}-\d{2})(?:[ T](\d{2}:\d{2})(?::(\d{2})(?:\.(\d+))?)?(Z)?)?$/;

/** One spelling for ISO dates: "2026-01-05T00:00:00" becomes "2026-01-05". */
export function tidyDate(s: string): string | null {
  if (s.length < 10 || s.charCodeAt(4) !== 45 || s.charCodeAt(7) !== 45) return null;
  const m = ISO_DATE.exec(s);
  if (!m) return null;
  const [, date, time, seconds = "00", fraction = "", zone = ""] = m;
  const rest = fraction.replace(/0+$/, "");
  if (!time || (time === "00:00" && seconds === "00" && !rest && !zone)) return date;
  const tail = seconds !== "00" || rest ? `:${seconds}${rest ? `.${rest}` : ""}` : "";
  return `${date} ${time}${tail}${zone}`;
}

const TIME = /^(-?)(\d{1,4}):([0-5]\d)(?::([0-5]\d)(?:[.,](\d+))?)?(?:\s?([ap])\.?m\.?)?$/i;

const two = (n: number): string => String(n).padStart(2, "0");

/** One spelling for times: "6:00:00" and "6:00 AM" become "06:00". */
export function tidyTime(s: string): string | null {
  const m = TIME.exec(s);
  if (!m) return null;
  const [, sign, hours, minutes, seconds = "00", fraction = "", half] = m;
  let h = Number(hours);
  if (half) {
    if (h < 1 || h > 12) return null;
    h = (h % 12) + (half.toLowerCase() === "p" ? 12 : 0);
  }
  const rest = fraction.replace(/0+$/, "");
  const tail = seconds !== "00" || rest ? `:${seconds}${rest ? `.${rest}` : ""}` : "";
  return `${sign}${two(h)}:${minutes}${tail}`;
}

/** The character in front of the decimals. */
export type DecimalMark = "." | ",";

const AROUND = "[^\\d\\s.,()%+−-]{1,4}\\.?";
const WRITTEN = new RegExp(`^(\\()?([-−])?(${AROUND})?\\s?(\\()?([-−])?(\\d[\\d.,'’\\s]*|[.,]\\d+)(%)?\\s?(${AROUND})?([-−])?(\\))?$`);
const GROUPED = /^([1-9]\d{0,2}(?:([.,'’\s])\d{3})(?:\2\d{3})*|[1-9]\d?(?:,\d\d)+,\d{3})(?:([.,])(\d+))?$/;
const UNGROUPED = /^\d*[.,]?\d+$|^\d+[.,]$/;
const UNCLEAR = /^[1-9]\d{0,2}[.,]\d{3}$/;

function readDigits(body: string, mark: DecimalMark): number | null {
  const grouped = GROUPED.exec(body);
  if (grouped && !(UNCLEAR.test(body) && body.includes(mark))) {
    const [, whole, separator = ",", decimalMark, decimals = ""] = grouped;
    if (decimalMark === separator) return null;
    return Number(`${whole.replace(/\D/g, "")}.${decimals}`);
  }
  // More than 15 digits make a code, such as a card number. Rounding it would hide a change.
  if (!UNGROUPED.test(body) || /^0\d|^\d{16}/.test(body)) return null;
  return Number(body.replace(",", "."));
}

/** Splits "$1,234.50" or "5 kg" into the number and the unit next to it. */
export function splitNumber(text: string, mark: DecimalMark): { value: number; unit: string } | null {
  const s = text.trim();
  if (s.length === 0 || s.length > 40) return null;
  const m = WRITTEN.exec(s);
  if (!m) return null;
  const [, open, minus, before = "", innerOpen, innerMinus, body, percent, after = "", lastMinus, close] = m;
  if (Boolean(open || innerOpen) !== Boolean(close) || (open && innerOpen) || (before && after)) return null;
  const digits = readDigits(body.trim(), mark);
  if (digits === null) return null;
  const size = percent ? digits * 0.01 : digits;
  return { value: tidyNumber(close || minus || innerMinus || lastMinus ? -size : size), unit: before || after };
}

/** Reads numbers the way people write them: "$1,234.50", "(12.5%)", "1.234,50 €", "5 kg". */
export function writtenNumber(text: string): number | null {
  return splitNumber(text, ".")?.value ?? null;
}

const CURRENCY_SIGNS: Record<string, string> = { $: "USD", US$: "USD", "€": "EUR", "£": "GBP", "¥": "JPY", "₹": "INR" };
const CURRENCY_NAMES = new Set(
  (
    "USD EUR GBP JPY CNY RMB CHF CAD AUD NZD SEK NOK DKK ISK PLN CZK HUF RON BGN TRY RUB UAH INR PKR BDT LKR KRW TWD HKD SGD MYR THB IDR PHP " +
    "VND ZAR NGN KES GHS EGP MAD ILS SAR AED QAR KWD BRL MXN ARS CLP COP PEN KR ZŁ KČ FT LEI ЛВ РУБ RS FR RM RP TL"
  ).split(" "),
);

/** The currency that a sign or code stands for. "" for no unit, null for other units such as "kg". */
export function currencyOf(unit: string): string | null {
  const name = unit.trim();
  if (name === "") return "";
  if (CURRENCY_SIGNS[name]) return CURRENCY_SIGNS[name];
  const code = name.replace(/\.$/, "").toUpperCase();
  return CURRENCY_NAMES.has(code) || /\p{Sc}$/u.test(name) ? code : null;
}

/**
 * Reads a written number only when nothing is lost by it. "$5" is 5, but "5 kg", "A5" and "Q1"
 * say more than their number and stay text.
 */
export function writtenAmount(text: string, mark: DecimalMark = "."): { value: number; currency: string } | null {
  const found = splitNumber(text, mark);
  const currency = found ? currencyOf(found.unit) : null;
  return found && currency !== null ? { value: found.value, currency } : null;
}

/** The number in a text such as "1.234 €", without its sign and unit. */
function digitsOf(text: string): string {
  return /\d[\d.,'’\s]*|[.,]\d+/.exec(text)?.[0].trim() ?? "";
}

/** True for "1,234" and "1.234 €", which may mean a thousand or a bit more than one. */
export function isUnclear(text: string): boolean {
  return UNCLEAR.test(digitsOf(text));
}

/** Which character marks the decimals, as far as this one number can tell. */
export function decimalHint(text: string): DecimalMark | null {
  const digits = digitsOf(text);
  const last = Math.max(digits.lastIndexOf("."), digits.lastIndexOf(","));
  if (last < 0 || UNCLEAR.test(digits)) return null;
  const isComma = digits[last] === ",";
  const isRepeated = digits.indexOf(digits[last]) !== last;
  return isComma === isRepeated ? "." : ",";
}

/** How many decimals a written number has. Null for "1,234", where that is not clear. */
export function decimalsOf(text: string): number | null {
  const mark = decimalHint(text);
  const digits = digitsOf(text);
  if (!mark) return isUnclear(text) ? null : 0;
  return digits.includes(mark) ? digits.length - digits.lastIndexOf(mark) - 1 : 0;
}

const MONTHS = [
  "january januar janvier enero gennaio janeiro januari",
  "february februar fevrier febrero febbraio fevereiro februari",
  "march marz mars marzo marco maart mrz mrt",
  "april avril abril aprile",
  "may mai mayo maggio maio mei",
  "june juni juin junio giugno junho",
  "july juli juillet julio luglio julho",
  "august aout agosto augustus",
  "september septembre septiembre settembre setembro",
  "october oktober octobre octubre ottobre outubro",
  "november novembre noviembre novembro",
  "december dezember decembre diciembre dicembre dezembro",
].map((names) => names.split(" "));

/** Finds the month for "Jan", "January" or "janvier". Returns 0 for any other word. */
function monthNumber(word: string): number {
  const w = word.toLowerCase().normalize("NFD").replace(/\p{M}/gu, "");
  return w.length < 3 ? 0 : MONTHS.findIndex((names) => names.some((name) => name.startsWith(w))) + 1;
}

export type DateOrder = "day" | "month";

/** What a written date tells: all of "2026-01-05", or only its first or last part ("2026-01", "01-05"). */
export interface WrittenDate {
  text: string;
  /** Where the part starts in an ISO date: 0, or 5 when the year is missing. */
  from: 0 | 5;
}

const DATE_NUMBERS = /^(\d{1,2})([/.-])(\d{1,2})\2(\d{4}|\d{2})$/;
const YEAR_FIRST = /^(\d{4})(?:([/.-])(\d{1,2})\2(\d{1,2})|年(\d{1,2})月(?:(\d{1,2})日)?)$/;
const DAY_MONTH = /^(\d{1,2})\.?[\s-]+(?:de )?(\p{L}{3,10})\.?(?:,?[\s-]+(?:de )?'?(\d{4}|\d{2}))?$/u;
const MONTH_DAY = /^(\p{L}{3,10})\.?\s(\d{1,2}),?\s(\d{4})$/u;
const MONTH_YEAR = /^(\p{L}{3,10})\.?[\s-]+'?(\d{4}|\d{2})$/u;

function datePart(year: string | undefined, month: number, day: string | undefined): WrittenDate | null {
  const d = Number(day);
  if (month < 1 || month > 12 || (day !== undefined && (d < 1 || d > 31))) return null;
  if (year === undefined) return { text: `${two(month)}-${two(d)}`, from: 5 };
  const full = year.length === 4 ? year : (Number(year) < 50 ? "20" : "19") + year;
  return { text: `${full}-${two(month)}${day === undefined ? "" : `-${two(d)}`}`, from: 0 };
}

function dateWithoutTime(s: string, order: DateOrder): WrittenDate | null {
  let m = DATE_NUMBERS.exec(s);
  if (m) {
    const [dayFirst, monthFirst] = [datePart(m[4], Number(m[3]), m[1]), datePart(m[4], Number(m[1]), m[3])];
    // There is no 13th month, so 3/20/2026 can only be in March.
    return order === "day" ? (dayFirst ?? monthFirst) : (monthFirst ?? dayFirst);
  }
  m = YEAR_FIRST.exec(s);
  if (m) return datePart(m[1], Number(m[3] ?? m[5]), m[4] ?? m[6]);
  m = DAY_MONTH.exec(s);
  if (m) return datePart(m[3], monthNumber(m[2]), m[1]);
  m = MONTH_DAY.exec(s);
  if (m) return datePart(m[3], monthNumber(m[1]), m[2]);
  m = MONTH_YEAR.exec(s);
  return m ? datePart(m[2], monthNumber(m[1]), undefined) : null;
}

/** Reads "5 Jan 2026", "1/5/2026" or "Jan-26". The order only matters for the second kind. */
export function readDate(text: string, order: DateOrder): WrittenDate | null {
  const s = text.trim();
  if (s.length < 5 || s.length > 50 || !/\d/.test(s)) return null;
  const clock = /^(.*?),?\s(\d{1,2}:\d.*)$/.exec(s);
  const time = clock ? tidyTime(clock[2]) : "00:00";
  if (time === null) return null;
  const day = clock ? clock[1] : s;
  // The second try is for "Monday, 5 January 2026".
  const date = dateWithoutTime(day, order) ?? dateWithoutTime(day.replace(/^\p{L}+[.,]*\s/u, ""), order);
  if (!date || time === "00:00") return date;
  return date.text.length === 10 ? { text: `${date.text} ${time}`, from: 0 } : null;
}

/** Reads a complete date into ISO form. */
export function writtenDate(text: string, order: DateOrder): string | null {
  const date = readDate(text, order);
  return date && date.text.length >= 10 ? date.text : null;
}

/** True for dates such as 03/04/2026, which may be in March or in April. */
export function isUnclearDate(text: string): boolean {
  return readDate(text, "day")?.text !== readDate(text, "month")?.text;
}

/** Which part comes first in dates like 03/04/2026, as far as this one date can tell. */
export function dateOrderHint(text: string): DateOrder | null {
  const m = DATE_NUMBERS.exec(text.trim().split(/,?\s/, 1)[0]);
  if (!m) return null;
  if (Number(m[1]) > 12 && Number(m[3]) <= 12) return "day";
  if (Number(m[3]) > 12 && Number(m[1]) <= 12) return "month";
  // Wherever people write dates with dots, the day comes first.
  return m[2] === "." ? "day" : null;
}
