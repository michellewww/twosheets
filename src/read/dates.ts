import { serialToText } from "../core/format.ts";
import { tidyDate } from "../core/value.ts";

const DAY = 86_400;

/** A time of day or a duration, written the same way for all kinds of files: "07:30" or "36:00". */
export function clockText(seconds: number): string | null {
  return serialToText(seconds / DAY, seconds < DAY ? "h:mm:ss" : "[h]:mm:ss", false);
}

const WRITTEN_OUT = /^(\d{4}-\d\d-\d\d)?(?:[T ]?(\d\d):(\d\d)(?::(\d\d(?:\.\d+)?))?(?:Z|[+-]\d\d:\d\d)?)?$/;

/** Reads dates and times that are written out, such as "2026-01-31T13:45:00.000" or "13:45:00". */
export function isoText(text: string): string {
  const [all, date, hours = "0", minutes = "0", seconds = "0"] = WRITTEN_OUT.exec(text) ?? [];
  if (!all) return text;
  const inDay = Number(hours) * 3600 + Number(minutes) * 60 + Number(seconds);
  if (!date) return clockText(inDay) ?? text;
  // Going through a day count rounds fractions of a second like in Excel files. It only works after February 1900.
  const serial = Date.parse(date) / 86_400_000 + 25_569 + inDay / DAY;
  return (serial >= 61 ? serialToText(serial, "yyyy-mm-dd h:mm:ss", false) : tidyDate(text)) ?? text;
}
