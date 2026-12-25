import { relativeFormula, sameFormula, sheetMap } from "./formulas.ts";
import type { SheetMaps } from "./formulas.ts";
import type { CellKind, Sheet, SheetDiff, Value, Workbook } from "./types.ts";

/** Functions that give another result each time a file is opened. */
const VOLATILE = /(^|[^\p{L}\p{N}_.])(TODAY|NOW|RAND|RANDBETWEEN|RANDARRAY)\(/iu;

/** Programs calculate with slightly different rounding, so the last digits of a result mean nothing. */
function isSameResult(x: Value, y: Value): boolean {
  if (x === y) return true;
  if (typeof x !== "number" || typeof y !== "number") return false;
  const size = Math.max(Math.abs(x), Math.abs(y));
  return Math.abs(x - y) <= 1e-11 * (x === 0 || y === 0 ? 1 : size);
}

/** True when a cell next to this one has the same formula, as after filling it down or across. */
function isFilled(sheet: Sheet, r: number, c: number): boolean {
  const formula = sheet.formulas?.[r]?.[c];
  if (!formula) return false;
  const own = relativeFormula(formula, sheet.rowNumbers[r], c);
  const neighbours = [[r - 1, c], [r + 1, c], [r, c - 1], [r, c + 1]];
  return neighbours.some(([row, column]) => {
    const other = sheet.formulas?.[row]?.[column];
    return other ? relativeFormula(other, sheet.rowNumbers[row], column) === own : false;
  });
}

/** Looks at the formulas behind the cells: what was typed, and what only follows from it. */
export function explainFormulas(diffs: SheetDiff[], a: Workbook, b: Workbook): void {
  const maps: SheetMaps = new Map();
  for (const d of diffs) {
    if (d.a >= 0 && d.b >= 0) maps.set(a.sheets[d.a].name.toLowerCase(), sheetMap(d, a.sheets[d.a], b.sheets[d.b]));
  }
  const isStill = [...maps].every(([name, m]) => name === m.newName.toLowerCase() && !m.rows.moved && !m.columns.moved);

  for (const d of diffs) {
    if (d.a < 0 || d.b < 0) continue;
    const x = a.sheets[d.a];
    const y = b.sheets[d.b];
    if (!x.formulas && !y.formulas) continue;

    /** What kind of change this is, given what the values alone say. Null when it is none. */
    const explain = (ra: number, rb: number, ca: number, cb: number, known: CellKind | undefined): CellKind | null | undefined => {
      const old = x.formulas?.[ra]?.[ca];
      const now = y.formulas?.[rb]?.[cb];
      if (!old && !now) return known;
      const before = x.rows[ra][ca] ?? null;
      const after = y.rows[rb][cb] ?? null;
      if (!old) return "formula";
      if (!now) return after === null ? "value" : "overwritten";
      const from = { sheet: x.name, row: x.rowNumbers[ra], column: ca };
      const to = { sheet: y.name, row: y.rowNumbers[rb], column: cb };
      const same = (old === now && isStill) || sameFormula(old, now, from, to, maps, () => isFilled(x, ra, ca) || isFilled(y, rb, cb));
      if (!same) return "formula";
      if ((before === null && x.unsaved) || (after === null && y.unsaved) || isSameResult(before, after)) return null;
      if (known !== "value") return known;
      if (VOLATILE.test(now)) d.volatile = true;
      return "result";
    };

    for (const row of d.rows) {
      if (row.a < 0 || row.b < 0 || (!x.formulas?.[row.a] && !y.formulas?.[row.b])) continue;
      const known = new Map(row.cells.map((cell) => [cell.column, cell.kind]));
      row.cells = d.columns.flatMap((c, column) => {
        const kind = c.a < 0 || c.b < 0 || c.ignored ? known.get(column) : explain(row.a, row.b, c.a, c.b, known.get(column));
        return kind ? [{ column, kind }] : [];
      });
    }
  }
}
