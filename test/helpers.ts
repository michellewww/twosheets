import type { Sheet, SheetDiff, Value, Workbook, WorkbookDiff } from "../src/index.ts";

/** Builds a sheet from plain rows. Text that starts with "=" becomes a formula: ["=A1*2", 10]. */
export type Cell = Value | [formula: string, result: Value];

export function sheet(rows: Cell[][], name = "Sheet1"): Sheet {
  const out: Sheet = { name, rows: [], rowNumbers: [], width: 0 };
  rows.forEach((row, r) => {
    const values = row.map((c) => (Array.isArray(c) ? c[1] : c === "" ? null : c));
    const formulas = row.map((c) => (Array.isArray(c) ? c[0].replace(/^=/, "") : ""));
    if (values.every((v) => v === null) && formulas.every((f) => !f)) return;
    if (formulas.some(Boolean)) {
      out.formulas ??= [];
      out.formulas[out.rows.length] = formulas;
    }
    out.rows.push(values);
    out.rowNumbers.push(r + 1);
    out.width = Math.max(out.width, row.length);
  });
  return out;
}

export function book(sheets: Sheet | Sheet[], type: Workbook["type"] = "xlsx", name = "book"): Workbook {
  return { name, type, sheets: Array.isArray(sheets) ? sheets : [sheets] };
}

export function csv(text: string, name = "table.csv"): Workbook {
  const rows = text.trim().split("\n").map((l) => l.split(",").map((v) => (v === "" ? null : v)));
  return book(sheet(rows, name), "csv", name);
}

/** A short, readable account of a result, for comparing in tests. */
export function changes(d: WorkbookDiff, a: Workbook, b: Workbook): string[] {
  return d.sheets.flatMap((s) => sheetChanges(s, a, b));
}

function sheetChanges(s: SheetDiff, a: Workbook, b: Workbook): string[] {
  const out: string[] = [];
  if (s.kind === "added" || s.kind === "removed") return [`sheet ${s.kind}: ${s.name}`];
  const x = a.sheets[s.a];
  const y = b.sheets[s.b];
  for (const c of s.columns) {
    if (c.kind !== "same") out.push(`column ${c.kind}: ${c.kind === "renamed" ? `${c.oldName} → ${c.name}` : c.name}`);
    if (c.moved) out.push(`column moved: ${c.name}`);
  }
  for (const r of s.rows) {
    if (r.kind === "added") out.push(`+ row ${y.rowNumbers[r.b]}`);
    if (r.kind === "removed") out.push(`- row ${x.rowNumbers[r.a]}`);
    if (r.moved) out.push(`row ${x.rowNumbers[r.a]} moved to ${y.rowNumbers[r.b]}`);
    for (const cell of r.cells) {
      const c = s.columns[cell.column];
      out.push(`${cell.kind} ${c.name} ${x.rowNumbers[r.a]}→${y.rowNumbers[r.b]}: ${x.rows[r.a][c.a] ?? null} → ${y.rows[r.b][c.b] ?? null}`);
    }
  }
  return out;
}
