import type { Sheet, Value, Workbook } from "../core/types.ts";

type Row = [sku: string, product: string, supplier: string, stock: number, cost: number, price: number, margin?: number];

const MARCH: Row[] = [
  ["KT-101", "Enamel mug, white", "Nordlys", 140, 4.2, 9.5],
  ["KT-102", "Enamel mug, blue", "Nordlys", 96, 4.2, 9.5],
  ["KT-118", "Bread board, oak", "Holm & Sons", 38, 14.8, 32],
  ["KT-121", "Butter dish", "Atelier Blanc", 52, 8.1, 18.5],
  ["KT-130", "Tea towel, linen", "Casa Verde", 210, 3.4, 8.9],
  ["KT-131", "Apron, linen", "Casa Verde", 64, 11.5, 27],
  ["KT-144", "Salt cellar, ash", "Holm & Sons", 47, 6.9, 16],
  ["KT-150", "Carafe, 1 litre", "Nordlys", 73, 7.6, 17.5],
  ["LV-201", "Throw, wool", "Nordlys", 25, 31, 69],
  ["LV-204", "Cushion, 45 cm", "Casa Verde", 88, 9.8, 24],
  ["LV-207", "Candle holder, brass", "Atelier Blanc", 41, 12.4, 29],
  ["LV-210", "Beeswax candles, 6", "Holm & Sons", 120, 5.2, 12.5],
  ["LV-215", "Wall hook, oak", "Holm & Sons", 155, 3.1, 8],
  ["LV-222", "Basket, seagrass", "Casa Verde", 33, 13.7, 31],
  ["LV-230", "Table lamp, paper", "Nordlys", 18, 24.5, 58],
  ["BT-301", "Soap dish, stone", "Atelier Blanc", 77, 5.9, 14],
  ["BT-304", "Hand towel, cotton", "Casa Verde", 190, 4.6, 11.5],
  ["BT-305", "Bath towel, cotton", "Casa Verde", 102, 10.2, 24.5],
  ["BT-311", "Bath brush, beech", "Holm & Sons", 59, 6.3, 14.5],
  ["BT-316", "Laundry bag", "Casa Verde", 44, 7.9, 18],
  ["GD-402", "Plant pot, 14 cm", "Atelier Blanc", 85, 6.7, 15.5],
  ["GD-405", "Watering can, 2 litres", "Nordlys", 29, 15.5, 36],
  ["GD-411", "Twine, jute", "Holm & Sons", 230, 1.8, 4.5],
];

/** One month later: a new product, a dropped one, a moved one, and a supplier that raised its prices. */
function april(): Row[] {
  const rows = MARCH.map((row): Row => [...row]);
  const find = (sku: string): number => rows.findIndex((row) => row[0] === sku);
  for (const row of rows) if (row[2] === "Nordlys") row[4] = Math.round(row[4] * 105) / 100;
  rows[find("KT-101")][5] = 9.9;
  rows[find("KT-102")][5] = 9.9;
  rows[find("LV-201")][5] = 72;
  rows[find("LV-222")][3] = 12;
  rows[find("LV-207")][6] = 0.6;
  rows.splice(find("LV-210"), 1);
  const [bag] = rows.splice(find("BT-316"), 1);
  rows.splice(find("LV-207"), 0, bag);
  rows.splice(find("KT-130"), 0, ["KT-125", "Egg cups, set of 4", "Atelier Blanc", 60, 9.4, 21]);
  return rows;
}

function prices(rows: Row[]): Sheet {
  const sheet: Sheet = {
    name: "Prices",
    rows: [["SKU", "Product", "Supplier", "Stock", "Cost", "Price", "Margin"]],
    rowNumbers: [1],
    width: 7,
    formulas: [],
    formats: [],
  };
  rows.forEach((row, i) => {
    const n = i + 2;
    const [, , , , cost, price, typed] = row;
    sheet.rows.push([...row.slice(0, 6), typed ?? (price - cost) / price] as Value[]);
    sheet.rowNumbers.push(n);
    sheet.formats![i + 1] = ["", "", "", "", "0.00", "0.00", "0.0%"];
    if (typed === undefined) sheet.formulas![i + 1] = ["", "", "", "", "", "", `(F${n}-E${n})/F${n}`];
  });
  return sheet;
}

function suppliers(leadTime: number): Sheet {
  const rows: Value[][] = [
    ["Supplier", "Country", "Lead time (days)", "Terms"],
    ["Atelier Blanc", "France", 21, "30 days"],
    ["Casa Verde", "Portugal", leadTime, "30 days"],
    ["Holm & Sons", "Denmark", 10, "14 days"],
    ["Nordlys", "Norway", 12, "30 days"],
  ];
  return { name: "Suppliers", rows, rowNumbers: [1, 2, 3, 4, 5], width: 4 };
}

export function exampleBooks(): { old: Workbook; new: Workbook } {
  return {
    old: { name: "prices-march.xlsx", type: "xlsx", sheets: [prices(MARCH), suppliers(14)] },
    new: { name: "prices-april.xlsx", type: "xlsx", sheets: [prices(april()), suppliers(21)] },
  };
}
