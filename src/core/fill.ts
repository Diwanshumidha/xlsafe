import { UserError } from "./fsguard.js";

export const MAX_FILL_CELLS = 200_000;

export function colToNum(col: string): number {
  let n = 0;
  for (const ch of col.toUpperCase()) n = n * 26 + ch.charCodeAt(0) - 64;
  return n;
}

export function numToCol(n: number): string {
  let s = "";
  for (; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
  return s;
}

export function parseRange(range: string): { c1: number; r1: number; c2: number; r2: number } {
  const m = /^\s*([A-Za-z]{1,3})(\d{1,7})(?::([A-Za-z]{1,3})(\d{1,7}))?\s*$/.exec(range);
  if (!m) throw new UserError(`Invalid range '${range}'. Use a range like K2:K1000.`);
  const c1 = colToNum(m[1]), r1 = Number(m[2]);
  const c2 = m[3] ? colToNum(m[3]) : c1, r2 = m[4] ? Number(m[4]) : r1;
  if (c2 < c1 || r2 < r1 || r1 < 1 || c2 > 16384 || r2 > 1048576) throw new UserError(`Invalid range '${range}'.`);
  return { c1, r1, c2, r2 };
}

// A cell reference not glued to a name before it and not a function call after it.
const REF = /(?<![A-Za-z0-9_.])(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})(?![A-Za-z0-9_(])/g;

/**
 * Shift the relative parts of every cell reference by (dRow, dCol), like Excel's fill handle.
 * Text in "double quotes" and 'quoted sheet names' is left untouched; $-locked parts don't move.
 */
export function shiftFormula(formula: string, dRow: number, dCol: number): string {
  let out = "";
  const parts = formula.split(/("(?:[^"]|"")*"|'(?:[^']|'')*')/);
  for (let i = 0; i < parts.length; i++) {
    if (i % 2 === 1) {
      out += parts[i]; // quoted text or sheet name
      continue;
    }
    out += parts[i].replace(REF, (all, dc: string, col: string, dr: string, row: string) => {
      const c = dc ? colToNum(col) : colToNum(col) + dCol;
      const r = dr ? Number(row) : Number(row) + dRow;
      if (c < 1 || r < 1) throw new UserError(`Filling would move ${all} off the sheet.`);
      return `${dc}${numToCol(c)}${dr}${r}`;
    });
  }
  return out;
}

/** Build the 2-D values array for filling `formula` (written for the range's top-left cell) over `range`. */
export function buildFill(formula: string, range: string): { values: string[][]; cells: number } {
  if (typeof formula !== "string" || !formula.trim().startsWith("=")) {
    throw new UserError("'formula' must start with '=' and be written for the first cell of the range, e.g. =F2*G2.");
  }
  const { c1, r1, c2, r2 } = parseRange(range);
  const cells = (r2 - r1 + 1) * (c2 - c1 + 1);
  if (cells > MAX_FILL_CELLS) throw new UserError(`That's ${cells.toLocaleString()} cells; fill at most ${MAX_FILL_CELLS.toLocaleString()} per call.`);
  const f = formula.trim();
  const values: string[][] = [];
  for (let r = 0; r <= r2 - r1; r++) {
    const row: string[] = [];
    for (let c = 0; c <= c2 - c1; c++) row.push(r === 0 && c === 0 ? f : shiftFormula(f, r, c));
    values.push(row);
  }
  return { values, cells };
}
