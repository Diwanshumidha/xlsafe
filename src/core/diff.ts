import fs from "node:fs";
import ExcelJS from "exceljs";
import JSZip from "jszip";

export interface CellChange {
  sheet: string;
  cell: string;
  before: string;
  after: string;
}

export interface DiffResult {
  sheetsAdded: string[];
  sheetsRemoved: string[];
  changes: CellChange[];
  truncated: boolean;
  totalChanges: number;
  note?: string;
}

const MAX_CHANGES = 1000;

function show(v: unknown): string {
  if (v === null || v === undefined) return "";
  if (v instanceof Date) return v.toISOString().replace("T00:00:00.000Z", "");
  if (typeof v === "object") {
    const o = v as Record<string, unknown>;
    if ("formula" in o || "sharedFormula" in o) return "=" + String(o.formula ?? o.sharedFormula).replace(/^=/, "");
    if ("richText" in o) return (o.richText as { text: string }[]).map((r) => r.text).join("");
    if ("text" in o) return String(o.text);
    if ("error" in o) return String(o.error);
    return JSON.stringify(v);
  }
  return String(v);
}

function colName(n: number): string {
  let s = "";
  for (; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
  return s;
}

/**
 * Sheet names keyed by the number in xl/worksheets/sheetN.xml. The streaming reader only
 * knows that number reliably, so the names come from workbook.xml and its relationships.
 */
async function sheetNames(file: string): Promise<Map<number, string>> {
  const zip = await JSZip.loadAsync(await fs.promises.readFile(file));
  const wbXml = (await zip.file("xl/workbook.xml")?.async("string")) ?? "";
  const relsXml = (await zip.file("xl/_rels/workbook.xml.rels")?.async("string")) ?? "";
  const targets = new Map<string, string>();
  for (const m of relsXml.matchAll(/<Relationship\b[^>]*>/g)) {
    const id = /\bId="([^"]+)"/.exec(m[0])?.[1];
    const target = /\bTarget="([^"]+)"/.exec(m[0])?.[1];
    if (id && target) targets.set(id, target);
  }
  const names = new Map<number, string>();
  for (const m of wbXml.matchAll(/<sheet\b[^>]*>/g)) {
    const name = /\bname="([^"]*)"/.exec(m[0])?.[1];
    const rid = /\br:id="([^"]+)"/.exec(m[0])?.[1];
    const n = /sheet(\d+)\.xml$/.exec(targets.get(rid ?? "") ?? "")?.[1];
    if (name !== undefined && n) names.set(Number(n), decodeXml(name));
  }
  return names;
}

function decodeXml(s: string): string {
  return s.replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, "&");
}

/** Stream every non-empty row as display strings, one sheet at a time. */
async function* streamRows(file: string, names: Map<number, string>): AsyncGenerator<{ sheet: string; row: number; cells: string[] }> {
  const reader = new ExcelJS.stream.xlsx.WorkbookReader(file, {
    sharedStrings: "cache",
    hyperlinks: "ignore",
    styles: "ignore",
    worksheets: "emit",
    entries: "emit",
  });
  for await (const ws of reader as unknown as AsyncIterable<AsyncIterable<ExcelJS.Row> & { id: number | string }>) {
    // exceljs reports the id as a number for some sheets and a string for others.
    const sheet = names.get(Number(ws.id)) ?? `Sheet${ws.id}`;
    for await (const row of ws) {
      const vals = row.values as unknown[];
      const cells: string[] = [];
      for (let i = 1; i < vals.length; i++) cells[i] = show(vals[i]);
      yield { sheet, row: row.number, cells };
    }
  }
}

/**
 * Value/formula-level comparison of two workbooks (formatting changes are not listed).
 * Streams both files, keeping only the "before" cell text in memory, so it copes with
 * workbooks of hundreds of thousands of rows.
 */
export async function diffWorkbooks(beforePath: string, afterPath: string): Promise<DiffResult> {
  const [aNames, bNames] = await Promise.all([sheetNames(beforePath), sheetNames(afterPath)]);
  const aSheets = [...aNames.values()];
  const bSheets = [...bNames.values()];
  const res: DiffResult = {
    sheetsAdded: bSheets.filter((n) => !aSheets.includes(n)),
    sheetsRemoved: aSheets.filter((n) => !bSheets.includes(n)),
    changes: [],
    truncated: false,
    totalChanges: 0,
  };

  const before = new Map<string, Map<number, string[]>>();
  for await (const r of streamRows(beforePath, aNames)) {
    let rows = before.get(r.sheet);
    if (!rows) before.set(r.sheet, (rows = new Map()));
    rows.set(r.row, r.cells);
  }

  const record = (sheet: string, row: number, col: number, x: string, y: string) => {
    res.totalChanges++;
    if (res.changes.length < MAX_CHANGES) res.changes.push({ sheet, cell: colName(col) + row, before: x, after: y });
    else res.truncated = true;
  };
  const compare = (sheet: string, row: number, a: string[] | undefined, b: string[] | undefined) => {
    const len = Math.max(a?.length ?? 0, b?.length ?? 0);
    for (let c = 1; c < len; c++) {
      const x = a?.[c] ?? "";
      const y = b?.[c] ?? "";
      if (x !== y) record(sheet, row, c, x, y);
    }
  };

  for await (const r of streamRows(afterPath, bNames)) {
    const rows = before.get(r.sheet);
    compare(r.sheet, r.row, rows?.get(r.row), r.cells);
    rows?.delete(r.row);
  }
  // Rows that only exist in the "before" file were cleared (sheets removed entirely are reported above).
  for (const [sheet, rows] of before) {
    if (!bSheets.includes(sheet)) continue;
    for (const [row, cells] of rows) compare(sheet, row, cells, undefined);
  }

  res.changes.sort((p, q) => p.sheet.localeCompare(q.sheet) || rowCol(p.cell) - rowCol(q.cell));
  if (res.totalChanges === 0 && !res.sheetsAdded.length && !res.sheetsRemoved.length) {
    res.note = "No value or formula changes. There may be formatting-only changes; open the copy in Excel to check.";
  }
  return res;
}

function rowCol(addr: string): number {
  const m = /^([A-Z]+)(\d+)$/.exec(addr);
  if (!m) return 0;
  let col = 0;
  for (const ch of m[1]) col = col * 26 + ch.charCodeAt(0) - 64;
  return Number(m[2]) * 20000 + col;
}
