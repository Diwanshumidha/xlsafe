import fs from "node:fs";
import ExcelJS from "exceljs";
import JSZip from "jszip";
import { Book, Cell, RawRow } from "./xlsx.js";
import { ZipFile } from "./zipfile.js";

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
  return s
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, "&");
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
  try {
    return await fastDiff(beforePath, afterPath);
  } catch {
    // Unusual files (zip64, prefixed XML...): the slower ExcelJS comparison handles them.
    return slowDiff(beforePath, afterPath);
  }
}

/**
 * Value/formula-level comparison with XLSafe's own reader. Sheets whose stored XML is
 * byte-identical in both files are skipped without being read (when the shared-string table
 * only grew, so the same XML still means the same text). Changed sheets are walked row by row
 * in step, so memory stays flat however large they are.
 */
export async function fastDiff(beforePath: string, afterPath: string): Promise<DiffResult> {
  const [za, zb] = await Promise.all([ZipFile.open(beforePath), ZipFile.open(afterPath)]);
  const A = Book.fromZip(za),
    B = Book.fromZip(zb);
  const aNames = A.sheets.map((x) => x.name),
    bNames = B.sheets.map((x) => x.name);
  const res: DiffResult = {
    sheetsAdded: bNames.filter((n) => !aNames.includes(n)),
    sheetsRemoved: aNames.filter((n) => !bNames.includes(n)),
    changes: [],
    truncated: false,
    totalChanges: 0,
  };
  const sa = A.strings(),
    sb = B.strings();
  const sstGrewOnly = sa.length <= sb.length && sa.every((t, i) => t === sb[i]);
  const record = (sheet: string, cell: string, x: string, y: string) => {
    res.totalChanges++;
    if (res.changes.length < MAX_CHANGES) res.changes.push({ sheet, cell, before: x, after: y });
    else res.truncated = true;
  };
  for (const sb_ of B.sheets) {
    const sa_ = A.sheets.find((x) => x.name === sb_.name);
    if (!sa_) {
      // A new sheet: list what's in it, like the ExcelJS comparison does.
      for await (const r of B.rows(sb_, { detail: true })) {
        for (const c of [...r.cells.keys()].sort((p, q) => p - q)) {
          const after = display(B, r.cells.get(c));
          if (after !== "") record(sb_.name, colName(c) + r.row, "", after);
        }
      }
      continue;
    }
    const ea = za.entry(sa_.path),
      eb = zb.entry(sb_.path);
    if (sstGrewOnly && ea && eb && ea.crc === eb.crc && ea.size === eb.size) continue;
    // Walk both versions in step. A row whose XML is identical on both sides holds the same
    // values (the shared strings only grew), so it isn't parsed; rows with shared formulas are,
    // because later rows' formulas are written relative to them.
    const ia = A.rawRows(sa_)[Symbol.asyncIterator]();
    const ib = B.rawRows(sb_)[Symbol.asyncIterator]();
    const pa = A.rowParser({ detail: true }),
      pb = B.rowParser({ detail: true });
    const none = new Map<number, Cell>();
    const cmp = (row: number, x: Map<number, Cell>, y: Map<number, Cell>) => {
      const cols = new Set([...x.keys(), ...y.keys()]);
      for (const c of [...cols].sort((p, q) => p - q)) {
        const before = display(A, x.get(c)),
          after = display(B, y.get(c));
        if (before !== after) record(sb_.name, colName(c) + row, before, after);
      }
    };
    // Only a shared formula's first cell holds its text; rows of followers alone needn't be parsed.
    const masterRe = /<f\b[^>]*\bt="shared"[^>]*>[^<]/;
    const sharedIn = (r: RawRow) => r.content !== null && r.content.indexOf('t="shared"') >= 0 && masterRe.test(r.content);
    let ra = await ia.next(),
      rb = await ib.next();
    while (!ra.done || !rb.done) {
      if (rb.done || (!ra.done && ra.value.row < rb.value.row)) {
        cmp(ra.value.row, pa(ra.value), none);
        ra = await ia.next();
      } else if (ra.done || rb.value.row < ra.value.row) {
        cmp(rb.value.row, none, pb(rb.value));
        rb = await ib.next();
      } else {
        const same = sstGrewOnly && ra.value.content === rb.value.content;
        if (!same || sharedIn(ra.value) || sharedIn(rb.value)) {
          const x = pa(ra.value),
            y = pb(rb.value);
          if (!same) cmp(ra.value.row, x, y);
        }
        ra = await ia.next();
        rb = await ib.next();
      }
    }
  }
  res.changes.sort((p, q) => p.sheet.localeCompare(q.sheet) || rowCol(p.cell) - rowCol(q.cell));
  if (res.totalChanges === 0 && !res.sheetsAdded.length && !res.sheetsRemoved.length) {
    res.note = "No value or formula changes. There may be formatting-only changes; open the copy in Excel to check.";
  }
  return res;
}

/** Same display rules as the ExcelJS comparison: formulas as '=...', dates as ISO dates. */
function display(book: Book, c: Cell | undefined): string {
  if (!c) return "";
  if (c.formula) return "=" + (c.f || c.value);
  if (book.isDateStyle(c.s) && /^-?\d+(\.\d+)?(e[+-]?\d+)?$/i.test(c.value)) {
    const serial = Number(c.value) + (book.date1904 ? 1462 : 0);
    const ms = Math.round((serial - 25569) * 86400000);
    if (Number.isFinite(ms)) return new Date(ms).toISOString().replace("T00:00:00.000Z", "");
  }
  return c.value;
}

export async function slowDiff(beforePath: string, afterPath: string): Promise<DiffResult> {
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
