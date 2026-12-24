import fs from "node:fs";
import { StringDecoder } from "node:string_decoder";
import { PassThrough } from "node:stream";
import JSZip from "jszip";
import { UserError } from "./fsguard.js";
import { colToNum, numToCol } from "./fill.js";

/**
 * A small, fast, streaming .xlsx reader for XLSafe's own data tools. Unlike the upstream
 * Excel engine it never builds the whole workbook in memory: it inflates one sheet's XML as
 * a stream and only parses the cells of the columns that were asked for. A 100 MB sheet
 * takes seconds and little memory.
 *
 * Values are the ones Excel last saved (for formulas, the cached result). Dates come back
 * as Excel serial numbers, because formatting is not read.
 */

export interface Cell {
  value: string;
  formula: boolean;
}
export interface Row {
  row: number;
  cells: Map<number, Cell>; // by 1-based column number
}
export interface SheetRef {
  name: string;
  path: string; // zip entry, e.g. xl/worksheets/sheet5.xml
}

const ENTITY: Record<string, string> = { lt: "<", gt: ">", amp: "&", quot: '"', apos: "'" };

export function decodeXml(s: string): string {
  if (s.indexOf("&") >= 0) {
    s = s.replace(/&(#x[0-9a-fA-F]+|#\d+|lt|gt|amp|quot|apos);/g, (_, e: string) =>
      e[0] === "#" ? String.fromCodePoint(e[1] === "x" ? parseInt(e.slice(2), 16) : parseInt(e.slice(1), 10)) : ENTITY[e],
    );
  }
  // OOXML escapes control characters as _xHHHH_.
  if (s.indexOf("_x") >= 0) s = s.replace(/_x([0-9A-Fa-f]{4})_/g, (_, h: string) => String.fromCharCode(parseInt(h, 16)));
  return s;
}

export function encodeXml(s: string): string {
  // Drop characters XML 1.0 cannot carry at all.
  return s
    .replace(/[^\x09\x0A\x0D\x20-\uD7FF\uE000-\uFFFD\u{10000}-\u{10FFFF}]/gu, "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

/** Text of a <si> or <is> element: every <t>, ignoring phonetic runs. */
function richText(xml: string): string {
  if (xml.indexOf("<rPh") >= 0) xml = xml.replace(/<rPh\b[\s\S]*?<\/rPh>/g, "");
  let out = "";
  const re = /<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g;
  for (let m; (m = re.exec(xml));) out += m[1];
  return decodeXml(out);
}

function attr(attrs: string, name: string): string | undefined {
  const m = new RegExp(`(?:^|\\s)${name}="([^"]*)"`).exec(attrs);
  return m?.[1];
}

export function splitRef(ref: string): { col: number; row: number } | null {
  const m = /^\$?([A-Za-z]{1,3})\$?(\d{1,7})$/.exec(ref);
  return m ? { col: colToNum(m[1]), row: Number(m[2]) } : null;
}

/** Accepts 'GE' or 'ge'; returns the 1-based column number. */
export function parseCol(col: unknown, what = "column"): number {
  if (typeof col !== "string" || !/^[A-Za-z]{1,3}$/.test(col.trim())) {
    throw new UserError(`Invalid ${what} '${String(col)}'. Use a column letter like 'B' or 'GE'.`);
  }
  const n = colToNum(col.trim());
  if (n > 16384) throw new UserError(`Invalid ${what} '${col}'.`);
  return n;
}

export { colToNum, numToCol };

export class Book {
  private sst: string[] | null = null;
  private constructor(
    readonly zip: JSZip,
    readonly sheets: SheetRef[],
    private sstPath: string | null,
  ) {}

  static async open(file: string): Promise<Book> {
    let zip: JSZip;
    try {
      zip = await JSZip.loadAsync(await fs.promises.readFile(file));
    } catch {
      throw new UserError("This file couldn't be opened as an .xlsx workbook.");
    }
    const wb = (await zip.file("xl/workbook.xml")?.async("string")) ?? "";
    const rels = (await zip.file("xl/_rels/workbook.xml.rels")?.async("string")) ?? "";
    if (!wb) throw new UserError("This file has no workbook part; it may not be a regular .xlsx file.");
    const targets = new Map<string, string>();
    let sstPath: string | null = null;
    for (const m of rels.matchAll(/<Relationship\b[^>]*>/g)) {
      const id = attr(m[0].slice(13), "Id");
      const target = attr(m[0].slice(13), "Target");
      const type = attr(m[0].slice(13), "Type") ?? "";
      if (!id || !target) continue;
      const p = target.startsWith("/") ? target.slice(1) : "xl/" + target.replace(/^\.\//, "");
      targets.set(id, p);
      if (type.endsWith("/sharedStrings")) sstPath = p;
    }
    const sheets: SheetRef[] = [];
    for (const m of wb.matchAll(/<(?:\w+:)?sheet\b[^>]*>/g)) {
      const name = attr(m[0], "name");
      const rid = /\br:id="([^"]+)"/.exec(m[0])?.[1];
      const p = rid ? targets.get(rid) : undefined;
      if (name !== undefined && p && /worksheets\//.test(p) && zip.file(p)) sheets.push({ name: decodeXml(name), path: p });
    }
    return new Book(zip, sheets, sstPath ?? (zip.file("xl/sharedStrings.xml") ? "xl/sharedStrings.xml" : null));
  }

  sheet(name: unknown): SheetRef {
    if (typeof name !== "string" || !name) throw new UserError("Missing 'sheetName'.");
    const exact = this.sheets.find((s) => s.name === name);
    if (exact) return exact;
    const norm = (s: string) => s.trim().toLowerCase().replace(/\s+/g, " ");
    const loose = this.sheets.filter((s) => norm(s.name) === norm(name));
    if (loose.length === 1) return loose[0];
    throw new UserError(`No sheet named '${name}'. Sheets: ${this.sheets.map((s) => `'${s.name}'`).join(", ")}.`);
  }

  private async strings(): Promise<string[]> {
    if (this.sst) return this.sst;
    const out: string[] = [];
    if (this.sstPath) {
      const xml = (await this.zip.file(this.sstPath)?.async("string")) ?? "";
      const re = /<si>([\s\S]*?)<\/si>|<si\/>/g;
      for (let m; (m = re.exec(xml));) out.push(m[1] ? richText(m[1]) : "");
    }
    return (this.sst = out);
  }

  /**
   * Stream the rows of one sheet. Only columns in `cols` are parsed (all when omitted).
   * Stops early once `toRow` is passed.
   */
  async *rows(sheet: SheetRef, opts: { cols?: Set<number>; fromRow?: number; toRow?: number } = {}): AsyncGenerator<Row> {
    const sst = await this.strings();
    const from = opts.fromRow ?? 1;
    const to = opts.toRow ?? Infinity;
    // JSZip's stream is an old-style stream without async iteration: pipe it into a native one.
    const src = this.zip.file(sheet.path)!.nodeStream("nodebuffer") as unknown as NodeJS.ReadableStream;
    const stream = new PassThrough({ highWaterMark: 1 << 20 });
    src.on("error", (e) => stream.destroy(e));
    src.pipe(stream);
    const dec = new StringDecoder("utf8");
    let buf = "";
    let lastRow = 0;
    let first = true;
    const rowRe = /<row\b([^>]*?)(\/>|>([\s\S]*?)<\/row>)/g;
    const parse = function* (seg: string): Generator<Row | "stop"> {
      rowRe.lastIndex = 0;
      for (let m; (m = rowRe.exec(seg));) {
        const r = Number(attr(m[1], "r") ?? lastRow + 1);
        lastRow = r;
        if (r < from) continue;
        if (r > to) {
          yield "stop";
          return;
        }
        const cells = m[3] ? parseCells(m[3], sst, opts.cols) : new Map<number, Cell>();
        yield { row: r, cells };
      }
    };
    try {
      for await (const chunk of stream as AsyncIterable<Buffer>) {
        buf += dec.write(chunk);
        if (first) {
          first = false;
          if (/<\w+:worksheet\b/.test(buf)) throw new UserError(PREFIXED);
        }
        const cut = buf.lastIndexOf("<row");
        if (cut <= 0) continue;
        for (const r of parse(buf.slice(0, cut))) {
          if (r === "stop") return;
          yield r;
        }
        buf = buf.slice(cut);
      }
      buf += dec.end();
      for (const r of parse(buf)) {
        if (r === "stop") return;
        yield r;
      }
    } finally {
      src.unpipe(stream);
      src.pause();
      stream.destroy();
    }
  }
}

const cellRe = /<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g;

export const PREFIXED = "This sheet is stored in an XML layout XLSafe's fast tools don't support. Use read_sheet and write_to_sheet instead.";

function parseCells(xml: string, sst: string[], cols?: Set<number>): Map<number, Cell> {
  const out = new Map<number, Cell>();
  let col = 0;
  cellRe.lastIndex = 0;
  for (let m; (m = cellRe.exec(xml));) {
    const attrs = m[1];
    const ref = attr(attrs, "r");
    col = ref ? (splitRef(ref)?.col ?? col + 1) : col + 1;
    if (cols && !cols.has(col)) continue;
    const inner = m[2] ?? "";
    const formula = inner.indexOf("<f") >= 0;
    const t = attr(attrs, "t");
    let value = "";
    if (t === "inlineStr") {
      const is = /<is>([\s\S]*?)<\/is>/.exec(inner);
      value = is ? richText(is[1]) : "";
    } else {
      const v = /<v>([\s\S]*?)<\/v>/.exec(inner)?.[1];
      if (v !== undefined) {
        if (t === "s") value = sst[Number(v)] ?? "";
        else if (t === "b") value = v === "1" ? "TRUE" : "FALSE";
        else value = decodeXml(v);
      }
    }
    if (value === "" && !formula) continue;
    out.set(col, { value, formula });
  }
  return out;
}
