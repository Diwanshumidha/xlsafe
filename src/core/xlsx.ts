import { StringDecoder } from "node:string_decoder";
import { UserError } from "./fsguard.js";
import { colToNum, numToCol, shiftFormula } from "./fill.js";
import { ZipFile } from "./zipfile.js";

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
  /** How Excel stores the value: a number (dates included), text, TRUE/FALSE or an error like #N/A. */
  kind: "number" | "text" | "bool" | "error";
  /** With rows({detail}): the formula text without '=' (shared formulas expanded), and the style index. */
  f?: string;
  s?: number;
}
export interface Row {
  row: number;
  cells: Map<number, Cell>; // by 1-based column number
}
export interface RawRow {
  row: number;
  content: string | null; // the XML between <row ...> and </row>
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
  private dateStyles: Set<number> | null = null;
  private constructor(
    readonly zip: ZipFile,
    readonly sheets: SheetRef[],
    readonly sstPath: string | null,
    /** Workbook uses the 1904 date system (old Mac files). */
    readonly date1904: boolean,
  ) {}

  static async open(file: string): Promise<Book> {
    return Book.fromZip(await ZipFile.open(file));
  }

  static fromZip(zip: ZipFile): Book {
    const wb = zip.text("xl/workbook.xml") ?? "";
    const rels = zip.text("xl/_rels/workbook.xml.rels") ?? "";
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
      if (name !== undefined && p && /worksheets\//.test(p) && zip.has(p)) sheets.push({ name: decodeXml(name), path: p });
    }
    const date1904 = /<(?:\w+:)?workbookPr\b[^>]*\bdate1904="(1|true)"/.test(wb);
    return new Book(zip, sheets, sstPath ?? (zip.has("xl/sharedStrings.xml") ? "xl/sharedStrings.xml" : null), date1904);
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

  /** The shared-string table, as text. */
  strings(): string[] {
    if (this.sst) return this.sst;
    const out: string[] = [];
    if (this.sstPath) {
      const xml = this.zip.text(this.sstPath) ?? "";
      const re = /<si>([\s\S]*?)<\/si>|<si\/>/g;
      for (let m; (m = re.exec(xml));) out.push(m[1] ? richText(m[1]) : "");
    }
    return (this.sst = out);
  }

  /** Is cell style `s` (index into cellXfs) a date or time format? */
  isDateStyle(s: number | undefined): boolean {
    if (s === undefined) return false;
    if (!this.dateStyles) {
      this.dateStyles = new Set();
      const xml = this.zip.text("xl/styles.xml") ?? "";
      const custom = new Map<number, string>();
      for (const m of xml.matchAll(/<numFmt\b[^>]*>/g)) {
        const id = Number(attr(m[0].slice(7), "numFmtId"));
        const code = attr(m[0].slice(7), "formatCode");
        if (code !== undefined) custom.set(id, decodeXml(code));
      }
      const xfs = /<cellXfs\b[^>]*>([\s\S]*?)<\/cellXfs>/.exec(xml)?.[1] ?? "";
      let i = 0;
      for (const m of xfs.matchAll(/<xf\b[^>]*>/g)) {
        const id = Number(attr(m[0].slice(3), "numFmtId") ?? 0);
        if (isDateFormat(id, custom.get(id))) this.dateStyles.add(i);
        i++;
      }
    }
    return this.dateStyles.has(s);
  }

  /**
   * Stream the rows of one sheet. Only columns in `cols` are parsed (all when omitted).
   * Stops early once `toRow` is passed. With `detail`, cells also carry their formula text
   * (shared formulas expanded) and style index.
   */
  async *rows(sheet: SheetRef, opts: { cols?: Set<number>; fromRow?: number; toRow?: number; detail?: boolean } = {}): AsyncGenerator<Row> {
    const from = opts.fromRow ?? 1;
    const parser = this.rowParser({ cols: opts.cols, detail: opts.detail });
    for await (const raw of this.rawRows(sheet, opts.toRow)) {
      // Shared-formula masters can sit above fromRow, so detail mode parses those rows too.
      if (raw.row < from && !opts.detail) continue;
      const cells = parser(raw);
      if (raw.row >= from) yield { row: raw.row, cells };
    }
  }

  /**
   * Parses the cells of raw rows from one sheet, in order. With `detail`, formulas carry their
   * text (shared formulas expanded, which needs every row of the sheet passed in, in order).
   */
  rowParser(opts: { cols?: Set<number>; detail?: boolean } = {}): (raw: RawRow) => Map<number, Cell> {
    const sst = this.strings();
    const shared = opts.detail ? new Map<string, { text: string; row: number; col: number }>() : null;
    return (raw) => (raw.content ? parseCells(raw.content, raw.row, sst, opts.cols, shared) : new Map());
  }

  /** The rows of one sheet as unparsed XML, streamed. Stops once `toRow` is passed. */
  async *rawRows(sheet: SheetRef, toRow = Infinity): AsyncGenerator<RawRow> {
    const dec = new StringDecoder("utf8");
    let buf = "";
    let lastRow = 0;
    let first = true;
    const rowRe = /<row\b([^>]*?)(\/>|>([\s\S]*?)<\/row>)/g;
    const parse = function* (seg: string): Generator<RawRow | "stop"> {
      rowRe.lastIndex = 0;
      for (let m; (m = rowRe.exec(seg));) {
        const r = Number(attr(m[1], "r") ?? lastRow + 1);
        lastRow = r;
        if (r > toRow) {
          yield "stop";
          return;
        }
        yield { row: r, content: m[3] ?? null };
      }
    };
    for await (const chunk of this.zip.stream(sheet.path)) {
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
  }
}

/** Built-in date/time formats, or a custom code with date/time parts outside quotes and brackets. */
export function isDateFormat(id: number, code?: string): boolean {
  if ((id >= 14 && id <= 22) || (id >= 27 && id <= 36) || (id >= 45 && id <= 47) || (id >= 50 && id <= 58)) return true;
  if (!code) return false;
  const bare = code
    .split(";")[0]
    .replace(/"[^"]*"/g, "")
    .replace(/\\./g, "")
    .replace(/\[(?!h\]|m\]|s\]|hh\]|mm\]|ss\])[^\]]*\]/gi, "");
  return /[dmyhs]/i.test(bare) && !/^general$/i.test(bare.trim());
}

const cellRe = /<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g;

export const PREFIXED = "This sheet is stored in an XML layout XLSafe's fast tools don't support. Use read_sheet and write_to_sheet instead.";

function parseCells(
  xml: string,
  row: number,
  sst: string[],
  cols: Set<number> | undefined,
  shared: Map<string, { text: string; row: number; col: number }> | null,
): Map<number, Cell> {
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
    let kind: Cell["kind"] = t === "b" ? "bool" : t === "e" ? "error" : t === undefined || t === "n" ? "number" : "text";
    if (t === "inlineStr") {
      const is = /<is>([\s\S]*?)<\/is>/.exec(inner);
      value = is ? richText(is[1]) : "";
    } else {
      const v = /<v>([\s\S]*?)<\/v>/.exec(inner)?.[1];
      if (v !== undefined) {
        if (t === "s") value = sst[Number(v)] ?? "";
        else if (t === "b") value = v === "1" ? "TRUE" : "FALSE";
        else if (t === undefined || t === "n") {
          // Stored as text like 0.63159685013596101 or 1.0E-3: show it the way Excel does.
          const n = Number(v);
          if (v.trim() !== "" && Number.isFinite(n)) value = String(n);
          else [value, kind] = [decodeXml(v), "text"];
        } else value = decodeXml(v);
      }
    }
    if (shared) {
      const s = attr(attrs, "s");
      let f: string | undefined;
      if (formula) {
        const fm = /<f\b([^>]*?)(?:\/>|>([\s\S]*?)<\/f>)/.exec(inner);
        const fa = fm?.[1] ?? "";
        f = fm?.[2] !== undefined ? decodeXml(fm[2]) : undefined;
        if (attr(fa, "t") === "shared") {
          const si = attr(fa, "si") ?? "";
          if (f) shared.set(si, { text: f, row, col });
          else {
            const master = shared.get(si);
            try {
              f = master ? shiftFormula(master.text, row - master.row, col - master.col) : undefined;
            } catch {
              f = undefined;
            }
          }
        }
      }
      if (value === "" && !formula) continue;
      out.set(col, { value, formula, kind, f: formula ? (f ?? "") : undefined, s: s === undefined ? undefined : Number(s) });
      continue;
    }
    if (value === "" && !formula) continue;
    out.set(col, { value, formula, kind });
  }
  return out;
}
