import { UserError } from "./fsguard.js";
import { Book, encodeXml, numToCol, PREFIXED, splitRef } from "./xlsx.js";
import { ZipFile } from "./zipfile.js";

/**
 * Write plain values into empty cells of a working copy by editing the sheet XML directly.
 *
 * The upstream Excel engine loads and re-saves the whole workbook for every write, which for
 * a large workbook means half a minute and gigabytes of memory per call. This only rewrites
 * the sheets that change; every other part of the file (other sheets, styles, pivot caches,
 * calc chain) is copied byte for byte, still compressed.
 *
 * It is deliberately narrow: it only fills cells that are empty and have no formula, so it can
 * never break a formula, the calc chain or a shared formula. Text is written as inline strings,
 * so the shared-string table is not touched either. Anything else is reported as skipped.
 */

export interface CellEdit {
  sheet: string; // zip entry of the sheet, e.g. xl/worksheets/sheet5.xml
  row: number;
  col: number;
  value: string | number;
}
export interface PatchResult {
  written: number;
  skipped: { cell: string; reason: string; sheet?: string }[];
}

/**
 * A workbook opened for writing: the zip, and each sheet's XML decompressed once and kept,
 * so checking, scanning and patching the same sheet don't decompress it again.
 */
export class WorkbookPatch {
  private xml = new Map<string, string>();
  private blank: Set<number> | null = null;
  private constructor(
    readonly zip: ZipFile,
    readonly book: Book,
  ) {}

  static async open(file: string): Promise<WorkbookPatch> {
    const zip = await ZipFile.open(file);
    return new WorkbookPatch(zip, Book.fromZip(zip));
  }

  sheetXml(path: string): string {
    let x = this.xml.get(path);
    if (x === undefined) {
      x = this.zip.text(path) ?? "";
      if (!x) throw new UserError("A sheet to write to is missing from the file.");
      this.xml.set(path, x);
    }
    return x;
  }

  /** Indexes of shared strings that are empty or only spaces: cells pointing at them show as blank. */
  private blankShared(): Set<number> {
    if (!this.blank) {
      this.blank = new Set();
      this.book.strings().forEach((t, i) => {
        if (!t.trim()) this.blank!.add(i);
      });
    }
    return this.blank;
  }

  private group(edits: CellEdit[]): Map<string, Map<number, Map<number, string | number>>> {
    const bySheet = new Map<string, Map<number, Map<number, string | number>>>();
    for (const e of edits) {
      let rows = bySheet.get(e.sheet);
      if (!rows) bySheet.set(e.sheet, (rows = new Map()));
      let cols = rows.get(e.row);
      if (!cols) rows.set(e.row, (cols = new Map()));
      cols.set(e.col, e.value);
    }
    return bySheet;
  }

  /** Which edits would be refused (cell not empty, or has a formula). Changes nothing. */
  check(edits: CellEdit[]): PatchResult {
    const res: PatchResult = { written: 0, skipped: [] };
    for (const [path, rows] of this.group(edits)) {
      const out = patchSheetXml(this.sheetXml(path), rows, this.blankShared(), true);
      res.written += out.written;
      res.skipped.push(...out.skipped.map((x) => ({ ...x, sheet: path })));
    }
    return res;
  }

  /** Patch in memory; call save() to write the file. Cells that can't be written are skipped and listed. */
  apply(edits: CellEdit[]): PatchResult {
    const res: PatchResult = { written: 0, skipped: [] };
    for (const [path, rows] of this.group(edits)) {
      const out = patchSheetXml(this.sheetXml(path), rows, this.blankShared());
      res.written += out.written;
      res.skipped.push(...out.skipped);
      if (out.written) {
        this.xml.set(path, out.xml);
        this.zip.replace(path, out.xml);
      }
    }
    return res;
  }

  /** Unchanged entries keep their original compressed bytes; only edited sheets are deflated again. */
  save(file: string): Promise<void> {
    return this.zip.save(file);
  }
}

/**
 * With `allOrNothing`, nothing is saved when any cell can't be written (so a pair of cells that
 * belong together is never half written); the result then lists the cells that were refused.
 */
export async function writeEmptyCells(file: string, edits: CellEdit[], opts: { allOrNothing?: boolean } = {}): Promise<PatchResult & { saved: boolean }> {
  const wb = await WorkbookPatch.open(file);
  if (opts.allOrNothing) {
    const dry = wb.check(edits);
    if (dry.skipped.length) return { written: 0, skipped: dry.skipped, saved: false };
  }
  const res = wb.apply(edits);
  if (!res.written) return { ...res, saved: false };
  await wb.save(file);
  return { ...res, saved: true };
}

/** True when the <t> runs of a string item hold nothing but whitespace. */
function isBlankText(xml: string): boolean {
  const re = /<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g;
  const clean = xml.replace(/<rPh\b[\s\S]*?<\/rPh>/g, "");
  for (let m; (m = re.exec(clean));) if (m[1].trim()) return false;
  return true;
}

const rowOpenRe = /<row\b([^>]*?)(\/?)>/g;
const cellRe = /<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g;

function attr(attrs: string, name: string): string | undefined {
  return new RegExp(`(?:^|\\s)${name}="([^"]*)"`).exec(attrs)?.[1];
}

/** Exported for tests. `rows` maps row -> column -> value. */
export function patchSheetXml(
  xml: string,
  rows: Map<number, Map<number, string | number>>,
  blankShared: Set<number> = new Set(),
  dryRun = false,
): { xml: string } & PatchResult {
  if (/<\w+:worksheet\b/.test(xml.slice(0, 2000))) throw new UserError(PREFIXED);
  const res: PatchResult = { written: 0, skipped: [] };
  const colStyles = parseColStyles(xml);
  const targets = [...rows.keys()].sort((a, b) => a - b);
  if (!targets.length) return { xml, ...res };

  let sdStart = xml.indexOf("<sheetData");
  if (sdStart < 0) throw new UserError("This sheet has no data section XLSafe can write to.");
  if (xml.startsWith("<sheetData/>", sdStart)) xml = xml.slice(0, sdStart) + "<sheetData></sheetData>" + xml.slice(sdStart + 12);
  const sdOpenEnd = xml.indexOf(">", sdStart) + 1;
  const sdEnd = xml.indexOf("</sheetData>", sdOpenEnd);
  if (sdEnd < 0) throw new UserError("This sheet's data section is malformed.");

  const parts: string[] = [xml.slice(0, sdOpenEnd)];
  let pos = sdOpenEnd;
  let ti = 0;
  let implicitRow = 0;
  let minR = Infinity,
    maxR = 0,
    minC = Infinity,
    maxC = 0;
  const note = (r: number, c: number) => {
    minR = Math.min(minR, r);
    maxR = Math.max(maxR, r);
    minC = Math.min(minC, c);
    maxC = Math.max(maxC, c);
  };
  const newRow = (r: number) => {
    const cells = [...rows.get(r)!.entries()].sort((a, b) => a[0] - b[0]);
    for (const [c] of cells) note(r, c);
    res.written += cells.length;
    return `<row r="${r}">${cells.map(([c, v]) => cellXml(r, c, v, colStyles.get(c))).join("")}</row>`;
  };

  rowOpenRe.lastIndex = sdOpenEnd;
  for (let m; ti < targets.length && (m = rowOpenRe.exec(xml)) && m.index < sdEnd;) {
    const r = Number(attr(m[1], "r") ?? implicitRow + 1);
    implicitRow = r;
    // New rows that belong before this one.
    while (ti < targets.length && targets[ti] < r) {
      parts.push(xml.slice(pos, m.index), newRow(targets[ti++]));
      pos = m.index;
    }
    if (ti >= targets.length || targets[ti] !== r) continue;
    ti++;
    const selfClosing = m[2] === "/";
    const openEnd = m.index + m[0].length;
    const closeAt = selfClosing ? openEnd : xml.indexOf("</row>", openEnd);
    const content = selfClosing ? "" : xml.slice(openEnd, closeAt);
    const rowAttrs = m[1].replace(/\s+spans="[^"]*"/, ""); // spans is only a hint; drop it as the row grows
    const rowStyle = attr(rowAttrs, "customFormat") === "1" ? attr(rowAttrs, "s") : undefined;
    const patched = patchRow(content, r, rows.get(r)!, (c) => rowStyle ?? colStyles.get(c), res, note, blankShared);
    parts.push(xml.slice(pos, m.index), `<row${rowAttrs}>${patched}</row>`);
    pos = selfClosing ? openEnd : closeAt + 6;
    rowOpenRe.lastIndex = pos;
  }
  parts.push(xml.slice(pos, sdEnd));
  while (ti < targets.length) parts.push(newRow(targets[ti++]));
  parts.push(xml.slice(sdEnd));
  if (dryRun) return { xml, ...res };
  let out = parts.join("");
  if (maxR) out = growDimension(out, minR, maxR, minC, maxC);
  return { xml: out, ...res };
}

function patchRow(
  content: string,
  r: number,
  want: Map<number, string | number>,
  styleFor: (c: number) => string | undefined,
  res: PatchResult,
  note: (r: number, c: number) => void,
  blankShared: Set<number>,
): string {
  const cells: { col: number; xml: string; attrs: string; inner: string }[] = [];
  let col = 0;
  let end = 0;
  cellRe.lastIndex = 0;
  for (let m; (m = cellRe.exec(content));) {
    const ref = attr(m[1], "r");
    col = ref ? (splitRef(ref)?.col ?? col + 1) : col + 1;
    cells.push({ col, xml: m[0], attrs: m[1], inner: m[2] ?? "" });
    end = m.index + m[0].length;
  }
  // Anything after the last cell (e.g. extLst) stays after the cells.
  const tail = content.slice(end);
  const byCol = new Map(cells.map((c) => [c.col, c]));
  const added: { col: number; xml: string }[] = [];
  for (const [c, v] of want) {
    const ref = numToCol(c) + r;
    const ex = byCol.get(c);
    if (ex) {
      if (ex.inner.indexOf("<f") >= 0) {
        res.skipped.push({ cell: ref, reason: "has a formula" });
        continue;
      }
      if (!isEmptyCell(ex.attrs, ex.inner, blankShared)) {
        res.skipped.push({ cell: ref, reason: "not empty" });
        continue;
      }
      ex.xml = cellXml(r, c, v, attr(ex.attrs, "s"));
    } else {
      added.push({ col: c, xml: cellXml(r, c, v, styleFor(c)) });
    }
    note(r, c);
    res.written++;
  }
  const all = [...cells, ...added].sort((a, b) => a.col - b.col);
  return all.map((c) => c.xml).join("") + tail;
}

/** Empty as the user sees it: no value, or an empty/space-only string. Same rule as the reader. */
function isEmptyCell(attrs: string, inner: string, blankShared: Set<number>): boolean {
  const t = attr(attrs, "t");
  if (t === "inlineStr") return isBlankText(inner);
  const v = /<v>([\s\S]*?)<\/v>/.exec(inner)?.[1];
  if (v === undefined || v === "") return true;
  if (t === "s") return blankShared.has(Number(v));
  if (t === "str") return !v.trim();
  return false;
}

function cellXml(r: number, c: number, v: string | number, style: string | undefined): string {
  const s = style && style !== "0" ? ` s="${style}"` : "";
  const ref = numToCol(c) + r;
  if (typeof v === "number" && Number.isFinite(v)) return `<c r="${ref}"${s}><v>${v}</v></c>`;
  const text = encodeXml(String(v));
  const space = /^\s|\s$/.test(text) ? ' xml:space="preserve"' : "";
  return `<c r="${ref}"${s} t="inlineStr"><is><t${space}>${text}</t></is></c>`;
}

/** Column default styles from <cols>, so a new cell looks like its neighbours. */
function parseColStyles(xml: string): Map<number, string> {
  const out = new Map<number, string>();
  const cols = /<cols>([\s\S]*?)<\/cols>/.exec(xml.slice(0, xml.indexOf("<sheetData") + 1 || 200_000))?.[1];
  if (!cols) return out;
  for (const m of cols.matchAll(/<col\b([^>]*)\/?>/g)) {
    const min = Number(attr(m[1], "min")),
      max = Number(attr(m[1], "max")),
      style = attr(m[1], "style");
    if (!style || !min || !max || max - min > 16384) continue;
    for (let c = min; c <= max; c++) out.set(c, style);
  }
  return out;
}

function growDimension(xml: string, r1: number, r2: number, c1: number, c2: number): string {
  return xml.replace(/<dimension ref="([^"]*)"\s*\/>/, (all, ref: string) => {
    const [a, b] = ref.split(":");
    const p = splitRef(a),
      q = splitRef(b ?? a);
    if (!p || !q) return all;
    const nr1 = Math.min(p.row, r1),
      nr2 = Math.max(q.row, r2),
      nc1 = Math.min(p.col, c1),
      nc2 = Math.max(q.col, c2);
    return `<dimension ref="${numToCol(nc1)}${nr1}:${numToCol(nc2)}${nr2}"/>`;
  });
}
