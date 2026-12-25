import type { CallToolResult, Tool } from "@modelcontextprotocol/sdk/types.js";
import { isOpenInExcel, sha256File } from "./fileops.js";
import { ResolvedFile, UserError } from "./fsguard.js";
import { normalize } from "./match.js";
import { Book, Cell, numToCol, parseCol, SheetRef } from "./xlsx.js";
import { CellEdit, WorkbookPatch } from "./xlpatch.js";
import type { DataToolDeps } from "./datatools.js";

/**
 * More of XLSafe's fast data tools: checking a column, bulk writes, lookups, group totals and
 * comparisons. Like the others they stream the sheet XML instead of using the upstream engine,
 * and writes go through the cell patcher, which fills only empty, non-formula cells.
 */

const FILE = { type: "string", description: "Excel file path exactly as returned by list_excel_files, e.g. 'Finance/2026/budget.xlsx'." };
const SHEET = { type: "string", description: "Sheet name, e.g. 'Sheet1'." };
const COL = { type: "string", description: "Column letter, e.g. 'D'." };
const COLS = { type: "array", items: { type: "string" }, description: "Column letters, e.g. ['B','C']." };
const FIRST = { type: "integer", description: "First data row (the row below the header)." };
const LAST = { type: "integer", description: "Optional last row." };

const MAX_WRITE = 50_000;
const FAR_GAP = 26;
const FAR = {
  type: "boolean",
  description: `Allow writing more than ${FAR_GAP} columns past the sheet's last used column (default false). The Excel engine then pads every such row out to that column, which makes later reads and edits of the sheet much slower.`,
};
const MAX_DISTINCT = 200_000;
const PLACEHOLDERS = new Set(["na", "n/a", "n.a.", "nil", "none", "null", "-", "--", "tbd", "tba", "#n/a", "?", "x", "nan"]);

export class SheetTools {
  constructor(private d: DataToolDeps) {}

  static readonly NAMES = new Set(["check_column", "write_column", "lookup_column", "summarize", "compare_sheets"]);
  static readonly WRITES = new Set(["write_column", "lookup_column"]);

  tools(): Tool[] {
    return [
      {
        name: "check_column",
        description:
          "Data-quality check of one column of a large sheet, before matching or writing into it. Reports blanks, duplicates (with their rows), values that differ only " +
          "in case, spacing or punctuation, numbers stored as text, extra spaces, placeholders like NA or '-', errors like #N/A, how many cells are numbers, text, dates " +
          "or formulas, and the value shapes (e.g. 'AAA-99999' for AST-02930) so odd entries in an ID column stand out. Pass pattern (a regular expression) to list " +
          "values that don't fit it. Every finding comes with example row numbers.",
        inputSchema: {
          type: "object",
          properties: {
            file: FILE,
            sheetName: SHEET,
            column: COL,
            firstRow: FIRST,
            lastRow: LAST,
            pattern: { type: "string", description: "Optional regular expression every value should match, e.g. '^AST-\\\\d{5}$'." },
          },
          required: ["file", "sheetName", "column", "firstRow"],
        },
        annotations: { readOnlyHint: true },
      },
      {
        name: "write_column",
        description:
          "Fast bulk write of values into one column of a large sheet, by row number: thousands of cells in one call, much faster than write_to_sheet. " +
          "Give startRow and values (consecutive rows; null skips a row), or rows as [[row, value], ...]. JSON numbers are written as numbers, strings as text " +
          "(so '02930' keeps its zero). Only empty, non-formula cells are written; cells that already hold something are listed, not changed. " +
          "With allOrNothing, nothing is written if any cell is refused. Not for formulas (use fill_formula). Edits a safe working copy; needs the user's approval.",
        inputSchema: {
          type: "object",
          properties: {
            file: FILE,
            sheetName: SHEET,
            column: COL,
            startRow: { type: "integer", description: "Row of the first value in values." },
            values: { type: "array", items: { type: ["string", "number", "null"] }, description: "Values for startRow, startRow+1, ..." },
            rows: { type: "array", items: { type: "array" }, description: "Or: [[row, value], ...] for scattered rows." },
            allOrNothing: { type: "boolean", description: "Write nothing if any target cell isn't empty (default false)." },
            allowFarColumn: FAR,
          },
          required: ["file", "sheetName", "column"],
        },
        annotations: { readOnlyHint: false, destructiveHint: true },
      },
      {
        name: "lookup_column",
        description:
          "Like VLOOKUP/XLOOKUP, done inside XLSafe: for each row of the target sheet, finds the source row with the same key and brings its value across. " +
          "Keys can be several columns (e.g. name + location). mode 'normalized' (default) ignores case, spacing and punctuation; 'exact' doesn't. " +
          "Without write it only previews: how many rows would get a value, which keys have no match, which source keys appear twice with different values " +
          "(never written), and which target cells already hold a different value. With write:true it fills the empty target cells with the values themselves " +
          "(not formulas); needs the user's approval. For keys that only roughly match, use match_rows instead.",
        inputSchema: {
          type: "object",
          properties: {
            file: FILE,
            target: {
              type: "object",
              properties: {
                sheetName: SHEET,
                keyColumns: COLS,
                writeColumn: { ...COL, description: "Column to fill, e.g. 'K'." },
                firstRow: FIRST,
                lastRow: LAST,
              },
              required: ["sheetName", "keyColumns", "writeColumn", "firstRow"],
            },
            source: {
              type: "object",
              properties: {
                sheetName: SHEET,
                keyColumns: COLS,
                valueColumn: { ...COL, description: "Column holding the value to bring across." },
                firstRow: FIRST,
                lastRow: LAST,
              },
              required: ["sheetName", "keyColumns", "valueColumn", "firstRow"],
            },
            mode: { type: "string", enum: ["normalized", "exact"] },
            write: { type: "boolean", description: "Write the values (default false: preview only)." },
            allowFarColumn: FAR,
          },
          required: ["file", "target", "source"],
        },
        annotations: { readOnlyHint: false, destructiveHint: true },
      },
      {
        name: "summarize",
        description:
          "Group totals of a large sheet, like a pivot table, computed inside XLSafe: row counts and sum / avg / min / max / distinct of value columns, per group " +
          "of up to 3 columns, with optional filters. Use it to answer questions about thousands of rows without reading them. normalizeGroups merges groups " +
          "that differ only in case, spacing or punctuation (and lists the spellings). Values are what Excel last saved; text in a number column is counted and skipped.",
        inputSchema: {
          type: "object",
          properties: {
            file: FILE,
            sheetName: SHEET,
            firstRow: FIRST,
            lastRow: LAST,
            groupBy: { ...COLS, description: "Up to 3 columns to group by, e.g. ['D']. Omit for one total over all rows." },
            values: {
              type: "array",
              description: "e.g. [{column:'E', op:'sum'}, {column:'B', op:'distinct'}]. Omit to count rows only.",
              items: {
                type: "object",
                properties: { column: COL, op: { type: "string", enum: ["sum", "avg", "min", "max", "count", "distinct"] } },
                required: ["column", "op"],
              },
            },
            filters: {
              type: "array",
              description: "Rows must pass all, e.g. [{column:'F', op:'equals', value:'North'}, {column:'H', op:'empty'}].",
              items: {
                type: "object",
                properties: {
                  column: COL,
                  op: { type: "string", enum: ["equals", "notEquals", "contains", "empty", "notEmpty", "gt", "gte", "lt", "lte"] },
                  value: { type: ["string", "number"] },
                },
                required: ["column", "op"],
              },
            },
            normalizeGroups: { type: "boolean" },
            sortBy: { type: "string", description: "'group' (default), 'rows', or a value like 'sum:E' (largest first)." },
            limit: { type: "integer", description: "Groups to show (default 100, max 1000)." },
          },
          required: ["file", "sheetName", "firstRow"],
        },
        annotations: { readOnlyHint: true },
      },
      {
        name: "compare_sheets",
        description:
          "Reconcile two lists by key, in one workbook or two (otherFile): which keys are only on the left, only on the right, and, for keys on both, which " +
          "of the chosen columns differ. Keys can be several columns; mode 'normalized' (default) ignores case, spacing and punctuation. Numbers compare as numbers " +
          "(within tolerance), text after trimming. A key used more than once pairs up in sheet order and is reported. Start with show 'summary', then page " +
          "through 'only_left', 'only_right', 'different' or 'duplicates'. Nothing is written.",
        inputSchema: {
          type: "object",
          properties: {
            file: FILE,
            otherFile: { ...FILE, description: "Optional second workbook for the right side. Omit to compare two sheets of file." },
            left: {
              type: "object",
              properties: { sheetName: SHEET, keyColumns: COLS, firstRow: FIRST, lastRow: LAST },
              required: ["sheetName", "keyColumns", "firstRow"],
            },
            right: {
              type: "object",
              properties: { sheetName: SHEET, keyColumns: COLS, firstRow: FIRST, lastRow: LAST },
              required: ["sheetName", "keyColumns", "firstRow"],
            },
            columns: {
              type: "array",
              description: "Value columns to compare, e.g. [{left:'E', right:'G'}]. Up to 20.",
              items: { type: "object", properties: { left: COL, right: COL }, required: ["left", "right"] },
            },
            mode: { type: "string", enum: ["normalized", "exact"] },
            tolerance: { type: "number", description: "Allowed difference between numbers (default 0)." },
            ignoreCase: { type: "boolean", description: "Compare text values ignoring case (default false)." },
            show: { type: "string", enum: ["summary", "only_left", "only_right", "different", "duplicates"] },
            offset: { type: "integer" },
            limit: { type: "integer", description: "Default 100, max 500." },
          },
          required: ["file", "left", "right"],
        },
        annotations: { readOnlyHint: true },
      },
    ];
  }

  async call(name: string, a: Record<string, unknown>): Promise<CallToolResult> {
    switch (name) {
      case "check_column":
        return this.checkColumn(a);
      case "write_column":
        return this.writeColumn(a);
      case "lookup_column":
        return this.lookupColumn(a);
      case "summarize":
        return this.summarize(a);
      case "compare_sheets":
        return this.compare(a);
    }
    throw new UserError(`Unknown tool '${name}'.`);
  }

  private async open(file: unknown): Promise<{ f: ResolvedFile; book: Book; path: string }> {
    const f = this.d.guard.resolve(file, this.d.maxBytes);
    const path = await this.d.workspace.readPath(f);
    return { f, book: await Book.open(path), path };
  }

  // ---------- check_column ----------

  private async checkColumn(a: Record<string, unknown>): Promise<CallToolResult> {
    const { f, book } = await this.open(a.file);
    const sheet = book.sheet(a.sheetName);
    const col = parseCol(a.column);
    const first = reqInt(a.firstRow, "firstRow");
    const last = optInt(a.lastRow, "lastRow");
    let pattern: RegExp | null = null;
    if (typeof a.pattern === "string" && a.pattern) {
      try {
        pattern = new RegExp(a.pattern);
      } catch (e) {
        throw new UserError(`pattern isn't a valid regular expression: ${(e as Error).message}`);
      }
    }

    const finding = () => ({ count: 0, rows: [] as number[], samples: [] as string[] });
    const note = (x: ReturnType<typeof finding>, row: number, v?: string) => {
      x.count++;
      if (x.rows.length < 10) {
        x.rows.push(row);
        if (v !== undefined) x.samples.push(`${row}: ${short(v)}`);
      }
    };
    const blank = finding(),
      numText = finding(),
      spaces = finding(),
      placeholder = finding(),
      errors = finding(),
      noMatch = finding();
    const kinds = { numbers: 0, dates: 0, text: 0, trueFalse: 0, errors: 0, formulas: 0 };
    const byValue = new Map<string, number[]>();
    const byNorm = new Map<string, Set<string>>();
    const shapes = new Map<string, { n: number; rows: number[] }>();
    let capped = false,
      filled = 0,
      sum = 0,
      min = Infinity,
      max = -Infinity;
    const values = new Map<number, Cell>();
    await scan(book, sheet, new Set([col]), first, last, true, (row, cells) => {
      const c = cells.get(col);
      if (c) values.set(row, c);
    });
    // Without lastRow, blanks are counted up to the last row with a value in this column.
    let end = last ?? first - 1;
    if (last === undefined) for (const [r, c] of values) if (c.value.trim() && r > end) end = r;
    for (let r = first; r <= end; r++) if (!values.get(r)?.value.trim()) note(blank, r);

    for (const [row, c] of [...values].sort((x, y) => x[0] - y[0])) {
      if (row > end) break;
      if (c.formula) kinds.formulas++;
      const v = c.value;
      if (!v.trim()) continue;
      filled++;
      if (c.kind === "error") {
        kinds.errors++;
        note(errors, row, v);
      } else if (c.kind === "bool") kinds.trueFalse++;
      else if (c.kind === "number") {
        if (book.isDateStyle(c.s)) kinds.dates++;
        else kinds.numbers++;
        const n = Number(v);
        sum += n;
        min = Math.min(min, n);
        max = Math.max(max, n);
      } else {
        kinds.text++;
        if (/^\s*[-+]?(\d{1,3}(,\d{3})+|\d+)(\.\d+)?\s*$/.test(v) && !/^\s*0\d/.test(v)) note(numText, row, v);
      }
      if (v !== v.trim() || /\s{2,}/.test(v)) note(spaces, row, JSON.stringify(v));
      if (PLACEHOLDERS.has(v.trim().toLowerCase())) note(placeholder, row, v);
      if (pattern && !pattern.test(v)) note(noMatch, row, v);

      const rows = byValue.get(v);
      if (rows) rows.push(row);
      else if (byValue.size < MAX_DISTINCT) byValue.set(v, [row]);
      else capped = true;
      const k = normalize(v);
      if (k) {
        const set = byNorm.get(k);
        if (set) {
          if (set.size < 6) set.add(v);
        } else if (byNorm.size < MAX_DISTINCT) byNorm.set(k, new Set([v]));
      }
      const sh = shape(v);
      const s = shapes.get(sh);
      if (s) {
        s.n++;
        if (s.rows.length < 5) s.rows.push(row);
      } else if (shapes.size < 5000) shapes.set(sh, { n: 1, rows: [row] });
    }

    const dups = [...byValue].filter(([, r]) => r.length > 1).sort((x, y) => y[1].length - x[1].length);
    const variants = [...byNorm.values()].filter((s) => s.size > 1);
    const shapeList = [...shapes].sort((x, y) => y[1].n - x[1].n);
    const out = (x: ReturnType<typeof finding>) =>
      x.count ? { count: x.count, rows: x.rows, ...(x.samples.length ? { examples: x.samples } : {}) } : undefined;
    this.d.audit.log("tool", `check_column ${f.aiPath} [${sheet.name}] ${numToCol(col)}`, true);
    return json({
      sheet: sheet.name,
      column: numToCol(col),
      rows: `${first}-${end}`,
      filled,
      ...kinds,
      blank: out(blank),
      duplicates: dups.length
        ? {
            valuesUsedMoreThanOnce: dups.length + (capped ? "+" : ""),
            rowsInvolved: dups.reduce((n, [, r]) => n + r.length, 0),
            top: dups.slice(0, 20).map(([v, r]) => `${short(v)} (x${r.length}) rows ${r.slice(0, 6).join(", ")}${r.length > 6 ? ", ..." : ""}`),
          }
        : undefined,
      sameExceptCaseOrSpacing: variants.length
        ? { groups: variants.length, examples: variants.slice(0, 10).map((s) => [...s].map((v) => JSON.stringify(v)).join(" / ")) }
        : undefined,
      numbersStoredAsText: out(numText),
      extraSpaces: out(spaces),
      placeholders: out(placeholder),
      errorValues: out(errors),
      ...(pattern ? { notMatchingPattern: out(noMatch) ?? { count: 0 } } : {}),
      shapes: shapeList.slice(0, 8).map(([s, x]) => `${s} x${x.n} (e.g. row ${x.rows[0]})`),
      ...(shapeList.length > 1
        ? {
            rareShapes: shapeList
              .slice(-5)
              .filter(([, x]) => x.n <= 3)
              .map(([s, x]) => `${s}: rows ${x.rows.join(", ")}`),
          }
        : {}),
      ...(kinds.numbers ? { numberStats: { sum: round(sum), min, max } } : {}),
    });
  }

  // ---------- write_column ----------

  private async writeColumn(a: Record<string, unknown>): Promise<CallToolResult> {
    const f = this.d.guard.resolve(a.file, this.d.maxBytes);
    const col = parseCol(a.column);
    const items: [number, string | number][] = [];
    const add = (row: unknown, v: unknown) => {
      if (v === null || v === undefined || v === "") return;
      if (!Number.isInteger(row) || (row as number) < 1 || (row as number) > 1_048_576) throw new UserError(`Row ${String(row)} isn't a valid row number.`);
      if (typeof v === "number") {
        if (!Number.isFinite(v)) throw new UserError(`Row ${row}: ${v} isn't a number Excel can store.`);
      } else if (typeof v === "string") {
        if (v.startsWith("="))
          throw new UserError(`Row ${row}: '${short(v)}' looks like a formula. write_column writes values; use fill_formula or write_to_sheet for formulas.`);
        if (v.length > 32_767) throw new UserError(`Row ${row}: text longer than Excel's 32,767-character cell limit.`);
      } else if (typeof v === "boolean") v = v ? "TRUE" : "FALSE";
      else throw new UserError(`Row ${row}: values must be text or numbers.`);
      items.push([row as number, v as string | number]);
    };
    if (Array.isArray(a.values)) {
      const start = reqInt(a.startRow, "startRow");
      a.values.forEach((v, i) => add(start + i, v));
    }
    if (Array.isArray(a.rows)) {
      for (const p of a.rows) {
        if (!Array.isArray(p) || p.length !== 2) throw new UserError("rows: each item must be [row, value].");
        add(p[0], p[1]);
      }
    }
    if (!Array.isArray(a.values) && !Array.isArray(a.rows)) throw new UserError("Give startRow and values, or rows as [[row, value], ...].");
    if (!items.length) return text("No values given, nothing written.", true);
    if (items.length > MAX_WRITE) throw new UserError(`At most ${MAX_WRITE.toLocaleString("en-US")} values per call.`);
    const seen = new Set<number>();
    for (const [r] of items) {
      if (seen.has(r)) throw new UserError(`Row ${r} is given twice.`);
      seen.add(r);
    }

    const readPath = await this.d.workspace.readPath(f);
    const book = await Book.open(readPath);
    const sheet = book.sheet(a.sheetName);
    const rows = items.map(([r]) => r);
    const lo = Math.min(...rows),
      hi = Math.max(...rows);
    const reason =
      `Wants to write ${items.length.toLocaleString("en-US")} values into '${sheet.name}' column ${numToCol(col)}` +
      (lo === hi ? ` (row ${lo})` : ` (rows ${lo}-${hi})`) +
      ". Only empty cells are filled.";
    const edits: CellEdit[] = items.map(([row, value]) => ({ sheet: sheet.path, row, col, value }));
    return this.write(f, readPath, edits, reason, `write_column ${f.aiPath} [${sheet.name}] ${numToCol(col)} ${items.length} values`, {
      allOrNothing: a.allOrNothing === true,
      allowFarColumn: a.allowFarColumn === true,
    });
  }

  /**
   * Approval, working copy, then the patch. `readPath` is the file the edits were worked out
   * from: if the working copy holds different bytes by the time of writing, nothing is written.
   */
  private async write(
    f: ResolvedFile,
    readPath: string,
    edits: CellEdit[],
    reason: string,
    auditText: string,
    opts: { allOrNothing?: boolean; allowFarColumn?: boolean },
  ): Promise<CallToolResult> {
    if (!opts.allowFarColumn) await farColumnCheck(readPath, edits);
    const hash = await sha256File(readPath);
    if (!(await this.d.approve(f, reason))) return text(`The user declined edit access to '${f.aiPath}'.`, true);
    const wc = await this.d.workspace.ensureCopy(f);
    if (isOpenInExcel(wc.workPath)) throw new UserError("The working copy is open in Excel. Ask the user to close it, then try again.");
    if ((await sha256File(wc.workPath)) !== hash) throw new UserError(`'${f.aiPath}' changed while this call ran. Try again.`);
    const wb = await WorkbookPatch.open(wc.workPath);
    const skippedOf = (s: { cell: string; reason: string }[]) => s.slice(0, 30).map((x) => `${x.cell} (${x.reason})`);
    if (opts.allOrNothing) {
      const dry = wb.check(edits);
      if (dry.skipped.length)
        return text(`Nothing written (allOrNothing): ${dry.skipped.length} target cells aren't empty, e.g. ${skippedOf(dry.skipped).join(", ")}.`, true);
    }
    const res = wb.apply(edits);
    if (!res.written) return text(`Nothing written: every target cell already holds something, e.g. ${skippedOf(res.skipped).join(", ")}.`, true);
    await wb.save(wc.workPath);
    this.d.workspace.markEdited(wc);
    this.d.onChange();
    this.d.audit.log("tool", auditText, true, { write: true });
    return json({
      written: res.written,
      skipped: res.skipped.length,
      ...(res.skipped.length
        ? { skippedCells: skippedOf(res.skipped), note: "Skipped cells already held a value or a formula and were left as they are." }
        : {}),
      next: "Written to the working copy. Tell the user to open XLSafe, review the changes and apply them.",
    });
  }

  // ---------- lookup_column ----------

  private async lookupColumn(a: Record<string, unknown>): Promise<CallToolResult> {
    const { f, book, path } = await this.open(a.file);
    const mode = keyMode(a.mode);
    const t = listSide(a.target, "target", "writeColumn");
    const s = listSide(a.source, "source", "valueColumn");
    if (t.keys.length !== s.keys.length) throw new UserError("target.keyColumns and source.keyColumns need the same number of columns.");
    const ts = book.sheet(t.sheetName),
      ss = book.sheet(s.sheetName);
    if (ts.path === ss.path && t.extra === s.extra) throw new UserError("The write column and the value column are the same cell range.");

    // Source: key -> value (first row seen), and keys whose rows disagree.
    const index = new Map<string, { row: number; value: string; number: boolean; date: boolean }>();
    const conflicts = new Map<string, Set<string>>();
    let sourceRows = 0,
      sourceDates = 0;
    await scan(book, ss, new Set([...s.keys, s.extra]), s.firstRow, s.lastRow, true, (row, cells) => {
      const k = keyOf(cells, s.keys, mode);
      if (!k) return;
      sourceRows++;
      const c = cells.get(s.extra);
      const v = c?.value ?? "";
      const date = !!c && c.kind === "number" && book.isDateStyle(c.s);
      if (date) sourceDates++;
      const prev = index.get(k);
      if (!prev) index.set(k, { row, value: v, number: c?.kind === "number", date });
      else if (prev.value.trim() !== v.trim()) {
        let set = conflicts.get(k);
        if (!set) conflicts.set(k, (set = new Set([`row ${prev.row}: ${short(prev.value)}`])));
        if (set.size < 5) set.add(`row ${row}: ${short(v)}`);
      }
    });

    const edits: CellEdit[] = [];
    let targetRows = 0;
    const unmatched: string[] = [],
      ambiguous: string[] = [],
      emptySource: number[] = [],
      sameAlready: number[] = [],
      differs: string[] = [];
    let unmatchedN = 0,
      ambiguousN = 0,
      differsN = 0;
    await scan(book, ts, new Set([...t.keys, t.extra]), t.firstRow, t.lastRow, false, (row, cells) => {
      const k = keyOf(cells, t.keys, mode);
      if (!k) return;
      targetRows++;
      const hit = index.get(k);
      if (!hit) {
        if (unmatchedN++ < 15) unmatched.push(`row ${row}: ${t.keys.map((c) => short(cells.get(c)?.value ?? "")).join(" | ")}`);
        return;
      }
      if (conflicts.has(k)) {
        if (ambiguousN++ < 10) ambiguous.push(`row ${row}: ${[...conflicts.get(k)!].join("; ")}`);
        return;
      }
      if (!hit.value.trim()) {
        if (emptySource.length < 15) emptySource.push(row);
        return;
      }
      const have = cells.get(t.extra)?.value ?? "";
      if (have.trim()) {
        if (have.trim() === hit.value.trim()) sameAlready.push(row);
        else if (differsN++ < 15) differs.push(`row ${row}: has ${short(have)}, source row ${hit.row} says ${short(hit.value)}`);
        return;
      }
      edits.push({ sheet: ts.path, row, col: t.extra, value: hit.number ? Number(hit.value) : hit.value });
    });

    const summary = {
      mode,
      sourceRowsWithKey: sourceRows,
      targetRowsWithKey: targetRows,
      wouldFill: edits.length,
      alreadySame: sameAlready.length,
      alreadyDifferent: differsN,
      noMatch: unmatchedN,
      sourceKeyWithDifferentValues: ambiguousN,
      sourceValueEmpty: emptySource.length,
      ...(differs.length ? { differentExamples: differs } : {}),
      ...(unmatched.length ? { noMatchExamples: unmatched } : {}),
      ...(ambiguous.length
        ? { ambiguousExamples: ambiguous, ambiguousNote: "These rows are not filled: the source has the same key with different values." }
        : {}),
      ...(sourceDates ? { dateNote: "Some source values are dates; they are written as date numbers. Format the column as a date if it isn't already." } : {}),
    };
    if (a.write !== true) {
      this.d.audit.log("tool", `lookup_column ${f.aiPath} preview [${ss.name} -> ${ts.name}]`, true);
      return json({
        ...summary,
        next: edits.length
          ? "Preview only. Check the examples, then call again with write:true to fill the empty cells."
          : "Nothing to fill. Check the key columns and mode.",
      });
    }
    if (!edits.length) return text("Nothing to fill. " + JSON.stringify(summary), true);
    const reason =
      `Wants to fill ${edits.length.toLocaleString("en-US")} empty cells in '${ts.name}' column ${numToCol(t.extra)} ` +
      `with values looked up from '${ss.name}' column ${numToCol(s.extra)}.`;
    const res = await this.write(f, path, edits, reason, `lookup_column ${f.aiPath} [${ss.name} -> ${ts.name}] ${edits.length} values`, {
      allowFarColumn: a.allowFarColumn === true,
    });
    if (res.isError) return res;
    const done = JSON.parse((res.content[0] as { text: string }).text);
    return json({ ...summary, ...done });
  }

  // ---------- summarize ----------

  private async summarize(a: Record<string, unknown>): Promise<CallToolResult> {
    const { f, book } = await this.open(a.file);
    const sheet = book.sheet(a.sheetName);
    const first = reqInt(a.firstRow, "firstRow");
    const last = optInt(a.lastRow, "lastRow");
    const groupBy = (Array.isArray(a.groupBy) ? a.groupBy : []).map((c) => parseCol(c, "groupBy column"));
    if (groupBy.length > 3) throw new UserError("Group by at most 3 columns.");
    const OPS = ["sum", "avg", "min", "max", "count", "distinct"];
    const vals = (Array.isArray(a.values) ? a.values : []).map((v, i) => {
      const o = (v ?? {}) as Record<string, unknown>;
      if (!OPS.includes(String(o.op))) throw new UserError(`values[${i}].op must be one of ${OPS.join(", ")}.`);
      return { col: parseCol(o.column, `values[${i}].column`), op: String(o.op) };
    });
    if (vals.length > 12) throw new UserError("At most 12 values.");
    const FOPS = ["equals", "notEquals", "contains", "empty", "notEmpty", "gt", "gte", "lt", "lte"];
    const filters = (Array.isArray(a.filters) ? a.filters : []).map((v, i) => {
      const o = (v ?? {}) as Record<string, unknown>;
      const op = String(o.op);
      if (!FOPS.includes(op)) throw new UserError(`filters[${i}].op must be one of ${FOPS.join(", ")}.`);
      const want = o.value === undefined || o.value === null ? "" : String(o.value);
      if (["gt", "gte", "lt", "lte"].includes(op) && !isNum(want)) throw new UserError(`filters[${i}]: ${op} needs a number value.`);
      if (["equals", "notEquals", "contains"].includes(op) && o.value === undefined) throw new UserError(`filters[${i}]: ${op} needs a value.`);
      return { col: parseCol(o.column, `filters[${i}].column`), op, want };
    });
    const norm = a.normalizeGroups === true;
    const limit = Math.min(optInt(a.limit, "limit") ?? 100, 1000);

    interface Acc {
      label: string[];
      spellings: Set<string>;
      rows: number;
      v: { sum: number; n: number; min: number; max: number; nonNumeric: number; filled: number; distinct: Set<string> }[];
    }
    const groups = new Map<string, Acc>();
    let rowsSeen = 0,
      rowsKept = 0,
      tooMany = false;
    const need = new Set([...groupBy, ...vals.map((v) => v.col), ...filters.map((x) => x.col)]);
    await scan(book, sheet, need, first, last, false, (row, cells) => {
      if (![...need].some((c) => cells.get(c)?.value.trim())) return; // blank row
      rowsSeen++;
      for (const x of filters) {
        const v = (cells.get(x.col)?.value ?? "").trim();
        const ok =
          x.op === "empty"
            ? !v
            : x.op === "notEmpty"
              ? !!v
              : x.op === "equals"
                ? eqText(v, x.want)
                : x.op === "notEquals"
                  ? !eqText(v, x.want)
                  : x.op === "contains"
                    ? v.toLowerCase().includes(x.want.toLowerCase())
                    : isNum(v) && cmpNum(Number(v), x.op, Number(x.want));
        if (!ok) return;
      }
      rowsKept++;
      const label = groupBy.map((c) => (cells.get(c)?.value ?? "").trim());
      const key = label.map((v) => (norm ? normalize(v) : v)).join("\u0001");
      let g = groups.get(key);
      if (!g) {
        if (groups.size >= 50_000) {
          tooMany = true;
          return;
        }
        groups.set(
          key,
          (g = {
            label,
            spellings: new Set(),
            rows: 0,
            v: vals.map(() => ({ sum: 0, n: 0, min: Infinity, max: -Infinity, nonNumeric: 0, filled: 0, distinct: new Set() })),
          }),
        );
      }
      g.rows++;
      if (norm && g.spellings.size < 5) g.spellings.add(label.join(" | "));
      vals.forEach((spec, i) => {
        const acc = g!.v[i];
        const raw = (cells.get(spec.col)?.value ?? "").trim();
        if (!raw) return;
        acc.filled++;
        if (spec.op === "distinct") {
          if (acc.distinct.size < MAX_DISTINCT) acc.distinct.add(raw);
          return;
        }
        if (spec.op === "count") return;
        if (!isNum(raw)) {
          acc.nonNumeric++;
          return;
        }
        const n = Number(raw);
        acc.sum += n;
        acc.n++;
        acc.min = Math.min(acc.min, n);
        acc.max = Math.max(acc.max, n);
      });
    });

    const head = (spec: { col: number; op: string }) => `${spec.op}:${numToCol(spec.col)}`;
    const cell = (acc: Acc["v"][number], op: string): number | string => {
      switch (op) {
        case "sum":
          return round(acc.sum);
        case "avg":
          return acc.n ? round(acc.sum / acc.n) : "";
        case "min":
          return acc.n ? acc.min : "";
        case "max":
          return acc.n ? acc.max : "";
        case "count":
          return acc.filled;
        default:
          return acc.distinct.size;
      }
    };
    let list = [...groups.values()];
    const sortBy = typeof a.sortBy === "string" ? a.sortBy : "group";
    const byLabel = (x: Acc, y: Acc) => x.label.join("\u0001").localeCompare(y.label.join("\u0001"), undefined, { numeric: true });
    if (sortBy === "rows") list.sort((x, y) => y.rows - x.rows || byLabel(x, y));
    else if (sortBy !== "group") {
      const i = vals.findIndex((v) => head(v).toLowerCase() === sortBy.toLowerCase());
      if (i < 0) throw new UserError(`sortBy '${sortBy}' isn't one of: group, rows, ${vals.map(head).join(", ")}.`);
      list.sort((x, y) => (Number(cell(y.v[i], vals[i].op)) || 0) - (Number(cell(x.v[i], vals[i].op)) || 0) || byLabel(x, y));
    } else list.sort(byLabel);
    const total = list.length;
    list = list.slice(0, limit);

    const cols = [...groupBy.map(numToCol), "rows", ...vals.map(head)];
    const lines = [cols.join("\t")];
    for (const g of list) {
      lines.push([...g.label.map((v) => (v ? cellish(v) : "(blank)")), g.rows, ...vals.map((s, i) => cell(g.v[i], s.op))].join("\t"));
    }
    const notes: string[] = [];
    vals.forEach((s, i) => {
      if (!["sum", "avg", "min", "max"].includes(s.op)) return;
      const bad = [...groups.values()].reduce((n, g) => n + g.v[i].nonNumeric, 0);
      if (bad) notes.push(`${head(s)}: ${bad} non-numeric cells skipped (check_column shows which).`);
    });
    if (norm) {
      const merged = list.filter((g) => g.spellings.size > 1).slice(0, 15);
      if (merged.length) notes.push("Groups merged from different spellings: " + merged.map((g) => [...g.spellings].join(" / ")).join("; "));
    }
    if (tooMany) notes.push("More than 50,000 groups: later groups were dropped. Group by fewer or broader columns.");
    this.d.audit.log("tool", `summarize ${f.aiPath} [${sheet.name}]`, true);
    return text(
      `Sheet '${sheet.name}', rows ${first}-${last ?? "end"}: ${rowsSeen} non-blank rows, ${rowsKept} after filters, ${total} groups` +
        (total > list.length ? ` (first ${list.length} shown; raise limit or filter)` : "") +
        ".\n\n" +
        lines.join("\n") +
        (notes.length ? "\n\n" + notes.join("\n") : ""),
    );
  }

  // ---------- compare_sheets ----------

  private async compare(a: Record<string, unknown>): Promise<CallToolResult> {
    const A = await this.open(a.file);
    const B = a.otherFile !== undefined && a.otherFile !== null && a.otherFile !== "" ? await this.open(a.otherFile) : A;
    const mode = keyMode(a.mode);
    const L = listSide(a.left, "left"),
      R = listSide(a.right, "right");
    if (L.keys.length !== R.keys.length) throw new UserError("left.keyColumns and right.keyColumns need the same number of columns.");
    const pairsIn = Array.isArray(a.columns) ? a.columns : [];
    if (pairsIn.length > 20) throw new UserError("At most 20 columns to compare.");
    const cols = pairsIn.map((p, i) => {
      const o = (p ?? {}) as Record<string, unknown>;
      return { l: parseCol(o.left, `columns[${i}].left`), r: parseCol(o.right, `columns[${i}].right`) };
    });
    const tol = a.tolerance === undefined ? 0 : Number(a.tolerance);
    if (!(tol >= 0)) throw new UserError("tolerance must be 0 or more.");
    const ignoreCase = a.ignoreCase === true;
    const show = (a.show ?? "summary") as string;
    if (!["summary", "only_left", "only_right", "different", "duplicates"].includes(show))
      throw new UserError("show must be 'summary', 'only_left', 'only_right', 'different' or 'duplicates'.");
    const offset = optInt(a.offset, "offset") ?? 0;
    const limit = Math.min(optInt(a.limit, "limit") ?? 100, 500);

    const ls = A.book.sheet(L.sheetName),
      rs = B.book.sheet(R.sheetName);
    type Rec = { row: number; key: string; label: string; vals: string[] };
    const load = async (book: Book, sheet: SheetRef, side: ReturnType<typeof listSide>, which: "l" | "r") => {
      const byKey = new Map<string, Rec[]>();
      let n = 0;
      await scan(book, sheet, new Set([...side.keys, ...cols.map((c) => c[which])]), side.firstRow, side.lastRow, false, (row, cells) => {
        const key = keyOf(cells, side.keys, mode);
        if (!key) return;
        n++;
        const rec = {
          row,
          key,
          label: side.keys.map((c) => short(cells.get(c)?.value ?? "", 50)).join(" | "),
          vals: cols.map((c) => cells.get(c[which])?.value ?? ""),
        };
        const list = byKey.get(key);
        if (list) list.push(rec);
        else byKey.set(key, [rec]);
      });
      return { byKey, n };
    };
    const left = await load(A.book, ls, L, "l");
    const right = await load(B.book, rs, R, "r");

    const same = (x: string, y: string) => {
      const p = x.trim(),
        q = y.trim();
      if (isNum(p) && isNum(q)) return Math.abs(Number(p) - Number(q)) <= tol + 1e-9 * Math.max(1, Math.abs(Number(p)));
      return ignoreCase ? p.toLowerCase() === q.toLowerCase() : p === q;
    };
    const onlyLeft: unknown[] = [],
      onlyRight: unknown[] = [],
      different: unknown[] = [],
      dups: unknown[] = [];
    const diffByCol = cols.map(() => 0);
    let matched = 0,
      identical = 0;
    for (const [k, ls_] of left.byKey) {
      const rs_ = right.byKey.get(k) ?? [];
      if (ls_.length > 1 || rs_.length > 1) dups.push({ key: ls_[0].label, leftRows: ls_.map((x) => x.row), rightRows: rs_.map((x) => x.row) });
      for (let i = 0; i < ls_.length; i++) {
        const x = ls_[i],
          y = rs_[i];
        if (!y) {
          onlyLeft.push({ row: x.row, key: x.label });
          continue;
        }
        matched++;
        const diffs: string[] = [];
        cols.forEach((c, j) => {
          if (!same(x.vals[j], y.vals[j])) {
            diffByCol[j]++;
            diffs.push(`${numToCol(c.l)}/${numToCol(c.r)}: ${short(x.vals[j]) || "(blank)"} vs ${short(y.vals[j]) || "(blank)"}`);
          }
        });
        if (diffs.length) different.push({ key: x.label, leftRow: x.row, rightRow: y.row, differences: diffs });
        else identical++;
      }
    }
    for (const [k, rs_] of right.byKey) {
      const n = left.byKey.get(k)?.length ?? 0;
      if (!n && rs_.length > 1) dups.push({ key: rs_[0].label, leftRows: [], rightRows: rs_.map((x) => x.row) });
      for (const y of rs_.slice(n)) onlyRight.push({ row: y.row, key: y.label });
    }

    this.d.audit.log("tool", `compare_sheets ${A.f.aiPath} [${ls.name}] vs ${B.f.aiPath} [${rs.name}]`, true);
    const page = (list: unknown[]) => ({
      total: list.length,
      offset,
      items: list.slice(offset, offset + limit),
      ...(offset + limit < list.length ? { next: `offset=${offset + limit}` } : {}),
    });
    const head = {
      left: `${A === B ? "" : A.f.aiPath + " "}'${ls.name}'`,
      right: `${B.f.aiPath === A.f.aiPath ? "" : B.f.aiPath + " "}'${rs.name}'`,
      mode,
    };
    if (show !== "summary") {
      const list = { only_left: onlyLeft, only_right: onlyRight, different, duplicates: dups }[show]!;
      return json({ ...head, show, ...page(list) });
    }
    return json({
      ...head,
      leftRowsWithKey: left.n,
      rightRowsWithKey: right.n,
      matched,
      identical,
      different: different.length,
      ...(cols.length ? { differencesByColumn: cols.map((c, j) => `${numToCol(c.l)}/${numToCol(c.r)}: ${diffByCol[j]}`) } : {}),
      onlyLeft: onlyLeft.length,
      onlyRight: onlyRight.length,
      keysUsedMoreThanOnce: dups.length,
      examples: {
        different: different.slice(0, 10),
        onlyLeft: onlyLeft.slice(0, 10),
        onlyRight: onlyRight.slice(0, 10),
        ...(dups.length ? { duplicates: dups.slice(0, 5) } : {}),
      },
      next: "Page through a list with show: 'different', 'only_left', 'only_right' or 'duplicates' and offset.",
    });
  }
}

// ---------- helpers ----------

/**
 * Refuses a write far to the right of a sheet's data. excelize (the upstream engine) pads each
 * row out to its last cell, so 20,000 values in column ZZ of a 10-column sheet made the next
 * engine read take 23 s instead of 3 s.
 */
async function farColumnCheck(file: string, edits: CellEdit[]): Promise<void> {
  const book = await Book.open(file);
  const bySheet = new Map<string, number>();
  for (const e of edits) bySheet.set(e.sheet, Math.max(bySheet.get(e.sheet) ?? 0, e.col));
  for (const [path, col] of bySheet) {
    // Fast path: the sheet's <dimension> already reaches near the column.
    let head = "";
    for await (const chunk of book.zip.stream(path)) {
      head += chunk.toString("utf8");
      if (head.includes("<sheetData") || head.length > 1_000_000) break;
    }
    const dim = /<dimension ref="[A-Z]*\d*:?([A-Z]+)\d+"/.exec(head);
    if (dim && col <= parseCol(dim[1]) + FAR_GAP) continue;
    let used = 0;
    for await (const raw of book.rawRows({ name: "", path })) {
      if (!raw.content) continue;
      const re = /<c\b[^>]*?\br="([A-Z]+)\d+"/g;
      for (let m; (m = re.exec(raw.content));) used = Math.max(used, parseCol(m[1]));
    }
    if (col > used + FAR_GAP) {
      const name = book.sheets.find((x) => x.path === path)?.name ?? "the sheet";
      throw new UserError(
        `Column ${numToCol(col)} is ${col - used} columns past the last used column of '${name}' (${numToCol(used)}). ` +
          `Writing that far out makes every later read and edit of the sheet much slower. Use a column nearer the data, ` +
          `e.g. ${numToCol(used + 1)}, or pass allowFarColumn:true if the user wants this column.`,
      );
    }
  }
}

/**
 * Streams rows first..last of a sheet, parsing only `cols`. With `detail`, cells carry their
 * style (for dates); shared formulas above `first` are still read so formulas expand right.
 */
async function scan(
  book: Book,
  sheet: SheetRef,
  cols: Set<number>,
  first: number,
  last: number | undefined,
  detail: boolean,
  fn: (row: number, cells: Map<number, Cell>) => void,
): Promise<void> {
  for await (const r of book.rows(sheet, { cols, fromRow: first, toRow: last, detail })) fn(r.row, r.cells);
}

function listSide(v: unknown, name: string, extraName?: "writeColumn" | "valueColumn") {
  if (typeof v !== "object" || v === null) throw new UserError(`'${name}' must be an object with sheetName, keyColumns and firstRow.`);
  const o = v as Record<string, unknown>;
  if (!Array.isArray(o.keyColumns) || !o.keyColumns.length) throw new UserError(`${name}.keyColumns: give at least one column, e.g. ['B'].`);
  if (o.keyColumns.length > 5) throw new UserError(`${name}.keyColumns: at most 5 columns.`);
  return {
    sheetName: o.sheetName,
    keys: o.keyColumns.map((c) => parseCol(c, `${name}.keyColumns`)),
    firstRow: reqInt(o.firstRow, `${name}.firstRow`),
    lastRow: optInt(o.lastRow, `${name}.lastRow`),
    extra: extraName ? parseCol(o[extraName], `${name}.${extraName}`) : 0,
  };
}

function keyMode(v: unknown): "normalized" | "exact" {
  if (v === undefined || v === null || v === "normalized") return "normalized";
  if (v === "exact") return "exact";
  throw new UserError("mode must be 'normalized' or 'exact'.");
}

/** The row's key, or "" when every key cell is blank or a placeholder like NA or "-". */
function keyOf(cells: Map<number, Cell>, keys: number[], mode: "normalized" | "exact"): string {
  const parts = keys.map((c) => {
    const v = (cells.get(c)?.value ?? "").trim();
    if (PLACEHOLDERS.has(v.toLowerCase())) return "";
    return mode === "exact" ? v : normalize(v);
  });
  return parts.some((p) => p) ? parts.join("\u0001") : "";
}

/** Letters become A, digits 9; runs of spaces one space. 'AST-02930' -> 'AAA-99999'. */
function shape(v: string): string {
  const s = v
    .trim()
    .replace(/\s+/g, " ")
    .replace(/[A-Za-z]/g, "A")
    .replace(/\d/g, "9");
  return s.length > 24 ? `${s.slice(0, 12)}… (${s.length} chars)` : s;
}

function isNum(v: string): boolean {
  return v.trim() !== "" && Number.isFinite(Number(v));
}

function cmpNum(x: number, op: string, y: number): boolean {
  return op === "gt" ? x > y : op === "gte" ? x >= y : op === "lt" ? x < y : x <= y;
}

function eqText(v: string, want: string): boolean {
  if (isNum(v) && isNum(want)) return Number(v) === Number(want);
  return v.toLowerCase() === want.trim().toLowerCase();
}

function round(n: number): number {
  return Math.round(n * 1e6) / 1e6;
}

function short(v: string, n = 80): string {
  const s = v.replace(/[\t\r\n]+/g, " ");
  return s.length > n ? s.slice(0, n) + "…" : s;
}

function cellish(v: string): string {
  return short(v, 60);
}

function reqInt(v: unknown, name: string): number {
  const n = optInt(v, name);
  if (!n) throw new UserError(`'${name}' is required (a row number, 1 or more).`);
  return n;
}

function optInt(v: unknown, name: string): number | undefined {
  if (v === undefined || v === null || v === "") return undefined;
  const n = Number(v);
  if (!Number.isInteger(n) || n < 0 || n > 1_048_576) throw new UserError(`'${name}' must be a whole number.`);
  return n;
}

function text(t: string, isError = false): CallToolResult {
  return { content: [{ type: "text", text: t }], isError };
}

function json(o: unknown): CallToolResult {
  return text(JSON.stringify(o, null, 1));
}
