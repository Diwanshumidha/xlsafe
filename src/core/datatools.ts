import crypto from "node:crypto";
import type { CallToolResult, Tool } from "@modelcontextprotocol/sdk/types.js";
import type { AuditLog } from "./audit.js";
import { isOpenInExcel, sha256File } from "./fileops.js";
import { FolderGuard, ResolvedFile, UserError } from "./fsguard.js";
import { matchRecords, MatchMode, MatchRecord, normalize, similarity } from "./match.js";
import { Book, Cell, encodeXml, numToCol, parseCol, splitRef } from "./xlsx.js";
import { CellEdit, WorkbookPatch } from "./xlpatch.js";
import type { Workspace } from "./workspace.js";
import { SheetTools } from "./sheettools.js";

/**
 * XLSafe's own data tools for large workbooks. They read with a streaming reader instead of the
 * upstream Excel engine, so a 100 MB sheet costs seconds, not minutes and gigabytes, and they
 * return compact text instead of HTML tables. The heavy work (scanning, matching, numbering)
 * happens here; the AI gets summaries and decides.
 */

export interface DataToolDeps {
  guard: FolderGuard;
  workspace: Workspace;
  audit: AuditLog;
  maxBytes: number;
  approve: (f: ResolvedFile, reason: string) => Promise<boolean>;
  onChange: () => void;
}

const FILE = {
  type: "string",
  description: "Excel file path exactly as returned by list_excel_files, e.g. 'Finance/2026/budget.xlsx'.",
};
const SHEET = { type: "string", description: "Sheet name, e.g. 'Sheet1'." };
const COLS = { type: "array", items: { type: "string" }, description: "Column letters, e.g. ['R','S']." };

const SIDE = {
  type: "object",
  properties: {
    sheetName: SHEET,
    firstRow: { type: "integer", description: "First data row (the row below the header)." },
    lastRow: { type: "integer", description: "Optional last row to consider." },
    groupColumn: {
      type: "string",
      description: "Optional column that must match on both sides first, e.g. the location column. Compared ignoring case, spaces and punctuation.",
    },
    skipIfFilled: { ...COLS, description: "Skip rows where any of these columns already has a value, e.g. the ID column being filled." },
  },
  required: ["sheetName", "firstRow"],
};

interface Plan {
  id: string;
  aiPath: string;
  hash: string;
  createdAt: number;
  mode: MatchMode;
  threshold: number;
  left: { sheet: string; rows: Set<number>; show: Map<number, string>; group: Map<number, string> };
  right: { sheet: string; rows: Set<number>; show: Map<number, string>; group: Map<number, string> };
  pairs: { left: number; right: number; score: number }[];
  unmatchedLeft: number[];
  unmatchedRight: number[];
}

const MAX_PLANS = 10;
const MAX_TEXT = 150_000;

export class DataTools {
  private plans = new Map<string, Plan>();
  private writing: Promise<unknown> = Promise.resolve();

  private more: SheetTools;

  constructor(private d: DataToolDeps) {
    this.more = new SheetTools(d);
  }

  static readonly NAMES = new Set(["find_columns", "read_columns", "match_rows", "review_matches", "assign_ids", ...SheetTools.NAMES]);

  tools(): Tool[] {
    return [
      {
        name: "find_columns",
        description:
          "Fast profile of a sheet's columns, for large sheets. Finds the header row (or uses headerRow), and for each column gives its letter, header, " +
          "how many cells are filled, how many hold formulas, how many distinct values and which values repeat. Pass headers to look up specific " +
          "columns by name: it also warns when two columns share a header. Use this before reading or editing a large sheet, to be sure of the right column letters.",
        inputSchema: {
          type: "object",
          properties: {
            file: FILE,
            sheetName: SHEET,
            headerRow: { type: "integer", description: "Optional header row. Detected when omitted." },
            headers: { type: "array", items: { type: "string" }, description: "Optional header names to look for (case and spacing ignored, partial match)." },
          },
          required: ["file", "sheetName"],
        },
        annotations: { readOnlyHint: true },
      },
      {
        name: "read_columns",
        description:
          "Fast, compact read of chosen columns of a large sheet as tab-separated text, with row numbers. Much cheaper than read_sheet for tall sheets. " +
          "Page with fromRow/limit; filter with onlyEmpty or onlyFilled. Rows where all the chosen columns are empty are left out. Values are those Excel last saved (formula results); dates show as Excel serial numbers.",
        inputSchema: {
          type: "object",
          properties: {
            file: FILE,
            sheetName: SHEET,
            columns: { ...COLS, description: "Up to 30 column letters, e.g. ['A','R','S','AA']." },
            fromRow: { type: "integer", description: "First row to read (default 1)." },
            limit: { type: "integer", description: "Rows to return (default 300, max 2000)." },
            headerRow: { type: "integer", description: "Optional header row to print the column names from." },
            onlyEmpty: { type: "string", description: "Optional column letter: only rows where this column is empty." },
            onlyFilled: { type: "string", description: "Optional column letter: only rows where this column has a value." },
          },
          required: ["file", "sheetName", "columns"],
        },
        annotations: { readOnlyHint: true },
      },
      {
        name: "match_rows",
        description:
          "Match rows between two sheets of one workbook (e.g. a register and a verification list) inside XLSafe, one-to-one, and keep the result as a match id. " +
          "keys say what to compare: each key lists columns on the left and right; the best-scoring column combination counts. groupColumn on both sides " +
          "restricts matches to the same group (e.g. same location). mode: 'exact', 'normalized' (ignores case, spaces, punctuation) or 'fuzzy' (default; scores 0-1 on words and spelling). " +
          "Pairs scoring at least threshold are 'confident'; pairs between minScore and threshold are 'borderline' for you to judge with review_matches. " +
          "Nothing is written. Then use assign_ids to write IDs for the pairs.",
        inputSchema: {
          type: "object",
          properties: {
            file: FILE,
            left: SIDE,
            right: SIDE,
            keys: {
              type: "array",
              description: "What to compare, e.g. [{left:['R','S'], right:['D']}, {left:['P'], right:['G','H'], weight:0.5}].",
              items: {
                type: "object",
                properties: { left: COLS, right: COLS, weight: { type: "number", description: "Default 1." } },
                required: ["left", "right"],
              },
            },
            mode: { type: "string", enum: ["exact", "normalized", "fuzzy"] },
            threshold: { type: "number", description: "Score for a confident match, 0-1 (default 0.85)." },
            minScore: { type: "number", description: "Lowest score kept as borderline, 0-1 (default 0.6)." },
          },
          required: ["file", "left", "right", "keys"],
        },
        annotations: { readOnlyHint: true },
      },
      {
        name: "review_matches",
        description:
          "Page through a match_rows result: 'confident' or 'borderline' pairs (with both rows' values and the score), or 'unmatched_left' / 'unmatched_right' rows.",
        inputSchema: {
          type: "object",
          properties: {
            matchId: { type: "string" },
            show: { type: "string", enum: ["confident", "borderline", "unmatched_left", "unmatched_right"] },
            offset: { type: "integer", description: "Default 0." },
            limit: { type: "integer", description: "Default 100, max 500." },
            group: { type: "string", description: "Optional: only this group (e.g. one location), when match_rows used groupColumn." },
          },
          required: ["matchId", "show"],
        },
        annotations: { readOnlyHint: true },
      },
      {
        name: "assign_ids",
        description:
          "Write a new unique ID into both rows of each matched pair from match_rows, e.g. AST-02930, AST-02931... IDs are prefix + a zero-padded number counting up from " +
          "startNumber; any number already used in either sheet (or anywhere in the workbook's shared text) is skipped, so IDs never repeat. Only empty, non-formula cells are written; others are reported. " +
          "By default only confident pairs are used: add borderline pairs you checked with accept, drop pairs with reject (each as [leftRow, rightRow]). " +
          "Edits a safe working copy; needs the user's approval.",
        inputSchema: {
          type: "object",
          properties: {
            matchId: { type: "string" },
            leftColumn: { type: "string", description: "Column letter on the left sheet to write the ID into." },
            rightColumn: { type: "string", description: "Column letter on the right sheet to write the ID into." },
            prefix: { type: "string", description: "e.g. 'AST-'." },
            startNumber: { type: "integer", description: "First number to use, e.g. 2930." },
            digits: { type: "integer", description: "Zero-padded width, e.g. 5 for 02930 (default 5)." },
            includeBorderline: { type: "boolean", description: "Also use every borderline pair (default false)." },
            accept: { type: "array", items: { type: "array", items: { type: "integer" } }, description: "Extra pairs [leftRow, rightRow] to include." },
            reject: { type: "array", items: { type: "array", items: { type: "integer" } }, description: "Pairs [leftRow, rightRow] to leave out." },
          },
          required: ["matchId", "leftColumn", "rightColumn", "prefix", "startNumber"],
        },
        annotations: { readOnlyHint: false, destructiveHint: true },
      },
      ...this.more.tools(),
    ];
  }

  async call(name: string, a: Record<string, unknown>): Promise<CallToolResult> {
    switch (name) {
      case "find_columns":
        return this.findColumns(a);
      case "read_columns":
        return this.readColumns(a);
      case "match_rows":
        return this.matchRows(a);
      case "review_matches":
        return this.review(a);
      case "assign_ids":
        return this.queue(() => this.assignIds(a));
    }
    if (SheetTools.WRITES.has(name)) return this.queue(() => this.more.call(name, a));
    if (SheetTools.NAMES.has(name)) return this.more.call(name, a);
    throw new UserError(`Unknown tool '${name}'.`);
  }

  /** Writes to working copies run one at a time. */
  private queue(fn: () => Promise<CallToolResult>): Promise<CallToolResult> {
    const p = this.writing.then(fn);
    this.writing = p.catch(() => {});
    return p;
  }

  private async open(file: unknown): Promise<{ f: ResolvedFile; book: Book; path: string }> {
    const f = this.d.guard.resolve(file, this.d.maxBytes);
    const path = await this.d.workspace.readPath(f);
    return { f, book: await Book.open(path), path };
  }

  // ---------- find_columns ----------

  private async findColumns(a: Record<string, unknown>): Promise<CallToolResult> {
    const { f, book } = await this.open(a.file);
    const sheet = book.sheet(a.sheetName);
    let headerRow = optInt(a.headerRow, "headerRow");
    const headers = new Map<number, string>();
    if (!headerRow) {
      let best = 0;
      for await (const r of book.rows(sheet, { toRow: 50 })) {
        let n = 0;
        for (const c of r.cells.values()) if (!c.formula && c.value.trim() && isNaN(Number(c.value))) n++;
        if (n > best) [best, headerRow] = [n, r.row];
      }
      if (!headerRow) throw new UserError("Couldn't find a header row in the first 50 rows; pass headerRow.");
    }
    for await (const r of book.rows(sheet, { fromRow: headerRow, toRow: headerRow })) {
      for (const [c, cell] of r.cells) if (cell.value.trim()) headers.set(c, cell.value.replace(/\s+/g, " ").trim());
    }

    const wanted = Array.isArray(a.headers) ? a.headers.filter((h): h is string => typeof h === "string" && h.trim() !== "").slice(0, 40) : [];
    let cols: number[];
    const lookups: { query: string; columns: string[]; suggestions?: string[] }[] = [];
    if (wanted.length) {
      const set = new Set<number>();
      for (const q of wanted) {
        const nq = normalize(q);
        const hits = [...headers].filter(([, h]) => normalize(h).includes(nq)).map(([c]) => c);
        hits.forEach((c) => set.add(c));
        const entry: (typeof lookups)[number] = { query: q, columns: hits.map((c) => `${numToCol(c)} '${headers.get(c)}'`) };
        if (!hits.length) {
          entry.suggestions = [...headers]
            .map(([c, h]) => ({ c, h, s: similarity(q, h) }))
            .sort((x, y) => y.s - x.s)
            .slice(0, 3)
            .map((x) => `${numToCol(x.c)} '${x.h}'`);
        }
        lookups.push(entry);
      }
      cols = [...set].sort((x, y) => x - y);
    } else {
      cols = [...headers.keys()].sort((x, y) => x - y);
    }

    const cap = cols.length <= 30 ? 50_000 : 3_000;
    const stats = new Map(cols.map((c) => [c, { filled: 0, formulas: 0, counts: new Map<string, number>(), capped: false, samples: [] as string[] }]));
    let lastRow = headerRow;
    for await (const r of book.rows(sheet, { fromRow: headerRow + 1, cols: new Set(cols) })) {
      if (r.cells.size) lastRow = r.row;
      for (const [c, cell] of r.cells) {
        const s = stats.get(c)!;
        if (cell.formula) s.formulas++;
        const v = cell.value.trim();
        if (!v) continue;
        s.filled++;
        const n = s.counts.get(v);
        if (n !== undefined) s.counts.set(v, n + 1);
        else if (s.counts.size < cap) s.counts.set(v, 1);
        else s.capped = true;
        if (s.samples.length < 3 && !s.samples.includes(v)) s.samples.push(v.slice(0, 80));
      }
    }

    const byHeader = new Map<string, string[]>();
    for (const [c, h] of headers) {
      const k = normalize(h);
      byHeader.set(k, [...(byHeader.get(k) ?? []), numToCol(c)]);
    }
    const sameHeader = [...byHeader].filter(([, v]) => v.length > 1).map(([, v]) => `'${headers.get(colNum(v[0]))}' is the header of columns ${v.join(", ")}`);

    const columns = cols.map((c) => {
      const s = stats.get(c)!;
      const repeats = [...s.counts].filter(([, n]) => n > 1).sort((x, y) => y[1] - x[1]);
      return {
        column: numToCol(c),
        header: headers.get(c) ?? "",
        filled: s.filled,
        empty: lastRow - headerRow! - s.filled,
        formulas: s.formulas,
        distinct: s.capped ? `${s.counts.size}+` : s.counts.size,
        valuesUsedMoreThanOnce: repeats.length + (s.capped ? "+" : ""),
        topRepeats: repeats.slice(0, 5).map(([v, n]) => `${v.slice(0, 60)} (x${n})`),
        samples: s.samples,
      };
    });
    this.d.audit.log("tool", `find_columns ${f.aiPath} [${sheet.name}]`, true);
    return json({
      sheet: sheet.name,
      headerRow,
      lastDataRow: lastRow,
      ...(lookups.length ? { lookups } : {}),
      ...(sameHeader.length ? { warning: sameHeader } : {}),
      columns,
    });
  }

  // ---------- read_columns ----------

  private async readColumns(a: Record<string, unknown>): Promise<CallToolResult> {
    const { f, book } = await this.open(a.file);
    const sheet = book.sheet(a.sheetName);
    if (!Array.isArray(a.columns) || !a.columns.length) throw new UserError("Give 'columns', e.g. ['A','R','S'].");
    if (a.columns.length > 30) throw new UserError("At most 30 columns per call.");
    const cols = a.columns.map((c) => parseCol(c));
    const onlyEmpty = a.onlyEmpty ? parseCol(a.onlyEmpty, "onlyEmpty column") : 0;
    const onlyFilled = a.onlyFilled ? parseCol(a.onlyFilled, "onlyFilled column") : 0;
    const fromRow = optInt(a.fromRow, "fromRow") ?? 1;
    const limit = Math.min(optInt(a.limit, "limit") ?? 300, 2000);
    const headerRow = optInt(a.headerRow, "headerRow");
    const need = new Set([...cols, ...(onlyEmpty ? [onlyEmpty] : []), ...(onlyFilled ? [onlyFilled] : [])]);

    const lines: string[] = ["row\t" + cols.map(numToCol).join("\t")];
    if (headerRow) {
      for await (const r of book.rows(sheet, { fromRow: headerRow, toRow: headerRow, cols: need }))
        lines.push(`(header ${r.row})\t` + cols.map((c) => cellText(r.cells.get(c))).join("\t"));
    }
    let size = lines.join("\n").length;
    let count = 0;
    let next: number | null = null;
    for await (const r of book.rows(sheet, { fromRow, cols: need })) {
      if (onlyEmpty && r.cells.get(onlyEmpty)?.value.trim()) continue;
      if (onlyFilled && !r.cells.get(onlyFilled)?.value.trim()) continue;
      if (!cols.some((c) => r.cells.get(c)?.value.trim())) continue;
      if (count >= limit || size > MAX_TEXT) {
        next = r.row;
        break;
      }
      const line = r.row + "\t" + cols.map((c) => cellText(r.cells.get(c))).join("\t");
      lines.push(line);
      size += line.length + 1;
      count++;
    }
    lines.push(next ? `\n[${count} rows shown. More rows follow: call again with fromRow=${next}.]` : `\n[${count} rows shown. End of sheet.]`);
    this.d.audit.log("tool", `read_columns ${f.aiPath} [${sheet.name}] ${cols.map(numToCol).join(",")} from ${fromRow}`, true);
    return text(lines.join("\n"));
  }

  // ---------- match_rows ----------

  private async matchRows(a: Record<string, unknown>): Promise<CallToolResult> {
    const { f, book, path } = await this.open(a.file);
    const mode = (a.mode ?? "fuzzy") as MatchMode;
    if (!["exact", "normalized", "fuzzy"].includes(mode)) throw new UserError("mode must be 'exact', 'normalized' or 'fuzzy'.");
    const threshold = num01(a.threshold, 0.85, "threshold");
    const minScore = Math.min(num01(a.minScore, 0.6, "minScore"), threshold);
    if (!Array.isArray(a.keys) || !a.keys.length) throw new UserError("Give at least one key, e.g. [{left:['R'], right:['D']}].");
    if (a.keys.length > 10) throw new UserError("At most 10 keys.");
    const keys = a.keys.map((k, i) => {
      const o = (k ?? {}) as Record<string, unknown>;
      if (!Array.isArray(o.left) || !o.left.length || !Array.isArray(o.right) || !o.right.length)
        throw new UserError(`Key ${i + 1} needs 'left' and 'right' column lists.`);
      const weight = o.weight === undefined ? 1 : Number(o.weight);
      if (!(weight > 0)) throw new UserError(`Key ${i + 1}: weight must be above 0.`);
      return { left: o.left.map((c) => parseCol(c)), right: o.right.map((c) => parseCol(c)), weight };
    });
    const L = side(a.left, "left"),
      R = side(a.right, "right");
    if (!!L.group !== !!R.group) throw new UserError("Give groupColumn on both sides, or on neither.");

    const load = async (s: ReturnType<typeof side>, which: "left" | "right") => {
      const sheet = book.sheet(s.sheetName);
      const keyCols = keys.map((k) => k[which]);
      const need = new Set([...keyCols.flat(), ...s.skip, ...(s.group ? [s.group] : [])]);
      const recs: MatchRecord[] = [];
      const show = new Map<number, string>();
      const groupNames = new Map<string, string>();
      let skippedFilled = 0,
        skippedNoKeys = 0;
      for await (const r of book.rows(sheet, { fromRow: s.firstRow, toRow: s.lastRow, cols: need })) {
        if (!r.cells.size) continue;
        if (s.skip.some((c) => r.cells.get(c)?.value.trim())) {
          skippedFilled++;
          continue;
        }
        const kv = keyCols.map((cs) => cs.map((c) => r.cells.get(c)?.value ?? ""));
        if (!kv.flat().some((v) => v.trim())) {
          skippedNoKeys++;
          continue;
        }
        const graw = s.group ? (r.cells.get(s.group)?.value ?? "").trim() : "";
        const group = s.group ? normalize(graw) : "";
        if (!groupNames.has(group)) groupNames.set(group, graw);
        recs.push({ row: r.row, group, keys: kv });
        const parts = [...need].filter((c) => !s.skip.includes(c)).sort((x, y) => x - y);
        show.set(r.row, parts.map((c) => `${numToCol(c)}: ${(r.cells.get(c)?.value ?? "").replace(/\s+/g, " ").slice(0, 70)}`).join(" | "));
      }
      return { sheet, recs, show, groupNames, skippedFilled, skippedNoKeys };
    };
    const left = await load(L, "left");
    const right = await load(R, "right");
    const out = matchRecords(left.recs, right.recs, keys, mode, minScore);

    const plan: Plan = {
      id: "m" + crypto.randomBytes(3).toString("hex"),
      aiPath: f.aiPath,
      hash: await sha256File(path),
      createdAt: Date.now(),
      mode,
      threshold,
      left: { sheet: left.sheet.name, rows: new Set(left.recs.map((r) => r.row)), show: left.show, group: new Map(left.recs.map((r) => [r.row, r.group])) },
      right: {
        sheet: right.sheet.name,
        rows: new Set(right.recs.map((r) => r.row)),
        show: right.show,
        group: new Map(right.recs.map((r) => [r.row, r.group])),
      },
      pairs: out.pairs,
      unmatchedLeft: out.unmatchedLeft,
      unmatchedRight: out.unmatchedRight,
    };
    this.plans.set(plan.id, plan);
    if (this.plans.size > MAX_PLANS) this.plans.delete(this.plans.keys().next().value!);

    const confident = out.pairs.filter((p) => p.score >= threshold);
    const borderline = out.pairs.filter((p) => p.score < threshold);
    let groups: unknown[] | undefined, groupsOnlyOnRight: string[] | undefined, groupsOnlyOnLeft: string[] | undefined;
    if (L.group) {
      const g = new Map<string, { group: string; leftRows: number; rightRows: number; confident: number; borderline: number }>();
      const get = (k: string) => {
        let x = g.get(k);
        if (!x) g.set(k, (x = { group: left.groupNames.get(k) ?? right.groupNames.get(k) ?? k, leftRows: 0, rightRows: 0, confident: 0, borderline: 0 }));
        return x;
      };
      for (const r of left.recs) get(r.group).leftRows++;
      for (const r of right.recs) get(r.group).rightRows++;
      for (const p of out.pairs) get(plan.right.group.get(p.right)!)[p.score >= threshold ? "confident" : "borderline"]++;
      groups = [...g.values()].sort((x, y) => x.group.localeCompare(y.group)).slice(0, 80);
      groupsOnlyOnRight = [...g.values()].filter((x) => !x.leftRows && x.rightRows).map((x) => `${x.group || "(blank)"} (${x.rightRows} rows)`);
      groupsOnlyOnLeft = [...g.values()].filter((x) => x.leftRows && !x.rightRows).map((x) => `${x.group || "(blank)"} (${x.leftRows} rows)`);
    }
    const showPair = (p: Plan["pairs"][number]) => ({
      left: p.left,
      right: p.right,
      score: p.score,
      leftValues: plan.left.show.get(p.left),
      rightValues: plan.right.show.get(p.right),
    });

    this.d.audit.log(
      "tool",
      `match_rows ${f.aiPath} [${left.sheet.name} ↔ ${right.sheet.name}] ${confident.length} confident, ${borderline.length} borderline`,
      true,
    );
    return json({
      matchId: plan.id,
      mode,
      threshold,
      minScore,
      left: { sheet: left.sheet.name, rowsCompared: left.recs.length, skippedAlreadyFilled: left.skippedFilled, skippedNoKeyValues: left.skippedNoKeys },
      right: { sheet: right.sheet.name, rowsCompared: right.recs.length, skippedAlreadyFilled: right.skippedFilled, skippedNoKeyValues: right.skippedNoKeys },
      confidentPairs: confident.length,
      borderlinePairs: borderline.length,
      unmatchedLeft: out.unmatchedLeft.length,
      unmatchedRight: out.unmatchedRight.length,
      ...(groups ? { groups, groupsOnlyOnRight, groupsOnlyOnLeft } : {}),
      weakestConfident: confident.slice(-8).map(showPair),
      borderlineSample: borderline.slice(0, 15).map(showPair),
      unmatchedRightSample: out.unmatchedRight.slice(0, 8).map((r) => ({ row: r, values: plan.right.show.get(r) })),
      next:
        "Check the weakest confident pairs and the borderline ones with review_matches. Then call assign_ids with this matchId " +
        "(accept the borderline pairs you agree with, reject any wrong confident ones). If the scores look off, run match_rows again with other keys or thresholds.",
    });
  }

  private plan(id: unknown): Plan {
    const p = typeof id === "string" ? this.plans.get(id) : undefined;
    if (!p) throw new UserError(`No match result '${String(id)}'. Run match_rows again (results are kept for this session only).`);
    return p;
  }

  private review(a: Record<string, unknown>): CallToolResult {
    const plan = this.plan(a.matchId);
    const offset = optInt(a.offset, "offset") ?? 0;
    const limit = Math.min(optInt(a.limit, "limit") ?? 100, 500);
    const g = typeof a.group === "string" && a.group.trim() ? normalize(a.group) : null;
    const inL = (r: number) => g === null || plan.left.group.get(r) === g;
    const inR = (r: number) => g === null || plan.right.group.get(r) === g;
    let rows: unknown[];
    switch (a.show) {
      case "confident":
      case "borderline": {
        const want = a.show === "confident";
        rows = plan.pairs
          .filter((p) => p.score >= plan.threshold === want && inR(p.right))
          .map((p) => ({ left: p.left, right: p.right, score: p.score, leftValues: plan.left.show.get(p.left), rightValues: plan.right.show.get(p.right) }));
        break;
      }
      case "unmatched_left":
        rows = plan.unmatchedLeft.filter(inL).map((r) => ({ row: r, values: plan.left.show.get(r) }));
        break;
      case "unmatched_right":
        rows = plan.unmatchedRight.filter(inR).map((r) => ({ row: r, values: plan.right.show.get(r) }));
        break;
      default:
        throw new UserError("show must be 'confident', 'borderline', 'unmatched_left' or 'unmatched_right'.");
    }
    const page = rows.slice(offset, offset + limit);
    return json({
      matchId: plan.id,
      show: a.show,
      leftSheet: plan.left.sheet,
      rightSheet: plan.right.sheet,
      total: rows.length,
      offset,
      items: page,
      ...(offset + limit < rows.length ? { next: `offset=${offset + limit}` } : {}),
    });
  }

  // ---------- assign_ids ----------

  private async assignIds(a: Record<string, unknown>): Promise<CallToolResult> {
    const plan = this.plan(a.matchId);
    const f = this.d.guard.resolve(plan.aiPath, this.d.maxBytes);
    const leftCol = parseCol(a.leftColumn, "leftColumn");
    const rightCol = parseCol(a.rightColumn, "rightColumn");
    const prefix = typeof a.prefix === "string" ? a.prefix : "";
    if (!prefix.trim() || prefix.length > 20) throw new UserError("Give a prefix of 1-20 characters, e.g. 'AST-'.");
    const start = optInt(a.startNumber, "startNumber");
    if (start === undefined || start < 0) throw new UserError("Give startNumber, e.g. 2930.");
    const digits = optInt(a.digits, "digits") ?? 5;
    if (digits < 1 || digits > 12) throw new UserError("digits must be 1-12.");

    // Which pairs.
    const key = (l: number, r: number) => `${l}:${r}`;
    const pairList = (v: unknown, name: string): [number, number][] => {
      if (v === undefined) return [];
      if (!Array.isArray(v)) throw new UserError(`${name} must be a list of [leftRow, rightRow].`);
      return v.map((p) => {
        if (!Array.isArray(p) || p.length !== 2 || !p.every((n) => Number.isInteger(n))) throw new UserError(`${name}: each item must be [leftRow, rightRow].`);
        return [p[0], p[1]] as [number, number];
      });
    };
    const reject = new Set(pairList(a.reject, "reject").map(([l, r]) => key(l, r)));
    const chosen = new Map<string, [number, number]>();
    for (const p of plan.pairs) {
      if ((p.score >= plan.threshold || a.includeBorderline === true) && !reject.has(key(p.left, p.right))) chosen.set(key(p.left, p.right), [p.left, p.right]);
    }
    for (const [l, r] of pairList(a.accept, "accept")) {
      if (!plan.left.rows.has(l)) throw new UserError(`accept: row ${l} isn't one of the left rows compared in ${plan.id}.`);
      if (!plan.right.rows.has(r)) throw new UserError(`accept: row ${r} isn't one of the right rows compared in ${plan.id}.`);
      chosen.set(key(l, r), [l, r]);
    }
    const seenL = new Map<number, number>(),
      seenR = new Map<number, number>();
    const clashes: string[] = [];
    for (const [l, r] of chosen.values()) {
      if (seenL.has(l)) clashes.push(`left row ${l} is paired with right rows ${seenL.get(l)} and ${r}`);
      if (seenR.has(r)) clashes.push(`right row ${r} is paired with left rows ${seenR.get(r)} and ${l}`);
      seenL.set(l, r);
      seenR.set(r, l);
    }
    if (clashes.length) throw new UserError(`Each row can get only one ID. Fix these (use reject): ${clashes.slice(0, 10).join("; ")}.`);
    if (!chosen.size) return text("No pairs selected, nothing written.", true);
    const pairs = [...chosen.values()].sort((x, y) => x[0] - y[0] || x[1] - y[1]);

    // The file must be exactly what was matched.
    const readPath = await this.d.workspace.readPath(f);
    if ((await sha256File(readPath)) !== plan.hash) {
      throw new UserError(`'${plan.aiPath}' changed after match_rows (${plan.id}); row numbers may have moved. Run match_rows again.`);
    }
    const wb = await WorkbookPatch.open(readPath);
    const ls = wb.book.sheet(plan.left.sheet),
      rs = wb.book.sheet(plan.right.sheet);
    if (ls.path === rs.path && leftCol === rightCol) throw new UserError("Left and right are the same sheet and column.");

    // Numbers already used: any matching text in the shared-string table (so anywhere in the
    // workbook) and any inline or formula text in the two sheets.
    const esc = (x: string) => x.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
    const idRe = new RegExp("^\\s*" + esc(prefix) + "(\\d+)\\s*$");
    const used = new Set<number>();
    for (const t of wb.book.strings()) {
      const m = idRe.exec(t);
      if (m) used.add(Number(m[1]));
    }
    const xmlRe = new RegExp(">\\s*" + esc(encodeXml(prefix)) + "(\\d+)\\s*<", "g");
    for (const path of new Set([ls.path, rs.path])) for (const m of wb.sheetXml(path).matchAll(xmlRe)) used.add(Number(m[1]));

    // Target cells that can't be filled (not empty, or a formula), found by a dry run of the write.
    const blocked = new Map<string, string>(); // "L:row" / "R:row" -> reason
    const probe: CellEdit[] = pairs.flatMap(([l, r]) => [
      { sheet: ls.path, row: l, col: leftCol, value: "" },
      { sheet: rs.path, row: r, col: rightCol, value: "" },
    ]);
    for (const x of wb.check(probe).skipped) {
      const ref = splitRef(x.cell)!;
      if (x.sheet === ls.path && ref.col === leftCol) blocked.set(`L:${ref.row}`, `${x.cell} ${x.reason}`);
      if (x.sheet === rs.path && ref.col === rightCol) blocked.set(`R:${ref.row}`, `${x.cell} ${x.reason}`);
    }

    const skipped: string[] = [];
    const todo = pairs.filter(([l, r]) => {
      const why = blocked.get(`L:${l}`) ?? blocked.get(`R:${r}`);
      if (why) skipped.push(`[${l}, ${r}]: ${why}`);
      return !why;
    });
    if (!todo.length) return text(`Nothing written: every selected pair has a target cell that isn't empty. ${skipped.slice(0, 10).join("; ")}`, true);

    let n = start,
      skippedNumbers = 0;
    const max = 10 ** digits - 1;
    const edits: CellEdit[] = [];
    const assigned: { id: string; left: number; right: number }[] = [];
    for (const [l, r] of todo) {
      while (used.has(n)) {
        n++;
        skippedNumbers++;
      }
      if (n > max) throw new UserError(`Ran out of ${digits}-digit numbers after ${prefix}${max}. Use more digits.`);
      const id = prefix + String(n).padStart(digits, "0");
      used.add(n++);
      edits.push({ sheet: ls.path, row: l, col: leftCol, value: id }, { sheet: rs.path, row: r, col: rightCol, value: id });
      assigned.push({ id, left: l, right: r });
    }
    const first = assigned[0].id,
      last = assigned[assigned.length - 1].id;

    const reason =
      `Wants to write ${assigned.length} IDs (${first} to ${last}) into '${plan.left.sheet}' column ${numToCol(leftCol)} ` +
      `and '${plan.right.sheet}' column ${numToCol(rightCol)}, one per matched pair. Only empty cells are filled.`;
    if (!(await this.d.approve(f, reason))) return text(`The user declined edit access to '${f.aiPath}'.`, true);

    const wc = await this.d.workspace.ensureCopy(f);
    if (isOpenInExcel(wc.workPath)) throw new UserError("The working copy is open in Excel. Ask the user to close it, then try again.");
    if ((await sha256File(wc.workPath)) !== plan.hash) {
      throw new UserError(`'${plan.aiPath}' changed after match_rows (${plan.id}). Run match_rows again.`);
    }
    // The working copy has the same bytes as the file just checked (hash above), so the
    // in-memory workbook is patched and saved over it directly.
    const res = wb.apply(edits);
    if (res.skipped.length) {
      const cells = res.skipped
        .slice(0, 15)
        .map((s) => `${s.cell} (${s.reason})`)
        .join(", ");
      throw new UserError(`Nothing was written: ${res.skipped.length} target cells can't be filled, e.g. ${cells}. Run match_rows again.`);
    }
    await wb.save(wc.workPath);
    this.d.workspace.markEdited(wc);
    this.d.onChange();
    this.plans.delete(plan.id); // row state changed; a fresh match is needed for more
    this.d.audit.log("tool", `assign_ids ${f.aiPath} ${assigned.length} IDs ${first}..${last}`, true, { write: true });

    return json({
      written: assigned.length,
      cellsWritten: res.written,
      firstId: first,
      lastId: last,
      numbersSkippedBecauseAlreadyUsed: skippedNumbers,
      pairsSkipped: skipped.length,
      ...(skipped.length ? { skippedExamples: skipped.slice(0, 20) } : {}),
      assignedSample: assigned.slice(0, 20),
      note: "Written to the working copy. Tell the user to open XLSafe, review the changes and apply them. Use read_columns to check the results.",
    });
  }
}

function side(v: unknown, name: string) {
  const o = (v ?? {}) as Record<string, unknown>;
  if (typeof v !== "object" || v === null) throw new UserError(`'${name}' must be an object with sheetName and firstRow.`);
  const firstRow = optInt(o.firstRow, `${name}.firstRow`);
  if (!firstRow) throw new UserError(`${name}.firstRow is required (the first data row, below the header).`);
  return {
    sheetName: o.sheetName,
    firstRow,
    lastRow: optInt(o.lastRow, `${name}.lastRow`),
    group: o.groupColumn ? parseCol(o.groupColumn, `${name}.groupColumn`) : 0,
    skip: Array.isArray(o.skipIfFilled) ? o.skipIfFilled.map((c) => parseCol(c, `${name}.skipIfFilled`)) : [],
  };
}

function optInt(v: unknown, name: string): number | undefined {
  if (v === undefined || v === null || v === "") return undefined;
  const n = Number(v);
  if (!Number.isInteger(n) || n < 0 || n > 1_048_576) throw new UserError(`'${name}' must be a whole number.`);
  return n;
}

function num01(v: unknown, def: number, name: string): number {
  if (v === undefined || v === null) return def;
  const n = Number(v);
  if (!(n >= 0 && n <= 1)) throw new UserError(`'${name}' must be between 0 and 1.`);
  return n;
}

function colNum(letters: string): number {
  return parseCol(letters);
}

function cellText(c: Cell | undefined): string {
  return (c?.value ?? "").replace(/[\t\r\n]+/g, " ").slice(0, 300);
}

function text(t: string, isError = false): CallToolResult {
  return { content: [{ type: "text", text: t }], isError };
}

function json(o: unknown): CallToolResult {
  return text(JSON.stringify(o, null, 1));
}
