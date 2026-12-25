import path from "node:path";
import type { CallToolResult, Tool } from "@modelcontextprotocol/sdk/types.js";
import type { AuditLog } from "./audit.js";
import { FolderGuard, pathKey, ResolvedFile, UserError } from "./fsguard.js";
import type { Upstream } from "./upstream.js";
import type { Workspace } from "./workspace.js";
import { buildFill, MAX_FILL_CELLS } from "./fill.js";
import { DataTools } from "./datatools.js";

export type ApprovalDecision = "file" | "all" | "deny";
export interface ApprovalRequest {
  file: string; // AI-facing path
  reason: string;
}
export type Approver = (req: ApprovalRequest) => Promise<ApprovalDecision>;

/** Upstream tools that only read. Anything else (including tools added upstream later) needs approval. */
const READ_TOOLS = new Set(["excel_describe_sheets", "excel_read_sheet"]);
/**
 * Never offered to the AI. screen_capture drives the real Excel app (and upstream leaves a hidden
 * EXCEL.EXE running that hijacks files the user opens). XLSafe's patched build drops it anyway.
 */
const BLOCKED_TOOLS = new Set(["excel_screen_capture"]);

const FILE_PARAM = {
  type: "string",
  description: "Excel file path exactly as returned by list_excel_files, e.g. 'Finance/2026/budget.xlsx'.",
};

export const SERVER_INSTRUCTIONS = `You are connected to XLSafe, which gives you access to Excel files in folders the user chose.
- Start with list_excel_files to see what is available. Refer to files by the paths it returns.
- Reading is always allowed. Editing needs the user's approval: call request_edit_access (or just call an editing tool and the user will be asked).
- You never edit the user's real files. Every edit goes to a private working copy; the user reviews the changes in the XLSafe app and decides whether to apply them. Tell the user to open XLSafe to review and apply when you are done.
- Reads show your own pending edits once you have edited a file.
- Large sheets (thousands of rows): don't read everything. Use find_columns to find the right columns by header (it also shows how full each column is and which values repeat), and read_columns for compact, paged reads of just the columns you need: both are much faster than describe_sheets and read_sheet on big files. For totals, counts and breakdowns, use summarize (group totals with filters) rather than reading rows; write formulas (SUMIFS, COUNTIFS...) only when the user wants them in the file. For a calculated column, use fill_formula. To write many values into a column (hundreds or thousands of rows), use write_column, not write_to_sheet.
- Before matching on a column or writing IDs into one, run check_column on it: it finds duplicates, blanks, text in number or ID columns, stray spaces and odd entries. Tell the user what it finds before changing anything.
- Bringing a value from one list into another by a shared key (VLOOKUP-style): use lookup_column, preview first, then write:true. Reconciling two lists or two files (what's missing, what differs): use compare_sheets.
- Matching rows between two lists (reconciliations, register vs. verification, giving matched items a shared ID): use match_rows, check the weakest and borderline pairs with review_matches, then assign_ids. Don't try to match thousands of rows by reading them yourself. Before matching, confirm the column letters with find_columns, and tell the user if the request names a column that doesn't fit (e.g. it holds quantities, not IDs) or two columns share the same header.
- Values you read back are computed by a built-in engine that doesn't support array arithmetic inside functions (e.g. SUMPRODUCT(A2:A9,1-B2:B9) shows #VALUE!). Excel calculates those correctly when the file is opened; prefer SUMIFS/COUNTIFS-style formulas when you need to read the result yourself.`;

interface Deps {
  guard: FolderGuard;
  workspace: Workspace;
  upstream: Upstream;
  audit: AuditLog;
  approver: Approver;
  maxBytes: number;
  dataDir: string;
  onChange: () => void;
}

export class ToolLayer {
  private approvedAll = false;
  private approved = new Set<string>();
  private queue: Promise<unknown> = Promise.resolve();
  private data: DataTools;

  constructor(private d: Deps) {
    this.data = new DataTools({
      guard: d.guard,
      workspace: d.workspace,
      audit: d.audit,
      maxBytes: d.maxBytes,
      approve: (f, reason) => this.ensureApproved(f, reason),
      onChange: d.onChange,
    });
  }

  listTools(): Tool[] {
    const builtins: Tool[] = [
      {
        name: "list_excel_files",
        description: "List the Excel files the user has shared. Optionally limit to one folder, e.g. 'Finance' or 'Finance/2026'.",
        inputSchema: { type: "object", properties: { folder: { type: "string", description: "Optional folder to list." } } },
        annotations: { readOnlyHint: true },
      },
      {
        name: "request_edit_access",
        description:
          "Ask the user for permission to edit a file. The user sees your reason in a pop-up. Edits always go to a safe working copy, never the original.",
        inputSchema: {
          type: "object",
          properties: { file: FILE_PARAM, reason: { type: "string", description: "Short, plain-language explanation of what you will change and why." } },
          required: ["file", "reason"],
        },
      },
      {
        name: "fill_formula",
        description: `Fill one formula down (and/or across) a whole range, like dragging Excel's fill handle. Write the formula for the FIRST cell of the range; relative references are adjusted for every other cell, $-locked ones are not. Use this instead of write_to_sheet for calculated columns on large sheets (up to ${MAX_FILL_CELLS.toLocaleString()} cells per call). Edits a safe working copy; needs the user's approval.`,
        inputSchema: {
          type: "object",
          properties: {
            file: FILE_PARAM,
            sheetName: { type: "string", description: "Sheet to fill." },
            range: { type: "string", description: "Target range, e.g. 'K2:K100001'." },
            formula: { type: "string", description: "Formula for the first cell of the range, e.g. '=F2*G2*(1-H2)'." },
          },
          required: ["file", "sheetName", "range", "formula"],
        },
        annotations: { readOnlyHint: false, destructiveHint: true },
      },
      {
        name: "get_status",
        description: "Show which files you may edit and which files have pending edits awaiting the user's review.",
        inputSchema: { type: "object", properties: {} },
        annotations: { readOnlyHint: true },
      },
    ];
    const proxied = this.upstreamTools().map((t) => {
      const schema = structuredClone(t.inputSchema) as Tool["inputSchema"] & { properties?: Record<string, unknown>; required?: string[] };
      const props = { file: FILE_PARAM, ...(schema.properties ?? {}) };
      delete (props as Record<string, unknown>).fileAbsolutePath;
      const required = ["file", ...(schema.required ?? []).filter((r) => r !== "fileAbsolutePath")];
      const isRead = READ_TOOLS.has(t.name);
      return {
        name: t.name.replace(/^excel_/, ""),
        description: (t.description ?? "") + (isRead ? "" : " (Edits a safe working copy; needs the user's approval.)"),
        inputSchema: { ...schema, properties: props, required },
        annotations: { readOnlyHint: isRead, destructiveHint: !isRead },
      } as Tool;
    });
    return [...builtins, ...this.data.tools(), ...proxied];
  }

  async call(name: string, rawArgs: Record<string, unknown> | undefined): Promise<CallToolResult> {
    const args = rawArgs ?? {};
    try {
      switch (name) {
        case "list_excel_files":
          return this.listFiles(args.folder);
        case "get_status":
          return this.status();
        case "fill_formula":
          return await this.fill(args);
        case "find_columns":
        case "read_columns":
        case "match_rows":
        case "review_matches":
        case "assign_ids":
        case "check_column":
        case "write_column":
        case "lookup_column":
        case "summarize":
        case "compare_sheets": {
          const res = await this.data.call(name, args);
          return { ...res, content: res.content.map((c) => (c.type === "text" ? { ...c, text: capText(this.scrub(c.text, [])) } : c)) };
        }
        case "request_edit_access": {
          const f = this.d.guard.resolve(args.file, this.d.maxBytes);
          const ok = await this.ensureApproved(f, String(args.reason ?? "").slice(0, 500) || "(no reason given)");
          return text(
            ok
              ? `Approved. You may now edit '${f.aiPath}'. Your edits go to a working copy that the user will review.`
              : `The user declined edit access to '${f.aiPath}'. Do not retry unless the user asks you to.`,
            !ok,
          );
        }
      }
      const upstreamName = "excel_" + name;
      const tool = this.upstreamTools().find((t) => t.name === upstreamName);
      if (!tool) throw new UserError(`Unknown tool '${name}'.`);
      return await this.proxy(tool, args);
    } catch (e) {
      const raw = (e as Error).message;
      const msg =
        e instanceof UserError
          ? e.message
          : /Connection closed/i.test(raw)
            ? "The Excel engine stopped unexpectedly during this operation and was restarted. The step may or may not have been saved: read the affected range to check before retrying."
            : `Something went wrong: ${raw}`;
      this.d.audit.log("tool", `${name} failed: ${msg}`, false, { file: safeFile(args.file) });
      return text(this.scrub(msg, []), true);
    }
  }

  private upstreamTools(): Tool[] {
    return this.d.upstream.listTools().filter((t) => !BLOCKED_TOOLS.has(t.name));
  }

  private listFiles(folder: unknown): CallToolResult {
    const files = this.d.guard.list(typeof folder === "string" ? folder : undefined);
    const pending = new Set(this.d.workspace.list().map((w) => pathKey(w.originalPath)));
    const rows = files.map(({ absPath, ...f }) => ({ ...f, hasYourPendingEdits: pending.has(pathKey(absPath)) }));
    this.d.audit.log("tool", `Listed files${folder ? ` in ${folder}` : ""} (${rows.length})`);
    return text(JSON.stringify({ folders: this.d.guard.roots.map((r) => r.label), files: rows }, null, 2));
  }

  private status(): CallToolResult {
    const pending = this.d.workspace
      .list()
      .map((w) => ({ file: this.d.guard.aiPathFor(w.originalPath), edits: w.editCount }))
      .filter((p) => p.file);
    return text(
      JSON.stringify(
        {
          editAccess: this.approvedAll ? "all shared files (this session)" : [...this.approved].length ? "only approved files" : "none yet",
          pendingReview: pending,
          note: "The user applies or discards your edits in the XLSafe app.",
        },
        null,
        2,
      ),
    );
  }

  private async fill(args: Record<string, unknown>): Promise<CallToolResult> {
    const f = this.d.guard.resolve(args.file, this.d.maxBytes);
    const sheetName = typeof args.sheetName === "string" ? args.sheetName : "";
    if (!sheetName) throw new UserError("Missing 'sheetName'.");
    const range = String(args.range ?? "").toUpperCase();
    const { values, cells } = buildFill(String(args.formula ?? ""), range);
    const reason = `Wants to fill a formula into ${cells.toLocaleString()} cells (${range}) on sheet '${sheetName}'.`;
    if (!(await this.ensureApproved(f, reason))) return text(`The user declined edit access to '${f.aiPath}'.`, true);

    const wc = await this.d.workspace.ensureCopy(f);
    const res = await this.d.upstream.call("excel_write_to_sheet", { fileAbsolutePath: wc.workPath, sheetName, newSheet: false, range, values });
    const failed = Boolean(res.isError);
    this.d.audit.log("tool", `fill_formula ${f.aiPath} [${sheetName}!${range}] ${cells.toLocaleString()} cells`, !failed, { write: true });
    if (failed) {
      const msg = (res.content ?? []).map((c) => (c.type === "text" ? c.text : "")).join("");
      return text(
        this.scrub(msg, [
          [wc.workPath, f.aiPath],
          [f.absPath, f.aiPath],
        ]),
        true,
      );
    }
    this.d.workspace.markEdited(wc);
    this.d.onChange();
    const lastRow = values[values.length - 1];
    return text(
      `Filled ${cells.toLocaleString()} cells in ${sheetName}!${range}. First: ${values[0][0]}  Last: ${lastRow[lastRow.length - 1]}. ` +
        "Excel recalculates these when the user opens the file.",
    );
  }

  private isApproved(f: ResolvedFile): boolean {
    return this.approvedAll || this.approved.has(pathKey(f.absPath));
  }

  /** Ask the user (one dialog at a time). */
  private ensureApproved(f: ResolvedFile, reason: string): Promise<boolean> {
    if (this.isApproved(f)) return Promise.resolve(true);
    const run = async () => {
      if (this.isApproved(f)) return true; // approved while we waited in the queue
      const decision = await this.d.approver({ file: f.aiPath, reason });
      if (decision === "all") this.approvedAll = true;
      if (decision === "file") this.approved.add(pathKey(f.absPath));
      this.d.audit.log(
        "approval",
        decision === "deny" ? `Denied edit access to ${f.aiPath}` : decision === "all" ? "Allowed edits to all shared files" : `Allowed edits to ${f.aiPath}`,
        decision !== "deny",
        { reason },
      );
      this.d.onChange();
      return decision !== "deny";
    };
    const p = this.queue.then(run, run);
    this.queue = p.catch(() => {});
    return p;
  }

  private async proxy(tool: Tool, args: Record<string, unknown>): Promise<CallToolResult> {
    const f = this.d.guard.resolve(args.file, this.d.maxBytes);
    const isRead = READ_TOOLS.has(tool.name);
    let target: string;
    let wc = null;
    if (isRead) {
      target = await this.d.workspace.readPath(f);
    } else {
      const reason = `Wants to run '${tool.name.replace(/^excel_/, "")}'${args.sheetName ? ` on sheet '${String(args.sheetName)}'` : ""}${args.range ? ` (${String(args.range)})` : ""}.`;
      if (!(await this.ensureApproved(f, reason))) {
        return text(`The user declined edit access to '${f.aiPath}'.`, true);
      }
      wc = await this.d.workspace.ensureCopy(f);
      target = wc.workPath;
    }

    // Only forward parameters the upstream tool declares, and always our own path.
    const declared = Object.keys((tool.inputSchema as { properties?: object }).properties ?? {});
    const fwd: Record<string, unknown> = {};
    for (const k of declared) if (k !== "fileAbsolutePath" && k in args) fwd[k] = args[k];
    fwd.fileAbsolutePath = target;

    const res = await this.d.upstream.call(tool.name, fwd);
    if (wc && !res.isError) {
      this.d.workspace.markEdited(wc);
      this.d.onChange();
    }
    this.d.audit.log(
      "tool",
      `${tool.name.replace(/^excel_/, "")} ${f.aiPath}${args.sheetName ? ` [${String(args.sheetName)}${args.range ? "!" + String(args.range) : ""}]` : ""}`,
      !res.isError,
      {
        write: !isRead,
      },
    );
    return {
      ...res,
      content: (res.content ?? []).map((c) =>
        c.type === "text"
          ? {
              ...c,
              text: capText(
                this.scrub(c.text, [
                  [target, f.aiPath],
                  [f.absPath, f.aiPath],
                ]),
              ),
            }
          : c,
      ),
    };
  }

  /** Never leak real disk paths to the AI. */
  private scrub(s: string, pairs: [string, string][]): string {
    const all: [string, string][] = [...pairs, [this.d.dataDir, "[XLSafe data]"]];
    for (const r of this.d.guard.roots) all.push([r.dir, r.label]);
    for (const [from, to] of all) {
      for (const variant of new Set([from, from.replace(/\\/g, "\\\\"), from.replace(/\\/g, "/")])) {
        s = s.split(variant).join(to);
        if (process.platform === "win32") s = s.replace(new RegExp(escapeRe(variant), "gi"), to);
      }
    }
    return s;
  }

  resetApprovals(): void {
    this.approvedAll = false;
    this.approved.clear();
  }

  approvalSummary(): { all: boolean; files: number } {
    return { all: this.approvedAll, files: this.approved.size };
  }
}

const MAX_REPLY_CHARS = 200_000;

/** Keep any single reply small enough for the AI's context. */
function capText(t: string): string {
  if (t.length <= MAX_REPLY_CHARS) return t;
  return (
    t.slice(0, MAX_REPLY_CHARS) +
    `\n\n[XLSafe: reply truncated; ${(t.length - MAX_REPLY_CHARS).toLocaleString()} more characters not shown. Read a smaller range.]`
  );
}

function text(t: string, isError = false): CallToolResult {
  return { content: [{ type: "text", text: t }], isError };
}

function safeFile(v: unknown): string | undefined {
  return typeof v === "string" ? path.basename(v).slice(0, 200) : undefined;
}

function escapeRe(s: string): string {
  return s.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
}
