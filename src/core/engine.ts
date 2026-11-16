import path from "node:path";
import fs from "node:fs";
import { EventEmitter } from "node:events";
import { AuditLog } from "./audit.js";
import { BackupStore, BackupGroup } from "./backups.js";
import type { Settings } from "./config.js";
import { diffWorkbooks, DiffResult } from "./diff.js";
import { isOpenInExcel } from "./fileops.js";
import { FolderGuard, UserError } from "./fsguard.js";
import { McpHttpServer } from "./server.js";
import { Approver, ToolLayer } from "./tools.js";
import { Tunnel, TunnelError } from "./tunnel.js";
import { TailscaleFunnel } from "./tailscale.js";
import { Upstream } from "./upstream.js";
import { Workspace } from "./workspace.js";

export interface EngineOptions {
  dataDir: string;
  excelServerPath: string;
  cloudflaredPath: string;
  tailscalePath: string;
  approver: Approver;
  version: string;
}

export interface SharingState {
  status: "stopped" | "starting" | "running" | "error";
  connectorUrl?: string;
  expiresAt?: number;
  error?: string;
  /** A link that fixes `error` (e.g. turn on Tailscale Funnel). */
  actionUrl?: string;
  /** Informational message, e.g. why sharing stopped. */
  notice?: string;
  folders: { label: string; dir: string }[];
  approvals: { all: boolean; files: number };
}

export interface ChangeInfo {
  id: string;
  fileName: string;
  originalPath: string;
  aiPath: string | null;
  editCount: number;
  createdAt: string;
  lastEditAt: string | null;
  openInExcel: boolean;
}

/** Everything the app does, independent of Electron (so it can be tested headless). */
export class Engine extends EventEmitter {
  readonly audit: AuditLog;
  readonly backups: BackupStore;
  readonly workspace: Workspace;
  private upstream: Upstream;
  private guard = new FolderGuard([]);
  private tools: ToolLayer | null = null;
  private server: McpHttpServer | null = null;
  private tunnel: Tunnel | TailscaleFunnel | null = null;
  private expiryTimer: NodeJS.Timeout | null = null;
  private st: SharingState = { status: "stopped", folders: [], approvals: { all: false, files: 0 } };

  constructor(private o: EngineOptions) {
    super();
    this.audit = new AuditLog(path.join(o.dataDir, "logs"));
    this.backups = new BackupStore(path.join(o.dataDir, "backups"));
    this.workspace = new Workspace(path.join(o.dataDir, "work"), this.backups);
    this.upstream = new Upstream(o.excelServerPath);
  }

  state(): SharingState {
    return { ...this.st, approvals: this.tools?.approvalSummary() ?? { all: false, files: 0 } };
  }

  private set(patch: Partial<SharingState>): void {
    this.st = { ...this.st, ...patch };
    this.emit("state", this.state());
  }

  /** Start sharing. `secret` and `tunnelToken` are already decrypted. */
  async startSharing(s: Settings, secret: string, tunnelToken: string): Promise<SharingState> {
    if (this.st.status === "running" || this.st.status === "starting") return this.state();
    this.guard = new FolderGuard(s.folders);
    if (!this.guard.roots.length) {
      this.set({ status: "error", error: "None of your chosen folders could be found. Add a folder in Settings." });
      return this.state();
    }
    this.set({ status: "starting", error: undefined, actionUrl: undefined, notice: undefined, connectorUrl: undefined, folders: this.guard.roots });
    try {
      await this.upstream.start();
      this.tools = new ToolLayer({
        guard: this.guard,
        workspace: this.workspace,
        upstream: this.upstream,
        audit: this.audit,
        approver: this.o.approver,
        maxBytes: s.maxFileSizeMB * 1024 * 1024,
        dataDir: this.o.dataDir,
        onChange: () => this.emit("changes"),
      });
      const expiresAt = Date.now() + s.sessionTimeoutMinutes * 60_000;
      this.server = new McpHttpServer({
        port: s.port,
        secret,
        tools: this.tools,
        audit: this.audit,
        expiresAt,
        version: this.o.version,
        clientIpHeader: s.tunnelMode === "tailscale" ? "x-forwarded-for" : s.tunnelMode === "none" ? undefined : "cf-connecting-ip",
      });
      const port = await this.server.start();

      let base = `http://127.0.0.1:${port}`;
      if (s.tunnelMode === "tailscale") {
        this.tunnel = new TailscaleFunnel(this.o.tailscalePath, port);
      } else if (s.tunnelMode !== "none") {
        this.tunnel = new Tunnel({
          cloudflaredPath: this.o.cloudflaredPath,
          localPort: port,
          mode: s.tunnelMode,
          token: tunnelToken,
          hostname: s.namedTunnelHostname,
        });
      }
      if (this.tunnel) {
        this.tunnel.on("lost", (e: Error) => {
          this.audit.log("sharing", e.message, false);
          void this.stopSharing(`${e.message} Click "Start sharing" to reconnect.`, true);
        });
        base = await this.tunnel.start();
      }
      this.expiryTimer = setTimeout(() => void this.stopSharing("Sharing stopped automatically because the time limit was reached."), expiresAt - Date.now());
      this.set({ status: "running", connectorUrl: `${base}/mcp/${secret}`, expiresAt });
      this.audit.log("sharing", `Started sharing ${this.guard.roots.map((r) => r.label).join(", ")} (${s.tunnelMode === "none" ? "this computer only" : "via secure tunnel"})`);
    } catch (e) {
      await this.teardown();
      const msg = e instanceof Error ? e.message : String(e);
      this.audit.log("sharing", `Could not start sharing: ${msg}`, false);
      this.set({ status: "error", error: msg, actionUrl: e instanceof TunnelError ? e.actionUrl : undefined, connectorUrl: undefined });
    }
    return this.state();
  }

  async stopSharing(reason?: string, isError = false): Promise<void> {
    const wasRunning = this.st.status === "running" || this.st.status === "starting";
    await this.teardown();
    if (wasRunning) this.audit.log("sharing", reason ?? "Stopped sharing", !isError);
    this.set({
      status: isError ? "error" : "stopped",
      error: isError ? reason : undefined,
      notice: isError ? undefined : reason,
      actionUrl: undefined,
      connectorUrl: undefined,
      expiresAt: undefined,
    });
  }

  private async teardown(): Promise<void> {
    if (this.expiryTimer) clearTimeout(this.expiryTimer);
    this.expiryTimer = null;
    this.tools?.resetApprovals();
    this.tools = null;
    await this.tunnel?.stop();
    this.tunnel = null;
    await this.server?.stop();
    this.server = null;
    this.workspace.clearSnapshots();
  }

  async shutdown(): Promise<void> {
    await this.teardown();
    await this.upstream.stop();
  }

  // ----- changes the AI made, for the user to review -----

  listChanges(): ChangeInfo[] {
    const guard = new FolderGuard(this.st.folders.map((f) => f.dir));
    return this.workspace.list().map((w) => ({
      id: w.id,
      fileName: path.basename(w.originalPath),
      originalPath: w.originalPath,
      aiPath: guard.aiPathFor(w.originalPath),
      editCount: w.editCount,
      createdAt: w.createdAt,
      lastEditAt: w.lastEditAt,
      openInExcel: isOpenInExcel(w.workPath),
    }));
  }

  async diff(id: string): Promise<DiffResult & { originalChanged: boolean }> {
    const wc = this.workspace.get(id);
    const originalChanged = await this.workspace.originalChanged(wc);
    if (!fs.existsSync(wc.originalPath)) {
      return { sheetsAdded: [], sheetsRemoved: [], changes: [], truncated: false, totalChanges: 0, note: "The original file no longer exists.", originalChanged };
    }
    try {
      return { ...(await diffWorkbooks(wc.originalPath, wc.workPath)), originalChanged };
    } catch (e) {
      return {
        sheetsAdded: [],
        sheetsRemoved: [],
        changes: [],
        truncated: false,
        totalChanges: 0,
        note: `Couldn't compare the files automatically (${(e as Error).message}). Use "Open copy in Excel" to check the changes.`,
        originalChanged,
      };
    }
  }

  workPath(id: string): string {
    return this.workspace.get(id).workPath;
  }

  async apply(id: string, force = false): Promise<void> {
    const wc = await this.workspace.apply(id, { force });
    this.audit.log("apply", `Applied AI changes to ${wc.originalPath} (previous version backed up)`);
    this.emit("changes");
  }

  async discard(id: string): Promise<void> {
    const wc = await this.workspace.discard(id);
    this.audit.log("discard", `Discarded AI changes to ${wc.originalPath}`);
    this.emit("changes");
  }

  listBackups(): BackupGroup[] {
    return this.backups.list();
  }

  async restore(key: string, file: string): Promise<string> {
    const original = await this.backups.restore(key, file);
    this.audit.log("restore", `Restored ${original} from backup ${file.split("__")[0]}`);
    this.emit("changes");
    return original;
  }
}

export { UserError };
