import fs from "node:fs";
import path from "node:path";
import crypto from "node:crypto";

export type TunnelMode = "quick" | "named" | "tailscale" | "none";

export interface Settings {
  /** Folders the AI may see. Absolute paths. */
  folders: string[];
  tunnelMode: TunnelMode;
  /** Public hostname of a Cloudflare named tunnel (stable link), e.g. excel.example.com */
  namedTunnelHostname: string;
  /** Encrypted (or plain, see secretsEncrypted) Cloudflare tunnel token. */
  namedTunnelToken: string;
  /** Encrypted (or plain) secret that forms part of the connector URL. */
  secret: string;
  secretsEncrypted: boolean;
  port: number;
  sessionTimeoutMinutes: number;
  approvalTimeoutSeconds: number;
  maxFileSizeMB: number;
  setupComplete: boolean;
  /** Windows: keep a Start menu / Desktop shortcut pointing at this exe. */
  startMenuShortcut: boolean;
  desktopShortcut: boolean;
}

export const DEFAULT_SETTINGS: Settings = {
  folders: [],
  tunnelMode: "quick",
  namedTunnelHostname: "",
  namedTunnelToken: "",
  secret: "",
  secretsEncrypted: false,
  port: 47821,
  sessionTimeoutMinutes: 120,
  approvalTimeoutSeconds: 75,
  maxFileSizeMB: 50,
  setupComplete: false,
  startMenuShortcut: true,
  desktopShortcut: false,
};

export const ALLOWED_TIMEOUTS = [30, 60, 120, 240, 480];
export const BACKUPS_TO_KEEP = 3;
export const EXCEL_EXTENSIONS = [".xlsx", ".xlsm", ".xltx", ".xltm"];

export function newSecret(): string {
  return crypto.randomBytes(32).toString("base64url");
}

export class SettingsStore {
  private file: string;
  constructor(dataDir: string) {
    this.file = path.join(dataDir, "settings.json");
  }

  load(): Settings {
    try {
      const raw = JSON.parse(fs.readFileSync(this.file, "utf8"));
      return sanitize({ ...DEFAULT_SETTINGS, ...raw });
    } catch {
      return { ...DEFAULT_SETTINGS };
    }
  }

  save(s: Settings): void {
    fs.mkdirSync(path.dirname(this.file), { recursive: true });
    const tmp = this.file + ".tmp";
    fs.writeFileSync(tmp, JSON.stringify(sanitize(s), null, 2), { mode: 0o600 });
    fs.renameSync(tmp, this.file);
  }
}

/** Coerce untrusted values (from disk or the renderer) into a valid Settings object. */
export function sanitize(s: Settings): Settings {
  const out = { ...DEFAULT_SETTINGS, ...s };
  out.folders = Array.isArray(out.folders)
    ? [...new Set(out.folders.filter((f) => typeof f === "string" && path.isAbsolute(f)))]
    : [];
  if (!["quick", "named", "tailscale", "none"].includes(out.tunnelMode)) out.tunnelMode = "quick";
  out.namedTunnelHostname = String(out.namedTunnelHostname ?? "")
    .trim()
    .replace(/^https?:\/\//i, "")
    .replace(/\/.*$/, "");
  if (out.namedTunnelHostname && !/^[a-z0-9.-]+$/i.test(out.namedTunnelHostname)) out.namedTunnelHostname = "";
  out.port = Number.isInteger(out.port) && out.port >= 1024 && out.port <= 65535 ? out.port : DEFAULT_SETTINGS.port;
  if (!ALLOWED_TIMEOUTS.includes(out.sessionTimeoutMinutes)) out.sessionTimeoutMinutes = 120;
  // Cloudflare drops requests that take over 100s, so the approval pop-up must answer sooner.
  out.approvalTimeoutSeconds = clampInt(out.approvalTimeoutSeconds, 30, 90, 75);
  out.maxFileSizeMB = clampInt(out.maxFileSizeMB, 1, 500, 50);
  out.secretsEncrypted = Boolean(out.secretsEncrypted);
  out.setupComplete = Boolean(out.setupComplete);
  out.startMenuShortcut = Boolean(out.startMenuShortcut);
  out.desktopShortcut = Boolean(out.desktopShortcut);
  return out;
}

function clampInt(v: unknown, min: number, max: number, def: number): number {
  const n = Number(v);
  return Number.isInteger(n) ? Math.min(max, Math.max(min, n)) : def;
}
