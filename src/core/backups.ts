import fs from "node:fs";
import path from "node:path";
import crypto from "node:crypto";
import { BACKUPS_TO_KEEP } from "./config.js";
import { atomicReplace, copyWithRetry } from "./fileops.js";
import { pathKey, UserError } from "./fsguard.js";

export interface BackupEntry {
  file: string; // backup file name inside the group folder
  createdAt: string;
  sizeKB: number;
  reason: string;
}

export interface BackupGroup {
  key: string;
  originalPath: string;
  backups: BackupEntry[]; // newest first
}

interface Meta {
  originalPath: string;
  reasons: Record<string, string>;
}

/**
 * Backups live outside the shared folders (so the AI can never see or touch them),
 * one sub-folder per original file. Only the newest BACKUPS_TO_KEEP are kept.
 */
export class BackupStore {
  constructor(private dir: string) {
    fs.mkdirSync(dir, { recursive: true });
  }

  static keyFor(originalPath: string): string {
    return crypto.createHash("sha256").update(pathKey(originalPath)).digest("hex").slice(0, 20);
  }

  private groupDir(key: string): string {
    if (!/^[0-9a-f]{20}$/.test(key)) throw new UserError("Invalid backup id.");
    return path.join(this.dir, key);
  }

  private readMeta(key: string): Meta | null {
    try {
      return JSON.parse(fs.readFileSync(path.join(this.groupDir(key), "meta.json"), "utf8"));
    } catch {
      return null;
    }
  }

  /** Back up the current original before it is overwritten. */
  async backup(originalPath: string, reason: string): Promise<BackupEntry> {
    const key = BackupStore.keyFor(originalPath);
    const dir = this.groupDir(key);
    await fs.promises.mkdir(dir, { recursive: true });
    const stamp = new Date().toISOString().replace(/[:.]/g, "-");
    const name = `${stamp}__${path.basename(originalPath)}`;
    await copyWithRetry(originalPath, path.join(dir, name));

    const meta = this.readMeta(key) ?? { originalPath, reasons: {} };
    meta.originalPath = originalPath;
    meta.reasons[name] = reason;
    this.prune(key, meta);
    await fs.promises.writeFile(path.join(dir, "meta.json"), JSON.stringify(meta, null, 2));
    const st = fs.statSync(path.join(dir, name));
    return { file: name, createdAt: st.mtime.toISOString(), sizeKB: Math.ceil(st.size / 1024), reason };
  }

  private files(key: string): string[] {
    try {
      return fs
        .readdirSync(this.groupDir(key))
        .filter((f) => f.includes("__"))
        .sort()
        .reverse(); // ISO timestamps sort chronologically
    } catch {
      return [];
    }
  }

  private prune(key: string, meta: Meta): void {
    for (const old of this.files(key).slice(BACKUPS_TO_KEEP)) {
      fs.rmSync(path.join(this.groupDir(key), old), { force: true });
      delete meta.reasons[old];
    }
  }

  list(): BackupGroup[] {
    const groups: BackupGroup[] = [];
    let keys: string[] = [];
    try {
      keys = fs.readdirSync(this.dir).filter((k) => /^[0-9a-f]{20}$/.test(k));
    } catch {
      /* none yet */
    }
    for (const key of keys) {
      const meta = this.readMeta(key);
      if (!meta) continue;
      const backups = this.files(key).map((file) => {
        const st = fs.statSync(path.join(this.groupDir(key), file));
        return { file, createdAt: st.mtime.toISOString(), sizeKB: Math.ceil(st.size / 1024), reason: meta.reasons[file] ?? "" };
      });
      if (backups.length) groups.push({ key, originalPath: meta.originalPath, backups });
    }
    return groups.sort((a, b) => b.backups[0].createdAt.localeCompare(a.backups[0].createdAt));
  }

  backupPath(key: string, file: string): string {
    if (!this.files(key).includes(file)) throw new UserError("Backup not found.");
    return path.join(this.groupDir(key), file);
  }

  folderOf(key: string): string {
    return this.groupDir(key);
  }

  /** Restore a backup over the original. The current original is backed up first. */
  async restore(key: string, file: string): Promise<string> {
    const meta = this.readMeta(key);
    if (!meta) throw new UserError("Backup not found.");
    const src = this.backupPath(key, file);
    // Keep the chosen backup safe even if pruning would remove it.
    const staged = path.join(this.groupDir(key), `.restore-${crypto.randomBytes(4).toString("hex")}`);
    await fs.promises.copyFile(src, staged);
    try {
      if (fs.existsSync(meta.originalPath)) await this.backup(meta.originalPath, "Before restoring an older backup");
      else await fs.promises.mkdir(path.dirname(meta.originalPath), { recursive: true });
      await atomicReplace(staged, meta.originalPath);
    } finally {
      await fs.promises.rm(staged, { force: true });
    }
    return meta.originalPath;
  }
}
