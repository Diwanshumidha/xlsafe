import fs from "node:fs";
import path from "node:path";
import crypto from "node:crypto";
import { BackupStore } from "./backups.js";
import { atomicReplace, copyWithRetry, isOpenInExcel, sha256File } from "./fileops.js";
import { pathKey, ResolvedFile, UserError } from "./fsguard.js";

export interface WorkingCopy {
  id: string;
  originalPath: string;
  workPath: string;
  /** Hash of the original at the moment the copy was made. */
  baseHash: string;
  createdAt: string;
  lastEditAt: string | null;
  editCount: number;
}

export class ConflictError extends UserError {}

/**
 * Working copies are the only files the AI ever edits. They live in the app's private
 * data folder, outside the shared folders. Reads of files without a working copy go to
 * a read-only snapshot, so even reads never open the user's original.
 */
export class Workspace {
  private manifestPath: string;
  private copies = new Map<string, WorkingCopy>(); // by pathKey(originalPath)

  constructor(private dir: string, private backups: BackupStore) {
    fs.mkdirSync(path.join(dir, "copies"), { recursive: true });
    fs.mkdirSync(path.join(dir, "snapshots"), { recursive: true });
    this.manifestPath = path.join(dir, "manifest.json");
    try {
      const list: WorkingCopy[] = JSON.parse(fs.readFileSync(this.manifestPath, "utf8"));
      for (const c of list) if (fs.existsSync(c.workPath)) this.copies.set(pathKey(c.originalPath), c);
    } catch {
      /* first run */
    }
  }

  private persist(): void {
    const tmp = this.manifestPath + ".tmp";
    fs.writeFileSync(tmp, JSON.stringify([...this.copies.values()], null, 2));
    fs.renameSync(tmp, this.manifestPath);
  }

  list(): WorkingCopy[] {
    return [...this.copies.values()].sort((a, b) => (b.lastEditAt ?? b.createdAt).localeCompare(a.lastEditAt ?? a.createdAt));
  }

  get(id: string): WorkingCopy {
    const c = [...this.copies.values()].find((x) => x.id === id);
    if (!c) throw new UserError("That working copy no longer exists.");
    return c;
  }

  find(originalPath: string): WorkingCopy | undefined {
    return this.copies.get(pathKey(originalPath));
  }

  /** Path the AI's read tools should use for this file. */
  async readPath(f: ResolvedFile): Promise<string> {
    const wc = this.find(f.absPath);
    if (wc) return wc.workPath;
    const st = fs.statSync(f.absPath);
    const key = crypto.createHash("sha256").update(`${pathKey(f.absPath)}|${st.size}|${st.mtimeMs}`).digest("hex").slice(0, 20);
    const snapDir = path.join(this.dir, "snapshots", key);
    const snap = path.join(snapDir, path.basename(f.absPath));
    if (!fs.existsSync(snap)) {
      await fs.promises.mkdir(snapDir, { recursive: true });
      await copyWithRetry(f.absPath, snap);
    }
    return snap;
  }

  /** Get (creating if needed) the working copy the AI's write tools will use. */
  async ensureCopy(f: ResolvedFile): Promise<WorkingCopy> {
    const existing = this.find(f.absPath);
    if (existing) return existing;
    const id = crypto.randomBytes(8).toString("hex");
    const dir = path.join(this.dir, "copies", id);
    await fs.promises.mkdir(dir, { recursive: true });
    const workPath = path.join(dir, path.basename(f.absPath));
    await copyWithRetry(f.absPath, workPath);
    const wc: WorkingCopy = {
      id,
      originalPath: f.absPath,
      workPath,
      baseHash: await sha256File(workPath),
      createdAt: new Date().toISOString(),
      lastEditAt: null,
      editCount: 0,
    };
    this.copies.set(pathKey(f.absPath), wc);
    this.persist();
    return wc;
  }

  markEdited(wc: WorkingCopy): void {
    wc.editCount++;
    wc.lastEditAt = new Date().toISOString();
    this.persist();
  }

  /** Has the original been changed (by a person) since the AI's copy was taken? */
  async originalChanged(wc: WorkingCopy): Promise<boolean> {
    if (!fs.existsSync(wc.originalPath)) return true;
    return (await sha256File(wc.originalPath)) !== wc.baseHash;
  }

  /** Copy the AI's edits over the original, backing the original up first. */
  async apply(id: string, opts: { force?: boolean } = {}): Promise<WorkingCopy> {
    const wc = this.get(id);
    if (isOpenInExcel(wc.workPath)) {
      throw new UserError("The working copy is open in Excel. Save and close it there first, then apply.");
    }
    if (!opts.force && (await this.originalChanged(wc))) {
      throw new ConflictError(
        `'${path.basename(wc.originalPath)}' was changed by someone else after the AI started editing. Applying would overwrite those changes.`,
      );
    }
    if (fs.existsSync(wc.originalPath)) await this.backups.backup(wc.originalPath, "Before applying AI changes");
    await atomicReplace(wc.workPath, wc.originalPath);
    await this.remove(wc);
    return wc;
  }

  async discard(id: string): Promise<WorkingCopy> {
    const wc = this.get(id);
    await this.remove(wc);
    return wc;
  }

  private async remove(wc: WorkingCopy): Promise<void> {
    this.copies.delete(pathKey(wc.originalPath));
    this.persist();
    await fs.promises.rm(path.dirname(wc.workPath), { recursive: true, force: true }).catch(() => {});
  }

  /** Delete read snapshots; they are cheap to recreate. */
  clearSnapshots(): void {
    fs.rmSync(path.join(this.dir, "snapshots"), { recursive: true, force: true });
    fs.mkdirSync(path.join(this.dir, "snapshots"), { recursive: true });
  }
}
