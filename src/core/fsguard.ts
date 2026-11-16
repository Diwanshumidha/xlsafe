import fs from "node:fs";
import path from "node:path";
import { EXCEL_EXTENSIONS } from "./config.js";

/** Error whose message is safe to show to the AI and the user. */
export class UserError extends Error {}

export interface Root {
  /** Name the AI sees, e.g. "Finance". */
  label: string;
  /** Real absolute path on disk. */
  dir: string;
}

export interface ResolvedFile {
  /** Path as the AI refers to it: "<label>/<sub/dirs>/<file>.xlsx" */
  aiPath: string;
  /** Real absolute path of the original file. */
  absPath: string;
}

export interface ListedFile {
  path: string;
  absPath: string;
  sizeKB: number;
  modified: string;
}

const isWin = process.platform === "win32";
const WIN_RESERVED = /^(con|prn|aux|nul|com[0-9]|lpt[0-9])(\..*)?$/i;
const MAX_LIST = 2000;
const MAX_DEPTH = 8;

export function pathKey(p: string): string {
  return isWin ? path.normalize(p).toLowerCase() : path.normalize(p);
}

function isInside(child: string, parent: string): boolean {
  const c = pathKey(child);
  const p = pathKey(parent).replace(/[\\/]+$/, "") + path.sep;
  return c.startsWith(p);
}

function isHiddenName(name: string): boolean {
  // "~$x.xlsx" are Excel lock files, ".~xlsafe" are our temp files, dot-folders are hidden.
  return name.startsWith("~$") || name.startsWith(".");
}

export class FolderGuard {
  readonly roots: Root[];

  constructor(folders: string[]) {
    const used = new Set<string>();
    this.roots = [];
    for (const f of folders) {
      let dir: string;
      try {
        dir = fs.realpathSync.native(f);
        if (!fs.statSync(dir).isDirectory()) continue;
      } catch {
        continue; // folder removed or unplugged; skip silently, the UI shows it as missing
      }
      const base = (path.basename(dir) || dir.replace(/[:\\/]/g, "")).replace(/[\\/]/g, "_");
      let label = base;
      for (let i = 2; used.has(label.toLowerCase()); i++) label = `${base} (${i})`;
      used.add(label.toLowerCase());
      this.roots.push({ label, dir });
    }
  }

  /**
   * Turn an AI-supplied path into a real file path, refusing anything that is not
   * an existing Excel file inside one of the shared folders.
   */
  resolve(aiPath: unknown, maxBytes: number): ResolvedFile {
    if (typeof aiPath !== "string" || aiPath.trim() === "") {
      throw new UserError("Missing 'file'. Use list_excel_files to see the available files.");
    }
    if (aiPath.length > 1024 || aiPath.includes("\0")) throw new UserError("Invalid file path.");
    const parts = aiPath.trim().replace(/\\/g, "/").split("/").filter((p) => p !== "" && p !== ".");
    if (parts.length < 2) {
      throw new UserError(`'${aiPath}' is not a file path. Paths look like '<folder>/<file>.xlsx'; use list_excel_files.`);
    }
    for (const p of parts) {
      if (p === ".." || p.includes(":") || WIN_RESERVED.test(p) || /[<>"|?*]/.test(p) || isHiddenName(p)) {
        throw new UserError(`Access denied: '${aiPath}' is not an allowed path.`);
      }
    }
    const root = this.roots.find((r) => r.label.toLowerCase() === parts[0].toLowerCase());
    if (!root) {
      throw new UserError(`Unknown folder '${parts[0]}'. Shared folders: ${this.roots.map((r) => r.label).join(", ") || "(none)"}.`);
    }
    const ext = path.extname(parts[parts.length - 1]).toLowerCase();
    if (!EXCEL_EXTENSIONS.includes(ext)) {
      throw new UserError(`Only Excel files (${EXCEL_EXTENSIONS.join(", ")}) can be used.`);
    }
    const candidate = path.resolve(root.dir, ...parts.slice(1));
    if (!isInside(candidate, root.dir)) throw new UserError(`Access denied: '${aiPath}'.`);

    let real: string;
    try {
      real = fs.realpathSync.native(candidate);
    } catch {
      throw new UserError(`File not found: '${aiPath}'.`);
    }
    // Symlinks / junctions must not lead outside the shared folder.
    if (!isInside(real, root.dir)) throw new UserError(`Access denied: '${aiPath}'.`);
    const st = fs.statSync(real);
    if (!st.isFile()) throw new UserError(`'${aiPath}' is not a file.`);
    if (st.size > maxBytes) {
      throw new UserError(`'${aiPath}' is larger than the ${Math.round(maxBytes / 1048576)} MB limit set by the user.`);
    }
    return { aiPath: this.toAiPath(root, real), absPath: real };
  }

  private toAiPath(root: Root, abs: string): string {
    return [root.label, ...path.relative(root.dir, abs).split(path.sep)].join("/");
  }

  /** Map an absolute original path back to its AI-facing path (or null if not shared). */
  aiPathFor(abs: string): string | null {
    for (const r of this.roots) if (isInside(abs, r.dir)) return this.toAiPath(r, abs);
    return null;
  }

  /** List Excel files, optionally under one sub-folder ("Finance/2026"). Never follows links. */
  list(sub?: string): ListedFile[] {
    const out: ListedFile[] = [];
    let starts: { root: Root; dir: string }[] = this.roots.map((root) => ({ root, dir: root.dir }));

    if (sub && sub.trim() && sub.trim() !== "/") {
      const parts = sub.replace(/\\/g, "/").split("/").filter((p) => p && p !== ".");
      if (parts.some((p) => p === ".." || p.includes(":") || isHiddenName(p))) throw new UserError("Invalid folder.");
      const root = this.roots.find((r) => r.label.toLowerCase() === parts[0].toLowerCase());
      if (!root) throw new UserError(`Unknown folder '${parts[0]}'.`);
      const dir = path.resolve(root.dir, ...parts.slice(1));
      if (pathKey(dir) !== pathKey(root.dir) && !isInside(dir, root.dir)) throw new UserError("Access denied.");
      starts = [{ root, dir }];
    }

    const walk = (root: Root, dir: string, depth: number) => {
      if (depth > MAX_DEPTH || out.length >= MAX_LIST) return;
      let entries: fs.Dirent[];
      try {
        entries = fs.readdirSync(dir, { withFileTypes: true });
      } catch {
        return;
      }
      for (const e of entries) {
        if (out.length >= MAX_LIST) return;
        if (isHiddenName(e.name) || e.isSymbolicLink()) continue;
        const full = path.join(dir, e.name);
        if (e.isDirectory()) walk(root, full, depth + 1);
        else if (e.isFile() && EXCEL_EXTENSIONS.includes(path.extname(e.name).toLowerCase())) {
          try {
            const st = fs.statSync(full);
            out.push({ path: this.toAiPath(root, full), absPath: full, sizeKB: Math.ceil(st.size / 1024), modified: st.mtime.toISOString() });
          } catch {
            /* vanished */
          }
        }
      }
    };
    for (const s of starts) walk(s.root, s.dir, 0);
    return out;
  }
}
