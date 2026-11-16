import fs from "node:fs";
import path from "node:path";
import crypto from "node:crypto";
import { UserError } from "./fsguard.js";

export async function sha256File(file: string): Promise<string> {
  const h = crypto.createHash("sha256");
  await new Promise<void>((resolve, reject) => {
    fs.createReadStream(file).on("data", (d) => h.update(d)).on("end", resolve).on("error", reject);
  });
  return h.digest("hex");
}

const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms));

function isLockError(e: unknown): boolean {
  const code = (e as NodeJS.ErrnoException)?.code;
  return code === "EBUSY" || code === "EPERM" || code === "EACCES";
}

/** Excel writes "~$name.xlsx" next to a workbook while it has it open. */
export function isOpenInExcel(file: string): boolean {
  const lock = path.join(path.dirname(file), "~$" + path.basename(file).slice(2));
  const lockFull = path.join(path.dirname(file), "~$" + path.basename(file));
  return fs.existsSync(lock) || fs.existsSync(lockFull);
}

/** Copy, retrying briefly when antivirus / OneDrive holds the file for a moment. */
export async function copyWithRetry(src: string, dst: string): Promise<void> {
  for (let attempt = 0; ; attempt++) {
    try {
      await fs.promises.copyFile(src, dst);
      return;
    } catch (e) {
      if (!isLockError(e) || attempt >= 4) {
        if (isLockError(e)) throw new UserError(`'${path.basename(src)}' is locked by another program. Close it and try again.`);
        throw e;
      }
      await sleep(250 * (attempt + 1));
    }
  }
}

/**
 * Replace `target` with the contents of `source` atomically: write a temp file in the
 * same folder, then rename over the target (an atomic replace on NTFS and POSIX).
 */
export async function atomicReplace(source: string, target: string): Promise<void> {
  const tmp = path.join(path.dirname(target), `.~xlsafe-${crypto.randomBytes(6).toString("hex")}.tmp`);
  await copyWithRetry(source, tmp);
  try {
    for (let attempt = 0; ; attempt++) {
      try {
        await fs.promises.rename(tmp, target);
        return;
      } catch (e) {
        if (!isLockError(e)) throw e;
        if (attempt >= 5) {
          throw new UserError(
            `'${path.basename(target)}' is open in Excel or another program. Close it there, then try again.`,
          );
        }
        await sleep(300 * (attempt + 1));
      }
    }
  } finally {
    await fs.promises.rm(tmp, { force: true }).catch(() => {});
  }
}
