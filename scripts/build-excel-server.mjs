// Builds XLSafe's patched excel-mcp-server from a pinned upstream commit.
// Patches, applied in this order (see each for details):
//   third_party/excel-mcp-server/xlsafe-no-ole.patch  never touch the user's running Excel over OLE, and other fixes
//   third_party/excel-mcp-server/xlsafe-cache.patch   keep the last workbook parsed between calls, open lazily
// and, to the vendored excelize library:
//   third_party/excel-mcp-server/excelize-keep-sheets.patch  don't drop parsed sheets on save
//
// Usage: node scripts/build-excel-server.mjs      (needs git and Go >= 1.23)
// Output: vendor/win/excel-mcp-server.exe and vendor/<this-os>/excel-mcp-server
import { execFileSync } from "node:child_process";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";

const REPO = "https://github.com/negokaz/excel-mcp-server";
const TAG = "v0.12.0";
const COMMIT = "1ff4340573c3e421920282da1602afd89f3bb282";

const root = path.join(path.dirname(fileURLToPath(import.meta.url)), "..");
const patches = ["xlsafe-no-ole.patch", "xlsafe-cache.patch"].map((p) => path.join(root, "third_party", "excel-mcp-server", p));
const work = fs.mkdtempSync(path.join(os.tmpdir(), "xlsafe-excel-server-"));
const run = (cmd, args, opts = {}) => execFileSync(cmd, args, { stdio: "inherit", ...opts });

try {
  // LF endings on every OS, so the patches (kept LF by .gitattributes) apply on Windows too.
  run("git", ["-c", "core.autocrlf=false", "clone", "--quiet", "--depth", "1", "--branch", TAG, REPO, work]);
  const head = execFileSync("git", ["rev-parse", "HEAD"], { cwd: work }).toString().trim();
  if (head !== COMMIT) throw new Error(`Tag ${TAG} points to ${head}, expected ${COMMIT}. Refusing to build.`);
  for (const patch of patches) run("git", ["apply", "-p1", patch], { cwd: work });
  // Vendor the (checksum-verified) dependencies so excelize itself can be patched.
  run("go", ["mod", "vendor"], { cwd: work });
  const excelize = "vendor/github.com/xuri/excelize/v2";
  run("git", ["apply", "-p1", `--directory=${excelize}`, path.join(root, "third_party", "excel-mcp-server", "excelize-keep-sheets.patch")], { cwd: work });
  run("go", ["test", "-mod=vendor", "./internal/excel/"], { cwd: work, env: { ...process.env, CGO_ENABLED: "0" } });

  const targets = [{ goos: "windows", goarch: "amd64", out: path.join(root, "vendor", "win", "excel-mcp-server.exe") }];
  const hostDir = { win32: "win", linux: "linux", darwin: "darwin" }[process.platform];
  const hostArch = { x64: "amd64", arm64: "arm64" }[process.arch];
  if (hostDir && hostDir !== "win" && hostArch) {
    targets.push({ goos: process.platform, goarch: hostArch, out: path.join(root, "vendor", hostDir, "excel-mcp-server") });
  }
  for (const t of targets) {
    fs.mkdirSync(path.dirname(t.out), { recursive: true });
    console.log(`Building ${t.goos}/${t.goarch} → ${path.relative(root, t.out)}`);
    run("go", ["build", "-mod=vendor", "-trimpath", "-ldflags", `-s -w -X main.version=${TAG.slice(1)}-xlsafe`, "-o", t.out, "./cmd/excel-mcp-server"], {
      cwd: work,
      env: { ...process.env, GOOS: t.goos, GOARCH: t.goarch, CGO_ENABLED: "0" },
    });
  }
} finally {
  fs.rmSync(work, { recursive: true, force: true });
}
