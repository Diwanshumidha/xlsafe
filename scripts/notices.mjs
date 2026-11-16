// Writes third_party/licenses/npm-packages.txt: name, version, license and full license text
// of every npm package shipped inside XLSafe (production dependencies only).
import fs from "node:fs";
import path from "node:path";
import { execFileSync } from "node:child_process";
import { fileURLToPath } from "node:url";

const root = path.join(path.dirname(fileURLToPath(import.meta.url)), "..");
const bin = path.join(root, "node_modules", ".bin", process.platform === "win32" ? "license-checker-rseidelsohn.cmd" : "license-checker-rseidelsohn");
const data = JSON.parse(execFileSync(bin, ["--production", "--json", "--excludePrivatePackages", "--start", root], { maxBuffer: 64 * 1024 * 1024, shell: process.platform === "win32" }).toString());

const out = ["Third-party npm packages bundled with XLSafe", "=".repeat(44), ""];
for (const [pkg, info] of Object.entries(data).sort(([a], [b]) => a.localeCompare(b))) {
  out.push(`${pkg}`, `License: ${info.licenses}`, info.repository ? `Source: ${info.repository}` : "", "");
  const file = info.licenseFile && !/readme/i.test(path.basename(info.licenseFile)) ? info.licenseFile : null;
  if (file && fs.existsSync(file)) out.push(fs.readFileSync(file, "utf8").trim());
  out.push("", "-".repeat(78), "");
}
const dest = path.join(root, "third_party", "licenses", "npm-packages.txt");
fs.writeFileSync(dest, out.filter((l, i, a) => !(l === "" && a[i - 1] === "")).join("\n") + "\n");
console.log(`Wrote ${path.relative(root, dest)} (${Object.keys(data).length} packages)`);
