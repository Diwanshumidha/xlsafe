// Downloads the pinned cloudflared.exe for the Windows build and verifies its SHA-256.
// Usage: node scripts/fetch-cloudflared.mjs
import fs from "node:fs";
import path from "node:path";
import crypto from "node:crypto";
import { fileURLToPath } from "node:url";

const VERSION = "2026.10.3";
const SHA256 = "76b2805253d0d6ffacb092a7acfbee99e7af6917835c0c5410e23f3ef5052da2";
const URL = `https://github.com/cloudflare/cloudflared/releases/download/${VERSION}/cloudflared-windows-amd64.exe`;
const out = path.join(path.dirname(fileURLToPath(import.meta.url)), "..", "vendor", "win", "cloudflared.exe");

const hash = (buf) => crypto.createHash("sha256").update(buf).digest("hex");

if (fs.existsSync(out) && hash(fs.readFileSync(out)) === SHA256) {
  console.log(`cloudflared ${VERSION} already present`);
  process.exit(0);
}
console.log(`Downloading cloudflared ${VERSION}…`);
const res = await fetch(URL);
if (!res.ok) throw new Error(`Download failed: HTTP ${res.status}`);
const buf = Buffer.from(await res.arrayBuffer());
const got = hash(buf);
if (got !== SHA256) throw new Error(`Checksum mismatch for cloudflared.exe: expected ${SHA256}, got ${got}`);
fs.mkdirSync(path.dirname(out), { recursive: true });
fs.writeFileSync(out, buf);
console.log(`Saved ${out}`);
