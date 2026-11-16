import fs from "node:fs";
import path from "node:path";

const DIRS: Record<string, string> = {
  win32_x64: "excel-mcp-server_windows_amd64_v1",
  win32_arm64: "excel-mcp-server_windows_arm64_v8.0",
  win32_ia32: "excel-mcp-server_windows_386_sse2",
  darwin_x64: "excel-mcp-server_darwin_amd64_v1",
  darwin_arm64: "excel-mcp-server_darwin_arm64_v8.0",
  linux_x64: "excel-mcp-server_linux_amd64_v1",
  linux_arm64: "excel-mcp-server_linux_arm64_v8.0",
};

const exe = (name: string) => (process.platform === "win32" ? `${name}.exe` : name);

/**
 * Where XLSafe's patched excel-mcp-server lives (see scripts/build-excel-server.mjs).
 * Packaged builds ship it in resources/bin; development uses vendor/<os>/.
 */
export function excelServerBinary(appRoot: string, resourcesPath?: string): string {
  if (resourcesPath) {
    const packaged = path.join(resourcesPath, "bin", exe("excel-mcp-server"));
    if (fs.existsSync(packaged)) return packaged;
  }
  const osDir = process.platform === "win32" ? "win" : process.platform;
  const patched = path.join(appRoot, "vendor", osDir, exe("excel-mcp-server"));
  if (fs.existsSync(patched)) return patched;
  // The unpatched upstream build disturbs the user's open Excel on Windows: never fall back there.
  if (process.platform === "win32") throw new Error("Patched excel-mcp-server missing. Run: npm run build-excel-server");
  const dir = DIRS[`${process.platform}_${process.arch}`];
  if (!dir) throw new Error(`Unsupported platform ${process.platform}/${process.arch}`);
  return path.join(appRoot, "node_modules", "@negokaz", "excel-mcp-server", "dist", dir, exe("excel-mcp-server"));
}

/** Tailscale is installed by the user, not bundled. */
export function tailscaleBinary(): string {
  if (process.platform === "win32") {
    const dirs = [process.env.ProgramFiles, process.env["ProgramFiles(x86)"], "C:\\Program Files"].filter(Boolean) as string[];
    for (const d of dirs) {
      const p = path.join(d, "Tailscale", "tailscale.exe");
      if (fs.existsSync(p)) return p;
    }
  }
  return exe("tailscale");
}

/** cloudflared: bundled in resources/bin, else vendor/ (dev), else rely on PATH. */
export function cloudflaredBinary(appRoot: string, resourcesPath?: string): string {
  const candidates = [
    resourcesPath && path.join(resourcesPath, "bin", exe("cloudflared")),
    path.join(appRoot, "vendor", process.platform === "win32" ? "win" : "", exe("cloudflared")),
  ].filter(Boolean) as string[];
  return candidates.find((c) => fs.existsSync(c)) ?? exe("cloudflared");
}
