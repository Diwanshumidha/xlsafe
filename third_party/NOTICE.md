# Third-party software in XLSafe

XLSafe is MIT-licensed (see `LICENSE`). The Windows build bundles the following software, each under its own open-source license. Full license texts are in `third_party/licenses/` and are installed with the app under `resources/licenses/`.

| Component | Version | License | Notes |
|---|---|---|---|
| [Electron](https://github.com/electron/electron) | see `package.json` | MIT | App runtime (includes Chromium and Node.js; their licenses ship with Electron as `LICENSES.chromium.html`). |
| [excel-mcp-server](https://github.com/negokaz/excel-mcp-server) by negokaz | 0.12.0 | MIT | **Modified.** Built from the pinned upstream commit with `third_party/excel-mcp-server/xlsafe-no-ole.patch` and `xlsafe-cache.patch` applied (see README, "Patched excel-mcp-server"). Not code-signed by XLSafe. |
| [excelize](https://github.com/qax-os/excelize) by the excelize authors (compiled into excel-mcp-server) | v2.9.2-0.20250717000717-dd07139785fe | BSD-3-Clause | **Modified** by `third_party/excel-mcp-server/excelize-keep-sheets.patch` (keeps parsed sheets after saving). License: `third_party/licenses/excelize-LICENSE.txt`. |
| [cloudflared](https://github.com/cloudflare/cloudflared) by Cloudflare | 2026.10.3 | Apache-2.0 | Unmodified release binary, checksum-verified by `scripts/fetch-cloudflared.mjs`. Used only when the user picks a Cloudflare connection. |
| npm packages (exceljs, jszip, @modelcontextprotocol/sdk and their dependencies) | see `package-lock.json` | MIT, ISC, BSD, Apache-2.0, BlueOak-1.0.0, Zlib | Generated list with full texts: `third_party/licenses/npm-packages.txt` (`node scripts/notices.mjs`). |

Tailscale is not bundled; XLSafe calls the user's own Tailscale installation if they choose a Tailscale connection.
