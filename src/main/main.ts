import path from "node:path";
import fs from "node:fs";
import { execFile } from "node:child_process";
import {
  app,
  BrowserWindow,
  clipboard,
  dialog,
  ipcMain,
  IpcMainInvokeEvent,
  Menu,
  Notification,
  safeStorage,
  session,
  shell,
} from "electron";
import { ALLOWED_TIMEOUTS, newSecret, sanitize, Settings, SettingsStore } from "../core/config.js";
import { Engine } from "../core/engine.js";
import { cloudflaredBinary, excelServerBinary, tailscaleBinary } from "../core/binaries.js";
import { tailscaleInfo } from "../core/tailscale.js";
import { UserError } from "../core/fsguard.js";
import { ConflictError } from "../core/workspace.js";
import type { ApprovalDecision, ApprovalRequest } from "../core/tools.js";

if (!app.requestSingleInstanceLock()) app.quit();

const appRoot = app.getAppPath();
const resources = app.isPackaged ? process.resourcesPath : undefined;
// XLSAFE_DATA_DIR / XLSAFE_SMOKE are development aids only; packaged builds ignore them.
const devDataDir = !app.isPackaged ? process.env.XLSAFE_DATA_DIR : undefined;
const dataDir = devDataDir || path.join(process.env.LOCALAPPDATA || app.getPath("userData"), "XLSafe");
const store = new SettingsStore(dataDir);
let settings: Settings;
let win: BrowserWindow | null = null;
let engine: Engine;
let quitting = false;

// ---------- secrets (DPAPI on Windows via safeStorage) ----------

/** Decrypted secrets live only in memory; settings.json holds the encrypted form. */
const plain = { secret: "", token: "" };

async function encrypt(text: string): Promise<string> {
  if (!text) return "";
  return settings.secretsEncrypted ? (await safeStorage.encryptStringAsync(text)).toString("base64") : text;
}

async function decrypt(stored: string, encrypted: boolean): Promise<string> {
  if (!stored) return "";
  if (!encrypted) return stored;
  try {
    return (await safeStorage.decryptStringAsync(Buffer.from(stored, "base64"))).result;
  } catch {
    return ""; // e.g. settings copied from another Windows user; a new secret will be generated
  }
}

async function persistSecrets(): Promise<void> {
  settings.secret = await encrypt(plain.secret);
  settings.namedTunnelToken = await encrypt(plain.token);
  store.save(settings);
}

async function loadSettings(): Promise<void> {
  settings = store.load();
  plain.secret = await decrypt(settings.secret, settings.secretsEncrypted);
  plain.token = await decrypt(settings.namedTunnelToken, settings.secretsEncrypted);
  if (!plain.secret) plain.secret = newSecret();
  settings.secretsEncrypted = await safeStorage.isAsyncEncryptionAvailable();
  await persistSecrets();
}

/** Settings as the window sees them: no secrets. */
function publicSettings() {
  const { secret: _s, namedTunnelToken: _t, ...rest } = settings;
  return { ...rest, hasTunnelToken: Boolean(plain.token), folderStatus: settings.folders.map((f) => ({ path: f, exists: isDir(f) })) };
}

function isDir(p: string): boolean {
  try {
    return fs.statSync(p).isDirectory();
  } catch {
    return false;
  }
}

// ---------- Windows shortcuts ----------

const APP_ID = "io.github.diwanshumidha.xlsafe";

function isPortable(): boolean {
  return Boolean(process.env.PORTABLE_EXECUTABLE_FILE);
}

function shortcutPaths(): string[] {
  return [
    path.join(app.getPath("appData"), "Microsoft", "Windows", "Start Menu", "Programs", "XLSafe.lnk"),
    path.join(app.getPath("desktop"), "XLSafe.lnk"),
  ];
}

/** The exe the user actually launched (the portable build runs from a temp copy). */
function launchedExe(): string {
  return process.env.PORTABLE_EXECUTABLE_FILE || process.execPath;
}

/**
 * Keep Start menu / Desktop shortcuts pointing at wherever the exe lives now, so XLSafe
 * shows up in Windows search even without an installer. Also required for Windows to
 * show XLSafe's notifications.
 */
function syncShortcuts(): void {
  // Only the portable build manages its own shortcuts; the installer creates (and removes) them otherwise.
  if (process.platform !== "win32" || !app.isPackaged || !isPortable()) return;
  const icon = path.join(dataDir, "xlsafe.ico");
  try {
    fs.mkdirSync(dataDir, { recursive: true });
    fs.copyFileSync(path.join(process.resourcesPath, "icon.ico"), icon);
  } catch {
    /* fall back to the exe's own icon */
  }
  const options: Electron.ShortcutDetails = {
    target: launchedExe(),
    cwd: path.dirname(launchedExe()),
    description: "Let Claude safely edit copies of your Excel files",
    appUserModelId: APP_ID,
    ...(fs.existsSync(icon) ? { icon, iconIndex: 0 } : {}),
  };
  const [startMenu, desktop] = shortcutPaths();
  const places: [boolean, string][] = [
    [settings.startMenuShortcut, startMenu],
    [settings.desktopShortcut, desktop],
  ];
  for (const [wanted, lnk] of places) {
    try {
      if (!wanted) {
        fs.rmSync(lnk, { force: true });
        continue;
      }
      if (fs.existsSync(lnk)) {
        const cur = shell.readShortcutLink(lnk);
        if (cur.target === options.target && cur.icon === options.icon) continue;
      }
      shell.writeShortcutLink(lnk, fs.existsSync(lnk) ? "replace" : "create", options);
    } catch (e) {
      engine?.audit.log("error", `Couldn't update shortcut ${path.basename(path.dirname(lnk))}\\XLSafe: ${(e as Error).message}`, false);
    }
  }
}

// ---------- approval pop-up ----------

let approvalChain: Promise<unknown> = Promise.resolve();

function approver(req: ApprovalRequest): Promise<ApprovalDecision> {
  const ask = async (): Promise<ApprovalDecision> => {
    if (!win) return "deny";
    if (win.isMinimized()) win.restore();
    win.show();
    win.focus();
    win.flashFrame(true);
    if (Notification.isSupported()) {
      new Notification({ title: "XLSafe: Claude wants to edit a file", body: req.file }).show();
    }
    const ctrl = new AbortController();
    const timer = setTimeout(() => ctrl.abort(), settings.approvalTimeoutSeconds * 1000);
    try {
      const { response } = await dialog.showMessageBox(win, {
        type: "question",
        title: "Allow Claude to edit?",
        message: `Claude wants to edit:\n${req.file}`,
        detail:
          `Claude says: "${req.reason}"\n\n` +
          `Claude edits a safe copy. Your real file is not changed until you click "Apply" on the Review changes page.\n\n` +
          `If you don't answer within ${settings.approvalTimeoutSeconds} seconds, the request is denied.`,
        buttons: ["Allow this file", "Allow all shared files (until I stop sharing)", "Deny"],
        defaultId: 2,
        cancelId: 2,
        noLink: true,
        signal: ctrl.signal,
      });
      return response === 0 ? "file" : response === 1 ? "all" : "deny";
    } catch {
      return "deny";
    } finally {
      clearTimeout(timer);
      win?.flashFrame(false);
    }
  };
  const p = approvalChain.then(ask, ask);
  approvalChain = p.catch(() => {});
  return p;
}

// ---------- window ----------

function createWindow(): void {
  const smoke = !app.isPackaged ? process.env.XLSAFE_SMOKE : undefined;
  win = new BrowserWindow({
    width: 1120,
    height: 780,
    minWidth: 880,
    minHeight: 600,
    title: "XLSafe",
    icon: path.join(appRoot, "build", "icon.png"),
    backgroundColor: "#f6f7f5",
    show: false,
    webPreferences: {
      preload: path.join(__dirname, "preload.js"),
      contextIsolation: true,
      sandbox: true,
      nodeIntegration: false,
      webSecurity: true,
      spellcheck: false,
      offscreen: Boolean(smoke), // smoke test renders without a visible window
    },
  });
  if (smoke) win.webContents.once("did-finish-load", () => void smokeCapture(smoke));
  else win.once("ready-to-show", () => win?.show());
  win.loadFile(path.join(appRoot, "src", "renderer", "index.html"));
  win.on("close", async (e) => {
    if (quitting || engine.state().status !== "running") return;
    e.preventDefault();
    const { response } = await dialog.showMessageBox(win!, {
      type: "warning",
      buttons: ["Stop sharing and close", "Keep open"],
      defaultId: 1,
      cancelId: 1,
      noLink: true,
      title: "Still sharing",
      message: "Claude can still reach your Excel files.",
      detail: "Closing XLSafe will stop sharing. Pending changes are kept, so you can review them next time.",
    });
    if (response === 0) {
      quitting = true;
      await engine.shutdown();
      app.quit();
    }
  });
  win.on("closed", () => (win = null));
}

/** Dev only: screenshot every page into `outDir`, then quit. */
async function smokeCapture(outDir: string): Promise<void> {
  const wait = (ms: number) => new Promise((r) => setTimeout(r, ms));
  fs.mkdirSync(outDir, { recursive: true });
  const shot = async (name: string) => {
    await wait(600);
    fs.writeFileSync(path.join(outDir, `${name}.png`), (await win!.webContents.capturePage()).toPNG());
  };
  await shot("wizard");
  await win!.webContents.executeJavaScript(`document.querySelector('[data-action="show-privacy"]').click(); 0`);
  await shot("privacy");
  await win!.webContents.executeJavaScript(`document.getElementById("privacy-modal").hidden = true; 0`);
  await win!.webContents.executeJavaScript(`document.getElementById("wizard").hidden = true; 0`);
  for (const page of ["home", "changes", "backups", "activity", "settings"]) {
    await win!.webContents.executeJavaScript(`document.querySelector('[data-page="${page}"]').click(); 0`);
    await shot(page);
  }
  await win!.webContents.executeJavaScript(`document.querySelector('[data-page="changes"]').click(); 0`);
  await wait(400);
  await win!.webContents.executeJavaScript(`[...document.querySelectorAll(".change-actions .btn")].find((b) => b.textContent === "See what changed")?.click(); 0`);
  await wait(1200);
  await shot("diff");
  quitting = true;
  await engine.shutdown();
  app.exit(0);
}

function send(channel: string, payload: unknown): void {
  win?.webContents.send(channel, payload);
}

// ---------- IPC (every handler checks the sender is our own page) ----------

function handle(channel: string, fn: (...args: any[]) => unknown): void {
  ipcMain.handle(channel, async (event: IpcMainInvokeEvent, ...args: unknown[]) => {
    const url = event.senderFrame?.url ?? "";
    if (!win || event.sender !== win.webContents || !url.startsWith("file://")) throw new Error("Forbidden");
    try {
      return { ok: true, value: await fn(...args) };
    } catch (e) {
      const friendly = e instanceof UserError;
      return { ok: false, error: friendly ? e.message : `Unexpected error: ${(e as Error).message}`, conflict: e instanceof ConflictError };
    }
  });
}

const str = (v: unknown): string => {
  if (typeof v !== "string" || v.length > 2000) throw new UserError("Invalid input.");
  return v;
};

function requireStopped(): void {
  if (engine.state().status === "running" || engine.state().status === "starting") {
    throw new UserError("Stop sharing first, then change this setting.");
  }
}

/** Folders that would expose far too much. */
function folderProblem(dir: string): string | null {
  const resolved = path.resolve(dir);
  if (path.parse(resolved).root === resolved || resolved === path.parse(resolved).root.replace(/[\\/]$/, "")) {
    return "Sharing a whole drive is not allowed. Choose the folder where you keep your Excel files.";
  }
  const lower = resolved.toLowerCase();
  const sysDirs = [process.env.SystemRoot, process.env.ProgramFiles, process.env["ProgramFiles(x86)"], process.env.ProgramData, app.getPath("appData"), dataDir]
    .filter(Boolean)
    .map((d) => path.resolve(d!).toLowerCase());
  if (sysDirs.some((d) => lower === d || lower.startsWith(d + path.sep))) return "System and program folders can't be shared.";
  if (lower === path.resolve(app.getPath("home")).toLowerCase()) {
    return "Sharing your entire user folder is not allowed. Choose a more specific folder, like Documents\\Excel.";
  }
  return null;
}

function registerIpc(): void {
  handle("app:info", () => ({
    version: app.getVersion(),
    platform: process.platform,
    portable: isPortable(),
    encrypted: settings.secretsEncrypted,
    timeouts: ALLOWED_TIMEOUTS,
  }));
  handle("app:privacy", () => fs.readFileSync(path.join(appRoot, "PRIVACY.md"), "utf8"));
  handle("app:openPolicyLink", (url: unknown) => {
    // Only links that appear in our own privacy policy.
    const policy = fs.readFileSync(path.join(appRoot, "PRIVACY.md"), "utf8");
    const u = str(url);
    if (!/^https:\/\//.test(u) || !policy.includes(u)) throw new UserError("Link not allowed.");
    return shell.openExternal(u);
  });
  handle("app:removeData", async () => {
    const { response } = await dialog.showMessageBox(win!, {
      type: "warning",
      title: "Remove XLSafe data",
      message: "Delete all of XLSafe's data from this PC?",
      detail:
        "This stops sharing and permanently deletes XLSafe's settings, your secret link, Claude's pending working copies, the backups XLSafe kept, and the activity log" +
        (isPortable() ? ", and removes XLSafe's Start menu and Desktop shortcuts" : "") +
        ".\n\nYour own Excel files are not touched. XLSafe will close afterwards." +
        (isPortable() ? " You can then delete XLSafe.exe." : " To remove the app itself, use Windows Settings → Apps."),
      buttons: ["Delete everything", "Cancel"],
      defaultId: 1,
      cancelId: 1,
      noLink: true,
    });
    if (response !== 0) return false;
    quitting = true;
    await engine.shutdown().catch(() => {});
    if (isPortable()) for (const lnk of shortcutPaths()) fs.rmSync(lnk, { force: true });
    fs.rmSync(dataDir, { recursive: true, force: true });
    setTimeout(() => app.quit(), 100);
    return true;
  });
  handle("settings:get", () => publicSettings());
  handle("settings:save", async (patch: Record<string, unknown>) => {
    if (typeof patch !== "object" || !patch) throw new UserError("Invalid input.");
    const onlySetup = Object.keys(patch).every((k) => ["setupComplete", "startMenuShortcut", "desktopShortcut"].includes(k));
    if (!onlySetup) requireStopped();
    const next = { ...settings };
    if ("tunnelMode" in patch) next.tunnelMode = patch.tunnelMode as Settings["tunnelMode"];
    if ("namedTunnelHostname" in patch) next.namedTunnelHostname = str(patch.namedTunnelHostname);
    if ("sessionTimeoutMinutes" in patch) next.sessionTimeoutMinutes = Number(patch.sessionTimeoutMinutes);
    if ("approvalTimeoutSeconds" in patch) next.approvalTimeoutSeconds = Number(patch.approvalTimeoutSeconds);
    if ("maxFileSizeMB" in patch) next.maxFileSizeMB = Number(patch.maxFileSizeMB);
    if ("setupComplete" in patch) next.setupComplete = Boolean(patch.setupComplete);
    if ("startMenuShortcut" in patch) next.startMenuShortcut = Boolean(patch.startMenuShortcut);
    if ("desktopShortcut" in patch) next.desktopShortcut = Boolean(patch.desktopShortcut);
    settings = sanitize(next);
    if ("namedTunnelToken" in patch && str(patch.namedTunnelToken).trim()) plain.token = str(patch.namedTunnelToken).trim();
    await persistSecrets();
    syncShortcuts();
    return publicSettings();
  });
  handle("settings:clearTunnelToken", async () => {
    requireStopped();
    plain.token = "";
    settings.namedTunnelHostname = "";
    if (settings.tunnelMode === "named") settings.tunnelMode = "quick";
    await persistSecrets();
    return publicSettings();
  });
  handle("settings:newLink", async () => {
    requireStopped();
    plain.secret = newSecret();
    await persistSecrets();
    engine.audit.log("sharing", "Created a new secret link; the old link no longer works");
    return true;
  });

  handle("folders:add", async () => {
    requireStopped();
    const r = await dialog.showOpenDialog(win!, { title: "Choose a folder with your Excel files", properties: ["openDirectory"] });
    if (r.canceled || !r.filePaths[0]) return publicSettings();
    const dir = fs.realpathSync.native(r.filePaths[0]);
    const problem = folderProblem(dir);
    if (problem) throw new UserError(problem);
    const key = (p: string) => p.toLowerCase();
    const overlap = settings.folders.find((f) => key(dir).startsWith(key(f) + path.sep) || key(f).startsWith(key(dir) + path.sep) || key(f) === key(dir));
    if (overlap) throw new UserError(`This folder overlaps with one you already shared:\n${overlap}`);
    settings.folders = [...settings.folders, dir];
    store.save(settings);
    return publicSettings();
  });
  handle("folders:remove", (dir: unknown) => {
    requireStopped();
    settings.folders = settings.folders.filter((f) => f !== str(dir));
    store.save(settings);
    return publicSettings();
  });
  handle("folders:open", async (dir: unknown) => {
    if (!settings.folders.includes(str(dir))) throw new UserError("Unknown folder.");
    await shell.openPath(str(dir));
  });

  handle("sharing:state", () => engine.state());
  handle("sharing:start", async () => {
    if (!settings.folders.length) throw new UserError("Add at least one folder first.");
    if (settings.tunnelMode === "named" && (!settings.namedTunnelHostname || !plain.token)) {
      throw new UserError("Your stable link isn't set up yet. Add the Cloudflare hostname and token in Settings, or switch to Quick link.");
    }
    return engine.startSharing(settings, plain.secret, plain.token);
  });
  handle("sharing:stop", async () => {
    await engine.stopSharing();
    return engine.state();
  });
  handle("sharing:copyLink", () => {
    const url = engine.state().connectorUrl;
    if (!url) throw new UserError("Start sharing first.");
    clipboard.writeText(url);
    return true;
  });

  handle("changes:list", () => engine.listChanges());
  handle("changes:diff", (id: unknown) => engine.diff(str(id)));
  handle("changes:openCopy", async (id: unknown) => {
    const err = await shell.openPath(engine.workPath(str(id)));
    if (err) throw new UserError(`Couldn't open the copy: ${err}`);
  });
  handle("changes:showOriginal", (id: unknown) => {
    const c = engine.listChanges().find((x) => x.id === str(id));
    if (c) shell.showItemInFolder(c.originalPath);
  });
  handle("changes:apply", (id: unknown, force: unknown) => engine.apply(str(id), force === true));
  handle("changes:discard", (id: unknown) => engine.discard(str(id)));

  handle("backups:list", () => engine.listBackups());
  handle("backups:restore", (key: unknown, file: unknown) => engine.restore(str(key), str(file)));
  handle("backups:show", (key: unknown, file: unknown) => shell.showItemInFolder(engine.backups.backupPath(str(key), str(file))));

  handle("activity:recent", () => engine.audit.recent());

  handle("diagnostics:run", async () => {
    const checks: { name: string; ok: boolean; detail: string }[] = [];
    const xl = excelServerBinary(appRoot, resources);
    checks.push({ name: "Excel engine", ok: fs.existsSync(xl), detail: fs.existsSync(xl) ? "Installed" : "Missing; please reinstall XLSafe" });
    const cf = cloudflaredBinary(appRoot, resources);
    const cfVersion = await new Promise<string | null>((resolve) =>
      execFile(cf, ["--version"], { windowsHide: true, timeout: 10_000 }, (err, out) => resolve(err ? null : out.trim().split("\n")[0])),
    );
    checks.push({ name: "Secure connection (cloudflared)", ok: Boolean(cfVersion), detail: cfVersion ?? "Missing; please reinstall XLSafe" });
    if (settings.tunnelMode === "tailscale") {
      const ts = await tailscaleInfo(tailscaleBinary());
      const ok = ts.installed && !ts.error && ts.state === "Running" && Boolean(ts.dnsName);
      checks.push({ name: "Tailscale", ok, detail: ok ? `Connected as ${ts.dnsName}` : ts.error ?? `Not connected (${ts.state})` });
      if (ok) checks.push({ name: "Tailscale Funnel", ok: Boolean(ts.funnelAllowed), detail: ts.funnelAllowed ? "Allowed" : "Not turned on yet; Start sharing will show a button to turn it on" });
    }
    for (const f of settings.folders) checks.push({ name: `Folder: ${path.basename(f)}`, ok: isDir(f), detail: isDir(f) ? f : `Not found: ${f}` });
    if (!settings.folders.length) checks.push({ name: "Shared folders", ok: false, detail: "No folder chosen yet" });
    const online = await fetch("https://www.cloudflare.com/cdn-cgi/trace", { signal: AbortSignal.timeout(8000) }).then(
      (r) => r.ok,
      () => false,
    );
    checks.push({ name: "Internet connection", ok: online, detail: online ? "Online" : "Can't reach Cloudflare; check your internet or company firewall" });
    checks.push({ name: "Secret storage", ok: settings.secretsEncrypted, detail: settings.secretsEncrypted ? "Protected by Windows" : "Encryption unavailable; secrets stored in plain text" });
    return checks;
  });

  handle("help:openClaudeConnectors", () => shell.openExternal("https://claude.ai/settings/connectors"));
  handle("help:openCloudflareGuide", () =>
    shell.openExternal("https://developers.cloudflare.com/cloudflare-one/connections/connect-networks/get-started/create-remote-tunnel/"),
  );
  handle("help:openDataFolder", () => shell.openPath(dataDir));
  handle("help:openTailscaleDownload", () => shell.openExternal("https://tailscale.com/download/windows"));
  handle("help:openActionUrl", () => {
    // Only links the engine produced for fixing a connection problem, and only to these sites.
    const url = engine.state().actionUrl;
    if (!url || !/^https:\/\/(login\.tailscale\.com|tailscale\.com|dash\.cloudflare\.com)\//.test(url)) throw new UserError("No link to open.");
    return shell.openExternal(url);
  });
  handle("tailscale:info", async () => {
    const ts = await tailscaleInfo(tailscaleBinary());
    return { ...ts, previewUrl: ts.dnsName ? `https://${ts.dnsName}/mcp/…` : null };
  });
}

// ---------- app lifecycle ----------

app.on("second-instance", () => {
  if (win) {
    if (win.isMinimized()) win.restore();
    win.focus();
  }
});

app.on("web-contents-created", (_e, contents) => {
  contents.on("will-navigate", (e) => e.preventDefault());
  contents.on("will-attach-webview", (e) => e.preventDefault());
  contents.setWindowOpenHandler(() => ({ action: "deny" }));
});

app.whenReady().then(async () => {
  app.setAppUserModelId(APP_ID);
  Menu.setApplicationMenu(null);
  session.defaultSession.setPermissionRequestHandler((_wc, _perm, cb) => cb(false));
  session.defaultSession.webRequest.onBeforeRequest((details, cb) => {
    // The window only ever loads local files.
    cb({ cancel: !/^(file|devtools):/.test(details.url) });
  });

  await loadSettings();
  engine = new Engine({
    dataDir,
    excelServerPath: excelServerBinary(appRoot, resources),
    cloudflaredPath: cloudflaredBinary(appRoot, resources),
    tailscalePath: tailscaleBinary(),
    approver,
    version: app.getVersion(),
  });
  engine.on("state", (s) => send("event:state", s));
  engine.on("changes", () => send("event:changes", engine.listChanges()));
  engine.audit.on("event", (ev) => send("event:activity", ev));

  registerIpc();
  syncShortcuts();
  createWindow();
});

app.on("before-quit", async (e) => {
  if (quitting) return;
  e.preventDefault();
  quitting = true;
  await engine?.shutdown().catch(() => {});
  app.quit();
});

app.on("window-all-closed", () => app.quit());
