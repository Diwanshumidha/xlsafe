"use strict";
// UI for XLSafe. All data from disk / the AI is inserted with textContent (never innerHTML).

const api = window.xlsafe;
const $ = (sel) => document.querySelector(sel);
const $$ = (sel) => [...document.querySelectorAll(sel)];

function el(tag, props = {}, ...children) {
  const n = document.createElement(tag);
  for (const [k, v] of Object.entries(props)) {
    if (k === "class") n.className = v;
    else if (k === "text") n.textContent = v;
    else if (k.startsWith("on")) n.addEventListener(k.slice(2), v);
    else if (v !== false && v != null) n.setAttribute(k, v === true ? "" : v);
  }
  for (const c of children.flat()) if (c != null && c !== false) n.append(c instanceof Node ? c : String(c));
  return n;
}

async function call(channel, ...args) {
  const r = await api.invoke(channel, ...args);
  if (!r.ok) {
    const err = new Error(r.error);
    err.conflict = r.conflict;
    throw err;
  }
  return r.value;
}

let toastTimer;
function toast(msg, isError = false) {
  const t = $("#toast");
  t.textContent = msg;
  t.className = "toast" + (isError ? " error" : "");
  t.hidden = false;
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => (t.hidden = true), isError ? 6000 : 2500);
}

function confirmModal({ title, body, ok = "OK", danger = false, cancel = "Cancel" }) {
  return new Promise((resolve) => {
    $("#modal-title").textContent = title;
    $("#modal-body").textContent = body;
    const okBtn = $("#modal-ok");
    okBtn.textContent = ok;
    okBtn.className = "btn " + (danger ? "danger-solid" : "primary");
    $("#modal-cancel").textContent = cancel;
    $("#modal").hidden = false;
    okBtn.focus();
    const done = (v) => {
      $("#modal").hidden = true;
      okBtn.onclick = $("#modal-cancel").onclick = document.onkeydown = null;
      resolve(v);
    };
    okBtn.onclick = () => done(true);
    $("#modal-cancel").onclick = () => done(false);
    document.onkeydown = (e) => e.key === "Escape" && done(false);
  });
}

/** Run an action with a busy button and friendly error reporting. */
async function busy(btn, fn) {
  const label = btn?.textContent;
  if (btn) {
    btn.disabled = true;
    btn.textContent = "Working…";
  }
  try {
    return await fn();
  } catch (e) {
    toast(e.message, true);
  } finally {
    if (btn) {
      btn.disabled = false;
      btn.textContent = label;
    }
  }
}

const fmtTime = (iso) => new Date(iso).toLocaleTimeString([], { hour: "2-digit", minute: "2-digit" });
const fmtDateTime = (iso) => new Date(iso).toLocaleString([], { dateStyle: "medium", timeStyle: "short" });
function ago(iso) {
  const s = (Date.now() - new Date(iso).getTime()) / 1000;
  if (s < 60) return "just now";
  if (s < 3600) return `${Math.floor(s / 60)} min ago`;
  if (s < 86400) return `${Math.floor(s / 3600)} h ago`;
  return fmtDateTime(iso);
}
const ext = (name) => (name.split(".").pop() || "").toUpperCase().slice(0, 4);

// ------------------------------------------------------------------ state

let settings = null;
let sharing = { status: "stopped" };
let info = {};

// ------------------------------------------------------------------ navigation

function showPage(name) {
  $$(".nav").forEach((b) => b.classList.toggle("active", b.dataset.page === name));
  $$(".page").forEach((p) => (p.hidden = p.id !== `page-${name}`));
  if (name === "changes") renderChanges();
  if (name === "backups") renderBackups();
  if (name === "activity") renderActivity();
  if (name === "settings") renderSettings();
  $("main").scrollTop = 0;
}

// ------------------------------------------------------------------ folders

function folderRows(container, { removable }) {
  container.replaceChildren(
    ...(settings.folderStatus.length
      ? settings.folderStatus.map((f) =>
          el(
            "div",
            { class: "folder" },
            el("span", { text: "📁" }),
            el("span", { class: "path", title: f.path, text: f.path }),
            f.exists ? null : el("span", { class: "missing", text: "Not found" }),
            el("button", { class: "btn ghost", text: "Open", onclick: () => call("folders:open", f.path).catch((e) => toast(e.message, true)) }),
            removable
              ? el("button", {
                  class: "btn ghost danger lockable",
                  text: "Remove",
                  onclick: async (e) => {
                    const ok = await confirmModal({ title: "Stop sharing this folder?", body: f.path, ok: "Remove" });
                    if (ok) await busy(e.target, async () => applySettings(await call("folders:remove", f.path)));
                  },
                })
              : null,
          ),
        )
      : [el("div", { class: "muted", text: "No folders yet." })]),
  );
}

async function addFolder(btn) {
  await busy(btn, async () => applySettings(await call("folders:add")));
}

function applySettings(s) {
  settings = s;
  renderHome();
  if (!$("#page-settings").hidden) renderSettings();
  if (!$("#wizard").hidden) renderWizardFolders();
}

// ------------------------------------------------------------------ home

let countdownTimer;
function renderHome() {
  if (!settings) return;
  const s = sharing;
  const dot = $("#status-dot");
  dot.className = "status-dot " + s.status;
  const btn = $("#share-btn");
  btn.disabled = s.status === "starting";
  if (s.status === "running") {
    $("#status-title").textContent = "Sharing is on";
    $("#status-sub").textContent = `Claude can reach: ${s.folders.map((f) => f.label).join(", ")}`;
    btn.textContent = "Stop sharing";
    btn.className = "btn large";
  } else if (s.status === "starting") {
    $("#status-title").textContent = "Starting…";
    $("#status-sub").textContent = "Opening a secure connection. This can take up to a minute.";
    btn.textContent = "Starting…";
  } else {
    $("#status-title").textContent = s.status === "error" ? "Not sharing (problem)" : "Not sharing";
    $("#status-sub").textContent = "Claude can't reach your files.";
    btn.textContent = "Start sharing";
    btn.className = "btn primary large";
  }
  $("#status-error").hidden = !s.error;
  $("#status-error-text").textContent = s.error || "";
  $("#status-action").hidden = !s.actionUrl;
  $("#status-action").textContent = /tailscale\.com\/download/.test(s.actionUrl || "") ? "Download Tailscale" : /funnel/.test(s.actionUrl || "") ? "Turn on Funnel" : "Fix this";
  $("#status-notice").hidden = !s.notice;
  $("#status-notice").textContent = s.notice || "";

  $("#link-box").hidden = !s.connectorUrl;
  $("#link-text").textContent = s.connectorUrl || "";
  $("#quick-hint").hidden = settings.tunnelMode !== "quick";
  $("#stable-hint").hidden = !["tailscale", "named"].includes(settings.tunnelMode);

  clearInterval(countdownTimer);
  if (s.status === "running" && s.expiresAt) {
    const tick = () => {
      const min = Math.max(0, Math.round((s.expiresAt - Date.now()) / 60000));
      const approvals = s.approvals?.all ? "Claude may edit all shared files." : s.approvals?.files ? `Claude may edit ${s.approvals.files} file(s).` : "Claude must ask before editing.";
      $("#status-sub").textContent = `Claude can reach: ${s.folders.map((f) => f.label).join(", ")} · Stops automatically in ${min} min · ${approvals}`;
    };
    tick();
    countdownTimer = setInterval(tick, 30000);
  }
  folderRows($("#home-folders"), { removable: false });
}

async function toggleSharing(btn) {
  if (sharing.status === "running") {
    const ok = await confirmModal({
      title: "Stop sharing?",
      body: "Claude will no longer be able to reach your files. Pending changes are kept for you to review.",
      ok: "Stop sharing",
    });
    if (!ok) return;
    await busy(btn, () => call("sharing:stop"));
  } else {
    sharing = { ...sharing, status: "starting", error: undefined, notice: undefined };
    renderHome();
    try {
      sharing = await call("sharing:start");
    } catch (e) {
      sharing = { ...sharing, status: "error", error: e.message };
    }
    renderHome();
  }
}

// ------------------------------------------------------------------ changes

async function refreshBadge(list) {
  const items = list ?? (await call("changes:list").catch(() => []));
  const badge = $("#changes-badge");
  badge.hidden = !items.length;
  badge.textContent = items.length;
  $("#pending-card").hidden = !items.length;
  $("#pending-count").textContent = items.length === 1 ? "1 file has changes" : `${items.length} files have changes`;
  return items;
}

async function renderChanges(list) {
  const items = await refreshBadge(list);
  $("#changes-empty").hidden = items.length > 0;
  const openDiffs = new Set($$(".change[data-open]").map((n) => n.dataset.id));
  $("#changes-list").replaceChildren(...items.map((c) => changeCard(c, openDiffs.has(c.id))));
}

function changeCard(c, reopen) {
  const diffBox = el("div", { class: "diff", hidden: true });
  const card = el(
    "div",
    { class: "card change", "data-id": c.id },
    el(
      "div",
      { class: "change-head" },
      el("div", { class: "file-ico", text: ext(c.fileName) }),
      el(
        "div",
        { class: "change-info" },
        el("div", { class: "change-name", text: c.fileName }),
        el("div", { class: "change-meta", title: c.originalPath, text: c.originalPath }),
        el("div", { class: "change-meta", text: `${c.editCount} edit${c.editCount === 1 ? "" : "s"} by Claude · last ${ago(c.lastEditAt || c.createdAt)}` }),
      ),
    ),
    c.openInExcel ? el("div", { class: "alert warn", text: "The copy is open in Excel. Save and close it there before applying." }) : null,
    el(
      "div",
      { class: "change-actions" },
      el("button", { class: "btn primary", text: "Apply to my file", onclick: (e) => applyChange(c, e.target) }),
      el("button", { class: "btn", text: "See what changed", onclick: (e) => toggleDiff(c, card, diffBox, e.target) }),
      el("button", { class: "btn", text: "Open copy in Excel", onclick: (e) => busy(e.target, () => call("changes:openCopy", c.id)) }),
      el("button", { class: "btn ghost", text: "Show original", onclick: () => call("changes:showOriginal", c.id) }),
      el("button", { class: "btn ghost danger", text: "Discard", onclick: (e) => discardChange(c, e.target) }),
    ),
    diffBox,
  );
  if (reopen) setTimeout(() => toggleDiff(c, card, diffBox, card.querySelector(".change-actions .btn:nth-child(2)")), 0);
  return card;
}

async function toggleDiff(c, card, box, btn) {
  if (!box.hidden) {
    box.hidden = true;
    delete card.dataset.open;
    btn.textContent = "See what changed";
    return;
  }
  card.dataset.open = "1";
  box.hidden = false;
  box.replaceChildren(el("div", { class: "muted", text: "Comparing…" }));
  btn.textContent = "Hide changes";
  try {
    const d = await call("changes:diff", c.id);
    const parts = [];
    if (d.originalChanged) parts.push(el("div", { class: "alert warn", text: "Your original file was changed after Claude started. Applying will overwrite those newer changes." }));
    if (d.sheetsAdded.length) parts.push(el("p", { text: `New sheets: ${d.sheetsAdded.join(", ")}` }));
    if (d.sheetsRemoved.length) parts.push(el("p", { text: `Removed sheets: ${d.sheetsRemoved.join(", ")}` }));
    if (d.note) parts.push(el("p", { class: "muted", text: d.note }));
    if (d.changes.length) {
      parts.push(el("p", { class: "small muted", text: `${d.totalChanges} cell${d.totalChanges === 1 ? "" : "s"} changed${d.truncated ? ` (showing first ${d.changes.length})` : ""}. Formatting changes aren't listed.` }));
      parts.push(
        el(
          "div",
          { class: "diff-scroll" },
          el(
            "table",
            {},
            el("thead", {}, el("tr", {}, el("th", { text: "Sheet" }), el("th", { text: "Cell" }), el("th", { text: "Before" }), el("th", { text: "After" }))),
            el(
              "tbody",
              {},
              d.changes.map((ch) =>
                el("tr", {}, el("td", { text: ch.sheet }), el("td", { class: "addr", text: ch.cell }), el("td", { class: "before", text: ch.before || "(empty)" }), el("td", { class: "after", text: ch.after || "(empty)" })),
              ),
            ),
          ),
        ),
      );
    }
    box.replaceChildren(...parts);
  } catch (e) {
    box.replaceChildren(el("div", { class: "alert error", text: e.message }));
  }
}

async function applyChange(c, btn, force = false) {
  if (!force) {
    const ok = await confirmModal({
      title: `Apply Claude's changes to “${c.fileName}”?`,
      body: `Your file will be replaced with Claude's version.\n\nThe current version is backed up first, and you can restore it from the Backups page.`,
      ok: "Apply changes",
    });
    if (!ok) return;
  }
  btn.disabled = true;
  try {
    await call("changes:apply", c.id, force);
    toast(`Applied. “${c.fileName}” is updated and the old version is backed up.`);
    renderChanges();
  } catch (e) {
    btn.disabled = false;
    if (e.conflict) {
      const again = await confirmModal({
        title: "Your file was changed meanwhile",
        body: `${e.message}\n\nApply anyway? The current version will still be backed up.`,
        ok: "Overwrite anyway",
        danger: true,
      });
      if (again) return applyChange(c, btn, true);
    } else toast(e.message, true);
  }
}

async function discardChange(c, btn) {
  const ok = await confirmModal({
    title: `Discard Claude's changes to “${c.fileName}”?`,
    body: "Claude's edits to this file are deleted. Your original file stays as it is.",
    ok: "Discard changes",
    danger: true,
  });
  if (!ok) return;
  await busy(btn, async () => {
    await call("changes:discard", c.id);
    toast("Changes discarded.");
    renderChanges();
  });
}

// ------------------------------------------------------------------ backups

async function renderBackups() {
  const groups = await call("backups:list").catch((e) => (toast(e.message, true), []));
  $("#backups-empty").hidden = groups.length > 0;
  $("#backups-list").replaceChildren(
    ...groups.map((g) =>
      el(
        "div",
        { class: "card backup-group" },
        el("h3", { text: g.originalPath.split(/[\\/]/).pop() }),
        el("div", { class: "change-meta", title: g.originalPath, text: g.originalPath }),
        g.backups.map((b, i) =>
          el(
            "div",
            { class: "backup-row" },
            el("div", { class: "when" }, fmtDateTime(b.createdAt), i === 0 ? el("em", { class: "tag", text: "Latest" }) : null, el("div", { class: "small muted", text: `${b.reason || "Backup"} · ${b.sizeKB} KB` })),
            el("button", { class: "btn ghost", text: "Show file", onclick: () => call("backups:show", g.key, b.file) }),
            el("button", {
              class: "btn",
              text: "Restore",
              onclick: async (e) => {
                const ok = await confirmModal({
                  title: "Restore this version?",
                  body: `Your file will be replaced with the version from ${fmtDateTime(b.createdAt)}.\n\nThe current version is backed up first. Only the newest 3 backups are kept, so the oldest one may be removed.`,
                  ok: "Restore",
                });
                if (ok)
                  await busy(e.target, async () => {
                    await call("backups:restore", g.key, b.file);
                    toast("Restored.");
                    renderBackups();
                  });
              },
            }),
          ),
        ),
      ),
    ),
  );
}

// ------------------------------------------------------------------ activity

const KIND_ICON = { tool: "•", approval: "✋", apply: "✔", discard: "✕", restore: "↺", sharing: "⏻", auth: "⚠", error: "⚠" };
let activity = [];

function activityRow(ev) {
  return el(
    "li",
    {},
    el("span", { class: "time", title: fmtDateTime(ev.time), text: fmtTime(ev.time) }),
    el("span", { class: "k" + (ev.ok ? "" : " fail"), text: KIND_ICON[ev.kind] || "•" }),
    el("span", { class: "msg" + (ev.ok ? "" : " fail"), text: ev.message }),
  );
}

async function renderActivity() {
  activity = await call("activity:recent").catch(() => []);
  $("#activity-empty").hidden = activity.length > 0;
  $("#activity-list").parentElement.hidden = !activity.length;
  $("#activity-list").replaceChildren(...activity.slice().reverse().map(activityRow));
}

// ------------------------------------------------------------------ settings

function renderSettings() {
  const locked = sharing.status === "running" || sharing.status === "starting";
  $("#settings-locked").hidden = !locked;
  folderRows($("#settings-folders"), { removable: true });
  $$(`input[name="mode"]`).forEach((r) => (r.checked = r.value === settings.tunnelMode));
  $("#named-fields").hidden = settings.tunnelMode !== "named";
  $("#ts-fields").hidden = settings.tunnelMode !== "tailscale";
  if (settings.tunnelMode === "tailscale" && !$("#ts-status").textContent) checkTailscale();
  $("#named-host").value = settings.namedTunnelHostname;
  $("#named-token").value = "";
  $("#named-status").textContent = settings.hasTunnelToken ? "✓ Token saved (encrypted)" : "No token saved";
  $("#port-label").textContent = settings.port;
  const sel = $("#set-timeout");
  sel.replaceChildren(...info.timeouts.map((m) => el("option", { value: m, text: m < 60 ? `${m} minutes` : `${m / 60} hour${m === 60 ? "" : "s"}` })));
  sel.value = settings.sessionTimeoutMinutes;
  $("#set-approval").value = settings.approvalTimeoutSeconds;
  $("#set-maxsize").value = settings.maxFileSizeMB;
  $("#shortcuts-card").hidden = !(info.platform === "win32" && info.portable);
  $("#set-startmenu").checked = settings.startMenuShortcut;
  $("#set-desktop").checked = settings.desktopShortcut;
  $$("#page-settings .lockable").forEach((n) => (n.disabled = locked));
}

async function checkTailscale() {
  const out = $("#ts-status");
  out.className = "small muted";
  out.textContent = "Checking…";
  try {
    const ts = await call("tailscale:info");
    if (!ts.installed) {
      out.className = "small fail-text";
      out.textContent = "✖ Tailscale isn't installed. Download it, sign in, then check again.";
    } else if (ts.error || ts.state !== "Running") {
      out.className = "small fail-text";
      out.textContent = `✖ ${ts.error || `Tailscale isn't connected (${ts.state}). Open the Tailscale app and sign in.`}`;
    } else {
      out.className = "small ok-text";
      out.textContent = `✔ Connected. Your permanent link will be ${ts.previewUrl}` + (ts.funnelAllowed ? "" : " (Funnel still needs turning on)");
    }
  } catch (e) {
    out.textContent = e.message;
  }
}

async function saveSetting(patch) {
  try {
    applySettings(await call("settings:save", patch));
    toast("Saved.");
  } catch (e) {
    toast(e.message, true);
    renderSettings();
  }
}

// ------------------------------------------------------------------ privacy

/** Tiny Markdown renderer for PRIVACY.md (headings, lists, tables, bold, links); text only, no HTML. */
function renderMarkdown(md) {
  const out = [];
  let list = null, table = null;
  const inline = (s) => {
    const span = el("span");
    for (const part of s.split(/(\*\*[^*]+\*\*|https?:\/\/\S+|`[^`]+`|_[^_]+_)/)) {
      if (!part) continue;
      if (/^\*\*.*\*\*$/.test(part)) span.append(el("b", { text: part.slice(2, -2) }));
      else if (/^`.*`$/.test(part)) span.append(el("code", { text: part.slice(1, -1) }));
      else if (/^_.*_$/.test(part)) span.append(el("i", { text: part.slice(1, -1) }));
      else if (/^https?:/.test(part)) span.append(el("a", { href: "#", "data-ext": part, text: part }));
      else span.append(part);
    }
    return span;
  };
  for (const line of md.split(/\r?\n/)) {
    if (!line.startsWith("- ")) list = null;
    if (!line.startsWith("|")) table = null;
    if (/^#{1,3} /.test(line)) out.push(el(line.startsWith("# ") ? "h2" : "h3", {}, inline(line.replace(/^#+ /, ""))));
    else if (line.startsWith("- ")) {
      if (!list) out.push((list = el("ul")));
      list.append(el("li", {}, inline(line.slice(2))));
    } else if (line.startsWith("|")) {
      if (/^\|[\s|:-]+\|$/.test(line)) continue;
      const cells = line.split("|").slice(1, -1).map((c) => c.trim());
      if (!table) out.push((table = el("table", {}, el("tr", {}, cells.map((c) => el("th", {}, inline(c)))))));
      else table.append(el("tr", {}, cells.map((c) => el("td", {}, inline(c)))));
    } else if (line.trim()) out.push(el("p", {}, inline(line)));
  }
  return out;
}

async function showPrivacy() {
  const md = await call("app:privacy");
  $("#privacy-body").replaceChildren(...renderMarkdown(md));
  $("#privacy-modal").hidden = false;
}

// ------------------------------------------------------------------ wizard

let wizStep = 0;
function showWizard(step) {
  wizStep = step;
  $("#wizard").hidden = false;
  $$("#wizard section").forEach((s) => (s.hidden = Number(s.dataset.step) !== step));
  $("#wizard-dots").replaceChildren(...[0, 1, 2, 3].map((i) => el("span", { class: i <= step ? "on" : "" })));
  renderWizardFolders();
}
function renderWizardFolders() {
  folderRows($("#wizard-folders"), { removable: true });
  $("#wizard-folder-next").disabled = !settings.folders.length;
}

// ------------------------------------------------------------------ events

document.addEventListener("click", async (e) => {
  const ext = e.target.closest("[data-ext]");
  if (ext) {
    e.preventDefault();
    return call("app:openPolicyLink", ext.dataset.ext).catch((err) => toast(err.message, true));
  }
  const t = e.target.closest("[data-page],[data-page-link],[data-action],[data-next],[data-back]");
  if (!t) return;
  if (t.tagName === "A") e.preventDefault();
  if (t.dataset.page) return showPage(t.dataset.page);
  if (t.dataset.pageLink) return showPage(t.dataset.pageLink);
  if ("next" in t.dataset) {
    if (wizStep === 2) {
      const mode = $(`input[name="wiz-mode"]:checked`).value;
      try {
        settings = await call("settings:save", { tunnelMode: mode });
      } catch (err) {
        return toast(err.message, true);
      }
    }
    return showWizard(wizStep + 1);
  }
  if ("back" in t.dataset) return showWizard(wizStep - 1);

  switch (t.dataset.action) {
    case "add-folder":
      return addFolder(t);
    case "toggle-sharing":
      return toggleSharing(t);
    case "copy-link":
      return busy(t, async () => {
        await call("sharing:copyLink");
        toast("Link copied. Paste it into Claude.");
      });
    case "open-connectors":
      return call("help:openClaudeConnectors");
    case "open-cf-guide":
      return call("help:openCloudflareGuide");
    case "open-data":
      return call("help:openDataFolder");
    case "show-privacy":
      return showPrivacy().catch((err) => toast(err.message, true));
    case "close-privacy":
      $("#privacy-modal").hidden = true;
      return;
    case "remove-data":
      return call("app:removeData").catch((err) => toast(err.message, true));
    case "open-ts-download":
      return call("help:openTailscaleDownload");
    case "open-action":
      return call("help:openActionUrl").catch((err) => toast(err.message, true));
    case "ts-check":
      return busy(t, checkTailscale);
    case "finish-setup":
      settings = await call("settings:save", { setupComplete: true });
      $("#wizard").hidden = true;
      renderHome();
      if (settings.tunnelMode === "named" && !settings.hasTunnelToken) {
        showPage("settings");
        toast("Enter your stable link details here (or switch to Quick link).");
      }
      if (settings.tunnelMode === "tailscale") {
        showPage("settings");
        toast("Checking that Tailscale is ready…");
      }
      return;
    case "save-named":
      return busy(t, async () => {
        const patch = { tunnelMode: "named", namedTunnelHostname: $("#named-host").value };
        if ($("#named-token").value.trim()) patch.namedTunnelToken = $("#named-token").value;
        applySettings(await call("settings:save", patch));
        toast("Stable link saved.");
      });
    case "clear-named":
      return busy(t, async () => applySettings(await call("settings:clearTunnelToken")));
    case "new-link": {
      const ok = await confirmModal({
        title: "Create a new secret link?",
        body: "Your current link stops working. You'll need to paste the new link into Claude's connector settings.",
        ok: "Create new link",
        danger: true,
      });
      if (ok) return busy(t, async () => (await call("settings:newLink"), toast("New link created.")));
      return;
    }
    case "diagnostics":
      return busy(t, async () => {
        const checks = await call("diagnostics:run");
        $("#diag-list").replaceChildren(
          ...checks.map((c) => el("li", {}, el("span", { class: c.ok ? "ok" : "bad", text: c.ok ? "✔" : "✖" }), el("span", {}, el("b", { text: c.name }), " · ", c.detail))),
        );
      });
  }
});

document.addEventListener("change", (e) => {
  const t = e.target;
  if (t.name === "mode") {
    $("#named-fields").hidden = t.value !== "named";
    $("#ts-fields").hidden = t.value !== "tailscale";
    if (t.value === "tailscale") checkTailscale();
    if (t.value === "named" && !settings.hasTunnelToken) return; // saved with "Save stable link"
    return saveSetting({ tunnelMode: t.value });
  }
  if (t.id === "set-timeout") return saveSetting({ sessionTimeoutMinutes: Number(t.value) });
  if (t.id === "set-approval") return saveSetting({ approvalTimeoutSeconds: Number(t.value) });
  if (t.id === "set-maxsize") return saveSetting({ maxFileSizeMB: Number(t.value) });
  if (t.id === "set-startmenu") return saveSetting({ startMenuShortcut: t.checked });
  if (t.id === "set-desktop") return saveSetting({ desktopShortcut: t.checked });
});

api.on("event:state", (s) => {
  sharing = s;
  renderHome();
  if (!$("#page-settings").hidden) renderSettings();
});
api.on("event:changes", (list) => {
  if (!$("#page-changes").hidden) renderChanges(list);
  else refreshBadge(list);
});
api.on("event:activity", (ev) => {
  if ($("#page-activity").hidden) return;
  activity.push(ev);
  $("#activity-empty").hidden = true;
  $("#activity-list").parentElement.hidden = false;
  $("#activity-list").prepend(activityRow(ev));
});

// ------------------------------------------------------------------ boot

(async () => {
  info = await call("app:info");
  settings = await call("settings:get");
  sharing = await call("sharing:state");
  $("#version").textContent = `Version ${info.version}`;
  renderHome();
  refreshBadge();
  if (!settings.setupComplete) showWizard(0);
})();
