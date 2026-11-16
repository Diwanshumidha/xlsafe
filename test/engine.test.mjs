// End-to-end test of the core: real excel-mcp-server, real HTTP, an MCP client acting as the AI.
// Run: npm test   (uses the excel-mcp-server binary for the current OS, no tunnel)
import { test, before, after } from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import ExcelJS from "exceljs";
import { Client } from "@modelcontextprotocol/sdk/client/index.js";
import { StreamableHTTPClientTransport } from "@modelcontextprotocol/sdk/client/streamableHttp.js";
import { createRequire } from "node:module";
import { fileURLToPath } from "node:url";

const require = createRequire(import.meta.url);
const { Engine } = require("../dist/core/engine.js");
const { DEFAULT_SETTINGS, newSecret } = require("../dist/core/config.js");
const { excelServerBinary } = require("../dist/core/binaries.js");

const tmp = fs.mkdtempSync(path.join(os.tmpdir(), "xlsafe-test-"));
const shared = path.join(tmp, "Shared Excels");
const outside = path.join(tmp, "Private");
const dataDir = path.join(tmp, "data");
let decision = "file";
const asked = [];
let engine, client, url;

async function makeBook(file, value) {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet("Sheet1");
  ws.getCell("A1").value = "Item";
  ws.getCell("B1").value = value;
  await wb.xlsx.writeFile(file);
}

const call = async (name, args = {}) => {
  const r = await client.callTool({ name, arguments: args });
  return { ...r, text: r.content.map((c) => c.text ?? "").join("\n") };
};

before(async () => {
  fs.mkdirSync(path.join(shared, "Sub"), { recursive: true });
  fs.mkdirSync(outside);
  await makeBook(path.join(shared, "budget.xlsx"), 100);
  await makeBook(path.join(shared, "Sub", "q3 report.xlsx"), 5);
  await makeBook(path.join(outside, "secret.xlsx"), 999);
  fs.writeFileSync(path.join(shared, "notes.txt"), "not excel");
  try {
    fs.symlinkSync(path.join(outside, "secret.xlsx"), path.join(shared, "link.xlsx"));
  } catch {}

  engine = new Engine({
    dataDir,
    excelServerPath: excelServerBinary(path.join(__dirname_(), "..")),
    cloudflaredPath: "cloudflared",
    version: "test",
    approver: async (req) => {
      asked.push(req);
      return decision;
    },
  });
  const secret = newSecret();
  const st = await engine.startSharing({ ...DEFAULT_SETTINGS, folders: [shared], tunnelMode: "none", port: 47900 }, secret, "");
  assert.equal(st.status, "running", st.error);
  url = st.connectorUrl;
  client = new Client({ name: "fake-ai", version: "1" });
  await client.connect(new StreamableHTTPClientTransport(new URL(url)));
});

after(async () => {
  await client?.close();
  await engine?.shutdown();
  fs.rmSync(tmp, { recursive: true, force: true });
});

function __dirname_() {
  return path.dirname(fileURLToPath(import.meta.url));
}

test("tools hide fileAbsolutePath and expose file", async () => {
  const { tools } = await client.listTools();
  const names = tools.map((t) => t.name);
  for (const n of ["list_excel_files", "request_edit_access", "get_status", "read_sheet", "write_to_sheet"]) assert.ok(names.includes(n), n);
  for (const t of tools) assert.ok(!("fileAbsolutePath" in (t.inputSchema.properties ?? {})), t.name);
  assert.ok(!names.includes("screen_capture"), "screen_capture must never be offered");
});

test("lists only Excel files inside the shared folder", async () => {
  const r = await call("list_excel_files");
  const files = JSON.parse(r.text).files.map((f) => f.path).sort();
  assert.deepEqual(files, ["Shared Excels/Sub/q3 report.xlsx", "Shared Excels/budget.xlsx"]);
  assert.ok(!r.text.includes(tmp), "no real paths leaked");
});

test("rejects paths outside the shared folder", async () => {
  for (const bad of ["Shared Excels/../Private/secret.xlsx", outside + "/secret.xlsx", "Private/secret.xlsx", "Shared Excels/link.xlsx", "Shared Excels/notes.txt", "C:\\Windows\\x.xlsx"]) {
    const r = await call("read_sheet", { file: bad, sheetName: "Sheet1" });
    assert.equal(r.isError, true, bad);
    assert.ok(!r.text.includes("999"), bad);
  }
});

test("AI-supplied fileAbsolutePath is ignored", async () => {
  const r = await call("read_sheet", { file: "Shared Excels/budget.xlsx", fileAbsolutePath: path.join(outside, "secret.xlsx"), sheetName: "Sheet1" });
  assert.ok(!r.isError, r.text);
  assert.ok(r.text.includes("100") && !r.text.includes("999"));
  assert.ok(!r.text.includes(dataDir), "work path leaked: " + r.text);
});

test("denied edit leaves no working copy", async () => {
  decision = "deny";
  const r = await call("write_to_sheet", { file: "Shared Excels/budget.xlsx", sheetName: "Sheet1", newSheet: false, range: "B1", values: [[1]] });
  assert.equal(r.isError, true);
  assert.equal(engine.listChanges().length, 0);
  decision = "file";
});

test("approved edits go to a copy; original untouched until apply", async () => {
  const before = fs.readFileSync(path.join(shared, "budget.xlsx"));
  const r = await call("write_to_sheet", { file: "Shared Excels/budget.xlsx", sheetName: "Sheet1", newSheet: false, range: "B1:B2", values: [[250], ["=B1*2"]] });
  assert.ok(!r.isError, r.text);
  assert.deepEqual(fs.readFileSync(path.join(shared, "budget.xlsx")), before, "original unchanged");

  const read = await call("read_sheet", { file: "Shared Excels/budget.xlsx", sheetName: "Sheet1" });
  assert.ok(read.text.includes("250"), "AI sees its own edit");

  const changes = engine.listChanges();
  assert.equal(changes.length, 1);
  const d = await engine.diff(changes[0].id);
  assert.ok(d.changes.some((c) => c.cell === "B1" && c.before === "100" && c.after === "250"), JSON.stringify(d));
});

test("apply backs up and keeps only the last 3 backups", async () => {
  const file = path.join(shared, "budget.xlsx");
  for (let i = 1; i <= 5; i++) {
    if (i > 1) await call("write_to_sheet", { file: "Shared Excels/budget.xlsx", sheetName: "Sheet1", newSheet: false, range: "B1", values: [[1000 + i]] });
    const [c] = engine.listChanges();
    await engine.apply(c.id);
    await new Promise((r) => setTimeout(r, 15)); // distinct timestamps
  }
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.readFile(file);
  assert.equal(wb.getWorksheet("Sheet1").getCell("B1").value, 1005);
  const groups = engine.listBackups();
  assert.equal(groups.length, 1);
  assert.equal(groups[0].backups.length, 3);

  // Restore the newest backup (value 1004); this itself backs up the current file, still 3 kept.
  await engine.restore(groups[0].key, groups[0].backups[0].file);
  await wb.xlsx.readFile(file);
  assert.equal(wb.getWorksheet("Sheet1").getCell("B1").value, 1004);
  assert.equal(engine.listBackups()[0].backups.length, 3);
});

test("apply refuses when the original changed meanwhile", async () => {
  await call("write_to_sheet", { file: "Shared Excels/Sub/q3 report.xlsx", sheetName: "Sheet1", newSheet: false, range: "B1", values: [[7]] });
  await makeBook(path.join(shared, "Sub", "q3 report.xlsx"), 6); // a person edits the original
  const [c] = engine.listChanges();
  await assert.rejects(engine.apply(c.id), /changed by someone else/);
  await engine.discard(c.id);
  assert.equal(engine.listChanges().length, 0);
});

test("wrong secret is rejected", async () => {
  const bad = url.replace(/\/mcp\/.+$/, "/mcp/" + "x".repeat(43));
  const res = await fetch(bad, { method: "POST", headers: { "content-type": "application/json" }, body: "{}" });
  assert.equal(res.status, 404);
  const noPath = await fetch(url.replace(/\/mcp\/.+$/, "/"), { method: "POST" });
  assert.equal(noPath.status, 404);
});
