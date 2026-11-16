// Realistic editing session: formulas, formatting, table, sheet copy, new sheet, then Apply.
// Checks the saved file is what Excel expects, and (if LibreOffice is installed) that every
// formula recalculates to the hand-computed value.
import { test } from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import { execFileSync } from "node:child_process";
import { createRequire } from "node:module";
import { fileURLToPath } from "node:url";
import ExcelJS from "exceljs";
import JSZip from "jszip";
import { Client } from "@modelcontextprotocol/sdk/client/index.js";
import { StreamableHTTPClientTransport } from "@modelcontextprotocol/sdk/client/streamableHttp.js";

const require = createRequire(import.meta.url);
const { Engine } = require("../dist/core/engine.js");
const { DEFAULT_SETTINGS, newSecret } = require("../dist/core/config.js");
const { excelServerBinary } = require("../dist/core/binaries.js");
const root = path.join(path.dirname(fileURLToPath(import.meta.url)), "..");
const FILE = "Shared/Sales Q3.xlsx";

test("formulas, formatting, table, copy sheet and apply produce a correct Excel file", async (t) => {
  const tmp = fs.mkdtempSync(path.join(os.tmpdir(), "xlsafe-formulas-"));
  t.after(() => fs.rmSync(tmp, { recursive: true, force: true }));
  const shared = path.join(tmp, "Shared");
  fs.mkdirSync(shared);

  const wb = new ExcelJS.Workbook();
  wb.addWorksheet("Sales").addRows([["Item", "Qty", "Unit Price"], ["Laptop", 3, 899.5], ["Monitor", 7, 189.99], ["Keyboard", 15, 45], ["Mouse", 22, 19.75], ["Dock", 4, 249]]);
  wb.addWorksheet("Rates").addRows([["Item", "Tax %"], ["Laptop", 0.18], ["Monitor", 0.18], ["Keyboard", 0.12], ["Mouse", 0.12], ["Dock", 0.18]]);
  await wb.xlsx.writeFile(path.join(shared, "Sales Q3.xlsx"));

  const engine = new Engine({ dataDir: path.join(tmp, "data"), excelServerPath: excelServerBinary(root), cloudflaredPath: "x", tailscalePath: "x", version: "t", approver: async () => "file" });
  t.after(() => engine.shutdown());
  const st = await engine.startSharing({ ...DEFAULT_SETTINGS, folders: [shared], tunnelMode: "none", port: 47960 }, newSecret(), "");
  const ai = new Client({ name: "ai", version: "1" });
  await ai.connect(new StreamableHTTPClientTransport(new URL(st.connectorUrl)));
  t.after(() => ai.close());

  const ok = async (name, args) => {
    const r = await ai.callTool({ name, arguments: { file: FILE, ...args } });
    assert.ok(!r.isError, `${name} failed: ${r.content.map((c) => c.text).join("")}`);
    return r;
  };

  // 1. Line totals, tax via cross-sheet VLOOKUP, gross, share of total with absolute refs
  await ok("write_to_sheet", {
    sheetName: "Sales", newSheet: false, range: "D1:G6",
    values: [
      ["Line Total", "Tax", "Gross", "Share"],
      ["=B2*C2", "=ROUND(D2*VLOOKUP(A2,Rates!$A$2:$B$6,2,FALSE),2)", "=D2+E2", "=F2/$F$8"],
      ["=B3*C3", "=ROUND(D3*VLOOKUP(A3,Rates!$A$2:$B$6,2,FALSE),2)", "=D3+E3", "=F3/$F$8"],
      ["=B4*C4", "=ROUND(D4*VLOOKUP(A4,Rates!$A$2:$B$6,2,FALSE),2)", "=D4+E4", "=F4/$F$8"],
      ["=B5*C5", "=ROUND(D5*VLOOKUP(A5,Rates!$A$2:$B$6,2,FALSE),2)", "=D5+E5", "=F5/$F$8"],
      ["=B6*C6", "=ROUND(D6*VLOOKUP(A6,Rates!$A$2:$B$6,2,FALSE),2)", "=D6+E6", "=F6/$F$8"],
    ],
  });
  // 2. Totals / stats rows
  await ok("write_to_sheet", {
    sheetName: "Sales", newSheet: false, range: "A8:G10",
    values: [
      ["Total", "=SUM(B2:B6)", "", "=SUM(D2:D6)", "=SUM(E2:E6)", "=SUM(F2:F6)", "=SUM(G2:G6)"],
      ["Average", "=AVERAGE(B2:B6)", "=ROUND(AVERAGE(C2:C6),2)", "=AVERAGE(D2:D6)", "", "", ""],
      ["Big orders", '=COUNTIF(D2:D6,">1000")', "", '=SUMIF(D2:D6,">1000")', "", '=IF(F8>5000,"Target met","Below target")', ""],
    ],
  });
  // 3. Formatting: bold header with fill, currency, percent
  const hdr = { font: { bold: true, color: "#FFFFFF" }, fill: { type: "pattern", pattern: "solid", color: ["#1E7A4C"] } };
  await ok("format_range", { sheetName: "Sales", range: "A1:G1", styles: [[hdr, hdr, hdr, hdr, hdr, hdr, hdr]] });
  const cur = { numFmt: "#,##0.00" };
  await ok("format_range", { sheetName: "Sales", range: "D2:F6", styles: Array.from({ length: 5 }, () => [cur, cur, cur]) });
  const pct = { numFmt: "0.0%" };
  await ok("format_range", { sheetName: "Sales", range: "G2:G6", styles: Array.from({ length: 5 }, () => [pct]) });
  // 4. Table, sheet copy, and a new summary sheet referencing other sheets
  await ok("create_table", { sheetName: "Sales", range: "A1:G6", tableName: "SalesTable" });
  await ok("copy_sheet", { srcSheetName: "Sales", dstSheetName: "Sales Backup" });
  await ok("write_to_sheet", {
    sheetName: "Summary", newSheet: true, range: "A1:B5",
    values: [
      ["Metric", "Value"],
      ["Gross revenue", "=Sales!F8"],
      ["Best line", "=INDEX(Sales!A2:A6,MATCH(MAX(Sales!D2:D6),Sales!D2:D6,0))"],
      ["Items sold", "=SUMPRODUCT(Sales!B2:B6)"],
      ["Label", '="Q3: "&TEXT(Sales!F8,"#,##0")'],
    ],
  });
  await ok("write_to_sheet", { sheetName: "Sales", newSheet: false, range: "H1", values: [["Net"]] });
  const fill = await ok("fill_formula", { sheetName: "Sales", range: "H2:H6", formula: "=F2-E2" });
  assert.match(fill.content[0].text, /Filled 5 cells/);
  const [c] = engine.listChanges();
  await engine.apply(c.id);

  const saved = path.join(shared, "Sales Q3.xlsx");
  const zip = await JSZip.loadAsync(fs.readFileSync(saved));
  const sheetXml = (await Promise.all(Object.keys(zip.files).filter((f) => /^xl\/worksheets\/sheet\d+\.xml$/.test(f)).map((f) => zip.file(f).async("string")))).join("");
  assert.equal((sheetXml.match(/<f>=/g) ?? []).length, 0, "formulas must be stored without a leading '='");
  assert.match(await zip.file("xl/workbook.xml").async("string"), /fullCalcOnLoad="(1|true)"/, "Excel must recalculate on open");

  const check = new ExcelJS.Workbook();
  await check.xlsx.readFile(saved);
  assert.deepEqual(check.worksheets.map((w) => w.name).sort(), ["Rates", "Sales", "Sales Backup", "Summary"]);
  assert.equal(check.getWorksheet("Sales").getCell("A1").font?.bold, true);
  assert.equal(check.getWorksheet("Sales").getCell("D2").numFmt, "#,##0.00");

  let soffice = null;
  try {
    execFileSync("soffice", ["--version"], { stdio: "ignore" });
    soffice = "soffice";
  } catch {}
  if (!soffice) return t.diagnostic("LibreOffice not installed; skipped recalculation check");
  const out = path.join(tmp, "lo");
  execFileSync(soffice, ["--headless", "--calc", "--convert-to", "xlsx", "--outdir", out, saved], { stdio: "ignore", timeout: 120_000 });
  const lo = new ExcelJS.Workbook();
  await lo.xlsx.readFile(path.join(out, "Sales Q3.xlsx"));
  const val = (sheet, addr) => {
    const v = lo.getWorksheet(sheet).getCell(addr).value;
    return v && typeof v === "object" && "result" in v ? v.result : v;
  };
  const near = (a, b) => assert.ok(Math.abs(Number(a) - b) < 1e-6, `${a} != ${b}`);
  near(val("Sales", "D2"), 2698.5);
  near(val("Sales", "E3"), 239.39);
  near(val("Sales", "F8"), 7171.47);
  near(val("Sales", "C9"), 280.65);
  near(val("Sales", "B10"), 2);
  near(val("Sales", "D10"), 4028.43);
  assert.equal(val("Sales", "F10"), "Target met");
  assert.equal(val("Summary", "B3"), "Laptop");
  assert.equal(val("Summary", "B5"), "Q3: 7,171");
  near(val("Sales Backup", "F8"), 7171.47);
  near(val("Sales", "H2"), 2698.5);
  near(val("Sales", "H6"), 996);
});
