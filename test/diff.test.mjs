// The Review-screen comparison: own reader, skips unchanged sheets and rows.
import { test, before, after } from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import ExcelJS from "exceljs";
import { createRequire } from "node:module";

const require = createRequire(import.meta.url);
// slowDiff (the ExcelJS fallback) isn't cross-checked here: ExcelJS's streaming reader can
// crash on Windows when a sheet precedes xl/workbook.xml in the zip, as ExcelJS writes them.
const { fastDiff, diffWorkbooks } = require("../dist/core/diff.js");
const { writeEmptyCells } = require("../dist/core/xlpatch.js");

const tmp = fs.mkdtempSync(path.join(os.tmpdir(), "xlsafe-diff-"));
const base = path.join(tmp, "base.xlsx");

async function build(file, edit = () => {}) {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet("Data");
  ws.getCell("A1").value = "x";
  ws.getCell("B1").value = new Date(Date.UTC(2026, 3, 1));
  ws.getCell("B1").numFmt = "yyyy-mm-dd";
  ws.getCell("C1").value = 0.1;
  ws.getCell("D1").value = { formula: 'A1&"y"', result: "xy" };
  for (let r = 2; r <= 6; r++) ws.getCell(`C${r}`).value = r;
  ws.getCell("E2").value = { formula: "C2*2", shareType: "shared", ref: "E2:E6", result: 4 };
  for (let r = 3; r <= 6; r++) ws.getCell(`E${r}`).value = { sharedFormula: "E2", result: r * 2 };
  wb.addWorksheet("Other").getCell("A1").value = "untouched";
  edit(wb);
  await wb.xlsx.writeFile(file);
}

before(async () => build(base));
after(() => fs.rmSync(tmp, { recursive: true, force: true }));

test("a cell written by XLSafe's fast writer is the only change", async () => {
  const f = path.join(tmp, "patched.xlsx");
  fs.copyFileSync(base, f);
  await writeEmptyCells(f, [{ sheet: "xl/worksheets/sheet1.xml", row: 2, col: 6, value: "new" }]);
  const d = await fastDiff(base, f);
  assert.deepEqual(d.changes, [{ sheet: "Data", cell: "F2", before: "", after: "new" }]);
});

test("a re-saved workbook shows only real changes, displayed like before", async () => {
  const f = path.join(tmp, "resaved.xlsx");
  await build(f, (wb) => {
    const ws = wb.getWorksheet("Data");
    ws.getCell("B1").value = new Date(Date.UTC(2026, 3, 2));
    ws.getCell("C1").value = 0.2;
    ws.getCell("D1").value = { formula: 'A1&"z"', result: "xz" };
    ws.getCell("C4").value = 40;
  });
  const d = await fastDiff(base, f);
  assert.deepEqual(
    d.changes.map((c) => `${c.cell} ${c.before} -> ${c.after}`),
    ["B1 2026-04-01 -> 2026-04-02", "C1 0.1 -> 0.2", 'D1 =A1&"y" -> =A1&"z"', "C4 4 -> 40"],
  );
  assert.equal(d.totalChanges, 4);
});

test("shared formulas are expanded per cell, and an added sheet lists its cells", async () => {
  const f = path.join(tmp, "added.xlsx");
  await build(f, (wb) => {
    const ws = wb.getWorksheet("Data");
    ws.getCell("E4").value = { formula: "C4*3", result: 12 }; // breaks out of the shared block
    wb.addWorksheet("New").getCell("B2").value = "hello";
  });
  const d = await fastDiff(base, f);
  assert.deepEqual(d.sheetsAdded, ["New"]);
  assert.deepEqual(
    d.changes.map((c) => `${c.sheet}!${c.cell} ${c.before} -> ${c.after}`),
    ["Data!E4 =C4*2 -> =C4*3", "New!B2  -> hello"],
  );
});

test("identical files report no changes", async () => {
  const f = path.join(tmp, "same.xlsx");
  fs.copyFileSync(base, f);
  const d = await diffWorkbooks(base, f);
  assert.equal(d.totalChanges, 0);
  assert.match(d.note, /No value or formula changes/);
});
