// Data tools: the XML cell writer, the matcher, and find_columns / read_columns / match_rows /
// review_matches / assign_ids end to end through the real engine and HTTP server.
import { test, before, after, describe } from "node:test";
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
const { patchSheetXml, writeEmptyCells } = require("../dist/core/xlpatch.js");
const { similarity, matchRecords } = require("../dist/core/match.js");
const { Engine } = require("../dist/core/engine.js");
const { DEFAULT_SETTINGS, newSecret } = require("../dist/core/config.js");
const { excelServerBinary } = require("../dist/core/binaries.js");

const rowsOf = (o) => new Map(Object.entries(o).map(([r, cols]) => [Number(r), new Map(Object.entries(cols).map(([c, v]) => [Number(c), v]))]));
const SHEET = (data, dim = "A1:C3") =>
  `<?xml version="1.0"?><worksheet xmlns="x"><dimension ref="${dim}"/><cols><col min="4" max="4" width="9" style="7" customWidth="1"/></cols><sheetData>${data}</sheetData><pageMargins/></worksheet>`;

describe("patchSheetXml", () => {
  test("fills a missing cell in column order and keeps the rest byte for byte", () => {
    const xml = SHEET('<row r="1" spans="1:3"><c r="A1" s="2"><v>1</v></c><c r="C1"><f>A1*2</f><v>2</v></c></row><row r="3"><c r="A3"><v>9</v></c></row>');
    const out = patchSheetXml(xml, rowsOf({ 1: { 2: "AST-00001" } }));
    assert.equal(out.written, 1);
    assert.match(
      out.xml,
      /<row r="1"><c r="A1" s="2"><v>1<\/v><\/c><c r="B1" t="inlineStr"><is><t>AST-00001<\/t><\/is><\/c><c r="C1"><f>A1\*2<\/f><v>2<\/v><\/c><\/row>/,
    );
    assert.ok(out.xml.includes('<row r="3"><c r="A3"><v>9</v></c></row>'));
    assert.ok(out.xml.endsWith("</sheetData><pageMargins/></worksheet>"));
  });

  test("never touches formulas or values; keeps the style of an empty styled cell", () => {
    const xml = SHEET('<row r="2"><c r="A2"><f>1+1</f></c><c r="B2" t="s"><v>0</v></c><c r="C2" s="5"/></row>');
    const out = patchSheetXml(xml, rowsOf({ 2: { 1: "x", 2: "y", 3: "z" } }));
    assert.equal(out.written, 1);
    assert.deepEqual(
      out.skipped.map((s) => s.cell + " " + s.reason),
      ["A2 has a formula", "B2 not empty"],
    );
    assert.ok(out.xml.includes('<c r="C2" s="5" t="inlineStr"><is><t>z</t></is></c>'));
  });

  test("creates rows in order, uses column styles, escapes text and grows the dimension", () => {
    const xml = SHEET('<row r="2"><c r="A2"><v>1</v></c></row><row r="5" ht="20" customHeight="1"/>');
    const out = patchSheetXml(xml, rowsOf({ 1: { 4: "a<b & c" }, 3: { 1: 7 }, 5: { 2: "q" }, 9: { 1: " pad" } }));
    assert.equal(out.written, 4);
    const sd = out.xml.slice(out.xml.indexOf("<sheetData>"), out.xml.indexOf("</sheetData>"));
    assert.equal(
      sd,
      '<sheetData><row r="1"><c r="D1" s="7" t="inlineStr"><is><t>a&lt;b &amp; c</t></is></c></row>' +
        '<row r="2"><c r="A2"><v>1</v></c></row><row r="3"><c r="A3"><v>7</v></c></row>' +
        '<row r="5" ht="20" customHeight="1"><c r="B5" t="inlineStr"><is><t>q</t></is></c></row>' +
        '<row r="9"><c r="A9" t="inlineStr"><is><t xml:space="preserve"> pad</t></is></c></row>',
    );
    assert.ok(out.xml.includes('<dimension ref="A1:D9"/>'));
  });

  test("treats cells that show as blank as empty, like the reader does", () => {
    const xml = SHEET('<row r="1"><c r="A1" t="s"><v>3</v></c><c r="B1" t="s"><v>4</v></c><c r="C1" t="inlineStr"><is><t> </t></is></c></row>');
    const out = patchSheetXml(xml, rowsOf({ 1: { 1: "a", 2: "b", 3: "c" } }), new Set([3]));
    assert.equal(out.written, 2);
    assert.deepEqual(out.skipped, [{ cell: "B1", reason: "not empty" }]);
    assert.ok(out.xml.includes('<c r="A1" t="inlineStr"><is><t>a</t></is></c>'));
  });

  test("works on an empty sheet", () => {
    const out = patchSheetXml('<worksheet><dimension ref="A1"/><sheetData/></worksheet>', rowsOf({ 4: { 2: "x" } }));
    assert.ok(out.xml.includes('<sheetData><row r="4"><c r="B4" t="inlineStr"><is><t>x</t></is></c></row></sheetData>'));
    assert.ok(out.xml.includes('<dimension ref="A1:B4"/>'));
  });
});

describe("matching", () => {
  test("similarity", () => {
    assert.equal(similarity("Fire Ex.", "fire  ex"), 1);
    assert.equal(similarity("Chairs", "chair"), 1);
    assert.ok(similarity("Oil Stainer", 'SS Oil Stainer Wire Handle Small 8"') > 0.6);
    assert.ok(similarity("Deep Freezer", "Deep Fryer") < 0.85);
    assert.equal(similarity("NA", "NA"), 0, "placeholders never match");
  });

  test("one-to-one, same group only, identical items pair up in sheet order", () => {
    const L = [
      { row: 10, group: "a", keys: [["Chair"]] },
      { row: 11, group: "a", keys: [["Chair"]] },
      { row: 12, group: "b", keys: [["Chair"]] },
      { row: 13, group: "a", keys: [["Table"]] },
    ];
    const R = [
      { row: 5, group: "a", keys: [["chair"]] },
      { row: 6, group: "a", keys: [["chairs"]] },
      { row: 7, group: "a", keys: [["chair"]] },
    ];
    const out = matchRecords(L, R, [{ weight: 1 }], "fuzzy", 0.6);
    assert.deepEqual(
      out.pairs.map((p) => [p.left, p.right]),
      [
        [10, 5],
        [11, 6],
      ],
    );
    assert.deepEqual(out.unmatchedLeft, [12, 13]);
    assert.deepEqual(out.unmatchedRight, [7]);
  });
});

describe("data tools end to end", () => {
  const tmp = fs.mkdtempSync(path.join(os.tmpdir(), "xlsafe-data-"));
  const shared = path.join(tmp, "Shared");
  const file = path.join(shared, "far.xlsx");
  const F = "Shared/far.xlsx";
  let engine, client;
  const call = async (name, args = {}) => {
    const r = await client.callTool({ name, arguments: args });
    const t = r.content.map((c) => c.text ?? "").join("\n");
    return { isError: !!r.isError, text: t, json: () => JSON.parse(t) };
  };

  before(async () => {
    fs.mkdirSync(shared, { recursive: true });
    const wb = new ExcelJS.Workbook();
    // Register: title rows, header on row 3, two columns sharing the header "PV Unique ID".
    const reg = wb.addWorksheet("Asset Register");
    reg.getCell("A1").value = "Register";
    reg.getRow(3).values = ["Sr", "Asset Name", "Asset Description", "Location", "Cost", "Cost x2", "PV Unique ID", "PV Unique ID"];
    const items = [
      ["Chair", "Visitor chair", "Delhi"],
      ["Chair", "Visitor chair", "Delhi"],
      ["Deep Freezer", "Deep freezer 500L", "Delhi"],
      ["SS Oil Stainer Wire Handle", "Oil strainer", "Delhi"],
      ["Chair", "Visitor chair", "Noida"],
      ["Laptop", "Dell laptop i5", "Noida"],
      ["Table", "SS table", "Noida"],
    ];
    items.forEach((it, i) => {
      const r = 4 + i;
      reg.getRow(r).values = [i + 1, it[0], it[1], it[2], 1000 + i];
      reg.getCell(`F${r}`).value = { formula: `E${r}*2`, result: (1000 + i) * 2 };
    });
    reg.getCell("H10").value = "AST-00005"; // Table already done
    reg.getCell("G5").value = "old"; // the other "PV Unique ID" column has junk
    reg.getCell("E4").numFmt = "#,##0.00";

    const pv = wb.addWorksheet("Verification");
    pv.getRow(4).values = ["Sr. No.", "Unique ID", "Quantity", "Asset Name", "Outlet Name", "Outlet Region", "Asset Description"];
    const seen = [
      ["Chair", "Delhi", "Visitor Chair"],
      ["Chairs", "Delhi", "Visitor chair"],
      ["Oil Stainer", "Delhi", "Oil strainer"],
      ["Laptop", "Noida", "Dell laptop"],
      ["Table", "Noida", "SS Table"], // already has AST-00005
      ["Chair", "Gurgaon", "Visitor chair"], // no such location in the register
      ["Freezer", "Delhi", "Deep Freezer"],
    ];
    seen.forEach((s, i) => (pv.getRow(5 + i).values = [i + 1, null, 1, s[0], s[1], "North", s[2]]));
    pv.getCell("B9").value = "AST-00005";
    pv.getCell("B11").value = "AST-02931"; // an already-used number inside the new range
    pv.getCell("B7").value = ""; // shows as blank (an empty shared string): still counts as empty
    await wb.xlsx.writeFile(file);

    engine = new Engine({
      dataDir: path.join(tmp, "data"),
      excelServerPath: excelServerBinary(path.join(path.dirname(fileURLToPath(import.meta.url)), "..")),
      cloudflaredPath: "cloudflared",
      version: "test",
      approver: async () => "file",
    });
    const st = await engine.startSharing({ ...DEFAULT_SETTINGS, folders: [shared], tunnelMode: "none", port: 47901 }, newSecret(), "");
    assert.equal(st.status, "running", st.error);
    client = new Client({ name: "fake-ai", version: "1" });
    await client.connect(new StreamableHTTPClientTransport(new URL(st.connectorUrl)));
  });

  after(async () => {
    await client?.close();
    await engine?.shutdown();
    fs.rmSync(tmp, { recursive: true, force: true });
  });

  test("the tools are offered", async () => {
    const names = (await client.listTools()).tools.map((t) => t.name);
    for (const n of ["find_columns", "read_columns", "match_rows", "review_matches", "assign_ids"]) assert.ok(names.includes(n), n);
  });

  test("find_columns detects the header row, looks up headers and warns about a shared header", async () => {
    const r = (await call("find_columns", { file: F, sheetName: "asset register", headers: ["pv unique id", "Location", "Asset Nme"] })).json();
    assert.equal(r.headerRow, 3);
    assert.equal(r.lastDataRow, 10);
    assert.deepEqual(r.lookups[0].columns, ["G 'PV Unique ID'", "H 'PV Unique ID'"]);
    assert.ok(r.lookups[2].suggestions[0].startsWith("B 'Asset Name'"));
    assert.match(r.warning[0], /columns G, H/);
    const d = (await call("find_columns", { file: F, sheetName: "Verification", headers: ["Unique ID", "Quantity"] })).json();
    const byCol = Object.fromEntries(d.columns.map((c) => [c.column, c]));
    assert.equal(byCol.B.filled, 2);
    assert.equal(byCol.C.header, "Quantity");
    const all = (await call("find_columns", { file: F, sheetName: "Asset Register" })).json();
    assert.equal(all.columns.find((c) => c.column === "F").formulas, 7);
    assert.equal(all.columns.find((c) => c.column === "B").topRepeats[0], "Chair (x3)");
  });

  test("read_columns pages and filters", async () => {
    const r = await call("read_columns", { file: F, sheetName: "Asset Register", columns: ["B", "D", "F"], headerRow: 3, fromRow: 4, limit: 2 });
    const lines = r.text.split("\n");
    assert.equal(lines[0], "row\tB\tD\tF");
    assert.equal(lines[1], "(header 3)\tAsset Name\tLocation\tCost x2");
    assert.equal(lines[2], "4\tChair\tDelhi\t2000");
    assert.match(r.text, /fromRow=6/);
    const empty = await call("read_columns", { file: F, sheetName: "Verification", columns: ["D", "E"], fromRow: 5, onlyEmpty: "B" });
    assert.equal(empty.text.split("\n").filter((l) => /^\d/.test(l)).length, 5);
    assert.ok((await call("read_columns", { file: F, sheetName: "Nope", columns: ["A"] })).text.includes("Sheets: 'Asset Register'"));
  });

  let matchId;
  test("match_rows matches within location, one-to-one, without writing", async () => {
    const before = fs.readFileSync(file);
    const r = await call("match_rows", {
      file: F,
      left: { sheetName: "Asset Register", firstRow: 4, groupColumn: "D", skipIfFilled: ["H"] },
      right: { sheetName: "Verification", firstRow: 5, groupColumn: "E", skipIfFilled: ["B"] },
      keys: [
        { left: ["B"], right: ["D"] },
        { left: ["C"], right: ["G"], weight: 0.5 },
      ],
    });
    assert.equal(r.isError, false, r.text);
    const m = r.json();
    matchId = m.matchId;
    assert.equal(m.left.skippedAlreadyFilled, 1);
    assert.equal(m.right.skippedAlreadyFilled, 2);
    assert.deepEqual(m.groupsOnlyOnRight, ["Gurgaon (1 rows)"]);
    assert.equal(m.confidentPairs, 3); // two Delhi chairs, Noida laptop
    assert.ok(m.borderlinePairs >= 1); // oil stainer and/or freezer
    assert.deepEqual(fs.readFileSync(file), before);
    assert.equal(engine.listChanges().length, 0, "matching never makes a working copy");

    const conf = (await call("review_matches", { matchId, show: "confident" })).json();
    assert.deepEqual(conf.items.map((p) => [p.left, p.right]).sort(), [
      [4, 5],
      [5, 6],
      [9, 8],
    ]);
    const bl = (await call("review_matches", { matchId, show: "borderline", group: "delhi" })).json();
    assert.ok(
      bl.items.some((p) => p.left === 7 && p.right === 7),
      JSON.stringify(bl),
    );
    assert.ok(bl.items[0].leftValues.includes("B: "), "shows values");
  });

  test("assign_ids refuses clashing pairs", async () => {
    const r = await call("assign_ids", { matchId, leftColumn: "H", rightColumn: "B", prefix: "AST-", startNumber: 2930, accept: [[4, 7]] });
    assert.equal(r.isError, true);
    assert.match(r.text, /left row 4 is paired with right rows/);
  });

  test("assign_ids writes unique IDs to both sheets of a working copy only", async () => {
    const original = fs.readFileSync(file);
    const r = await call("assign_ids", {
      matchId,
      leftColumn: "H",
      rightColumn: "B",
      prefix: "AST-",
      startNumber: 2930,
      accept: [[7, 7]],
      reject: [[9, 8]],
    });
    assert.equal(r.isError, false, r.text);
    const out = r.json();
    assert.equal(out.written, 3);
    assert.equal(out.firstId, "AST-02930");
    assert.equal(out.lastId, "AST-02933", "AST-02931 is already used and skipped");
    assert.equal(out.numbersSkippedBecauseAlreadyUsed, 1);
    assert.deepEqual(fs.readFileSync(file), original, "original untouched");

    const [wc] = engine.listChanges();
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.readFile(engine.workPath(wc.id));
    const reg = wb.getWorksheet("Asset Register"),
      pv = wb.getWorksheet("Verification");
    assert.deepEqual(
      [4, 5, 6, 7, 8, 9, 10].map((r) => reg.getCell(`H${r}`).value),
      ["AST-02930", "AST-02932", null, "AST-02933", null, null, "AST-00005"],
    );
    assert.deepEqual(
      [5, 6, 7, 8, 9, 10, 11].map((r) => pv.getCell(`B${r}`).value),
      ["AST-02930", "AST-02932", "AST-02933", null, "AST-00005", null, "AST-02931"],
    );
    assert.deepEqual(reg.getCell("F6").value, { formula: "E6*2", result: 2004 }, "formulas intact");
    assert.equal(reg.getCell("E4").numFmt, "#,##0.00", "styles intact");
    assert.equal(reg.getCell("G5").value, "old");

    // The upstream engine can read the patched copy, and the review screen lists exactly the new cells.
    const read = await call("read_sheet", { file: F, sheetName: "Asset Register", range: "H4:H5" });
    assert.ok(read.text.includes("AST-02930") && read.text.includes("AST-02932"), read.text);
    const d = await engine.diff(wc.id);
    assert.equal(d.totalChanges, 6, JSON.stringify(d.changes));
    assert.ok(d.changes.every((c) => c.before === "" && /^AST-029\d\d$/.test(c.after)));

    // The match result is used up; the next one sees the new IDs.
    assert.equal((await call("assign_ids", { matchId, leftColumn: "H", rightColumn: "B", prefix: "AST-", startNumber: 2930 })).isError, true);
  });

  test("writeEmptyCells with allOrNothing saves nothing when one cell is refused", async () => {
    const [wc] = engine.listChanges();
    const p = engine.workPath(wc.id);
    const before = fs.readFileSync(p);
    const sheet = "xl/worksheets/sheet1.xml";
    const res = await writeEmptyCells(
      p,
      [
        { sheet, row: 6, col: 8, value: "x" },
        { sheet, row: 4, col: 8, value: "y" },
      ],
      { allOrNothing: true },
    );
    assert.equal(res.saved, false);
    assert.deepEqual(res.skipped, [{ cell: "H4", reason: "not empty", sheet }]);
    assert.deepEqual(fs.readFileSync(p), before);
  });

  test("the engine's cached workbook is reloaded after XLSafe's fast writer changes the file", async () => {
    const [wc] = engine.listChanges();
    const first = await call("read_sheet", { file: F, sheetName: "Asset Register", range: "H6:H6" });
    assert.ok(!first.text.includes("fresh"), first.text);
    await new Promise((r) => setTimeout(r, 20));
    const res = await writeEmptyCells(engine.workPath(wc.id), [{ sheet: "xl/worksheets/sheet1.xml", row: 6, col: 8, value: "fresh" }]);
    assert.equal(res.saved, true);
    const again = await call("read_sheet", { file: F, sheetName: "Asset Register", range: "H6:H6" });
    assert.ok(again.text.includes("fresh"), again.text);
  });

  test("assign_ids refuses a stale match after the file changed", async () => {
    const m = (
      await call("match_rows", {
        file: F,
        left: { sheetName: "Asset Register", firstRow: 4, groupColumn: "D", skipIfFilled: ["H"] },
        right: { sheetName: "Verification", firstRow: 5, groupColumn: "E", skipIfFilled: ["B"] },
        keys: [{ left: ["B"], right: ["D"] }],
        threshold: 0.5,
        minScore: 0.3,
      })
    ).json();
    await call("write_to_sheet", { file: F, sheetName: "Asset Register", newSheet: false, range: "J1", values: [["note"]] });
    const r = await call("assign_ids", { matchId: m.matchId, leftColumn: "H", rightColumn: "B", prefix: "AST-", startNumber: 2930 });
    assert.equal(r.isError, true);
    assert.match(r.text, /changed after match_rows/);
  });
});
