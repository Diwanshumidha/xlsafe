// check_column, write_column, lookup_column, summarize and compare_sheets, end to end through
// the real engine and HTTP server.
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
const { Engine } = require("../dist/core/engine.js");
const { DEFAULT_SETTINGS, newSecret } = require("../dist/core/config.js");
const { excelServerBinary } = require("../dist/core/binaries.js");

describe("sheet tools end to end", () => {
  const tmp = fs.mkdtempSync(path.join(os.tmpdir(), "xlsafe-sheet-"));
  const shared = path.join(tmp, "Shared");
  const file = path.join(shared, "assets.xlsx");
  const other = path.join(shared, "last-year.xlsx");
  const F = "Shared/assets.xlsx";
  let engine, client;
  const call = async (name, args = {}) => {
    const r = await client.callTool({ name, arguments: args });
    const t = r.content.map((c) => c.text ?? "").join("\n");
    return { isError: !!r.isError, text: t, json: () => JSON.parse(t) };
  };
  const readBack = async () => {
    const [wc] = engine.listChanges();
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.readFile(engine.workPath(wc.id));
    return wb;
  };

  before(async () => {
    fs.mkdirSync(shared, { recursive: true });
    const wb = new ExcelJS.Workbook();
    // Register: header row 1. A code, B name, C location, D cost, E date, F tag (to fill), G formula.
    const reg = wb.addWorksheet("Register");
    reg.getRow(1).values = ["Code", "Name", "Location", "Cost", "Bought", "Tag", "Double"];
    const rows = [
      ["AST-00001", "Chair", "Delhi", 100],
      ["AST-00002", "Chair", "delhi ", 150],
      ["AST-00002", "Table", "Noida", 400], // duplicate code
      ["ast 3", "Laptop", "Noida", "1,200"], // odd shape; cost stored as text
      ["NA", "Fan", "Delhi", 50], // placeholder
      [null, "Lamp", "Noida", 20], // blank code
      ["AST-00007", "Desk", "Gurgaon", 300],
    ];
    rows.forEach((r, i) => {
      const n = 2 + i;
      reg.getRow(n).values = r;
      reg.getCell(`E${n}`).value = new Date(Date.UTC(2025, 0, 1 + i));
      reg.getCell(`E${n}`).numFmt = "dd-mm-yyyy";
      reg.getCell(`G${n}`).value = { formula: `D${n}*2`, result: 0 };
    });
    reg.getCell("F3").value = "T-OLD";

    // Tags: key (code) -> tag, one code listed twice with different tags.
    const tags = wb.addWorksheet("Tags");
    tags.getRow(1).values = ["Code", "Tag"];
    [
      ["ast-00001", "T-1"],
      ["AST-00002", "T-2"],
      ["AST-00007", "T-7"],
      ["AST-00007", "T-7b"],
      ["AST-00099", "T-99"],
    ].forEach((r, i) => (tags.getRow(2 + i).values = r));
    await wb.xlsx.writeFile(file);

    // Last year's register, for compare_sheets across files.
    const ly = new ExcelJS.Workbook();
    const s = ly.addWorksheet("Register");
    s.getRow(1).values = ["Code", "Name", "Location", "Cost"];
    [
      ["AST-00001", "Chair", "Delhi", 100],
      ["AST-00002", "Chair", "Delhi", 140],
      ["AST-00007", "Desk", "Gurgaon", 300.0000001],
      ["AST-00050", "Sofa", "Delhi", 900],
    ].forEach((r, i) => (s.getRow(2 + i).values = r));
    await ly.xlsx.writeFile(other);

    engine = new Engine({
      dataDir: path.join(tmp, "data"),
      excelServerPath: excelServerBinary(path.join(path.dirname(fileURLToPath(import.meta.url)), "..")),
      cloudflaredPath: "cloudflared",
      version: "test",
      approver: async () => "file",
    });
    const st = await engine.startSharing({ ...DEFAULT_SETTINGS, folders: [shared], tunnelMode: "none", port: 47902 }, newSecret(), "");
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
    for (const n of ["check_column", "write_column", "lookup_column", "summarize", "compare_sheets"]) assert.ok(names.includes(n), n);
  });

  test("check_column finds duplicates, blanks, placeholders, odd shapes and pattern misses", async () => {
    const r = (await call("check_column", { file: F, sheetName: "Register", column: "A", firstRow: 2, pattern: "^AST-\\d{5}$" })).json();
    assert.equal(r.rows, "2-8");
    assert.equal(r.filled, 6);
    assert.deepEqual(r.blank.rows, [7]);
    assert.match(r.duplicates.top[0], /^AST-00002 \(x2\) rows 3, 4/);
    assert.deepEqual(r.placeholders.rows, [6]);
    assert.deepEqual(r.notMatchingPattern.rows, [5, 6]);
    assert.equal(r.shapes[0], "AAA-99999 x4 (e.g. row 2)");
    const cost = (await call("check_column", { file: F, sheetName: "Register", column: "D", firstRow: 2 })).json();
    assert.deepEqual(cost.numbersStoredAsText.rows, [5]);
    assert.equal(cost.numbers, 6);
    assert.equal(cost.text, 1);
    const loc = (await call("check_column", { file: F, sheetName: "Register", column: "C", firstRow: 2 })).json();
    assert.deepEqual(loc.extraSpaces.rows, [3]);
    assert.equal(loc.sameExceptCaseOrSpacing.groups, 1);
    const dates = (await call("check_column", { file: F, sheetName: "Register", column: "E", firstRow: 2 })).json();
    assert.equal(dates.dates, 7);
  });

  test("summarize groups, filters, sums and merges spellings", async () => {
    const r = await call("summarize", {
      file: F,
      sheetName: "Register",
      firstRow: 2,
      groupBy: ["C"],
      values: [
        { column: "D", op: "sum" },
        { column: "B", op: "distinct" },
      ],
      normalizeGroups: true,
      sortBy: "sum:D",
    });
    assert.equal(r.isError, false, r.text);
    const lines = r.text.split("\n");
    assert.equal(lines[2], "C\trows\tsum:D\tdistinct:B");
    assert.equal(lines[3], "Noida\t3\t420\t3");
    assert.equal(lines[4], "Delhi\t3\t300\t2", "ties sort by group");
    assert.equal(lines[5], "Gurgaon\t1\t300\t1");
    assert.match(r.text, /sum:D: 1 non-numeric cells skipped/);
    assert.match(r.text, /Delhi \/ delhi/);
    const f = await call("summarize", {
      file: F,
      sheetName: "Register",
      firstRow: 2,
      values: [{ column: "D", op: "max" }],
      filters: [
        { column: "D", op: "gte", value: 100 },
        { column: "B", op: "equals", value: "chair" },
      ],
    });
    assert.match(f.text, /2 after filters/);
    assert.match(f.text, /^rows\tmax:D\n2\t150$/m);
  });

  test("compare_sheets reconciles two files by key", async () => {
    const args = {
      file: F,
      otherFile: "Shared/last-year.xlsx",
      left: { sheetName: "Register", keyColumns: ["A"], firstRow: 2 },
      right: { sheetName: "Register", keyColumns: ["A"], firstRow: 2 },
      columns: [
        { left: "D", right: "D" },
        { left: "C", right: "C" },
      ],
      tolerance: 0.001,
      ignoreCase: true,
    };
    const r = (await call("compare_sheets", args)).json();
    assert.equal(r.matched, 3);
    assert.equal(r.identical, 2, JSON.stringify(r.examples.different));
    assert.deepEqual(r.examples.different[0].differences, ["D/D: 150 vs 140"]);
    assert.deepEqual(r.examples.onlyRight, [{ row: 5, key: "AST-00050" }]);
    assert.equal(r.onlyLeft, 2, "the second AST-00002 and 'ast 3'; 'NA' is no key");
    assert.equal(r.keysUsedMoreThanOnce, 1);
    const d = (await call("compare_sheets", { ...args, show: "duplicates" })).json();
    assert.deepEqual(d.items, [{ key: "AST-00002", leftRows: [3, 4], rightRows: [3] }]);
  });

  test("lookup_column previews, then fills only empty cells and never ambiguous keys", async () => {
    const args = {
      file: F,
      target: { sheetName: "Register", keyColumns: ["A"], writeColumn: "F", firstRow: 2 },
      source: { sheetName: "Tags", keyColumns: ["A"], valueColumn: "B", firstRow: 2 },
    };
    const p = (await call("lookup_column", args)).json();
    assert.equal(p.wouldFill, 2, JSON.stringify(p)); // rows 2 (case-insensitive key) and 4; row 3 already has T-OLD
    assert.equal(p.alreadyDifferent, 1);
    assert.match(p.differentExamples[0], /row 3: has T-OLD, source row 3 says T-2/);
    assert.equal(p.sourceKeyWithDifferentValues, 1);
    assert.equal(p.noMatch, 1, "'ast 3' only: 'NA' is no key");
    assert.equal(engine.listChanges().length, 0, "preview writes nothing");

    const w = await call("lookup_column", { ...args, write: true });
    assert.equal(w.isError, false, w.text);
    assert.equal(w.json().written, 2);
    const reg = (await readBack()).getWorksheet("Register");
    assert.deepEqual(
      [2, 3, 4, 5, 8].map((r) => reg.getCell(`F${r}`).value),
      ["T-1", "T-OLD", "T-2", null, null],
    );
  });

  test("write_column writes numbers and text, skips filled and formula cells, refuses formulas", async () => {
    const r = await call("write_column", { file: F, sheetName: "Register", column: "H", startRow: 2, values: [1.5, "02930", null, 7] });
    assert.equal(r.isError, false, r.text);
    assert.equal(r.json().written, 3);
    const s = await call("write_column", { file: F, sheetName: "Register", column: "G", rows: [[2, "x"]] });
    assert.equal(s.isError, true);
    assert.match(s.text, /G2 \(has a formula\)/);
    const mixed = (
      await call("write_column", {
        file: F,
        sheetName: "Register",
        column: "F",
        rows: [
          [2, "no"],
          [6, "T-6"],
        ],
      })
    ).json();
    assert.equal(mixed.written, 1);
    assert.deepEqual(mixed.skippedCells, ["F2 (not empty)"]);
    const aon = await call("write_column", {
      file: F,
      sheetName: "Register",
      column: "F",
      rows: [
        [3, "no"],
        [7, "T-7"],
      ],
      allOrNothing: true,
    });
    assert.equal(aon.isError, true);
    assert.match(aon.text, /Nothing written \(allOrNothing\)/);
    const far = await call("write_column", { file: F, sheetName: "Register", column: "AZ", startRow: 2, values: ["x"] });
    assert.equal(far.isError, true);
    assert.match(far.text, /Column AZ is 44 columns past the last used column of 'Register' \(H\)/);
    const fx = await call("write_column", { file: F, sheetName: "Register", column: "I", startRow: 2, values: ["=1+1"] });
    assert.match(fx.text, /looks like a formula/);

    const reg = (await readBack()).getWorksheet("Register");
    assert.deepEqual(
      [2, 3, 4, 5].map((r) => reg.getCell(`H${r}`).value),
      [1.5, "02930", null, 7],
    );
    assert.equal(reg.getCell("F6").value, "T-6");
    assert.equal(reg.getCell("F7").value, null);
    // The upstream engine sees the new values too.
    const read = await call("read_sheet", { file: F, sheetName: "Register", range: "H2:H3" });
    assert.ok(read.text.includes("02930"), read.text);
  });
});
