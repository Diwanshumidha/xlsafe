import { test } from "node:test";
import assert from "node:assert/strict";
import { createRequire } from "node:module";
const require = createRequire(import.meta.url);
const { shiftFormula, buildFill } = require("../dist/core/fill.js");

test("shiftFormula behaves like Excel's fill handle", () => {
  assert.equal(shiftFormula("=F2*G2*(1-H2)", 3, 0), "=F5*G5*(1-H5)");
  assert.equal(shiftFormula("=F2/$F$8", 1, 0), "=F3/$F$8");
  assert.equal(shiftFormula("=A$1+$A1", 2, 2), "=C$1+$A3");
  assert.equal(shiftFormula("=SUM(B2:D2)", 1, 0), "=SUM(B3:D3)");
  assert.equal(shiftFormula("=VLOOKUP(A2,Rates!$A$2:$B$6,2,FALSE)", 1, 0), "=VLOOKUP(A3,Rates!$A$2:$B$6,2,FALSE)");
  assert.equal(shiftFormula(`=IF(A2>0,"A1 ok","B2")`, 1, 0), `=IF(A3>0,"A1 ok","B2")`, "text in quotes untouched");
  assert.equal(shiftFormula("='Q3 Data'!A2+LOG10(B2)", 1, 0), "='Q3 Data'!A3+LOG10(B3)", "functions with digits untouched");
  assert.throws(() => shiftFormula("=A1", -1, 0), /off the sheet/);
});

test("buildFill makes one formula per cell and enforces limits", () => {
  const { values, cells } = buildFill("=B2*C2", "D2:E4");
  assert.equal(cells, 6);
  assert.deepEqual(values, [["=B2*C2", "=C2*D2"], ["=B3*C3", "=C3*D3"], ["=B4*C4", "=C4*D4"]]);
  assert.throws(() => buildFill("B2*C2", "D2:D3"), /must start with '='/);
  assert.throws(() => buildFill("=A1", "A1:Z10000"), /at most/);
});
