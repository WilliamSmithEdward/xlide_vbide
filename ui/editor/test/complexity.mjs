import assert from "node:assert/strict";
import { importTsModule } from "./_bundle.mjs";

const { analyzeModuleComplexity, analyzeProjectComplexity, formatComplexityReport } =
  await importTsModule("src/complexity.ts");

const complexMod = [
  "Option Explicit",
  "Public Sub SimpleSub()",
  "    Debug.Print 1",
  "End Sub",
  "",
  "Public Function HeavyCalc(ByVal a As Long, ByVal b As Long, ByVal c As Long) As Long",
  "    On Error GoTo ErrHandler",
  "    Dim i As Long",
  "    For i = 1 To a",
  "        If i > 2 And b > 0 Then",
  "            Select Case c",
  "                Case 1",
  "                    If a > 10 Or b > 10 Then",
  "                        HeavyCalc = HeavyCalc + IIf(i > 5, 1, 0)",
  "                    End If",
  "                Case 2",
  "                    HeavyCalc = HeavyCalc + 2",
  "                Case Else",
  "                    HeavyCalc = HeavyCalc + 3",
  "            End Select",
  "        ElseIf b < 0 Then",
  "            HeavyCalc = HeavyCalc - 1",
  "        End If",
  "    Next i",
  "ErrHandler:",
  "End Function",
].join("\n");

const rows = analyzeModuleComplexity("CalcMod", complexMod, "Book1.xlsm");
assert.equal(rows.length, 2);
const simple = rows.find((r) => r.procedure === "SimpleSub");
const heavy = rows.find((r) => r.procedure === "HeavyCalc");
assert.ok(simple && heavy);
assert.equal(simple.complexity, 1);
assert.equal(simple.maxNesting, 0);
assert.equal(simple.rating, "ok");

assert.equal(heavy.params, 3);
assert.ok(heavy.complexity >= 10, `expected complexity >= 10, got ${heavy.complexity}`);
assert.equal(heavy.maxNesting, 4);
assert.ok(heavy.rating === "warn" || heavy.rating === "high");

const proj = analyzeProjectComplexity([{ module: "CalcMod", source: complexMod }]);
assert.equal(proj[0].procedure, "HeavyCalc");

const md = formatComplexityReport(proj, "markdown");
assert.ok(md.includes("| CalcMod | HeavyCalc |"));
const csv = formatComplexityReport(proj, "csv");
assert.ok(csv.includes("CalcMod,HeavyCalc,6,"));

console.log("complexity.mjs: all assertions passed");
