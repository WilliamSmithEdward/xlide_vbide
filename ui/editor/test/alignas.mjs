import assert from "node:assert/strict";
import { mkdtemp, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { pathToFileURL } from "node:url";
import { build } from "esbuild";

const scratch = await mkdtemp(join(tmpdir(), "xlide-alignas-"));
try {
  const out = join(scratch, "alignas.mjs");
  await build({
    entryPoints: ["src/alignas.ts"],
    outfile: out,
    bundle: true,
    format: "esm",
    platform: "node",
    logLevel: "silent",
  });
  const { alignAsKeywords, alignAsBlockAtLine } = await import(pathToFileURL(out).href);

  // 1. Standard consecutive declarations align to column 29 (1-based)
  const basic = [
    "Sub Demo()",
    "    Dim i As Long",
    "    Dim totalAmount As Double",
    "    Const MAX_ITEMS As Long = 100 ' cap",
    "End Sub",
  ].join("\n");
  const basicOut = alignAsKeywords(basic);
  const basicLines = basicOut.split("\n");
  assert.equal(basicLines[1].indexOf("As"), 28, "Dim i As Long aligns to col 29 (0-based 28)");
  assert.equal(basicLines[2].indexOf("As"), 28, "Dim totalAmount As Double aligns to col 29");
  assert.equal(basicLines[3].indexOf("As"), 28, "Const MAX_ITEMS aligns to col 29");
  assert.ok(basicLines[3].endsWith("= 100 ' cap"), "initializer and comment preserved");
  assert.equal(alignAsKeywords(basicOut), basicOut, "idempotent");
  console.log("ok   consecutive declarations align to column 29 and stay idempotent");

  // 2. Long identifier shifts entire consecutive block right in 4-column increments (29 -> 33 -> 37)
  const wide = ["    Dim x As Long", "    Dim veryLongIdentifierNameHere As String"].join("\n");
  const wideOut = alignAsKeywords(wide).split("\n");
  // "    Dim veryLongIdentifierNameHere" has length 34 -> min col = 36 -> next step above 29 (+4*2) = 37 (0-based 36)
  assert.equal(wideOut[0].indexOf("As"), 36);
  assert.equal(wideOut[1].indexOf("As"), 36);
  console.log("ok   wide declarations shift block right in 4-column increments");

  // 3. Multi-line procedure parameter lists align to the first parameter's As column without touching return type
  const proc = [
    "Public Function Calc(ByVal amount As Double, _",
    "                     ByVal rate As Double, _",
    "                     Optional ByVal tax As Currency = 0) As Double",
    "End Function",
  ].join("\n");
  const procOut = alignAsKeywords(proc).split("\n");
  const col0 = procOut[0].indexOf("As");
  assert.equal(procOut[1].indexOf("As"), col0);
  assert.equal(procOut[2].indexOf("As"), col0);
  assert.ok(procOut[2].endsWith(") As Double"), "return type As Double untouched");
  assert.equal(
    alignAsKeywords(procOut.join("\n")),
    procOut.join("\n"),
    "multi-line proc idempotent",
  );
  console.log("ok   multi-line procedure parameters align to first parameter As column");

  // 4. Type ... End Type fields align and multi-declaration comma lines are left untouched
  const typeAndComma = [
    "Private Type Record",
    "    Id As Long",
    "    DisplayName As String",
    "End Type",
    "Dim a As Long, b As String",
  ].join("\n");
  const typeOut = alignAsKeywords(typeAndComma).split("\n");
  assert.equal(typeOut[1].indexOf("As"), 28);
  assert.equal(typeOut[2].indexOf("As"), 28);
  assert.equal(
    typeOut[4],
    "Dim a As Long, b As String",
    "comma-separated multi-declaration untouched",
  );
  console.log("ok   Type fields align and comma-separated multi-declarations are skipped");

  // 5. East Asian fullwidth identifiers align visually (2 columns per CJK char)
  const jp = ["    Dim a As Long", "    Dim 合計金額 As Double"].join("\n");
  const jpOut = alignAsKeywords(jp).split("\n");
  // "    Dim 合計金額" has 8 ASCII + 4 fullwidth (= 16 visual cols), so 28 - 16 = 12 spaces
  assert.equal(jpOut[1], "    Dim 合計金額            As Double");
  assert.equal(jpOut[0].indexOf("As"), 28);
  console.log("ok   East Asian fullwidth identifiers align by visual display column");

  // 6. Selection range only modifies lines inside [startLine..endLine]
  const ranged = alignAsKeywords(basic, { startLine: 2, endLine: 2 }).split("\n");
  assert.equal(ranged[1].indexOf("As"), 28);
  assert.equal(ranged[2], "    Dim totalAmount As Double", "line outside selection untouched");
  console.log("ok   selection range restricts alignment to selected lines");

  // 7. alignAsBlockAtLine returns only the minimal changed block for non-intrusive Enter commit
  const twoBlocks = [
    "Sub Demo()",
    "    Dim a As Long",
    "    Dim b As String",
    "",
    "    Dim c As Double",
    "End Sub",
  ].join("\n");
  const patch = alignAsBlockAtLine(twoBlocks, 3);
  assert.ok(patch);
  assert.equal(patch.startLine, 2);
  assert.equal(patch.endLine, 3);
  assert.ok(!patch.text.includes("Dim c"), "second declaration block untouched");
  console.log("ok   alignAsBlockAtLine scopes auto-alignment to the committed block only");
} finally {
  await rm(scratch, { recursive: true, force: true });
}
