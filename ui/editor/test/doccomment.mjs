import assert from "node:assert/strict";
import { build } from "esbuild";
import { mkdtemp, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import path from "node:path";
import { fileURLToPath, pathToFileURL } from "node:url";

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const scratch = await mkdtemp(path.join(tmpdir(), "xlide-doccomment-"));
const compiled = path.join(scratch, "doccomment.mjs");
await build({
  entryPoints: [path.join(root, "src/doccomment.ts")],
  outfile: compiled,
  bundle: true,
  format: "esm",
  platform: "node",
  logLevel: "silent",
});

try {
  const { parseProcedureAtLine, hasDocCommentAbove, buildProcedureDocComment } = await import(
    pathToFileURL(compiled).href
  );

  const lines = [
    "Option Explicit",
    "",
    "Public Function CalculateTotal(ByVal amount As Double, _",
    "    Optional ByVal taxRate As Double = 0.1, ByRef note As String) As Currency ' trailing",
    "    CalculateTotal = amount * (1 + taxRate)",
    "End Function",
    "",
    "Private Sub ResetAll()",
    "End Sub",
  ];

  const proc = parseProcedureAtLine(lines, 5);
  assert.ok(proc);
  assert.equal(proc.headerStartLine, 3);
  assert.equal(proc.kind, "Function");
  assert.equal(proc.name, "CalculateTotal");
  assert.equal(proc.returnType, "Currency");
  assert.deepEqual(
    proc.params.map((p) => `${p.name}:${p.typeName}:${p.optional}`),
    ["amount:Double:false", "taxRate:Double:true", "note:String:false"],
  );
  assert.equal(hasDocCommentAbove(lines, proc.headerStartLine), false);

  const comment = buildProcedureDocComment(proc, "\n");
  assert.equal(
    comment,
    [
      "' Summary: CalculateTotal",
      "' @param amount (Double)",
      "' @param taxRate (Double, Optional)",
      "' @param note (String)",
      "' @returns (Currency)",
      "",
    ].join("\n"),
  );
  console.log(
    "ok   parseProcedureAtLine and buildProcedureDocComment handle continued Function headers",
  );

  // Sub with no params has no @returns
  const subProc = parseProcedureAtLine(lines, 8);
  assert.ok(subProc);
  assert.equal(subProc.returnType, null);
  assert.equal(buildProcedureDocComment(subProc, "\n"), "' Summary: ResetAll\n");
  console.log("ok   Sub header generates Summary without @returns");

  // Existing doc comment is detected
  const withDoc = ["' Summary: Already documented", "Public Sub Foo()", "End Sub"];
  assert.equal(hasDocCommentAbove(withDoc, 2), true);
  console.log("ok   hasDocCommentAbove detects existing doc comments");
} finally {
  await rm(scratch, { recursive: true, force: true });
}
