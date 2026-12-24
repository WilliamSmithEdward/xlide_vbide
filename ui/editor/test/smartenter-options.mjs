import assert from "node:assert/strict";
import { build } from "esbuild";
import { mkdtemp, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { fileURLToPath, pathToFileURL } from "node:url";
import path from "node:path";

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const scratch = await mkdtemp(path.join(tmpdir(), "xlide-smartenter-"));
const compiled = path.join(scratch, "smartenteroptions.mjs");
await build({
  entryPoints: [path.join(root, "src/smartenteroptions.ts")],
  outfile: compiled,
  bundle: true,
  format: "esm",
  platform: "node",
  logLevel: "silent",
});

try {
  const mod = await import(pathToFileURL(compiled).href);

  // 1. Omit loop variable name on Next
  assert.deepEqual(mod.applyNextVariableOption({ endKeyword: "Next i" }, false), {
    endKeyword: "Next i",
  });
  assert.deepEqual(mod.applyNextVariableOption({ endKeyword: "Next i" }, true), {
    endKeyword: "Next",
  });
  assert.deepEqual(mod.applyNextVariableOption({ endKeyword: "Next cell" }, true), {
    endKeyword: "Next",
  });
  assert.deepEqual(mod.applyNextVariableOption({ endKeyword: "End If" }, true), {
    endKeyword: "End If",
  });
  console.log(
    "ok   applyNextVariableOption strips loop variable only when enabled and on Next <var>",
  );

  // 2. Detect standalone On Error Resume Next
  assert.equal(mod.isOnErrorResumeNextLine("    On Error Resume Next"), true);
  assert.equal(mod.isOnErrorResumeNextLine("on   error   resume   next"), true);
  assert.equal(mod.isOnErrorResumeNextLine("On Error Resume Next : Foo"), false);
  assert.equal(mod.isOnErrorResumeNextLine("On Error GoTo Handler"), false);
  assert.equal(mod.isOnErrorResumeNextLine("On Error GoTo 0"), false);
  console.log("ok   isOnErrorResumeNextLine matches standalone On Error Resume Next lines");

  // 3. Detect existing On Error GoTo 0 ahead in the same procedure
  const withExisting = [
    "Sub Demo()",
    "    On Error Resume Next",
    "    ",
    "    x = 1 / 0",
    "    On Error GoTo 0",
    "End Sub",
  ];
  assert.equal(mod.isOnErrorGoto0Ahead(withExisting, 1), true);

  const withoutExisting = [
    "Sub Demo()",
    "    On Error Resume Next",
    "    ",
    "    x = 1 / 0",
    "End Sub",
    "Sub Other()",
    "    On Error GoTo 0",
    "End Sub",
  ];
  assert.equal(mod.isOnErrorGoto0Ahead(withoutExisting, 1), false);

  const followedByAnotherResumeNext = [
    "Sub Demo()",
    "    On Error Resume Next",
    "    ",
    "    On Error Resume Next",
    "    On Error GoTo 0",
    "End Sub",
  ];
  assert.equal(mod.isOnErrorGoto0Ahead(followedByAnotherResumeNext, 1), false);
  console.log(
    "ok   isOnErrorGoto0Ahead scopes search to current procedure and stops at next On Error Resume Next",
  );

  // 4. Insertion preserves indentation and places caret on the blank line above On Error GoTo 0
  const ins = mod.buildOnErrorGoto0Insertion("    On Error Resume Next", "\r\n");
  assert.deepEqual(ins, {
    replacementText: "    \r\n    On Error GoTo 0",
    bodyText: "    ",
    bodyLineOffset: 0,
  });
  console.log(
    "ok   buildOnErrorGoto0Insertion preserves indentation and inserts blank line + On Error GoTo 0",
  );

  // 5. Comfy Smart Enter padding lines keep body indentation (#524)
  const comfyRaw = {
    replacementText: "\r\n        \r\n\r\n    End If",
    bodyText: "        ",
    bodyLineOffset: 1,
  };
  const comfyIndented = mod.indentComfyPaddingLines(comfyRaw, "\r\n");
  assert.equal(comfyIndented.replacementText, "        \r\n        \r\n        \r\n    End If");
  assert.equal(comfyIndented.bodyLineOffset, 1);

  const compactRaw = {
    replacementText: "        \r\n    End If",
    bodyText: "        ",
    bodyLineOffset: 0,
  };
  assert.equal(mod.indentComfyPaddingLines(compactRaw, "\r\n"), compactRaw);
  console.log("ok   indentComfyPaddingLines indents empty padding lines in comfy blocks (#524)");

  // 6. VBA indentationRules keep consecutive Select Case / If / #If clauses aligned (#524)
  const vbaCompiled = path.join(scratch, "vba.mjs");
  await build({
    entryPoints: [path.join(root, "src/vba.ts")],
    outfile: vbaCompiled,
    bundle: true,
    format: "esm",
    platform: "node",
    tsconfig: path.join(root, "tsconfig.json"),
    logLevel: "silent",
    plugins: [
      {
        name: "stub-monaco",
        setup(b) {
          b.onResolve({ filter: /^monaco-editor/ }, () => ({
            path: "monaco-stub",
            namespace: "stub",
          }));
          b.onResolve({ filter: /^xlide-spec\/vbaSourceScan$/ }, () => ({
            path: "spec-stub",
            namespace: "stub",
          }));
          b.onLoad({ filter: /^monaco-stub$/, namespace: "stub" }, () => ({
            contents: "export const languages = { IndentAction: { Indent: 1 } };",
            loader: "js",
          }));
          b.onLoad({ filter: /^spec-stub$/, namespace: "stub" }, () => ({
            contents: 'export const VBA_IDENTIFIER_PATTERN = "[A-Za-z_][A-Za-z0-9_]*";',
            loader: "js",
          }));
        },
      },
    ],
  });
  const vbaMod = await import(pathToFileURL(vbaCompiled).href);
  const { increaseIndentPattern, decreaseIndentPattern } =
    vbaMod.vbaLanguageConfiguration.indentationRules;

  for (const line of [
    "    Select Case x",
    "    Case 1",
    "    Case 1, 2 ' comment",
    "    Case Else",
    "    If x > 0 Then",
    "    ElseIf x < 0 Then",
    "    Else",
    "    Else ' fallback",
    "    #If VBA7 Then",
    "    #ElseIf Win64 Then",
    "    #Else",
  ]) {
    assert.equal(
      increaseIndentPattern.test(line),
      true,
      `expected increaseIndentPattern to match: ${line}`,
    );
  }
  for (const line of [
    "    Case 1",
    "    Case Else",
    "    End Select",
    "    ElseIf x < 0 Then",
    "    Else",
    "    End If",
    "    EndIf",
    "    #ElseIf Win64 Then",
    "    #Else",
    "    #End If",
    "    #EndIf",
  ]) {
    assert.equal(
      decreaseIndentPattern.test(line),
      true,
      `expected decreaseIndentPattern to match: ${line}`,
    );
  }
  // Ensure single-line If and identifier-prefixed names do not falsely trigger.
  assert.equal(increaseIndentPattern.test("    If x > 0 Then y = 1"), false);
  assert.equal(decreaseIndentPattern.test("    EndIfCount = 1"), false);
  console.log(
    "ok   vbaLanguageConfiguration indentationRules keep consecutive Case/Else/ElseIf/#Else clauses aligned (#524)",
  );
} finally {
  await rm(scratch, { recursive: true, force: true });
}
