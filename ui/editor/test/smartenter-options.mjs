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
} finally {
  await rm(scratch, { recursive: true, force: true });
}
