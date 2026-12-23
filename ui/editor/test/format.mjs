// Format Module and the editor's outdent, tested by calling them.
//
// Upstream's analyzer 10.7.1 fixed these in ITS formatter and grammar, and none of that reaches
// this page: Format Module is format.ts and the outdent rule is vba.ts's, and neither imports the
// analyzer. Measured on 2026-09-23 with upstream's own cases, ours still closed no block at a
// one-word EndIf, formatted and respelled the line a comment carries on to through ` _`, and
// capitalized a variable named step. The VBE takes EndIf as End If and the carried line as comment
// text, so each case here is the VBE's reading, and each failed on the code before the fix.

import assert from "node:assert/strict";
import { build } from "esbuild";
import { mkdtemp, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { fileURLToPath, pathToFileURL } from "node:url";
import path from "node:path";

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");

const scratch = await mkdtemp(path.join(tmpdir(), "xlide-format-"));
const compiled = path.join(scratch, "format.mjs");

// format.ts imports vba.ts, which builds its language configuration from monaco's enums at load.
// Neither the formatter nor the outdent pattern needs monaco itself, so it is a stub that answers
// every property with another stub. The spec's helpers resolve the way the page's build resolves
// them: the vendored copy.
await build({
  stdin: {
    contents: [
      `export { formatVba, formatVbaLines } from ${JSON.stringify(path.join(root, "src", "format.ts"))};`,
      `export { vbaLanguageConfiguration } from ${JSON.stringify(path.join(root, "src", "vba.ts"))};`,
    ].join("\n"),
    resolveDir: root,
    sourcefile: "format-entry.ts",
    loader: "ts",
  },
  outfile: compiled,
  bundle: true,
  format: "esm",
  platform: "node",
  logLevel: "silent",
  alias: { "xlide-spec": path.join(root, "vendor", "xlide-spec") },
  plugins: [
    {
      name: "stub-monaco",
      setup(on) {
        on.onResolve({ filter: /^monaco-editor\// }, (args) => ({
          path: args.path,
          namespace: "stub",
        }));
        on.onLoad({ filter: /.*/, namespace: "stub" }, () => ({
          loader: "js",
          contents: [
            "const handler = { get: (t, k) => k === Symbol.toPrimitive ? () => 0 : stub(), apply: () => stub(), construct: () => stub() };",
            "function stub() { return new Proxy(function () {}, handler); }",
            "export const languages = stub(); export const editor = stub(); export const Range = stub();",
            "export const KeyCode = stub(); export const KeyMod = stub(); export const Uri = stub();",
          ].join("\n"),
        }));
      },
    },
  ],
});

const { formatVba, formatVbaLines, vbaLanguageConfiguration } = await import(
  pathToFileURL(compiled).href
);

const checks = [];
function check(name, fn) {
  checks.push({ name, fn });
}

/** Formats lines and answers lines, so a failure shows the module rather than one long string. */
const format = (...lines) => formatVba(lines.join("\r\n")).split("\r\n");

check("a block If closed with the one-word EndIf is closed (#88)", () => {
  assert.deepEqual(
    format(
      "Sub T(ByVal n As Long)",
      "If n > 1 Then",
      "Debug.Print n",
      "EndIf",
      'Debug.Print "after"',
      "End Sub",
    ),
    [
      "Sub T(ByVal n As Long)",
      "    If n > 1 Then",
      "        Debug.Print n",
      "    EndIf",
      '    Debug.Print "after"',
      "End Sub",
    ],
  );
});

check("#EndIf sits at the margin with the other directives", () => {
  assert.deepEqual(format("Sub T()", "#If VBA7 Then", "x = 1", "#EndIf", "End Sub"), [
    "Sub T()",
    "#If VBA7 Then",
    "    x = 1",
    "#EndIf",
    "End Sub",
  ]);
});

check("the line a comment carries on to through ' _' is left exactly as written (#82)", () => {
  assert.deepEqual(format("Sub T()", "' note _", "  end sub", "Debug.Print 1", "End Sub"), [
    "Sub T()",
    "    ' note _",
    "  end sub",
    "    Debug.Print 1",
    "End Sub",
  ]);
});

check("a carried comment runs on while each line ends in ' _', and an empty line ends it", () => {
  assert.deepEqual(
    format(
      "Sub T()",
      "' first _",
      "second _",
      "third",
      "x = 1",
      "' note _",
      "",
      "y = 2",
      "End Sub",
    ),
    [
      "Sub T()",
      "    ' first _",
      "second _",
      "third",
      "    x = 1",
      "    ' note _",
      "",
      "    y = 2",
      "End Sub",
    ],
  );
});

check("Rem carries the same way, and no Rem comment's words are respelled", () => {
  assert.deepEqual(
    format("Sub T()", "Rem if this then that _", "end if", "x = 1: rem if not", "End Sub"),
    ["Sub T()", "    Rem if this then that _", "end if", "    x = 1: rem if not", "End Sub"],
  );
});

check("a comment on an #If line carries too", () => {
  assert.deepEqual(format("Sub T()", "#If VBA7 Then ' note _", "not code", "#End If", "End Sub"), [
    "Sub T()",
    "#If VBA7 Then ' note _",
    "not code",
    "#End If",
    "End Sub",
  ]);
});

check(
  "a word that is a keyword only in its own statement keeps its spelling elsewhere (#86)",
  () => {
    assert.deepEqual(
      format(
        "Option explicit",
        'Private Declare ptrsafe Function Beep Lib "kernel32" (ByVal f As Long) As Long',
        "Private ptrsafe As Long",
        "Sub T()",
        "Dim step As Long, error As String, explicit As Long",
        "For i = 1 To 10 step 2",
        "Next",
        "On error GoTo Fail",
        "step = 2",
        "Debug.Print error, explicit",
        "Fail:",
        "End Sub",
      ),
      [
        "Option Explicit",
        'Private Declare PtrSafe Function Beep Lib "kernel32" (ByVal f As Long) As Long',
        "Private ptrsafe As Long",
        "Sub T()",
        "    Dim step As Long, error As String, explicit As Long",
        "    For i = 1 To 10 Step 2",
        "    Next",
        "    On Error GoTo Fail",
        "    step = 2",
        "    Debug.Print error, explicit",
        "Fail:",
        "End Sub",
      ],
    );
  },
);

// Already right before the fix, pinned so the fix cannot take them away.
check("already right: an underscore with no space before it carries nothing", () => {
  assert.deepEqual(format("Sub T()", "' note_", "if x then", "y = 1", "end if", "End Sub"), [
    "Sub T()",
    "    ' note_",
    "    If x Then",
    "        y = 1",
    "    End If",
    "End Sub",
  ]);
});

check(
  "already right: spaces after a continuation's _ continue it (#83), If x Then: is one line (#84)",
  () => {
    assert.deepEqual(
      format(
        "Sub T()",
        "If 1 = 1 _   ",
        "Then Debug.Print 1",
        "If x Then: Debug.Print 2",
        "Debug.Print 3",
        "End Sub",
      ),
      [
        "Sub T()",
        "    If 1 = 1 _",
        "        Then Debug.Print 1",
        "    If x Then: Debug.Print 2",
        "    Debug.Print 3",
        "End Sub",
      ],
    );
  },
);

// The VBE does not count a no-break space as whitespace: at the start of a line it is part of a
// name. JavaScript's trim() does, so the line lost it, became the Error statement, and a second
// format respelled it. Found by test/properties.ts.
check("a no-break space is kept, and formatting twice changes nothing more", () => {
  const once = format("Sub T()", " error", "End Sub");
  assert.deepEqual(once, ["Sub T()", "     error", "End Sub"]);
  assert.deepEqual(format(...once), once);
});

check("a selection is formatted at the depth of the block it sits in", () => {
  const module = [
    "Sub T(ByVal n As Long)",
    "If n > 1 Then",
    "            Debug.Print n",
    "      n = n + 1",
    "End If",
    "End Sub",
  ].join("\r\n");
  // The two body lines alone: formatted by themselves they began at the margin.
  assert.deepEqual(formatVbaLines(module, 3, 4), ["        Debug.Print n", "        n = n + 1"]);
  // One line, the closer, and the whole module.
  assert.deepEqual(formatVbaLines(module, 5, 5), ["    End If"]);
  assert.deepEqual(formatVbaLines(module, 1, 6), formatVba(module).split("\r\n"));
});

check(
  "a selection that starts inside a continued statement keeps the continuation's indent",
  () => {
    const module = ["Sub T()", "Call Something(1, _", "2, _", "3)", "End Sub"].join("\n");
    assert.deepEqual(formatVbaLines(module, 3, 4), ["        2, _", "        3)"]);
  },
);

check("a selection past the module's lines is refused rather than guessed at", () => {
  assert.equal(formatVbaLines("Sub T()\r\nEnd Sub", 2, 3), null);
  assert.equal(formatVbaLines("Sub T()\r\nEnd Sub", 0, 1), null);
});

check("a line-continued block If indents its body and balances End If", () => {
  assert.deepEqual(
    format(
      "Sub T(a As Long, b As Long)",
      "If a = 1 _",
      "And b = 2 Then",
      "Debug.Print a",
      "ElseIf a = 2 _",
      "And b = 3 Then",
      "Debug.Print b",
      "End If",
      'Debug.Print "after"',
      "End Sub",
    ),
    [
      "Sub T(a As Long, b As Long)",
      "    If a = 1 _",
      "        And b = 2 Then",
      "        Debug.Print a",
      "    ElseIf a = 2 _",
      "            And b = 3 Then",
      "        Debug.Print b",
      "    End If",
      '    Debug.Print "after"',
      "End Sub",
    ],
  );
});

check("a line-continued single-line If does not open a block", () => {
  assert.deepEqual(
    format(
      "Sub T(a As Long, b As Long)",
      "If a = 1 _",
      "And b = 2 Then Debug.Print a",
      'Debug.Print "after"',
      "End Sub",
    ),
    [
      "Sub T(a As Long, b As Long)",
      "    If a = 1 _",
      "        And b = 2 Then Debug.Print a",
      '    Debug.Print "after"',
      "End Sub",
    ],
  );
});

check("a line-continued Function signature does not double-indent its body", () => {
  assert.deepEqual(
    format(
      "Public Function Add( _",
      "ByVal a As Long, _",
      "ByVal b As Long) As Long",
      "Add = a + b",
      "End Function",
    ),
    [
      "Public Function Add( _",
      "        ByVal a As Long, _",
      "        ByVal b As Long) As Long",
      "    Add = a + b",
      "End Function",
    ],
  );
});

check("the editor outdents a line as it becomes EndIf, and End If as before", () => {
  const outdents = vbaLanguageConfiguration.indentationRules.decreaseIndentPattern;
  assert.equal(outdents.test("    EndIf"), true, "EndIf");
  assert.equal(outdents.test("    End If"), true, "End If");
  assert.equal(outdents.test("    #EndIf"), true, "#EndIf");
  assert.equal(outdents.test("    EndIfCount = 1"), false, "a name that begins with EndIf");
});

check(
  "time literals inside block If conditions do not split on ':' and Event declarations canonicalize",
  () => {
    assert.deepEqual(
      format(
        "public event Changed(byval at as Date)",
        "sub CheckShift(byval t as Date)",
        "if t > #12:30:00 PM# then",
        "raiseevent Changed(t)",
        "elseif t < #08:00:00# then",
        "Debug.Print t",
        "end if",
        "for i = 1 to 2: Print #1, i: Close #1: next i",
        "end sub",
      ),
      [
        "Public Event Changed(ByVal at As Date)",
        "Sub CheckShift(ByVal t As Date)",
        "    If t > #12:30:00 PM# Then",
        "        RaiseEvent Changed(t)",
        "    ElseIf t < #08:00:00# Then",
        "        Debug.Print t",
        "    End If",
        "    For i = 1 To 2: Print #1, i: Close #1: Next i",
        "End Sub",
      ],
    );
  },
);

let failures = 0;
for (const { name, fn } of checks) {
  try {
    await fn();
    console.log(`ok   ${name}`);
  } catch (error) {
    failures++;
    console.error(`FAIL ${name}`);
    console.error(`     ${error.message.split("\n").join("\n     ")}`);
  }
}

await rm(scratch, { recursive: true, force: true });

console.log(`${checks.length - failures}/${checks.length} passed`);
if (failures > 0) {
  process.exitCode = 1;
}
