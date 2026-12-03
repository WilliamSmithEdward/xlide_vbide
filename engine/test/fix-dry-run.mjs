/*
 * A quick fix is tried before it is offered (#187).
 *
 * Every case here was compiled by the VBE in the audit that found the defects (116 modules,
 * Excel 365 64-bit, 2026-12-03): the fixes marked WITHHELD below produced text the VBE refused,
 * and the ones marked OFFERED produced text it compiled, or are meant to leave the error they
 * leave. The engine cannot ask the VBE, so what it does is apply the fix to a copy, analyse the
 * copy, and withhold a fix that leaves an error the module did not have.
 *
 * The cases are the shapes, not the whole corpus: one per way a fix was seen to break, one per
 * way a good fix could be mistaken for a bad one.
 *
 *   node test/fix-dry-run.mjs
 */

import { startEngine } from "./harness.mjs";

const { call, stop } = await startEngine("fix-dry-run");
const CRLF = "\r\n";

let passed = 0;
const failures = [];
const check = (what, ok, detail) => {
  console.log(`  ${ok ? "ok  " : "FAIL"} ${what}${detail !== undefined ? `  -- ${String(detail).slice(0, 150)}` : ""}`);
  if (ok) { passed += 1; } else { failures.push(what); }
};

await call("initialize", {});

const HEAD = ["Option Explicit", ""];
const HELPERS = [
  "Private Function Twice(ByVal n As Long, Optional ByVal m As Long) As Long", "    Twice = n * 2 + m", "End Function", "",
  "Private Sub Helper(ByVal a As Long, ByVal b As Long)", "    Debug.Print a + b", "End Sub", "",
];
const main = (...body) => ["Public Sub Main()", ...body.map((one) => `    ${one}`), "End Sub"];

let nextProject = 0;

/** The fixes offered over one whole module, suppressions left out. */
async function fixesFor(lines) {
  const source = lines.join(CRLF);
  const projectId = `dry${nextProject++}`;
  await call("project/open", {
    projectId, generation: 1,
    modules: [{ moduleName: "Subject", source, type: "standard" }],
  });
  const common = {
    documentKey: `${projectId}/Subject`, projectId, generation: 1, source,
    moduleName: "Subject", moduleType: "standard",
  };
  const first = await call("textDocument/diagnostics", common);
  const { actions } = await call("textDocument/codeAction", { ...common, start: 0, end: source.length });
  // The dry run must leave the module's own analysis exactly as it was.
  const second = await call("textDocument/diagnostics", common);
  return {
    fixes: (actions ?? []).filter((one) => !one.title.startsWith("Suppress ")),
    undisturbed: JSON.stringify(first.diagnostics) === JSON.stringify(second.diagnostics),
  };
}

const named = (fixes, title) => fixes.find((one) => one.title === title || one.title.startsWith(title));

/* ---- withheld: each of these left text the VBE refused ------------------------------------ */

console.log("\nwithheld:\n");

const WITHHELD = [
  ["a Call's parentheses closed after a line continuation",
    [...HEAD, ...HELPERS, ...main("Call Helper 1, _", "    2")],
    "Add parentheses to Call argument list", /invalid-line-continuation/],
  ["a function call's parentheses closed after a line continuation",
    [...HEAD, ...HELPERS, ...main("Dim n As Long", "n = Twice 3, _", "    4", "Debug.Print n")],
    "Add parentheses to function call arguments", /invalid-line-continuation/],
  ["End Sub put after the next procedure",
    [...HEAD, "Public Sub Main()", "    Debug.Print 1", "", "Public Sub Other()", "    Debug.Print 2", "End Sub"],
    "Insert 'End Sub'", /statement-outside-procedure/],
  ["End Type put after the procedure that follows the Type",
    [...HEAD, "Private Type Pair", "    A As Long", "", ...main("Dim p As Pair", "p.A = 1", "Debug.Print p.A")],
    "Insert 'End Type'", /./],
  ["End Enum put after the procedure that follows the Enum",
    [...HEAD, "Private Enum Colour", "    Red", "", ...main("Debug.Print Red")],
    "Insert 'End Enum'", /./],
  ["an object's initializer split into an assignment without Set",
    [...HEAD, ...main("Dim c As Collection = New Collection", "Debug.Print c.Count")],
    "Split declaration initializer", /set-required|object-variable-not-set/],
];

for (const [what, lines, title, reason] of WITHHELD) {
  const { fixes, undisturbed } = await fixesFor(lines);
  const fix = named(fixes, title);
  check(`${what} is withheld, with the error it would leave`,
    fix !== undefined && typeof fix.refused === "string" && reason.test(fix.refused),
    fix === undefined ? `no "${title}" among ${fixes.map((one) => one.title).join(" | ") || "(none)"}` : fix.refused ?? "offered");
  check("  and it is not the preferred entry while withheld", fix?.isPreferred !== true, String(fix?.isPreferred));
  check("  and trying it left the module's own findings as they were", undisturbed);
}

/* ---- offered: good fixes, and fixes that leave an error on purpose -------------------------- */

console.log("\noffered:\n");

const OFFERED = [
  ["Set added to a plain object assignment",
    [...HEAD, ...main("Dim c As Collection", "c = New Collection", "Debug.Print c.Count")],
    "Add Set to object assignment"],
  ["a Call's parentheses on one line",
    [...HEAD, ...HELPERS, ...main("Call Helper 1, 2")],
    "Add parentheses to Call argument list"],
  ["End If for a block left open",
    [...HEAD, ...main("If True Then", "    Debug.Print 1")],
    "Insert 'End If'"],
  ["End Function for the last procedure in the module",
    [...HEAD, "Public Function F() As Long", "    F = 1"],
    "Insert 'End Function'"],
  ["a number's initializer split",
    [...HEAD, ...main("Dim n As Long = 5", "Debug.Print n")],
    "Split declaration initializer"],
  // Two mistakes: the fix answers one and the other is the next finding's. Not a NEW error.
  ["the right closer where a wrong one stands, which leaves the wrong one for its own finding",
    [...HEAD, ...main("If True Then", "    Debug.Print 1", "Next")],
    "Insert 'End If'"],
  // Meant to leave an error: the placeholder is a name to replace.
  ["a placeholder for a missing argument, undeclared until it is replaced",
    [...HEAD, ...HELPERS, ...main("Helper 1")],
    "Insert placeholder for missing argument"],
  // Meant to surface errors: that is what the option is for.
  ["Option Explicit on a module that uses undeclared names",
    [...main("x = 1", "Debug.Print x")],
    "Add Option Explicit"],
  ["an unused declaration removed",
    [...HEAD, ...main("Dim spare As Long", "Debug.Print 1")],
    "Remove unused declaration"],
];

for (const [what, lines, title] of OFFERED) {
  const { fixes, undisturbed } = await fixesFor(lines);
  const fix = named(fixes, title);
  check(`${what} is offered`,
    fix !== undefined && fix.refused === undefined,
    fix === undefined ? `no "${title}" among ${fixes.map((one) => one.title).join(" | ") || "(none)"}` : fix.refused ?? "offered");
  check("  and trying it left the module's own findings as they were", undisturbed);
}

/* ---- the answer is kept while the text is, and asked again when it changes ------------------ */

console.log("\nthe memo:\n");

{
  const lines = [...HEAD, ...HELPERS, ...main("Call Helper 1, _", "    2")];
  const source = lines.join(CRLF);
  const projectId = `dry${nextProject++}`;
  await call("project/open", { projectId, generation: 1, modules: [{ moduleName: "Subject", source, type: "standard" }] });
  const common = { documentKey: `${projectId}/Subject`, projectId, generation: 1, moduleName: "Subject", moduleType: "standard" };
  await call("textDocument/diagnostics", { ...common, source });

  const ask = async (text) => named(
    (await call("textDocument/codeAction", { ...common, source: text, start: 0, end: text.length })).actions ?? [],
    "Add parentheses to Call argument list");

  const once = await ask(source);
  const twice = await ask(source);
  check("asked twice over the same text, the verdict is the same",
    typeof once?.refused === "string" && once.refused === twice?.refused, twice?.refused ?? "offered");

  // The same call on one line: the text changed, so the old verdict must not be reused.
  const joined = [...HEAD, ...HELPERS, ...main("Call Helper 1, 2")].join(CRLF);
  const after = await ask(joined);
  check("and a verdict is not carried over to different text",
    after !== undefined && after.refused === undefined, after?.refused ?? (after ? "offered" : "no such fix"));
}

/* ---- the live shape: diagnostics asked with the caret on the line the fix edits -------------- */

console.log("\nwith a caret on the line:\n");

{
  // The live path names the caret, which holds back a half-typed expression's complaints. A dry
  // run modelled on that request held back the fix's own error and passed everything.
  const source = [...HEAD, ...HELPERS, ...main("Call Helper 1, _", "    2")].join(CRLF);
  const projectId = `dry${nextProject++}`;
  await call("project/open", { projectId, generation: 1, modules: [{ moduleName: "Subject", source, type: "standard" }] });
  const common = { documentKey: `${projectId}/Subject`, projectId, generation: 1, source, moduleName: "Subject", moduleType: "standard" };
  const caret = source.indexOf("Helper 1, _") + "Helper 1, _".length;
  await call("textDocument/diagnostics", { ...common, activeIncompleteExpressionOffset: caret });
  const { actions } = await call("textDocument/codeAction", { ...common, start: 0, end: source.length });
  const fix = named(actions ?? [], "Add parentheses to Call argument list");
  check("a fix asked for with the caret on its line is still tried without one",
    fix !== undefined && typeof fix.refused === "string",
    fix === undefined ? `not among ${(actions ?? []).map((one) => one.title).join(" | ") || "(none)"}` : fix.refused ?? "offered");
}

/* ---- the live shape: the project has moved on since the squiggle was drawn ------------------- */

console.log("\nafter the project's generation moved:\n");

{
  // Every edit in the live product moves the project's generation. The dry run copied the
  // request the squiggle was drawn under, generation included, and the analyzer answers a
  // generation it has moved past by asking for a seed - so no dry run was ever made, and
  // every fix was offered untried. Only the live suite saw it (2026-12-03).
  const source = [...HEAD, ...HELPERS, ...main("Call Helper 1, _", "    2")].join(CRLF);
  const projectId = `dry${nextProject++}`;
  const modules = [{ moduleName: "Subject", source, type: "standard" }];
  await call("project/open", { projectId, generation: 1, modules });
  const common = { documentKey: `${projectId}/Subject`, projectId, source, moduleName: "Subject", moduleType: "standard" };
  await call("textDocument/diagnostics", { ...common, generation: 1 });
  await call("project/open", { projectId, generation: 2, modules });
  const { actions } = await call("textDocument/codeAction", { ...common, generation: 2, start: 0, end: source.length });
  const fix = named(actions ?? [], "Add parentheses to Call argument list");
  check("a fix is still tried after the project's generation has moved",
    fix !== undefined && typeof fix.refused === "string",
    fix === undefined ? `not among ${(actions ?? []).map((one) => one.title).join(" | ") || "(none)"}` : fix.refused ?? "offered");
}

/* ---- a very large module is not tried at all -------------------------------------------------- */

console.log("\npast the size limit:\n");

{
  // The engine answers one request at a time, and a dry run over a huge module is seconds that
  // completion waits. Past the limit the fix is offered untried, as it was before there was a
  // dry run - including one known to be wrong, which is the price and is said here on purpose.
  const filler = [];
  for (let i = 0; i < 2600; i++) {
    filler.push(`Public Function Work${i}(ByVal seed As Long) As Long`, `    Work${i} = seed * 2`, "End Function", "");
  }
  const source = [...HEAD, ...filler, ...HELPERS, ...main("Call Helper 1, _", "    2")].join(CRLF);
  const projectId = `dry${nextProject++}`;
  await call("project/open", { projectId, generation: 1, modules: [{ moduleName: "Subject", source, type: "standard" }] });
  const common = { documentKey: `${projectId}/Subject`, projectId, generation: 1, source, moduleName: "Subject", moduleType: "standard" };
  await call("textDocument/diagnostics", common);
  const at = source.indexOf("Call Helper 1, _");
  const { actions } = await call("textDocument/codeAction", { ...common, start: at, end: at + 16 });
  const fix = named(actions ?? [], "Add parentheses to Call argument list");
  check(`a module of ${source.length.toLocaleString()} characters has its fixes offered untried`,
    source.length > 120_000 && fix !== undefined && fix.refused === undefined,
    fix === undefined ? "no such fix" : fix.refused ?? "offered");
}

stop();

console.log(`\n${passed} passed, ${failures.length} failed`);
for (const failure of failures) { console.log(`  ${failure}`); }
process.exit(failures.length === 0 ? 0 : 1);
