// What a replacement becomes in the module on screen - tested by calling it (#259).
//
// The engine works out the same thing for Project and All (engine/test/search.mjs). The cases
// here are the engine's cases, so a change to one side that the other does not follow fails.

import assert from "node:assert/strict";
import { build } from "esbuild";
import { mkdtemp, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { fileURLToPath, pathToFileURL } from "node:url";
import path from "node:path";

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");

const scratch = await mkdtemp(path.join(tmpdir(), "xlide-searchreplace-"));
const compiled = path.join(scratch, "searchreplace.mjs");

await build({
  entryPoints: [path.join(root, "src", "searchreplace.ts")],
  outfile: compiled,
  bundle: true,
  format: "esm",
  platform: "node",
  logLevel: "silent",
});

const {
  buildNonCodeSpans,
  expandReplacement,
  isValidPattern,
  overlapsNonCodeSpan,
  positionAfterReplacement,
  preserveCaseReplacement,
} = await import(pathToFileURL(compiled).href);

let failed = 0;
const check = (name, run) => {
  try {
    run();
    console.log(`ok   ${name}`);
  } catch (error) {
    failed++;
    console.log(`FAIL ${name}\n     ${error.message}`);
  }
};

check("a pattern's replacement names what was captured", () => {
  assert.equal(
    expandReplacement('Part($1, "$&", $$)', ["Subtotal(22)", "22"], true),
    'Part(22, "Subtotal(22)", $)',
  );
  assert.equal(
    expandReplacement(
      "$<fn>($<arg>, $<missing>)",
      ["Subtotal(22)", "Subtotal", "22"],
      true,
      false,
      { fn: "Subtotal", arg: "22" },
    ),
    "Subtotal(22, )",
  );
  assert.equal(expandReplacement("$<fn>($1)", ["Subtotal(22)", "22"], true), "$<fn>(22)");
});

check("a plain replacement is taken as written", () => {
  assert.equal(expandReplacement("Part($1)\\n", ["Subtotal(1)"], false), "Part($1)\\n");
});

check("\\t and \\n are a tab and a line break; a group that does not exist stays as typed", () => {
  assert.equal(
    expandReplacement("$1\\t=\\n$2$10", ["total =", "total"], true),
    "total\t=\n$2total0",
  );
});

check("a doubled backslash is one backslash, not the start of \\n", () => {
  assert.equal(expandReplacement("a\\\\n", ["x"], true), "a\\n");
});

check("a replacement typed over two lines keeps its lines, whatever the line end", () => {
  assert.equal(expandReplacement("End If\r\n\r\nEnd Sub", ["x"], false), "End If\n\nEnd Sub");
});

check("a pattern that does not parse is said to be invalid", () => {
  assert.equal(isValidPattern("Subtotal("), false);
  assert.equal(isValidPattern("Subtotal\\((\\d+)\\)"), true);
});

check(
  "positionAfterReplacement advances past single-line, empty, and multi-line replacements",
  () => {
    assert.deepEqual(positionAfterReplacement(3, 5, "fooBar"), { lineNumber: 3, column: 11 });
    assert.deepEqual(positionAfterReplacement(3, 5, ""), { lineNumber: 3, column: 5 });
    assert.deepEqual(positionAfterReplacement(3, 5, "a\nb"), { lineNumber: 4, column: 2 });
    assert.deepEqual(positionAfterReplacement(3, 5, "a\r\nb\r\n"), { lineNumber: 5, column: 1 });
  },
);

check(
  "preserveCaseReplacement adapts replacement to ALL CAPS, lowercase, TitleCase, PascalCase, and camelCase",
  () => {
    assert.equal(preserveCaseReplacement("INVOICE", "orderItem"), "ORDERITEM");
    assert.equal(preserveCaseReplacement("invoice", "OrderItem"), "orderitem");
    assert.equal(preserveCaseReplacement("Invoice", "orderItem"), "OrderItem");
    assert.equal(preserveCaseReplacement("Invoice", "ORDER"), "Order");
    assert.equal(preserveCaseReplacement("invoiceTotal", "orderCount"), "orderCount");
    assert.equal(preserveCaseReplacement("invoiceTotal", "OrderCount"), "orderCount");
    assert.equal(preserveCaseReplacement("123", "Order"), "Order");
    assert.equal(expandReplacement("orderItem", ["INVOICE"], false, true), "ORDERITEM");
    assert.equal(expandReplacement("order$1", ["Invoice_2", "_2"], true, true), "Order_2");
  },
);

check(
  "buildNonCodeSpans and overlapsNonCodeSpan distinguish VBA code from comments and strings",
  () => {
    const vba = [
      "Option Explicit",
      "' leading token comment _",
      "  continued token comment",
      "Public Sub Run()",
      '    Dim token As String: token = "token ""inner"" token" \' trailing token',
      '    token = token & "ok" : Rem after colon token',
      "    Call Foo(Param:=token) : Rem named arg then comment token",
      "    Rem standalone token",
      "End Sub",
    ].join("\r\n");
    const spans = buildNonCodeSpans(vba, "vba");
    const hits = [...vba.matchAll(/token/g)].map((m) => ({
      index: m.index,
      nonCode: overlapsNonCodeSpan(spans, m.index, m.index + m[0].length),
    }));
    // Occurrences of "token":
    // 0: line 2 comment -> nonCode
    // 1: line 3 continued comment -> nonCode
    // 2: line 5 `Dim token` -> code (false)
    // 3: line 5 `token =` -> code (false)
    // 4, 5: line 5 inside string -> nonCode
    // 6: line 5 trailing `' trailing token` -> nonCode
    // 7, 8: line 6 `token = token` -> code (false)
    // 9: line 6 `: Rem after colon token` -> nonCode
    // 10: line 7 `Param:=token` -> code (false)
    // 11: line 7 `: Rem named arg then comment token` -> nonCode
    // 12: line 8 `Rem standalone token` -> nonCode
    assert.deepEqual(
      hits.map((h) => h.nonCode),
      [true, true, false, false, true, true, true, false, false, true, false, true, true],
    );
  },
);

check(
  "buildNonCodeSpans keeps Power Query #'quoted identifiers' as code while excluding strings and comments",
  () => {
    const pq = [
      "let",
      "    // line comment SalesRaw",
      "    /* block SalesRaw comment */",
      '    #"SalesRaw Step" = Table.RenameColumns(SalesRaw, {{"SalesRaw", "New"}})',
      "in",
      '    #"SalesRaw Step"',
    ].join("\n");
    const spans = buildNonCodeSpans(pq, "powerquery");
    const hits = [...pq.matchAll(/SalesRaw/g)].map((m) =>
      overlapsNonCodeSpan(spans, m.index, m.index + m[0].length),
    );
    // 0: // comment -> true
    // 1: /* comment */ -> true
    // 2: #"SalesRaw Step" -> false (quoted identifier is code)
    // 3: SalesRaw identifier -> false (code)
    // 4: "SalesRaw" string literal -> true
    // 5: #"SalesRaw Step" in `in` -> false (code)
    assert.deepEqual(hits, [true, true, false, false, true, false]);
  },
);

check(
  "buildNonCodeSpans handles escaped quotes in M quoted identifiers, comment markers inside M strings, and multiline block comments",
  () => {
    const pq = [
      "let",
      '    #"Col ""Target"" // not comment" = "prefix ""Target"" /* still string */",',
      "    /* multiline",
      '       "Target" inside block comment',
      "    */",
      '    Out = Target + #"Target"',
      "in",
      '    Out // trailing "Target" in line comment',
    ].join("\r\n");
    const spans = buildNonCodeSpans(pq, "powerquery");
    const hits = [...pq.matchAll(/Target/g)].map((m) =>
      overlapsNonCodeSpan(spans, m.index, m.index + m[0].length),
    );
    // 0: #"Col ""Target"" // not comment" -> false (quoted identifier with doubled quotes is code)
    // 1: "prefix ""Target"" /* still string */" -> true (string literal)
    // 2: inside /* ... */ multiline block comment -> true (block comment)
    // 3: plain identifier Target -> false (code)
    // 4: #"Target" quoted identifier -> false (code)
    // 5: trailing // line comment -> true (line comment)
    assert.deepEqual(hits, [false, true, true, false, false, true]);
  },
);

await rm(scratch, { recursive: true, force: true });
console.log(failed === 0 ? "\nsearchreplace: all passed" : `\nsearchreplace: ${failed} FAILED`);
process.exit(failed === 0 ? 0 : 1);
