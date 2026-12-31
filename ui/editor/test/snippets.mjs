// The developer's code snippets: what is kept, what is refused, and where one is offered
// (#256) - tested by calling it.
//
// The list is typed by a person and stored as text, so the rules here are the ones that keep
// a bad entry from costing the others, and the ones that keep a keyword from being offered
// where it is only a word: in a comment, in a string, after a dot.

import assert from "node:assert/strict";
import { importTsModule } from "./_bundle.mjs";

const {
  BUILTIN_VBA_SNIPPETS,
  effectiveSnippets,
  parseSnippets,
  serialiseSnippets,
  snippetProblem,
  snippetWordAt,
  startsStatement,
  MOST_STORED_CHARACTERS,
} = await importTsModule("src/snippets.ts");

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

const rst = {
  keyword: "rst",
  description: "Recordset loop",
  body: "Dim rst As DAO.Recordset\nSet rst = $1\n$0",
};

check("a list comes back from its stored text as it went in", () => {
  assert.deepEqual(parseSnippets(serialiseSnippets([rst])), [rst]);
});

check("the stored text is an object, which is what the host's store keeps", () => {
  assert.equal(typeof JSON.parse(serialiseSnippets([rst])), "object");
  assert.equal(Array.isArray(JSON.parse(serialiseSnippets([rst]))), false);
});

check("text that is not a list is no snippets, not an error", () => {
  assert.deepEqual(parseSnippets(null), []);
  assert.deepEqual(parseSnippets("not json"), []);
  assert.deepEqual(parseSnippets('{"items":"no"}'), []);
});

check("an entry that is not a snippet costs itself and nothing else", () => {
  const stored = JSON.stringify({
    items: [
      { keyword: "has space", body: "x" },
      { keyword: "nobody", body: "" },
      { keyword: "ok", body: "x = 1\r\ny = 2" },
      { keyword: "OK", body: "second of the same keyword" },
      null,
      { keyword: 7, body: "x" },
    ],
  });
  assert.deepEqual(parseSnippets(stored), [
    { keyword: "ok", description: "", body: "x = 1\ny = 2" },
  ]);
});

check("a snippet with nothing wrong has no problem", () => {
  assert.equal(snippetProblem(rst, []), null);
});

check("a missing keyword, a bad one and a taken one are each said in words", () => {
  assert.match(snippetProblem({ ...rst, keyword: "" }, []), /Give the snippet a keyword/);
  assert.match(snippetProblem({ ...rst, keyword: "2nd" }, []), /starts with a letter/);
  assert.match(snippetProblem({ ...rst, keyword: "a b" }, []), /starts with a letter/);
  assert.match(snippetProblem({ ...rst, keyword: "RST" }, [rst]), /already uses the keyword RST/);
});

check("a snippet with no code is refused", () => {
  assert.match(snippetProblem({ ...rst, body: "  \n" }, []), /some code/);
});

check("a list too long for the store is refused before it is sent", () => {
  const long = { keyword: "big", description: "", body: "x".repeat(MOST_STORED_CHARACTERS) };
  assert.match(snippetProblem(long, [rst]), /too long to save/);
});

check("the word being typed is what a snippet is offered for", () => {
  assert.equal(snippetWordAt("    rs"), "rs");
  assert.equal(snippetWordAt("    If x Then rs"), "rs");
  assert.equal(snippetWordAt("    "), "");
  assert.equal(snippetWordAt(""), "");
});

check("nothing is offered in a comment, in a string or after a dot or a bang", () => {
  assert.equal(snippetWordAt("    ' rs"), null);
  assert.equal(snippetWordAt("    x = 1 ' rs"), null);
  assert.equal(snippetWordAt("    Rem rs"), null);
  assert.equal(snippetWordAt('    s = "rs'), null);
  assert.equal(snippetWordAt("    db.rs"), null);
  assert.equal(snippetWordAt("    rst!rs"), null);
  assert.equal(snippetWordAt("    x = 12rs"), null);

  // Where a statement starts, a snippet leads the list; inside one it does not.
  for (const opening of [
    "",
    "    ",
    "    rs",
    "x = 1: rs",
    "x = 1:",
    "    If ready Then rs",
    "    If ready Then ",
    "    Else rs",
  ]) {
    assert.equal(startsStatement(opening), true, JSON.stringify(opening));
  }
  for (const inside of [
    "    Dim x As ",
    "    Dim x As rs",
    "    x = ",
    "    Call rs",
    "    Shape 1, rs",
    "    Set rs",
  ]) {
    assert.equal(startsStatement(inside), false, JSON.stringify(inside));
  }
});

check("a quote inside a string does not start a comment, and a closed string ends", () => {
  assert.equal(snippetWordAt(`    s = "it's" & rs`), "rs");
});

check(
  "built-in VBA productivity snippets are valid, unique, and overridden by user snippets",
  () => {
    assert.equal(BUILTIN_VBA_SNIPPETS.length >= 8, true);
    const resolvedBuiltins = effectiveSnippets([], true);
    assert.equal(resolvedBuiltins.length, BUILTIN_VBA_SNIPPETS.length);
    for (let i = 0; i < resolvedBuiltins.length; i++) {
      const one = resolvedBuiltins[i];
      const others = resolvedBuiltins.filter((_, idx) => idx !== i);
      assert.equal(snippetProblem(one, others), null, `invalid builtin snippet: ${one.keyword}`);
      assert.equal(one.description.length > 0, true, `missing description for ${one.keyword}`);
    }
    const customOverride = {
      keyword: "ERRHANDLER",
      description: "Mine",
      body: "On Error Resume Next",
    };
    const merged = effectiveSnippets([customOverride], true);
    const errMatches = merged.filter((s) => s.keyword.toLowerCase() === "errhandler");
    assert.equal(errMatches.length, 1);
    assert.equal(errMatches[0].description, "Mine");
    assert.equal(effectiveSnippets([rst], false).length, 1);
  },
);

check("Unicode snippet keywords and word prefixes are accepted (#534)", () => {
  const jp = {
    keyword: "集計処理",
    description: "集計テンプレート",
    body: "Sub 集計()\n\n    $0\n\nEnd Sub",
  };
  assert.equal(snippetProblem(jp, []), null);
  assert.deepEqual(parseSnippets(serialiseSnippets([jp])), [jp]);
  assert.equal(snippetWordAt("    集計"), "集計");
  assert.equal(startsStatement("    集計"), true);
  assert.equal(snippetWordAt("    obj.集計"), null);
});

check("nothing is offered at a standalone VBA line-continuation underscore (#650)", () => {
  assert.equal(snippetWordAt('Const str As String = "text 1 " & _'), null);
  assert.equal(snippetWordAt('Const str As String = "text 1 " & _ '), null);
  assert.equal(snippetWordAt('Const str As String = "text 1 " &_'), null);
  assert.equal(snippetWordAt("    x = 1 + _"), null);
  assert.equal(snippetWordAt('    MsgBox "a", _'), null);
  assert.equal(snippetWordAt("    _"), null);
  // Identifiers and multi-character underscore prefixes still offer snippets.
  assert.equal(snippetWordAt("    for_"), "for_");
  assert.equal(snippetWordAt("    _todo"), "_todo");
});

console.log(failed === 0 ? "\nsnippets: all passed" : `\nsnippets: ${failed} FAILED`);
process.exit(failed === 0 ? 0 : 1);
