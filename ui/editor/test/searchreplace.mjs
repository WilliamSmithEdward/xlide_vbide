// What a replacement becomes in the module on screen - tested by calling it (#259).
//
// The engine works out the same thing for Project and All (engine/test/search.mjs). The cases
// here are the engine's cases, so a change to one side that the other does not follow fails.

import assert from "node:assert/strict";
import { importTsModule } from "./_bundle.mjs";

const {
  buildNonCodeSpans,
  expandReplacement,
  isValidPattern,
  overlapsNonCodeSpan,
  positionAfterReplacement,
  preserveCaseReplacement,
} = await importTsModule("src/searchreplace.ts");
const {
  PREVIEW_LEFT_CONTEXT_CHARS,
  PREVIEW_LEFT_WINDOW_THRESHOLD,
  renderPreviewLine,
  renderScopedPayloadToContainer,
} = await importTsModule("src/search/results.ts");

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

check(
  "renderScopedPayloadToContainer keeps clean <mark> highlights when previewReplace is off and selects each match span on click (#644)",
  () => {
    const prevDoc = globalThis.document;
    const prevCss = globalThis.CSS;
    class MiniEl {
      constructor(tag) {
        this.tagName = String(tag).toUpperCase();
        this.className = "";
        this.dataset = {};
        this.hidden = false;
        this.textContent = "";
        this.title = "";
        this.tabIndex = -1;
        this.childNodes = [];
        this.listeners = new Map();
        this.attrs = new Map();
      }
      appendChild(node) {
        if (node && node.tagName === "#FRAGMENT") {
          this.childNodes.push(...node.childNodes);
        } else {
          this.childNodes.push(node);
        }
        return node;
      }
      append(...nodes) {
        for (const n of nodes) this.appendChild(n);
      }
      replaceChildren(...nodes) {
        this.childNodes = [];
        for (const n of nodes) this.appendChild(n);
      }
      setAttribute(k, v) {
        this.attrs.set(k, String(v));
      }
      getAttribute(k) {
        return this.attrs.get(k) ?? null;
      }
      removeAttribute(k) {
        this.attrs.delete(k);
        if (k === "title") this.title = "";
      }
      addEventListener(type, fn) {
        this.listeners.set(type, fn);
      }
      querySelectorAll() {
        return [];
      }
    }
    globalThis.CSS = { escape: (s) => String(s) };
    globalThis.document = {
      createElement: (tag) => new MiniEl(tag),
      createTextNode: (text) => ({ nodeType: 3, textContent: String(text), childNodes: [] }),
      createDocumentFragment: () => new MiniEl("#fragment"),
    };

    try {
      const line55 = '    sqlQuery = sqlQuery & " WHERE " & sqlFilter';
      const payload = {
        id: 1,
        truncated: false,
        replaced: 0,
        invalid: false,
        matches: [
          {
            project: "Bank_7_2.xlsm",
            module: "TestSQLqueries",
            line: 55,
            column: 5,
            length: 3,
            preview: line55,
          },
          {
            project: "Bank_7_2.xlsm",
            module: "TestSQLqueries",
            line: 55,
            column: 16,
            length: 3,
            preview: line55,
          },
          {
            project: "Bank_7_2.xlsm",
            module: "TestSQLqueries",
            line: 55,
            column: 39,
            length: 3,
            preview: line55,
          },
        ],
      };

      const navCalls = [];
      const replacedIndices = [];
      const dismissedIndices = [];
      const replacedGroups = [];
      const dismissedGroups = [];
      const container = new MiniEl("div");
      renderScopedPayloadToContainer(container, payload, {
        previewReplace: false,
        showReplaceAction: true,
        currentIndex: 1,
        query: "sql",
        replacement: "",
        regex: false,
        matchCase: false,
        preserveCase: false,
        navigate: (module, line, column, selectLine, project, endColumn) => {
          navCalls.push({ module, line, column, selectLine, project, endColumn });
        },
        onReplaceIndex: (idx) => replacedIndices.push(idx),
        onDismissIndex: (idx) => dismissedIndices.push(idx),
        onReplaceGroup: (proj, mod) => replacedGroups.push({ proj, mod }),
        onDismissGroup: (proj, mod) => dismissedGroups.push({ proj, mod }),
      });

      const groupHeaders = container.childNodes.filter((n) => n.className === "search-group");
      assert.equal(groupHeaders.length, 1);
      assert.equal(groupHeaders[0].tagName, "DIV");
      assert.equal(groupHeaders[0].getAttribute("role"), "button");
      const groupActionsEl = groupHeaders[0].childNodes[2];
      const groupCountEl = groupHeaders[0].childNodes[3];
      assert.equal(groupActionsEl.className, "search-row-actions");
      assert.equal(groupActionsEl.childNodes.length, 2);
      assert.equal(groupCountEl.className, "search-group-count");
      assert.equal(groupCountEl.textContent, "3");
      groupActionsEl.childNodes[0].listeners.get("click")({ stopPropagation() {} });
      groupActionsEl.childNodes[1].listeners.get("click")({ stopPropagation() {} });
      assert.deepEqual(replacedGroups, [{ proj: "Bank_7_2.xlsm", mod: "TestSQLqueries" }]);
      assert.deepEqual(dismissedGroups, [{ proj: "Bank_7_2.xlsm", mod: "TestSQLqueries" }]);

      const rows = container.childNodes.filter(
        (n) => typeof n.className === "string" && n.className.startsWith("search-row"),
      );
      assert.equal(rows.length, 3);
      assert.equal(rows[0].className, "search-row");
      assert.equal(rows[1].className, "search-row active");
      assert.equal(rows[1].getAttribute("aria-current"), "true");
      assert.equal(rows[2].className, "search-row");

      for (const row of rows) {
        const previewEl = row.childNodes[1];
        const actionsEl = row.childNodes[2];
        const delSpans = previewEl.childNodes.filter(
          (n) => typeof n.className === "string" && n.className.includes("search-hit-del"),
        );
        const marks = previewEl.childNodes.filter(
          (n) => n.tagName === "MARK" && n.className === "search-hit",
        );
        assert.equal(
          delSpans.length,
          0,
          "Find preview must not render search-hit-del strikethrough",
        );
        assert.equal(marks.length, 1);
        assert.equal(marks[0].textContent, "sql");
        assert.equal(actionsEl.className, "search-row-actions");
        assert.equal(actionsEl.childNodes.length, 2);
        row.listeners.get("click")({ target: row });
      }
      rows[1].childNodes[2].childNodes[0].listeners.get("click")({ stopPropagation() {} });
      rows[2].childNodes[2].childNodes[1].listeners.get("click")({ stopPropagation() {} });
      assert.deepEqual(replacedIndices, [1]);
      assert.deepEqual(dismissedIndices, [2]);

      assert.deepEqual(navCalls, [
        {
          module: "TestSQLqueries",
          line: 55,
          column: 5,
          selectLine: false,
          project: "Bank_7_2.xlsm",
          endColumn: 8,
        },
        {
          module: "TestSQLqueries",
          line: 55,
          column: 16,
          selectLine: false,
          project: "Bank_7_2.xlsm",
          endColumn: 19,
        },
        {
          module: "TestSQLqueries",
          line: 55,
          column: 39,
          selectLine: false,
          project: "Bank_7_2.xlsm",
          endColumn: 42,
        },
      ]);

      // Long-line right-hand match left-windowing (#644):
      const longLine =
        "    SQL = \"Select * from [Checking$] where vendor = 'Acme' and category = 'Utilities' and status = \" & sqlTailFilter";
      const tailCol = longLine.indexOf("sqlTailFilter") + 1;
      assert.ok(tailCol > PREVIEW_LEFT_WINDOW_THRESHOLD + 10);
      const longPreview = new MiniEl("span");
      renderPreviewLine(longPreview, longLine, tailCol, 3, null);
      assert.equal(longPreview.title, longLine.trim());
      assert.ok(
        longPreview.childNodes[0].textContent.startsWith("\u2026"),
        "Expected leading ellipsis on far-right match preview",
      );
      assert.equal(longPreview.childNodes[0].textContent.length, 1 + PREVIEW_LEFT_CONTEXT_CHARS);
      assert.equal(longPreview.childNodes[1].tagName, "MARK");
      assert.equal(longPreview.childNodes[1].textContent, "sql");
    } finally {
      globalThis.document = prevDoc;
      globalThis.CSS = prevCss;
    }
  },
);

console.log(failed === 0 ? "\nsearchreplace: all passed" : `\nsearchreplace: ${failed} FAILED`);
process.exit(failed === 0 ? 0 : 1);
