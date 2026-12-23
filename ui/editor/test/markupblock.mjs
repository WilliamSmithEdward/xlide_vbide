import assert from "node:assert/strict";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { build } from "esbuild";

const here = path.dirname(fileURLToPath(import.meta.url));
const entry = path.resolve(here, "../src/markupblock.ts");
const built = await build({
  entryPoints: [entry],
  bundle: true,
  format: "esm",
  write: false,
  platform: "node",
});
const encoded = Buffer.from(built.outputFiles[0].text, "utf8").toString("base64");
const {
  escapeMarkupQuoted,
  findControlHeaderLine,
  findElementEndLine,
  findTagClose,
  indexControlHeaderLines,
  indexControlHeaderSpans,
  readOpeningTagSpan,
  scanTagAttributes,
  unescapeMarkupNumericEntities,
} = await import(`data:text/javascript;base64,${encoded}`);

let passed = 0;
let failed = 0;
function check(name, fn) {
  try {
    fn();
    console.log(`ok   ${name}`);
    passed += 1;
  } catch (error) {
    console.error(`FAIL ${name}: ${error instanceof Error ? error.message : String(error)}`);
    failed += 1;
  }
}

check("single-line self-closing control closes on its own line", () => {
  const lines = [
    '<Form Name="F">',
    '    <Label Name="L1" Left="1" Top="1" Width="20" Height="10" />',
    "</Form>",
  ];
  assert.equal(findElementEndLine(lines, 1), 1);
  assert.equal(findElementEndLine(lines, 0), 2);
});

check("multi-line self-closing tag with quoted '>' ends on its closing line", () => {
  const lines = [
    '<Form Name="F">',
    '    <Label Name="L1"',
    '        Caption="a > b ""ok"""',
    '        Left="1" Top="1" />',
    '    <Label Name="L2" />',
    "</Form>",
  ];
  assert.equal(findElementEndLine(lines, 1), 3);
});

check("multi-line container opening tag finds its matching closing tag", () => {
  const lines = [
    '<Form Name="F">',
    '    <Frame Name="Box"',
    '        Caption="Group > 1">',
    '        <Label Name="Inner"',
    '            Caption="Inside" />',
    "    </Frame>",
    '    <Label Name="After" />',
    "</Form>",
  ];
  assert.equal(findElementEndLine(lines, 1), 5);
  assert.equal(findElementEndLine(lines, 0), 7);
});

check("comments containing fake tags do not skew tag balance", () => {
  const lines = [
    '<Form Name="F">',
    '    <Frame Name="Box">',
    '        <!-- </Frame> <Label Name="Fake"> -->',
    "        <!-- multi-line",
    "             </Frame> -->",
    '        <Label Name="Real" />',
    "    </Frame>",
    "</Form>",
  ];
  assert.equal(findElementEndLine(lines, 1), 6);
});

check("quoted attribute value spanning a newline does not close tag early", () => {
  const lines = [
    '<Form Name="F">',
    '    <Label Name="L1" Caption="line 1 >',
    'line 2" />',
    "</Form>",
  ];
  assert.equal(findElementEndLine(lines, 1), 2);
});

check("unclosed container returns -1", () => {
  const lines = [
    '<Form Name="F">',
    '    <Frame Name="Box">',
    '        <Label Name="Inner" />',
    "</Form>",
  ];
  assert.equal(findElementEndLine(lines, 1), -1);
});

check("same-line sibling tag does not swallow following element", () => {
  const lines = [
    '<Form Name="F">',
    '    <Label Name="L1" /><Label Name="L2">',
    "    </Label>",
    "</Form>",
  ];
  assert.equal(findElementEndLine(lines, 1), 1);
});

check("trailing multi-line comment after closing tag does not extend element end", () => {
  const lines = [
    '<Form Name="F">',
    '    <Frame Name="A"><Label Name="L1" /></Frame> <!-- multi-line',
    "    comment -->",
    "</Form>",
  ];
  assert.equal(findElementEndLine(lines, 1), 1);
});

check(
  "findTagClose and scanTagAttributes preserve VBA doubled quotes and embedded attributes",
  () => {
    const line =
      '    <Label Name="L1" Caption="Say ""Hi"" Left=""10"" > all" Left="20" Top="30" /> <!-- note -->';
    const open = line.indexOf("<");
    const end = findTagClose(line, open);
    assert.equal(line.slice(end + 1), " <!-- note -->");
    const inner = line.slice(open, end - 1);
    const attrs = scanTagAttributes(inner);
    assert.deepEqual(
      attrs.map((a) => [a.name, a.value]),
      [
        ["Name", "L1"],
        ["Caption", 'Say "Hi" Left="10" > all'],
        ["Left", "20"],
        ["Top", "30"],
      ],
    );
  },
);

check(
  "findControlHeaderLine skips comments, honors quoted '>' and matches case-insensitively",
  () => {
    const lines = [
      '<Form Name="F">',
      '    <!-- <Label Name="OkButton" /> -->',
      "    <!-- multi-line",
      '    <Label Name="OkButton" /> -->',
      '    <CommandButton Caption="A > B" name="okbutton" Left="10" Top="10" />',
      "</Form>",
    ];
    assert.equal(findControlHeaderLine(lines, "OkButton"), 5);
  },
);

check(
  "escapeMarkupQuoted and unescapeMarkupNumericEntities round-trip newlines, tabs, quotes, and '&#'",
  () => {
    const cases = [
      "Alle anwählen\r\n",
      "Die Randabstände und die Elementgröße werden aus der Vorlagengeometrie übernommen.\r\n",
      'C:\\temp\\new\t&OK & "quoted" &H8000000F&',
      "Literal &#10; and &#x0A; stay literal",
    ];
    for (const sample of cases) {
      const escaped = escapeMarkupQuoted(sample);
      assert.ok(!escaped.includes("\r") && !escaped.includes("\n") && !escaped.includes("\t"));
      const attrs = scanTagAttributes(`<Label Name="L1" Caption="${escaped}" Left="6" Top="126"`);
      assert.equal(attrs.find((a) => a.name === "Caption")?.value, sample);
    }
    assert.equal(unescapeMarkupNumericEntities("A&#x0D;&#x0A;B &OK"), "A\r\nB &OK");
  },
);

check("readOpeningTagSpan and header line lookup handle multi-line fragmented tags (#454)", () => {
  const lines = [
    '<Form Name="F" Width="360" Height="240">',
    '    <CommandButton Caption="Alle anwählen',
    '" Name="cmdAlle" Left="162" Top="180" Width="78" Height="18" />',
    '    <Label Name="lblAfter" Left="6" Top="126" Width="378" Height="12" />',
    "</Form>",
  ];
  const span = readOpeningTagSpan(lines, 1);
  assert.ok(span);
  assert.equal(span.endLineIndex, 2);
  assert.ok(span.closeOffset > 0);
  assert.equal(findControlHeaderLine(lines, "cmdAlle"), 2);
  assert.equal(findControlHeaderLine(lines, "lblAfter"), 4);
  const indexed = indexControlHeaderLines(lines);
  assert.equal(indexed.get("cmdalle"), 2);
  assert.equal(indexed.get("lblafter"), 4);
});

check(
  "indexControlHeaderSpans and readOpeningTagSpan isolate multiple tags on the same line",
  () => {
    const lines = [
      '<Form Name="F">',
      '    <Frame Name="F1" Width="120" Height="60"><Label Name="L1" Left="4" Top="6" /></Frame>',
      "</Form>",
    ];
    const spans = indexControlHeaderSpans(lines);
    const f1 = spans.get("f1");
    const l1 = spans.get("l1");
    assert.ok(f1 && l1);
    assert.equal(f1.line, 2);
    assert.equal(l1.line, 2);
    assert.equal(f1.tagName, "Frame");
    assert.equal(l1.tagName, "Label");
    assert.ok(l1.openCol > f1.openCol);

    const f1Span = readOpeningTagSpan(lines, f1.line - 1, f1.openCol);
    const l1Span = readOpeningTagSpan(lines, l1.line - 1, l1.openCol);
    assert.ok(f1Span && l1Span);
    assert.equal(
      f1Span.text.slice(f1Span.openOffset, f1Span.closeOffset + 1),
      '<Frame Name="F1" Width="120" Height="60">',
    );
    assert.equal(
      l1Span.text.slice(l1Span.openOffset, l1Span.closeOffset + 1),
      '<Label Name="L1" Left="4" Top="6" />',
    );
    assert.equal(findElementEndLine(lines, l1.line - 1, l1.openCol), 1);
    assert.equal(findElementEndLine(lines, f1.line - 1, f1.openCol), 1);

    // Unclosed tag scans incrementally across continuation lines and returns closeOffset: -1
    const unclosed = [
      '<Form Name="F">',
      '    <Label Name="Broken" Caption="open',
      "    still open",
      "</Form>",
    ];
    const brokenSpan = readOpeningTagSpan(unclosed, 1, 4);
    assert.ok(brokenSpan);
    assert.equal(brokenSpan.closeOffset, -1);
  },
);

console.log(`\n${passed} passed, ${failed} failed`);
process.exit(failed === 0 ? 0 : 1);
