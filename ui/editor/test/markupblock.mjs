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
  findControlHeaderLine,
  findElementEndLine,
  findTagClose,
  scanTagAttributes,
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
    '</Form>',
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
    '</Form>',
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
    '    </Frame>',
    '    <Label Name="After" />',
    '</Form>',
  ];
  assert.equal(findElementEndLine(lines, 1), 5);
  assert.equal(findElementEndLine(lines, 0), 7);
});

check("comments containing fake tags do not skew tag balance", () => {
  const lines = [
    '<Form Name="F">',
    '    <Frame Name="Box">',
    '        <!-- </Frame> <Label Name="Fake"> -->',
    '        <!-- multi-line',
    '             </Frame> -->',
    '        <Label Name="Real" />',
    '    </Frame>',
    '</Form>',
  ];
  assert.equal(findElementEndLine(lines, 1), 6);
});

check("quoted attribute value spanning a newline does not close tag early", () => {
  const lines = [
    '<Form Name="F">',
    '    <Label Name="L1" Caption="line 1 >',
    'line 2" />',
    '</Form>',
  ];
  assert.equal(findElementEndLine(lines, 1), 2);
});

check("unclosed container returns -1", () => {
  const lines = [
    '<Form Name="F">',
    '    <Frame Name="Box">',
    '        <Label Name="Inner" />',
    '</Form>',
  ];
  assert.equal(findElementEndLine(lines, 1), -1);
});

check("same-line sibling tag does not swallow following element", () => {
  const lines = [
    '<Form Name="F">',
    '    <Label Name="L1" /><Label Name="L2">',
    '    </Label>',
    '</Form>',
  ];
  assert.equal(findElementEndLine(lines, 1), 1);
});

check("trailing multi-line comment after closing tag does not extend element end", () => {
  const lines = [
    '<Form Name="F">',
    '    <Frame Name="A"><Label Name="L1" /></Frame> <!-- multi-line',
    '    comment -->',
    '</Form>',
  ];
  assert.equal(findElementEndLine(lines, 1), 1);
});

check("findTagClose and scanTagAttributes preserve VBA doubled quotes and embedded attributes", () => {
  const line = '    <Label Name="L1" Caption="Say ""Hi"" Left=""10"" > all" Left="20" Top="30" /> <!-- note -->';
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
});

check("findControlHeaderLine skips comments, honors quoted '>' and matches case-insensitively", () => {
  const lines = [
    '<Form Name="F">',
    '    <!-- <Label Name="OkButton" /> -->',
    '    <!-- multi-line',
    '    <Label Name="OkButton" /> -->',
    '    <CommandButton Caption="A > B" name="okbutton" Left="10" Top="10" />',
    '</Form>',
  ];
  assert.equal(findControlHeaderLine(lines, "OkButton"), 5);
});

console.log(`\n${passed} passed, ${failed} failed`);
process.exit(failed === 0 ? 0 : 1);
