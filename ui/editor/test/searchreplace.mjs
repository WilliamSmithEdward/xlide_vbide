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

const { expandReplacement, isValidPattern, positionAfterReplacement } = await import(pathToFileURL(compiled).href);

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
  assert.equal(expandReplacement('Part($1, "$&", $$)', ["Subtotal(22)", "22"], true), 'Part(22, "Subtotal(22)", $)');
});

check("a plain replacement is taken as written", () => {
  assert.equal(expandReplacement("Part($1)\\n", ["Subtotal(1)"], false), "Part($1)\\n");
});

check("\\t and \\n are a tab and a line break; a group that does not exist stays as typed", () => {
  assert.equal(expandReplacement("$1\\t=\\n$2$10", ["total =", "total"], true), "total\t=\n$2total0");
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

check("positionAfterReplacement advances past single-line, empty, and multi-line replacements", () => {
  assert.deepEqual(positionAfterReplacement(3, 5, "fooBar"), { lineNumber: 3, column: 11 });
  assert.deepEqual(positionAfterReplacement(3, 5, ""), { lineNumber: 3, column: 5 });
  assert.deepEqual(positionAfterReplacement(3, 5, "a\nb"), { lineNumber: 4, column: 2 });
  assert.deepEqual(positionAfterReplacement(3, 5, "a\r\nb\r\n"), { lineNumber: 5, column: 1 });
});

await rm(scratch, { recursive: true, force: true });
console.log(failed === 0 ? "\nsearchreplace: all passed" : `\nsearchreplace: ${failed} FAILED`);
process.exit(failed === 0 ? 0 : 1);
