// Runs the properties in properties.ts: the formatter, the procedure scanner and the tokenizer
// over generated module text.
//
// Each property runs a hundred times here. XLIDE_PROPERTY_RUNS raises that, which is what the Fuzz
// workflow does. A failure prints the smallest input fast-check found that breaks the property;
// that input becomes a case in the reader's own suite.
//
// monaco's API entry is stubbed the way format.mjs and tokenizer.mjs stub it; the Monarch
// compiler and lexer are monaco's own files, as in tokenizer.mjs.

import { importTsModule, monacoMonarchDir, stubMonacoPlugin, xlideSpecAlias } from "./_bundle.mjs";

const numRuns = Number(process.env.XLIDE_PROPERTY_RUNS ?? 100);
// A failure prints its seed; XLIDE_PROPERTY_SEED replays that run.
const seed =
  process.env.XLIDE_PROPERTY_SEED === undefined
    ? undefined
    : Number(process.env.XLIDE_PROPERTY_SEED);

const { properties } = await importTsModule("test/properties.ts", {
  alias: {
    ...xlideSpecAlias,
    // monaco's package exports do not reach its Monarch modules, so they are named by path.
    "monaco-monarch": monacoMonarchDir,
  },
  plugins: [stubMonacoPlugin({ filter: /^monaco-editor\/editor\/editor\.api\.js$/ })],
});

let failures = 0;
const checks = properties(numRuns, seed);
for (const { name, run } of checks) {
  try {
    run();
    console.log(`ok   ${name}`);
  } catch (error) {
    failures++;
    console.error(`FAIL ${name}`);
    console.error(`     ${error.message.split("\n").join("\n     ")}`);
  }
}

console.log(`${checks.length - failures}/${checks.length} passed, ${numRuns} runs each`);
if (failures > 0) {
  process.exitCode = 1;
}
