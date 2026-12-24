import assert from "node:assert/strict";
import { build } from "esbuild";
import { mkdtemp, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import path from "node:path";
import { fileURLToPath, pathToFileURL } from "node:url";

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const scratch = await mkdtemp(path.join(tmpdir(), "xlide-breakpoints-"));
const compiled = path.join(scratch, "breakpoints.mjs");
await build({
  entryPoints: [path.join(root, "src/breakpoints.ts")],
  outfile: compiled,
  bundle: true,
  format: "esm",
  platform: "node",
  logLevel: "silent",
});

try {
  const { BreakpointStore } = await import(pathToFileURL(compiled).href);
  const store = new BreakpointStore();
  let changes = 0;
  store.onDidChange(() => {
    changes++;
  });

  store.setForModule("Book1.xlsm", "Module2", [20, 5, 20], (line) => `Line ${line}`);
  store.setForModule("Book1.xlsm", "Module1", [10], (line) => `  Call Work(${line})  `);
  assert.equal(store.count(), 3);
  assert.deepEqual(
    store.all().map((r) => `${r.module}:${r.line}:${r.text}`),
    ["Module1:10:Call Work(10)", "Module2:5:Line 5", "Module2:20:Line 20"],
  );
  assert.equal(changes, 2);

  // Idempotent update emits no duplicate change
  store.setForModule("Book1.xlsm", "Module1", [10], (line) => `  Call Work(${line})  `);
  assert.equal(changes, 2);

  // Removing one breakpoint updates count and order
  store.removeOne("Book1.xlsm", "Module2", 5);
  assert.equal(store.count(), 2);
  assert.equal(changes, 3);

  // Pruning drops closed modules
  store.prune((_proj, mod) => mod === "Module1");
  assert.deepEqual(
    store.all().map((r) => r.module),
    ["Module1"],
  );

  // Clear all empties store
  store.clearAll();
  assert.equal(store.count(), 0);
  console.log("ok   BreakpointStore tracks, sorts, deduplicates, prunes, and clears breakpoints");
} finally {
  await rm(scratch, { recursive: true, force: true });
}
