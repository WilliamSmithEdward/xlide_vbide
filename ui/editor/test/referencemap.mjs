import assert from "node:assert/strict";
import { build } from "esbuild";
import { mkdtemp, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { fileURLToPath, pathToFileURL } from "node:url";
import path from "node:path";

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const scratch = await mkdtemp(path.join(tmpdir(), "xlide-refmap-"));
const compiled = path.join(scratch, "referencemap.mjs");
await build({
  entryPoints: [path.join(root, "src/referencemap.ts")],
  outfile: compiled,
  bundle: true,
  format: "esm",
  platform: "node",
  logLevel: "silent",
});

try {
  const mod = await import(pathToFileURL(compiled).href);

  const sample = {
    project: "Sales.xlsm",
    modules: [
      { name: "ModMain", kind: "Standard" },
      { name: "ModHelper", kind: "Standard" },
    ],
    procedures: [
      {
        module: "ModMain",
        name: "Run",
        kind: "Sub",
        visibility: "Public",
        line: 1,
        isEventHandler: false,
      },
      {
        module: "ModMain",
        name: "LocalStep",
        kind: "Sub",
        visibility: "Private",
        line: 10,
        isEventHandler: false,
      },
      {
        module: "ModHelper",
        name: "FormatRow",
        kind: "Function",
        visibility: "Public",
        line: 1,
        isEventHandler: false,
      },
      {
        module: "ModHelper",
        name: "Orphan",
        kind: "Sub",
        visibility: "Public",
        line: 12,
        isEventHandler: false,
      },
    ],
    edges: [
      {
        fromModule: "ModMain",
        fromProcedure: "Run",
        toModule: "ModHelper",
        toProcedure: "FormatRow",
        line: 3,
        crossModule: true,
      },
      {
        fromModule: "ModMain",
        fromProcedure: "Run",
        toModule: "ModMain",
        toProcedure: "LocalStep",
        line: 4,
        crossModule: false,
      },
    ],
  };

  const md = mod.formatReferenceMap(sample, {
    format: "markdown",
    crossModuleOnly: true,
    includeUnreferenced: true,
  });
  assert.ok(md.includes("# Reference Map: Sales.xlsm"));
  assert.ok(md.includes("`ModHelper.FormatRow`"));
  assert.ok(!md.includes("`ModMain.LocalStep`"));
  assert.ok(md.includes("## Unreferenced Procedures"));
  assert.ok(md.includes("`ModHelper.Orphan`"));
  console.log("ok   Markdown formatter respects crossModuleOnly and includeUnreferenced");

  const mmd = mod.formatReferenceMap(sample, {
    format: "mermaid",
    crossModuleOnly: false,
    includeUnreferenced: false,
  });
  assert.ok(mmd.startsWith("flowchart LR"));
  assert.ok(
    mmd.includes('ModMain__Run["ModMain.Run"] --> ModHelper__FormatRow["ModHelper.FormatRow"]'),
  );
  assert.ok(
    mmd.includes('ModMain__Run["ModMain.Run"] --> ModMain__LocalStep["ModMain.LocalStep"]'),
  );
  console.log("ok   Mermaid formatter emits valid flowchart LR edges");

  const json = JSON.parse(
    mod.formatReferenceMap(sample, {
      format: "json",
      crossModuleOnly: true,
      includeUnreferenced: true,
    }),
  );
  assert.equal(json.edges.length, 1);
  assert.equal(json.unreferencedProcedures.length, 2);
  console.log("ok   JSON formatter emits structured edges and unreferenced procedures");

  const csv = mod.formatReferenceMap(sample, {
    format: "csv",
    crossModuleOnly: true,
    includeUnreferenced: false,
  });
  assert.ok(csv.includes("FromModule,FromProcedure,ToModule,ToProcedure,Line,CrossModule"));
  assert.ok(csv.includes("ModMain,Run,ModHelper,FormatRow,3,true"));
  console.log("ok   CSV formatter emits header and call rows");
} finally {
  await rm(scratch, { recursive: true, force: true });
}
