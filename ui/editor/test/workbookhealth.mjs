import assert from "node:assert/strict";
import { build } from "esbuild";
import { mkdtemp, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import path from "node:path";
import { fileURLToPath, pathToFileURL } from "node:url";

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const scratch = await mkdtemp(path.join(tmpdir(), "xlide-health-"));
const compiled = path.join(scratch, "workbookhealth.mjs");
await build({
  entryPoints: [path.join(root, "src/workbookhealth.ts")],
  outfile: compiled,
  bundle: true,
  format: "esm",
  platform: "node",
  logLevel: "silent",
});

try {
  const { computeWorkbookHealth } = await import(pathToFileURL(compiled).href);

  const report = computeWorkbookHealth(
    [
      {
        name: "Book1.xlsm",
        components: [
          {
            name: "Module1",
            procedures: [
              { name: "Run", line: 3 },
              { name: "Calc", line: 10 },
            ],
          },
          { name: "Module2", procedures: [{ name: "Helper", line: 1 }] },
        ],
      },
    ],
    [
      {
        project: "Book1.xlsm",
        module: "Module2",
        line: 4,
        severity: "error",
        code: "type-mismatch",
        message: "Bad",
      },
      {
        project: "Book1.xlsm",
        module: "Module1",
        line: 2,
        severity: "warning",
        code: "option-explicit-missing",
        message: "Missing",
      },
      {
        project: "Book1.xlsm",
        module: "Module1",
        line: 12,
        severity: "info",
        code: "variable-never-read",
        message: "Unused",
      },
    ],
  );

  assert.equal(report.projectCount, 1);
  assert.equal(report.moduleCount, 2);
  assert.equal(report.procedureCount, 3);
  assert.equal(report.errorCount, 1);
  assert.equal(report.warningCount, 1);
  assert.equal(report.infoCount, 1);
  assert.equal(report.unusedCount, 1);
  assert.equal(report.missingOptionExplicitCount, 1);
  assert.equal(report.score, 90);
  assert.equal(report.hotspots[0].module, "Module2");
  assert.equal(report.hotspots[1].module, "Module1");
  console.log(
    "ok   computeWorkbookHealth aggregates counts, unused/Option Explicit metrics, score, and hotspots",
  );
} finally {
  await rm(scratch, { recursive: true, force: true });
}
