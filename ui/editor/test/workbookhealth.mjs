import assert from "node:assert/strict";
import { importTsModule } from "./_bundle.mjs";

const { computeWorkbookHealth } = await importTsModule("src/workbookhealth.ts");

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
