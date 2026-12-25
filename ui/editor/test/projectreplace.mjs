import assert from "node:assert/strict";
import { applyProjectReplacePlan, planProjectReplace } from "../src/projectreplace.ts";

const mods = [
  {
    project: "Sales.xlsm",
    module: "ModA",
    source: [
      "Option Explicit",
      'ActiveSheet.Range("A1").Value = 1',
      'ActiveSheet.Range("B2").Value = 2',
    ].join("\r\n"),
  },
  {
    project: "Sales.xlsm",
    module: "ModB",
    source: ["Option Explicit", 'ActiveSheet.Range("C3").Value = 3'].join("\n"),
  },
];

// Regex capture group replacement
const plan = planProjectReplace(mods, 'ActiveSheet\\.Range\\("([^"]+)"\\)', 'ws.Range("$1")', {
  regex: true,
});
assert.equal(plan.error, undefined);
assert.equal(plan.matches.length, 3);
assert.equal(plan.moduleCount, 2);
assert.equal(plan.matches[0].after, 'ws.Range("A1").Value = 1');

// Selective apply: only select match 0 and match 2 (skip match 1).
const selected = new Set([plan.matches[0].id, plan.matches[2].id]);
const applied = applyProjectReplacePlan(mods, plan, selected);
assert.equal(applied.totalLinesReplaced, 2);
assert.equal(applied.updatedModules.length, 2);
assert.ok(applied.updatedModules[0].source.includes('ws.Range("A1")'));
assert.ok(applied.updatedModules[0].source.includes('ActiveSheet.Range("B2")'));
assert.ok(applied.updatedModules[1].source.includes('ws.Range("C3")'));

// Invalid regex surfaces clean error without throwing.
const bad = planProjectReplace(mods, "[unclosed", "x", { regex: true });
assert.ok(bad.error);
assert.equal(bad.matches.length, 0);

console.log("projectreplace.mjs: all assertions passed");
