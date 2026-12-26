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

// Unicode whole-word replacement across Japanese, German, Cyrillic, Arabic, and combining marks.
const unicodeMods = [
  {
    project: "Intl.xlsm",
    module: "ModIntl",
    source: [
      "Dim 売上 As Long",
      "売上合計 = 売上 + 1",
      "Übersicht = Übersicht2 + 1",
      "Call Сумма(Сумма_2)",
      "المجموع = المجموع_الفرعي + 1",
      "Dim e\u0301tape As Long",
    ].join("\n"),
  },
];

const jpPlan = planProjectReplace(unicodeMods, "売上", "実績", { wholeWord: true });
assert.equal(jpPlan.matches.length, 2);
assert.equal(jpPlan.matches[0].after, "Dim 実績 As Long");
assert.equal(jpPlan.matches[1].after, "売上合計 = 実績 + 1");

const dePlan = planProjectReplace(unicodeMods, "Übersicht", "Bericht", { wholeWord: true });
assert.equal(dePlan.matches.length, 1);
assert.equal(dePlan.matches[0].after, "Bericht = Übersicht2 + 1");

const ruPlan = planProjectReplace(unicodeMods, "Сумма", "Итог", { wholeWord: true });
assert.equal(ruPlan.matches.length, 1);
assert.equal(ruPlan.matches[0].after, "Call Итог(Сумма_2)");

const arPlan = planProjectReplace(unicodeMods, "المجموع", "الإجمالي", { wholeWord: true });
assert.equal(arPlan.matches.length, 1);
assert.equal(arPlan.matches[0].after, "الإجمالي = المجموع_الفرعي + 1");

const nfdPlan = planProjectReplace(unicodeMods, "e\u0301tape", "phase", { wholeWord: true });
assert.equal(nfdPlan.matches.length, 1);
assert.equal(nfdPlan.matches[0].after, "Dim phase As Long");

console.log("projectreplace.mjs: all assertions passed");
