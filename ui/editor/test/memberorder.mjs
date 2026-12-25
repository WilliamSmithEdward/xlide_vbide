// The explorer's member orders (#92): as in code, by name, by kind, and a property's legs together
// under every one of them. Called rather than looked at, because the order is the whole behaviour.

import assert from "node:assert/strict";
import { importTsModule } from "./_bundle.mjs";

const { orderMembers } = await importTsModule("src/memberorder.ts", { platform: "neutral" });

let passed = 0;
let failed = 0;
const check = (name, got, want) => {
  try {
    assert.deepEqual(got, want);
    passed++;
    console.log(`ok   ${name}`);
  } catch {
    failed++;
    console.log(
      `FAIL ${name}\n     got  ${JSON.stringify(got)}\n     want ${JSON.stringify(want)}`,
    );
  }
};

const module = [
  { name: "Total", kind: "Property Let", line: 3 },
  { name: "Colour", kind: "Enum", line: 8 },
  { name: "run", kind: "Sub", line: 14 },
  { name: "Point", kind: "Type", line: 20 },
  { name: "Area", kind: "Function", line: 25 },
  { name: "Total", kind: "Property Get", line: 30 },
  { name: "Apply", kind: "Sub", line: 36 },
  { name: "Total", kind: "Property Set", line: 40 },
];
const names = (rows) => rows.map((row) => `${row.kind} ${row.name}`);

check(
  "as in code keeps the written order, a property's legs together where the first stood",
  names(orderMembers(module, "code")),
  [
    "Property Get Total",
    "Property Let Total",
    "Property Set Total",
    "Enum Colour",
    "Sub run",
    "Type Point",
    "Function Area",
    "Sub Apply",
  ],
);

check("by name is alphabetical, ignoring case", names(orderMembers(module, "name")), [
  "Sub Apply",
  "Function Area",
  "Enum Colour",
  "Type Point",
  "Sub run",
  "Property Get Total",
  "Property Let Total",
  "Property Set Total",
]);

check(
  "by kind puts Enums, Types, Subs, Functions, then Properties, each by name",
  names(orderMembers(module, "kind")),
  [
    "Enum Colour",
    "Type Point",
    "Sub Apply",
    "Sub run",
    "Function Area",
    "Property Get Total",
    "Property Let Total",
    "Property Set Total",
  ],
);

const withVis = [
  { name: "Helper", kind: "Sub", line: 2, visibility: "Private" },
  { name: "SharedOp", kind: "Sub", line: 5, visibility: "Friend" },
  { name: "PublicOp", kind: "Sub", line: 8, visibility: "Public" },
  { name: "InternalType", kind: "Type", line: 12, visibility: "Private" },
  { name: "PublicEnum", kind: "Enum", line: 16, visibility: "Public" },
];
check(
  "by visibility puts Public, Friend, then Private, ordered by kind and name within each group",
  names(orderMembers(withVis, "visibility")),
  ["Enum PublicEnum", "Sub PublicOp", "Sub SharedOp", "Type InternalType", "Sub Helper"],
);

const before = JSON.stringify(module);
orderMembers(module, "name");
check("the input is not reordered", JSON.stringify(module), before);

check("a module with nothing in it lists nothing", orderMembers([], "kind"), []);

console.log(`\n${passed}/${passed + failed} passed`);
process.exit(failed === 0 ? 0 : 1);
