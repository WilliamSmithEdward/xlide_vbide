// The folder view's arithmetic, tested by calling it.
//
// The live suite proves the annotations reach the tree; this proves what the tree DOES with
// them - merging, sorting, the unannotated root, the ancestors a follow has to unfold - one
// failing assertion at a time rather than one screenshot at a time.

import assert from "node:assert/strict";
import { importTsModule } from "./_bundle.mjs";

const { buildFolderTree, allFolders, ancestorPaths, folderSegments } =
  await importTsModule("src/foldertree.ts");
const {
  buildTypeGroups,
  isPersonalWorkbook,
  moduleOrder,
  kindFolderName,
  kindFolderLabelKey,
  orderExplorerProjects,
  typeGroupIdOf,
  typeGroupLabelKey,
} = await importTsModule("src/explorer.ts");

const checks = [];
function check(name, fn) {
  checks.push({ name, fn });
}

const byName = (a, b) => a.name.localeCompare(b.name);
const names = (modules) => modules.map((one) => one.name);

check("an unannotated module sits at the root", () => {
  const tree = buildFolderTree([{ name: "Loose" }, { name: "Also", folder: null }], byName);
  assert.deepEqual(names(tree.modules), ["Also", "Loose"]);
  assert.deepEqual(tree.folders, []);
});

check("a dotted path makes a folder inside a folder", () => {
  const tree = buildFolderTree([{ name: "Ledger", folder: "Accounts.Ledger" }], byName);
  assert.equal(tree.folders.length, 1);
  const accounts = tree.folders[0];
  assert.equal(accounts.name, "Accounts");
  assert.equal(accounts.path, "Accounts");
  assert.deepEqual(accounts.modules, []);
  const ledger = accounts.folders[0];
  assert.equal(ledger.path, "Accounts.Ledger");
  assert.deepEqual(names(ledger.modules), ["Ledger"]);
});

check("two spellings of one folder are one folder, called what the first module called it", () => {
  const tree = buildFolderTree(
    [
      { name: "Helpers", folder: "Shared" },
      { name: "Tools", folder: "shared" },
      { name: "Inner", folder: "SHARED.Deep" },
    ],
    byName,
  );
  assert.equal(tree.folders.length, 1);
  assert.equal(tree.folders[0].name, "Shared");
  assert.deepEqual(names(tree.folders[0].modules), ["Helpers", "Tools"]);
  assert.equal(tree.folders[0].folders[0].path, "Shared.Deep");
});

check("folders sort by name without regard to case, and modules by the order given", () => {
  const tree = buildFolderTree(
    [
      { name: "b", folder: "zeta" },
      { name: "a", folder: "Alpha" },
      { name: "c", folder: "beta" },
      { name: "Z", folder: "Alpha" },
      { name: "Y", folder: "Alpha" },
    ],
    (x, y) => y.name.localeCompare(x.name),
  );
  assert.deepEqual(
    tree.folders.map((folder) => folder.name),
    ["Alpha", "beta", "zeta"],
  );
  assert.deepEqual(names(tree.folders[0].modules), ["Z", "Y", "a"]);
});

check("a path with loose dots and spaces is read by its segments", () => {
  assert.deepEqual(folderSegments(" A . B .. C "), ["A", "B", "C"]);
  assert.deepEqual(folderSegments(""), []);
  assert.deepEqual(folderSegments(null), []);
  const tree = buildFolderTree([{ name: "M", folder: ".A..B." }], byName);
  assert.equal(tree.folders[0].folders[0].path, "A.B");
});

check("every folder is listed parents first", () => {
  const tree = buildFolderTree(
    [
      { name: "M", folder: "A.B.C" },
      { name: "N", folder: "A.D" },
      { name: "O", folder: "Z" },
    ],
    byName,
  );
  assert.deepEqual(
    allFolders(tree).map((folder) => folder.path),
    ["A", "A.B", "A.B.C", "A.D", "Z"],
  );
});

check("the ancestors of a path are the paths a follow unfolds", () => {
  assert.deepEqual(ancestorPaths("Accounts.Billing.Reminders"), [
    "Accounts",
    "Accounts.Billing",
    "Accounts.Billing.Reminders",
  ]);
  assert.deepEqual(ancestorPaths(null), []);
});

check("moduleOrder sorts alphabetically across kinds for name, and by kind for kind/code", () => {
  const modules = [
    { name: "Zebra", kind: 1 },
    { name: "Beta", kind: 2 },
    { name: "Alpha", kind: 1 },
    { name: "Sheet1", kind: 100 },
    { name: "EntryForm", kind: 3 },
  ];
  assert.deepEqual(names([...modules].sort(moduleOrder("name"))), [
    "Alpha",
    "Beta",
    "EntryForm",
    "Sheet1",
    "Zebra",
  ]);
  assert.deepEqual(names([...modules].sort(moduleOrder("kind"))), [
    "Sheet1",
    "EntryForm",
    "Alpha",
    "Zebra",
    "Beta",
  ]);
  assert.deepEqual(names([...modules].sort(moduleOrder("code"))), [
    "Sheet1",
    "EntryForm",
    "Alpha",
    "Zebra",
    "Beta",
  ]);
});

check("kindFolderName maps component kinds to default folder labels", () => {
  assert.equal(kindFolderName(100), "Documents");
  assert.equal(kindFolderName(3), "Forms");
  assert.equal(kindFolderName(1), "Modules");
  assert.equal(kindFolderName(2), "Class Modules");
  assert.equal(kindFolderName(11), "Designers");
  assert.equal(kindFolderLabelKey("Documents"), "ui.vbide.explorer.folder.documents");
  assert.equal(kindFolderLabelKey("Forms"), "ui.vbide.explorer.folder.forms");
  assert.equal(kindFolderLabelKey("Modules"), "ui.vbide.explorer.folder.modules");
  assert.equal(kindFolderLabelKey("Class Modules"), "ui.vbide.explorer.folder.classModules");
  assert.equal(kindFolderLabelKey("Designers"), "ui.vbide.explorer.folder.designers");
  assert.equal(kindFolderLabelKey("UserCustomFolder"), null);
});

check("typeGroupIdOf and typeGroupLabelKey map component kinds and Office hosts (#631)", () => {
  assert.equal(typeGroupIdOf(100), "documents");
  assert.equal(typeGroupIdOf(3), "forms");
  assert.equal(typeGroupIdOf(11), "designers");
  assert.equal(typeGroupIdOf(1), "modules");
  assert.equal(typeGroupIdOf(2), "classModules");
  assert.equal(typeGroupIdOf(99), "modules");

  assert.equal(typeGroupLabelKey("documents", "excel"), "ui.vbide.explorer.typeGroup.excelObjects");
  assert.equal(typeGroupLabelKey("documents", "word"), "ui.vbide.explorer.typeGroup.wordObjects");
  assert.equal(
    typeGroupLabelKey("documents", "powerpoint"),
    "ui.vbide.explorer.typeGroup.powerpointObjects",
  );
  assert.equal(
    typeGroupLabelKey("documents", "access"),
    "ui.vbide.explorer.typeGroup.accessObjects",
  );
  assert.equal(
    typeGroupLabelKey("documents", "outlook"),
    "ui.vbide.explorer.typeGroup.outlookObjects",
  );
  assert.equal(typeGroupLabelKey("documents", "visio"), "ui.vbide.explorer.typeGroup.visioObjects");
  assert.equal(
    typeGroupLabelKey("documents", "project"),
    "ui.vbide.explorer.typeGroup.projectObjects",
  );
  assert.equal(
    typeGroupLabelKey("documents", "other"),
    "ui.vbide.explorer.typeGroup.documentObjects",
  );
  assert.equal(typeGroupLabelKey("documents", null), "ui.vbide.explorer.typeGroup.documentObjects");
  assert.equal(typeGroupLabelKey("forms", "excel"), "ui.vbide.explorer.folder.forms");
  assert.equal(typeGroupLabelKey("designers", "excel"), "ui.vbide.explorer.folder.designers");
  assert.equal(typeGroupLabelKey("modules", "excel"), "ui.vbide.explorer.folder.modules");
  assert.equal(typeGroupLabelKey("classModules", "excel"), "ui.vbide.explorer.folder.classModules");
});

check(
  "buildTypeGroups arranges components in VBE type order and omits empty buckets (#631)",
  () => {
    const components = [
      { name: "clsBeta", kind: 2, folder: "Domain.Models" },
      { name: "modZebra", kind: 1, folder: "Core" },
      { name: "Sheet2", kind: 100, caption: "Summary" },
      { name: "frmLogin", kind: 3 },
      { name: "ThisWorkbook", kind: 100 },
      { name: "modAlpha", kind: 1 },
      { name: "clsAlpha", kind: 2 },
      { name: "Sheet1", kind: 100, caption: "Data" },
    ];

    const byCode = buildTypeGroups(components, "code");
    assert.deepEqual(
      byCode.map((g) => [g.id, names(g.components)]),
      [
        ["documents", ["Sheet1", "Sheet2", "ThisWorkbook"]],
        ["forms", ["frmLogin"]],
        ["modules", ["modAlpha", "modZebra"]],
        ["classModules", ["clsAlpha", "clsBeta"]],
      ],
    );

    // Even under "name" sort, type buckets stay in canonical VBE order while members sort A-Z inside each bucket.
    const byNameSort = buildTypeGroups(components, "name");
    assert.deepEqual(
      byNameSort.map((g) => [g.id, names(g.components)]),
      [
        ["documents", ["Sheet1", "Sheet2", "ThisWorkbook"]],
        ["forms", ["frmLogin"]],
        ["modules", ["modAlpha", "modZebra"]],
        ["classModules", ["clsAlpha", "clsBeta"]],
      ],
    );

    // Empty buckets (such as forms, designers, classModules) are omitted.
    const docsAndModsOnly = buildTypeGroups(
      [
        { name: "Helpers", kind: 1 },
        { name: "ThisWorkbook", kind: 100 },
      ],
      "code",
    );
    assert.deepEqual(
      docsAndModsOnly.map((g) => g.id),
      ["documents", "modules"],
    );
  },
);

check("orderExplorerProjects places ignored projects after active projects (#562)", () => {
  const projects = [
    { name: "AddInIgnored.xlam", ignored: true },
    { name: "PERSONAL.XLSB", ignored: false },
    { name: "ActiveBookA.xlsm", ignored: false },
    { name: "IgnoredBookB.xlsm", ignored: true },
    { name: "ActiveBookC.xlsm", ignored: false },
  ];
  assert.deepEqual(
    orderExplorerProjects(projects, "pinToBottom").map((p) => p.name),
    [
      "ActiveBookA.xlsm",
      "ActiveBookC.xlsm",
      "AddInIgnored.xlam",
      "IgnoredBookB.xlsm",
      "PERSONAL.XLSB",
    ],
  );
  assert.deepEqual(
    orderExplorerProjects(projects, "noChange").map((p) => p.name),
    [
      "PERSONAL.XLSB",
      "ActiveBookA.xlsm",
      "ActiveBookC.xlsm",
      "AddInIgnored.xlam",
      "IgnoredBookB.xlsm",
    ],
  );
  assert.deepEqual(
    orderExplorerProjects(projects, "hidden").map((p) => p.name),
    ["ActiveBookA.xlsm", "ActiveBookC.xlsm", "AddInIgnored.xlam", "IgnoredBookB.xlsm"],
  );
});

check(
  "orderExplorerProjects applies startup/personal mode to any XLSTART or Word startup project (#566)",
  () => {
    assert.equal(isPersonalWorkbook({ name: "personal.xlsm", startup: true }), true);
    assert.equal(isPersonalWorkbook({ name: "MyTools.xlam", startup: true }), true);
    assert.equal(isPersonalWorkbook({ name: "Normal.dotm", startup: true }), true);
    assert.equal(isPersonalWorkbook({ name: "personal.xlsm", startup: false }), false);
    assert.equal(isPersonalWorkbook({ name: "PERSONAL.XLSB" }), true);
    assert.equal(isPersonalWorkbook({ name: "PERSONAL.XLS" }), true);

    const projects = [
      { name: "personal.xlsm", ignored: false, startup: true },
      { name: "Ignored.xlsm", ignored: true, startup: false },
      { name: "MyTools.xlam", ignored: false, startup: true },
      { name: "Budget.xlsm", ignored: false, startup: false },
    ];
    assert.deepEqual(
      orderExplorerProjects(projects, "pinToBottom").map((p) => p.name),
      ["Budget.xlsm", "Ignored.xlsm", "personal.xlsm", "MyTools.xlam"],
    );
    assert.deepEqual(
      orderExplorerProjects(projects, "hidden").map((p) => p.name),
      ["Budget.xlsm", "Ignored.xlsm"],
    );
    assert.deepEqual(
      orderExplorerProjects(projects, "noChange").map((p) => p.name),
      ["personal.xlsm", "MyTools.xlam", "Budget.xlsm", "Ignored.xlsm"],
    );
  },
);

let failures = 0;
for (const { name, fn } of checks) {
  try {
    await fn();
    console.log(`ok   ${name}`);
  } catch (error) {
    failures++;
    console.error(`FAIL ${name}`);
    console.error(`     ${error.message}`);
  }
}

console.log(`${checks.length - failures}/${checks.length} passed`);
if (failures > 0) {
  process.exitCode = 1;
}
