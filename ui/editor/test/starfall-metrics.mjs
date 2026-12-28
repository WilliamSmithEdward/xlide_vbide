// Milestone 0 & 1 regression checks and DRY metrics for the StarfallCSS migration (#513).

import assert from "node:assert/strict";
import { execFileSync } from "node:child_process";
import { existsSync, readdirSync, readFileSync } from "node:fs";
import { readFile } from "node:fs/promises";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { compileStarfall } from "starfallcss";

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const sfDir = path.join(root, "src/starfall");
const sfEntry = path.join(sfDir, "index.sf.css");
const sfSource = await readFile(sfEntry, "utf8");

// 0. Legacy styles.css is completely retired (100% StarfallCSS adoption, #513 Milestone 9).
assert.equal(
  existsSync(path.join(root, "src/styles.css")),
  false,
  "Legacy src/styles.css must remain deleted; author all UI styles in src/starfall/*.sf.css",
);

// 0b. Zero !important across all .sf.css modules (StarfallCSS 1.7 includeHiddenReset handles [hidden]),
//     every .sf.css module stays under 1,000 lines, and every declared @macro is used.
const MAX_SF_MODULE_LINES = 1000;
const sfModuleFiles = readdirSync(sfDir)
  .filter((f) => f.endsWith(".sf.css"))
  .sort();
let sfImportantCount = 0;
const declaredMacros = new Set();
const usedMacros = new Set();
for (const file of sfModuleFiles) {
  const text = readFileSync(path.join(sfDir, file), "utf8");
  const lineCount = text.split(/\r?\n/).length;
  assert.ok(
    lineCount < MAX_SF_MODULE_LINES,
    `${file} must stay under ${MAX_SF_MODULE_LINES} lines (found ${lineCount}); split into focused modules`,
  );
  for (const m of text.matchAll(/@macro\s+([\w-]+)/g)) {
    declaredMacros.add(m[1]);
  }
  for (const m of text.matchAll(/@include\s+([\w-]+)/g)) {
    usedMacros.add(m[1]);
  }
  if (file !== "tokens.sf.css" && file !== "base.sf.css") {
    for (const m of text.matchAll(/var\((--vscode-[a-z0-9-]+)/gi)) {
      assert.fail(
        `${file} references raw ${m[1]} directly; bridge it through tokens.sf.css as a $color.* or $font.* token`,
      );
    }
  }
  const hits = text.match(/!important/g) || [];
  assert.equal(
    hits.length,
    0,
    `${file} must have zero !important declarations (found ${hits.length})`,
  );
  sfImportantCount += hits.length;
}
for (const macroName of declaredMacros) {
  assert.ok(
    usedMacros.has(macroName),
    `Declared StarfallCSS @macro '${macroName}' is unused; remove dead macros`,
  );
}

// 1. StarfallCSS entry stylesheet compiles with zero diagnostics (using @theme bridge & 1.7 resets).
const compiled = compileStarfall(sfSource, {
  file: sfEntry,
  includeReset: false,
  includeHiddenReset: true,
  includeFocusReset: true,
  includeTheme: true,
  includeDefaultDarkTheme: false,
  rtlSelector: "attr",
  treeShakeStdlib: true,
  imports: (specifier, fromFile) => {
    const baseDir = fromFile ? path.dirname(fromFile) : path.dirname(sfEntry);
    return readFileSync(path.resolve(baseDir, specifier), "utf8");
  },
});

assert.equal(
  compiled.diagnostics.length,
  0,
  `Expected zero StarfallCSS diagnostics, got: ${JSON.stringify(compiled.diagnostics)}`,
);
assert.ok(
  compiled.css.includes("[hidden]") && compiled.css.includes("--sf-color-focus"),
  "Compiled StarfallCSS output must include native 1.7 [hidden] and :focus-visible resets",
);

// 2. Semantic @theme bridge binds StarfallCSS theme variables to XLIDE's --vscode-* / --xl-* tokens
//    and emits semantic --sf-z-* layering tokens.
for (const [sfVar, xlVar] of [
  ["--sf-color-bg", "--vscode-editor-background"],
  ["--sf-color-surface", "--vscode-sideBar-background"],
  ["--sf-color-fg", "--vscode-foreground"],
  ["--sf-color-text", "--vscode-foreground"],
  ["--sf-color-border", "--vscode-panel-border"],
  ["--sf-color-brand", "--vscode-button-background"],
  ["--sf-color-primary", "--vscode-textLink-foreground"],
  ["--sf-color-accent", "--vscode-focusBorder"],
  ["--sf-color-menu-selection-bg", "--vscode-menu-selectionBackground"],
  ["--sf-color-danger", "--vscode-errorForeground"],
]) {
  assert.ok(
    compiled.css.includes(sfVar) && compiled.css.includes(xlVar),
    `Expected token bridge ${sfVar} -> ${xlVar} in compiled StarfallCSS output`,
  );
}
for (const zVar of [
  "--sf-z-base",
  "--sf-z-splitter",
  "--sf-z-dialog",
  "--sf-z-modal",
  "--sf-z-dropdown",
  "--sf-z-theme-picker",
]) {
  assert.ok(compiled.css.includes(zVar), `Expected semantic z-index token ${zVar} in compiled CSS`);
}

// 2b. Core DRY templates are registered and emit layered selectors.
for (const expectedTemplate of [
  "xl-truncate",
  "xl-focus-ring",
  "xl-focus-ring-outer",
  "xl-btn",
  "xl-field",
  "xl-select",
  "xl-section-head",
  "xl-icon-btn",
  "xl-list-row",
  "xl-badge",
  "xl-toolbar",
  "xl-menubar",
  "xl-brand",
  "xl-toolbar-strip",
  "xl-toolbar-btn",
  "xl-toolbar-divider",
  "xl-statusbar",
  "xl-dock",
  "xl-splitter",
  "xl-dock-split",
  "xl-dock-cell",
  "xl-dock-group",
  "xl-drop-overlay",
  "xl-drag-dim",
  "xl-drop-compass",
  "xl-panel",
  "xl-panel-list",
  "xl-panel-tab",
  "xl-panel-bar",
  "xl-subgrid-table",
  "xl-panel-empty",
  "xl-panel-more",
  "xl-prop-header",
  "xl-prop-row",
  "xl-outline-row",
  "xl-immediate-log",
  "xl-immediate-banner",
  "xl-immediate-buffer",
  "xl-modal-backdrop",
  "xl-modal-card",
  "xl-modal-close",
  "xl-resize-handle",
  "xl-menu-dropdown",
  "xl-search-widget",
  "xl-objbrowser",
  "xl-designer-view",
  "xl-pq-shell",
  "xl-color-pill",
  "xl-theme-picker",
  "xl-tag-select-popup",
  "xl-prop-options",
  "xl-colour-picker",
  "xl-editor-group",
  "xl-drag-ghost",
  "xl-empty-view",
  "xl-code-bar",
  "xl-tabbar",
  "xl-pq-codebar",
  "xl-tag-pill",
  "xl-scm-split",
  "xl-settings-card",
  "xl-codestyle-card",
  "xl-sync-card",
  "xl-changes-split",
  "xl-pq-preview",
  "xl-pq-inspector",
  "xl-designer-notice",
]) {
  assert.ok(
    compiled.templates.includes(expectedTemplate),
    `Expected Milestone 2 primitive template '${expectedTemplate}' in StarfallCSS AST`,
  );
}

// 3. Built dist/editor.css includes the StarfallCSS cascade layer declaration.
const builtCss = await readFile(path.join(root, "dist/editor.css"), "utf8");
assert.ok(
  builtCss.includes(
    "@layer sf.reset,sf.tokens,sf.templates,sf.slots,sf.variants,sf.utilities,sf.states,sf.overrides",
  ) ||
    builtCss.includes(
      "@layer sf.reset, sf.tokens, sf.templates, sf.slots, sf.variants, sf.utilities, sf.states, sf.overrides",
    ),
  "Built dist/editor.css must declare the 8-tier StarfallCSS @layer stack",
);

// 4. Run StarfallCSS strict CLI validator (`starfall check --strict --json`) per AgentImplementation.md.
const sfPkg = JSON.parse(
  readFileSync(path.join(root, "node_modules", "starfallcss", "package.json"), "utf8"),
);
const starfallBin = path.resolve(
  root,
  "node_modules",
  "starfallcss",
  typeof sfPkg.bin === "string" ? sfPkg.bin : sfPkg.bin.starfall,
);
const strictOut = execFileSync(process.execPath, [starfallBin, "check", "--strict", "--json"], {
  cwd: root,
  encoding: "utf8",
});
const strictReport = JSON.parse(strictOut);
assert.equal(
  strictReport.ok,
  true,
  `starfall check --strict failed: ${JSON.stringify(strictReport.diagnostics ?? strictReport)}`,
);
assert.equal(
  strictReport.diagnostics.length,
  0,
  "starfall check --strict must report 0 diagnostics",
);
assert.equal(strictReport.conflicts.length, 0, "starfall check --strict must report 0 conflicts");

// 4b. Verify all .sf.css modules pass `starfall format --check`.
execFileSync(process.execPath, [starfallBin, "format", "--check", "src/starfall"], {
  cwd: root,
  encoding: "utf8",
});

// 4c. Verify strict generated TypeScript definitions stay fresh (`starfall types --check`)
//     and emit the StarfallCSS 1.8 `starfallcss/helper` SfHelperRegistry augmentation.
execFileSync(
  process.execPath,
  [starfallBin, "types", "--out", "src/starfall/types.d.ts", "--check"],
  { cwd: root, encoding: "utf8" },
);
const generatedTypes = readFileSync(path.join(sfDir, "types.d.ts"), "utf8");
assert.ok(
  generatedTypes.includes("declare module 'starfallcss/helper'") &&
    generatedTypes.includes("interface SfHelperRegistry"),
  "src/starfall/types.d.ts must emit StarfallCSS 1.8 SfHelperRegistry module augmentation",
);

// 4d. Verify CSS size budget thresholds (`starfall audit --budget --json`).
const budgetOut = execFileSync(process.execPath, [starfallBin, "audit", "--budget", "--json"], {
  cwd: root,
  encoding: "utf8",
});
const budgetReport = JSON.parse(budgetOut);
assert.equal(
  budgetReport.ok,
  true,
  `starfall audit --budget failed: ${JSON.stringify(budgetReport.budget?.violations ?? budgetReport)}`,
);

// 4e. Verify semantic z-index stacking audit (`starfall audit --z-index --json`, StarfallCSS 1.8.3+
//     separates CSS keywords like `auto` into keywordCount so rawCount stays strictly 0).
const zIndexOut = execFileSync(process.execPath, [starfallBin, "audit", "--z-index", "--json"], {
  cwd: root,
  encoding: "utf8",
});
const zIndexReport = JSON.parse(zIndexOut);
assert.equal(zIndexReport.ok, true, `starfall audit --z-index failed: ${zIndexOut}`);
assert.equal(
  zIndexReport.zIndex.rawCount,
  0,
  `Expected 0 raw numeric z-index declarations, got ${zIndexReport.zIndex.rawCount}`,
);
assert.equal(
  zIndexReport.zIndex.collisions.length,
  0,
  `Unexpected z-index collisions: ${JSON.stringify(zIndexReport.zIndex.collisions)}`,
);
assert.ok(
  zIndexReport.zIndex.tokenCount >= 40,
  `Expected >= 40 tokenized z-index rules, got ${zIndexReport.zIndex.tokenCount}`,
);

// 4f. Verify WCAG 2.1 AA theme contrast across all configured contrastThemesFile palettes.
const contrastOut = execFileSync(process.execPath, [starfallBin, "contrast", "--theme", "--json"], {
  cwd: root,
  encoding: "utf8",
});
const contrastReport = JSON.parse(contrastOut);
assert.equal(contrastReport.ok, true, `starfall contrast --theme failed: ${contrastOut}`);
assert.ok(
  Array.isArray(contrastReport.checks) && contrastReport.checks.length >= 100,
  `Expected >= 100 audited contrast pairs across themes, got ${contrastReport.checks?.length ?? 0}`,
);

// 5. Report final StarfallCSS modular metrics.
console.log(
  `starfall-metrics: 0 diagnostics, ${compiled.templates.length} template(s), ` +
    `${sfModuleFiles.length} .sf.css module(s), ` +
    `strict-check=${strictReport.scannedFiles} files ok, ` +
    `budget=${budgetReport.budget.rawKb}KB/${budgetReport.budget.gzipKb}KB gzip, ` +
    `z-index=0 raw/${zIndexReport.zIndex.tokenCount} tokens/${zIndexReport.zIndex.keywordCount} kw, ` +
    `contrast=${contrastReport.checks.length} pairs ok, ` +
    `legacy styles.css=0 lines (retired), ` +
    `sf !important=${sfImportantCount} (0 in source), ` +
    `dist/editor.css=${builtCss.length} bytes`,
);
