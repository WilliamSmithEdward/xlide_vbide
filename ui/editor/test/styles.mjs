import assert from "node:assert/strict";
import { readdir, readFile } from "node:fs/promises";
import path from "node:path";
import { fileURLToPath } from "node:url";

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const sfDir = path.join(root, "src/starfall");
const sfFiles = (await readdir(sfDir)).filter((f) => f.endsWith(".sf.css")).sort();
const allSf = (await Promise.all(sfFiles.map((f) => readFile(path.join(sfDir, f), "utf8")))).join(
  "\n",
);
const baseSf = await readFile(path.join(sfDir, "base.sf.css"), "utf8");
const modalsSf = await readFile(path.join(sfDir, "modals.sf.css"), "utf8");

function blockFor(selector, source = allSf) {
  const escaped = selector.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  const match = source.match(new RegExp(`(?:^|\\n)[ \\t]*${escaped}\\s*\\{([^}]*)\\}`, "m"));
  assert.ok(match, `expected CSS rule for ${selector}`);
  return match[1];
}

// 1. HTML [hidden] must always win over author display: flex/grid/block rules.
assert.match(blockFor("[hidden]", baseSf), /display\s*:\s*none\s*!important\s*;/);

// 2. Modal cards must use border-box sizing and keep responsive viewport insets.
assert.match(modalsSf, /@template xl-modal-card[\s\S]*box-sizing\s*:\s*border-box\s*;/);
assert.match(modalsSf, /@template xl-modal-card[\s\S]*max-width\s*:\s*calc\(100vw - 40px\)\s*;/);
assert.match(
  blockFor("#close-confirm-card"),
  /max-width\s*:\s*min\(460px,\s*calc\(100vw - 40px\)\)\s*;/,
);

// 3. Light theme must define readable tokens for git conflicts and blame ghost text.
const lightTheme = blockFor(':root[data-theme="light"]', baseSf);
assert.match(lightTheme, /--vscode-gitDecoration-conflictingResourceForeground\s*:/);
assert.match(lightTheme, /--vscode-editorGhostText-foreground\s*:/);

// 4. Tag-select popup must inherit fixed positioning from xl-menu-dropdown so .dock-body overflow: hidden cannot clip it.
assert.match(allSf, /@template xl-tag-select-popup extends xl-menu-dropdown\b/);
assert.match(modalsSf, /@template xl-menu-dropdown[\s\S]*?position\s*:\s*fixed\s*;/);

// 5. Toolbar summary/project labels must ellipsize on a single line.
for (const selector of [".pq-lineage-link-text", ".pq-inspector-heading"]) {
  const block = blockFor(selector);
  const usesMacro = /@include\s+xl-truncate-rules\(\)\s*;/.test(block);
  if (!usesMacro) {
    assert.match(block, /white-space\s*:\s*nowrap\s*;/, `${selector} nowrap`);
    assert.match(block, /overflow\s*:\s*hidden\s*;/, `${selector} overflow`);
    assert.match(block, /text-overflow\s*:\s*ellipsis\s*;/, `${selector} ellipsis`);
  }
}
const indexHtml = await readFile(path.join(root, "index.html"), "utf8");
assert.match(
  indexHtml,
  /id="bookmarks-summary"[^>]*data-sf="@summary"/,
  "#bookmarks-summary uses StarfallCSS @summary truncation",
);
assert.match(
  indexHtml,
  /id="changes-project"[^>]*data-sf="@project"/,
  "#changes-project uses StarfallCSS @project truncation",
);
assert.match(
  indexHtml,
  /id="scm-project"[^>]*data-sf="@project"/,
  "#scm-project uses StarfallCSS @project truncation",
);

// 6. Power Query modal controls must have disabled, close, and theme-safe contrast rules.
assert.match(blockFor("& .modal-button:disabled", modalsSf), /@include xl-disabled-rules\(\)/);
assert.match(blockFor(".pq-tree-err"), /\$color\.danger-bg/);
assert.match(blockFor(".pq-tree-err.warn"), /color\s*:\s*#ffffff\s*;/);
assert.match(blockFor(".pq-mini-btn.danger:hover"), /color\s*:\s*#ffffff\s*;/);
assert.match(blockFor("& .modal-button.danger", modalsSf), /color\s*:\s*#ffffff\s*;/);
assert.match(blockFor("& .modal-button.danger:hover", modalsSf), /\$color\.error-border/);
assert.ok(
  !allSf.includes("--vscode-symbolIcon-structForeground"),
  "must not rely on undefined structForeground token",
);
assert.ok(
  !allSf.includes("--vscode-inputValidation-warningBorder"),
  "must not rely on undefined warningBorder token",
);

// 7. Context menus must layer above modals so right-click menus inside #pq-modal are visible.
const backdropZ = Number(
  modalsSf.match(/@template xl-modal-backdrop[\s\S]*?z-index\s*:\s*(\d+)/)?.[1] ?? 0,
);
const menuZ = Number(
  modalsSf.match(/@template xl-menu-dropdown[\s\S]*?z-index\s*:\s*(\d+)/)?.[1] ?? 0,
);
assert.ok(
  menuZ > backdropZ,
  `expected xl-menu-dropdown z-index (${menuZ}) > xl-modal-backdrop (${backdropZ})`,
);

// 8. Sticky preview row-number column must stay opaque over scrolling data cells, and drawer collapse must shrink via @layer sf.overrides (zero !important).
assert.ok(
  !/rgba\(/i.test(blockFor(".pq-grid tbody tr:nth-child(even) td.pq-grid-rownum")),
  "sticky # column on even rows must use an opaque background",
);
assert.match(blockFor("#pq-delete-card,\n  #pq-unsaved-card"), /width\s*:\s*min\(460px/);
assert.match(blockFor(".pq-code-preview-drawer"), /grid-row\s*:\s*4\s*;/);
assert.match(
  blockFor(".pq-code-preview-drawer"),
  /height\s*:\s*var\(--pq-drawer-height,\s*\d+px\)\s*;/,
);
assert.match(
  blockFor(".pq-code-preview-drawer:has(> .pq-preview-pane.collapsed)"),
  /height\s*:\s*auto\s*;/,
);

// 9. Inline boot <style> in index.html must stay inside @layer sf.reset so it never overrides
//    StarfallCSS theme grounds (e.g., High Contrast Light on dark Windows OS).
assert.match(
  indexHtml,
  /<style>[\s\S]*?@layer\s+sf\.reset\s*\{[\s\S]*?<\/style>/,
  "index.html inline boot <style> must be wrapped in @layer sf.reset",
);

// 10. Dead CSS class guardrail: every static `.className = "..."` assigned on a non-Starfall
//     element in `src/**/*.ts` must match a selector in StarfallCSS / monaco-bridge.css (or be
//     an explicit JS/semantic marker hook). Catches dead/invented classes like `.bookmarks-empty`
//     or `.modal-input` before they ship unstyled.
const monacoBridge = await readFile(path.join(root, "src/monaco-bridge.css"), "utf8");
const definedClasses = new Set();
const allCssSources = `${allSf}\n${monacoBridge}`.replace(/\/\*[\s\S]*?\*\//g, "");
for (const m of allCssSources.matchAll(/\.([A-Za-z_-][A-Za-z0-9_-]*)/g)) {
  definedClasses.add(m[1]);
}

const tsFiles = [];
async function collectTs(dir) {
  for (const entry of await readdir(dir, { withFileTypes: true })) {
    const full = path.join(dir, entry.name);
    if (entry.isDirectory()) {
      if (entry.name !== "starfall") await collectTs(full);
    } else if (entry.name.endsWith(".ts")) {
      tsFiles.push(full);
    }
  }
}
await collectTs(path.join(root, "src"));

const allTs = (await Promise.all(tsFiles.map((f) => readFile(f, "utf8")))).join("\n");
const jsQueriedClasses = new Set();
for (const m of allTs.matchAll(
  /(?:querySelector(?:All)?|closest|matches)\([^)]*\.([A-Za-z_-][A-Za-z0-9_-]*)/g,
)) {
  jsQueriedClasses.add(m[1]);
}

// Semantic / DOM-hook classes intentionally attached without direct CSS rules.
const ALLOWED_MARKER_CLASSES = new Set([
  "code-bar-object",
  "code-bar-procedure",
  "dc-Page",
  "pq-cell-error",
  "pq-cell-nested",
  "pq-cell-text",
  "pq-modal-maximize",
  "prop-clear",
  "scm-diff-body",
  "scope-select-module",
  "tag-select",
  "template-item-custom",
  "theme-preview-num",
  "tree-designer",
  "tree-pq-group",
  "tree-pq-step",
]);

const deadClasses = [];
for (const file of tsFiles) {
  const lines = (await readFile(file, "utf8")).split(/\r?\n/);
  for (let i = 0; i < lines.length; i++) {
    const m = lines[i].match(/(\b[A-Za-z_$][A-Za-z0-9_$]*)\.className\s*=\s*"([^"]+)"/);
    if (!m) continue;
    const varName = m[1];
    const nearby = lines.slice(Math.max(0, i - 2), Math.min(lines.length, i + 6)).join("\n");
    const hasSf = new RegExp(`\\b${varName}\\.dataset\\.sf\\s*=`).test(nearby);
    if (hasSf) continue;
    for (const cls of m[2].trim().split(/\s+/)) {
      if (!cls || cls.startsWith("codicon") || cls.startsWith("monaco-")) continue;
      if (definedClasses.has(cls) || jsQueriedClasses.has(cls) || ALLOWED_MARKER_CLASSES.has(cls)) {
        continue;
      }
      deadClasses.push(`${cls} (${path.relative(root, file)}:${i + 1})`);
    }
  }
}
assert.deepEqual(
  deadClasses,
  [],
  `Found unstyled/dead static CSS classes without data-sf: ${deadClasses.join(", ")}`,
);

console.log("CSS layout and theme invariants passed");
