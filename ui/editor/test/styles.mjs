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
const primitivesSf = await readFile(path.join(sfDir, "primitives.sf.css"), "utf8");
const tokensSf = await readFile(path.join(sfDir, "tokens.sf.css"), "utf8");

function blockFor(selector, source = allSf) {
  const escaped = selector.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  const match = source.match(new RegExp(`(?:^|\\n)[ \\t]*${escaped}\\s*\\{([^}]*)\\}`, "m"));
  assert.ok(match, `expected CSS rule for ${selector}`);
  return match[1];
}

// 1. HTML [hidden] must always win over author display: flex/grid/block rules via StarfallCSS 1.7
//    native includeHiddenReset, and zero-specificity focus reset must be enabled via includeFocusReset.
const sfConfig = JSON.parse(await readFile(path.join(root, "starfall.config.json"), "utf8"));
assert.equal(
  sfConfig.includeHiddenReset,
  true,
  "starfall.config.json must enable includeHiddenReset",
);
assert.equal(
  sfConfig.includeFocusReset,
  true,
  "starfall.config.json must enable includeFocusReset",
);
const builtCss = await readFile(path.join(root, "dist/editor.css"), "utf8");
assert.match(
  builtCss,
  /\[hidden\]\s*\{\s*display\s*:\s*none\s*!important\s*;?\s*\}/,
  "compiled dist/editor.css must emit the [hidden] display:none !important reset",
);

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

// 4. Tag-select popup must inherit fixed positioning from xl-popup-surface via xl-menu-dropdown so .dock-body overflow: hidden cannot clip it.
assert.match(allSf, /@template xl-tag-select-popup extends xl-menu-dropdown\b/);
assert.match(modalsSf, /@abstract template xl-popup-surface[\s\S]*?position\s*:\s*fixed\s*;/);
assert.match(modalsSf, /@template xl-menu-dropdown extends xl-popup-surface\b/);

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
assert.match(blockFor(".pq-tree-err"), /\$color\.badge-error-bg/);
assert.match(blockFor(".pq-tree-err.warn"), /color\s*:\s*\$color\.badge-warn-fg\s*;/);
assert.match(
  blockFor(".pq-mini-btn.danger:hover"),
  /color\s*:\s*(?:#ffffff|\$color\.on-solid)\s*;/,
);
assert.match(
  blockFor("& .modal-button.danger", modalsSf),
  /(?:color\s*:\s*(?:#ffffff|\$color\.on-solid)\s*;|@include\s+xl-btn-danger-rules\(\)\s*;)/,
);
assert.match(
  blockFor("@macro xl-btn-danger-rules()", primitivesSf),
  /color\s*:\s*(?:#ffffff|\$color\.on-solid)\s*;/,
);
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
const modalZ = Number(tokensSf.match(/\$z\.modal\s*:\s*(\d+)\s*;/)?.[1] ?? 0);
const dropdownZ = Number(tokensSf.match(/\$z\.dropdown\s*:\s*(\d+)\s*;/)?.[1] ?? 0);
assert.match(
  primitivesSf,
  /@macro xl-modal-backdrop-layout-rules\(\)[\s\S]*?z-index\s*:\s*\$z\.dialog\s*;/,
);
assert.match(
  modalsSf,
  /@template xl-modal-backdrop[\s\S]*?@variant confirm[\s\S]*?z-index\s*:\s*\$z\.modal\s*;/,
);
assert.match(
  modalsSf,
  /@abstract template xl-popup-surface[\s\S]*?z-index\s*:\s*\$z\.dropdown\s*;/,
);
assert.ok(
  dropdownZ > modalZ && modalZ > 0,
  `expected $z.dropdown (${dropdownZ}) > $z.modal (${modalZ})`,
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

// 10. Guard against StarfallCSS built-in display utility collisions on <select> variants (#575).
//     In v1.10.5, `@variant inline` on `xl-select` matched `[data-sf~="inline"] { display: inline }`
//     in `@layer sf.utilities`, blockifying Code Bar selects to `display: block` inside flex rows
//     and wrapping `::picker-icon` onto a clipped second line under `(General)`.
assert.doesNotMatch(
  primitivesSf,
  /@template xl-select[\s\S]*?@variant\s+(?:inline|block|inline-block|hidden|contents|none)\b/,
  "xl-select must never declare a @variant name that collides with a StarfallCSS display utility (#575)",
);
assert.match(
  baseSf,
  /@supports\s*\(appearance:\s*base-select\)[\s\S]*?:where\(select\)\s*\{[^}]*position:\s*relative;[^}]*display:\s*inline-flex;/,
  "base.sf.css must keep relative inline-flex positioning on base-select controls (#575)",
);
assert.match(
  baseSf,
  /:where\(select\)::picker-icon\s*\{[^}]*position:\s*absolute;[^}]*inset-inline-end:\s*1px;/,
  "base.sf.css must pin ::picker-icon to the inline-end edge (#575)",
);
const utilitiesSlice = builtCss.slice(Math.max(0, builtCss.indexOf("@layer sf.utilities")));
for (const match of allSf.matchAll(/@variant\s+([a-zA-Z0-9_-]+)/g)) {
  const variantName = match[1];
  if (variantName === "row") {
    continue;
  }
  const escaped = variantName.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  const collision = utilitiesSlice.match(new RegExp(`\\[data-sf~=${escaped}\\]\\{([^}]*)\\}`));
  if (collision) {
    assert.doesNotMatch(
      collision[1],
      /\bdisplay\s*:/,
      `@variant ${variantName} collides with StarfallCSS display utility: ${collision[0]} (#575)`,
    );
  }
}

// 11. UserForm Designer split divider must carry a theme-bridged visible track and contrasting
//     axis borders across both side-by-side and stacked layouts, readable collapse hover/focus,
//     full-pane expansion and grip hiding when collapsed, Dark+ >= 3:1 control border contrast,
//     and matching .dragging + grip promotion on SCM/Changes splitters (#633).
assert.match(
  blockFor(':root,\n  :root[data-theme="dark"]', baseSf),
  /--xl-border\s*:\s*#6e6e73\s*;/,
  "Dark+ must define --xl-border with >= 3:1 WCAG AA UI component contrast (#633)",
);
assert.match(
  blockFor(".designer-splitter"),
  /@include\s+xl-vsplitter-bar-rules\(\)\s*;/,
  ".designer-splitter must include xl-vsplitter-bar-rules() for track background and ew-resize cursor (#633)",
);
assert.match(
  blockFor(".designer-splitter"),
  /border-inline\s*:\s*1px\s+solid\s+\$color\.xl-border\s*;/,
  ".designer-splitter must draw contrasting inline borders in side-by-side layout (#633)",
);
assert.match(
  blockFor(".designer-view.stacked .designer-splitter"),
  /border-block\s*:\s*1px\s+solid\s+\$color\.xl-border\s*;/,
  ".designer-view.stacked .designer-splitter must draw contrasting block borders in stacked layout (#633)",
);
assert.match(
  blockFor(".designer-collapse:is(:hover, :focus-visible)"),
  /color\s*:\s*\$color\.on-brand\s*;/,
  ".designer-collapse:is(:hover, :focus-visible) must pair $color.brand fill with $color.on-brand foreground (#633)",
);
assert.match(
  blockFor(".designer-view:is(.hide-markup, .hide-canvas) .designer-splitter-grip"),
  /display\s*:\s*none\s*;/,
  "collapsed designer splitter must hide its resize grip (#633)",
);
assert.match(
  blockFor(".designer-view.hide-canvas .designer-markup-half"),
  /flex\s*:\s*1\s+1\s+auto\s*;/,
  "hiding the form canvas must let .designer-markup-half fill the designer view (#633)",
);
assert.match(
  blockFor("#scm-splitter:is(:hover, :focus-visible, .dragging) #scm-grip"),
  /background\s*:\s*\$color\.on-solid\s*;/,
  "#scm-splitter must promote #scm-grip contrast on hover, focus, and drag (#633)",
);
assert.match(
  allSf,
  /#changes-full-splitter:is\(:hover,\s*:focus-visible,\s*\.dragging\)[\s\S]*?& #changes-full-grip\s*\{\s*background\s*:\s*\$color\.on-solid\s*;/,
  "#changes-full-splitter must promote #changes-full-grip contrast on hover, focus, and drag (#633)",
);

// 12. Monaco's base codicon rule must stay layered inside @layer sf.reset so StarfallCSS layered
//     rules (.tab .tab-dirty { display: none; font-size: 9px }, .tab-close { font-size: 13px },
//     and workbench icon sizes) win the cascade instead of leaving a permanent 16px unsaved dot
//     visible on every clean tab (#658).
assert.match(
  builtCss,
  /@layer\s+sf\.reset\s*\{\s*\.codicon\[class\*=codicon-\]\s*\{[^}]*display\s*:\s*inline-block/,
  "base .codicon[class*=codicon-] rule must be wrapped in @layer sf.reset (#658)",
);
assert.doesNotMatch(
  builtCss,
  /\}\s*\.codicon\[class\*=codicon-\]\s*\{/,
  "dist/editor.css must not contain an unlayered top-level .codicon[class*=codicon-] rule (#658)",
);
assert.match(
  blockFor(".tab .tab-dirty"),
  /display\s*:\s*none\s*;[\s\S]*font-size\s*:\s*9px\s*;/,
  ".tab .tab-dirty must hide clean tab dots and size dirty dots at 9px (#658)",
);
assert.match(
  blockFor(".tab.dirty:not(:hover) .tab-close"),
  /display\s*:\s*none\s*;/,
  ".tab.dirty:not(:hover) .tab-close must yield its slot to the unsaved dot (#658)",
);
const editorGroupTs = await readFile(path.join(root, "src/workspace/editorgroup.ts"), "utf8");
assert.match(
  editorGroupTs,
  /unsaved\.hidden\s*=\s*!dirty\s*;/,
  "editorgroup.ts must set unsaved.hidden = !dirty on clean tabs (#658)",
);

// Note: Dead CSS class detection across both index.html and src/**/*.ts is enforced natively
// by StarfallCSS 1.6 (`noDeadClasses` in starfall.config.json) inside test/starfall-metrics.mjs.

console.log("CSS layout and theme invariants passed");
