// Permanent DRY UI Design-System & Control Guardrail Suite.
//
// Immediately flags any new bespoke stylesheet, unregistered CSS class prefix, unstyled raw DOM
// control, hand-rolled duplicate control chrome, broad safelist wildcard, or cross-view style
// divergence so XLIDE stays strictly DRY and unified on StarfallCSS primitives.

import assert from "node:assert/strict";
import { readdirSync, readFileSync } from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";

const editorRoot = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const srcDir = path.join(editorRoot, "src");
const sfDir = path.join(srcDir, "starfall");
const sfConfig = JSON.parse(readFileSync(path.join(editorRoot, "starfall.config.json"), "utf8"));

function runTest(name, fn) {
  fn();
  console.log(`ok   ${name}`);
}

function walkTsFiles(dir) {
  const out = [];
  for (const entry of readdirSync(dir, { withFileTypes: true })) {
    const full = path.join(dir, entry.name);
    if (entry.isDirectory()) {
      out.push(...walkTsFiles(full));
    } else if (entry.name.endsWith(".ts") && !entry.name.endsWith(".d.ts")) {
      out.push(full);
    }
  }
  return out.sort();
}

// ---------------------------------------------------------------------------
// 1. Strict .sf.css module inventory (flags any newly added bespoke stylesheet)
// ---------------------------------------------------------------------------
const SANCTIONED_SF_MODULES = [
  "base.sf.css",
  "chrome-menus.sf.css",
  "chrome.sf.css",
  "contracts.sf.css",
  "designer-controls.sf.css",
  "designer.sf.css",
  "dialogs-codestyle.sf.css",
  "dialogs-depgraph.sf.css",
  "dialogs-i18n.sf.css",
  "dialogs-productivity.sf.css",
  "dialogs-settings.sf.css",
  "dialogs-sync.sf.css",
  "dialogs-themes.sf.css",
  "dialogs-tools.sf.css",
  "docks.sf.css",
  "editor.sf.css",
  "explorer.sf.css",
  "index.sf.css",
  "modals.sf.css",
  "panels-problems-search.sf.css",
  "panels-tags-bookmarks.sf.css",
  "panels-tests.sf.css",
  "panels.sf.css",
  "powerquery-bar-dialogs.sf.css",
  "powerquery-inspector.sf.css",
  "powerquery-preview.sf.css",
  "powerquery-resize.sf.css",
  "powerquery-shell.sf.css",
  "primitives.sf.css",
  "properties.sf.css",
  "scm-changes.sf.css",
  "scm.sf.css",
  "surfaces.sf.css",
  "tokens.sf.css",
  "workbench-controls.sf.css",
];

runTest(
  "no unregistered .sf.css stylesheets exist (reuse existing Starfall modules/primitives)",
  () => {
    const actual = readdirSync(sfDir)
      .filter((f) => f.endsWith(".sf.css"))
      .sort();
    const unexpected = actual.filter((f) => !SANCTIONED_SF_MODULES.includes(f));
    assert.deepEqual(
      unexpected,
      [],
      `Unexpected new .sf.css file(s): ${unexpected.join(", ")}. Reuse existing StarfallCSS templates/macros in primitives.sf.css or justify and register the new module.`,
    );
  },
);

// ---------------------------------------------------------------------------
// 2. Strict CSS class prefix inventory across all .sf.css selectors
// ---------------------------------------------------------------------------
const SANCTIONED_CLASS_PREFIXES = new Set([
  "agent",
  "analysis",
  "badge",
  "bookmark",
  "bp",
  "brand",
  "callstack",
  "ch",
  "changes",
  "code",
  "codestyle",
  "codicon",
  "colour",
  "cs",
  "dc",
  "depgraph",
  "designer",
  "diff",
  "dock",
  "drag",
  "dragging",
  "drop",
  "editor",
  "empty",
  "explorer",
  "find",
  "ghost",
  "git",
  "group",
  "has",
  "health",
  "help",
  "hide",
  "history",
  "hotkeys",
  "immediate",
  "input",
  "inspector",
  "keybinding",
  "language",
  "line",
  "locals",
  "member",
  "menu",
  "modal",
  "monaco",
  "objbrowser",
  "outline",
  "panel",
  "panes",
  "pq",
  "problems",
  "procgraph",
  "profiler",
  "projreplace",
  "prop",
  "quickopen",
  "quote",
  "references",
  "refmap",
  "region",
  "scm",
  "scope",
  "search",
  "selecting",
  "settings",
  "snippets",
  "split",
  "sponsor",
  "status",
  "swatch",
  "sync",
  "tab",
  "taborder",
  "tag",
  "tags",
  "template",
  "testing",
  "tests",
  "theme",
  "tone",
  "toolbar",
  "tray",
  "tree",
  "update",
  "vis",
  "watch",
  "welcome",
  "xl",
  "xlide",
]);

runTest("no unregistered CSS class prefixes introduced in src/starfall/*.sf.css", () => {
  const discovered = new Set();
  for (const file of SANCTIONED_SF_MODULES) {
    const text = readFileSync(path.join(sfDir, file), "utf8")
      // Strip comments and $token.sub-token references so only real CSS class selectors remain.
      .replace(/\/\*[\s\S]*?\*\//g, "")
      .replace(/\/\/[^\n]*/g, "")
      .replace(/\$[a-z][a-z0-9-]*\.[a-z0-9-]+/gi, "");
    for (const line of text.split(/\r?\n/)) {
      // Only inspect selector lines (lines before `{` or comma-continued selectors, excluding declarations).
      const trimmed = line.trim();
      if (
        !trimmed ||
        trimmed.startsWith("@") ||
        (trimmed.includes(":") && !trimmed.includes("{") && !trimmed.endsWith(","))
      ) {
        continue;
      }
      const selectorPart = trimmed.split("{")[0];
      for (const m of selectorPart.matchAll(/(?:^|[\s,+~>(])\.([a-z][a-z0-9]*)-[a-z0-9-]+/g)) {
        discovered.add(m[1]);
      }
    }
  }
  const unregistered = [...discovered].filter((p) => !SANCTIONED_CLASS_PREFIXES.has(p)).sort();
  assert.deepEqual(
    unregistered,
    [],
    `Unregistered CSS class prefix(es) detected: ${unregistered.join(", ")}. Reuse existing XLIDE Starfall templates/macros instead of inventing a new bespoke component prefix.`,
  );
});

// ---------------------------------------------------------------------------
// 3. Zero NEW unstyled / bespoke ad-hoc DOM controls (button / input / select / textarea)
// ---------------------------------------------------------------------------
// Pre-existing legacy controls styled by #id or parent descendant rules (ratcheted: may shrink, never grow).
const LEGACY_PARENT_STYLED_CONTROLS = new Set([
  "src/agentdialog.ts:<textarea>:text",
  "src/analysisrulesdialog.ts:<input>:search",
  "src/editorzoom.ts:<button>:made",
  "src/explorer/renderers.ts:<input>:filterInput",
  "src/extractdialog.ts:<input>:name",
  "src/scm/diff.ts:<button>:open",
  "src/scm/diff.ts:<button>:restore",
  "src/scm/modals.ts:<input>:input",
  "src/scm/renderers.ts:<input>:input",
  "src/scm/renderers.ts:<input>:name",
  "src/scm/renderers.ts:<input>:email",
  "src/search/dom.ts:<textarea>:input",
  "src/settingsdialog.ts:<input>:field",
]);

runTest(
  "zero new unstyled/ad-hoc DOM controls (every new button/input/select/textarea uses Starfall)",
  () => {
    const tsFiles = walkTsFiles(srcDir);
    const found = new Set();
    for (const file of tsFiles) {
      const rel = path.relative(editorRoot, file).replace(/\\/g, "/");
      const lines = readFileSync(file, "utf8").split(/\r?\n/);
      for (let i = 0; i < lines.length; i++) {
        const m =
          /(?:const|let)\s+(\w+)\s*=\s*document\.createElement\(\s*["'](button|input|select|textarea)["']\s*\)/.exec(
            lines[i],
          );
        if (!m) continue;
        const [, varName, tag] = m;
        const windowText = lines.slice(i, Math.min(lines.length, i + 20)).join("\n");
        const hasSf = new RegExp(`${varName}\\.dataset\\.sf\\s*=`).test(windowText);
        const hasClass = new RegExp(`${varName}\\.(?:className\\s*=|classList\\.add\\()`).test(
          windowText,
        );
        const isNativeInputType =
          tag === "input" &&
          new RegExp(
            `${varName}\\.type\\s*=\\s*["'](?:checkbox|radio|color|file|range|hidden)["']`,
          ).test(windowText);
        const passedToHelper = new RegExp(
          `(?:style|wire|setup|make|init)\\w*\\([^)]*\\b${varName}\\b`,
        ).test(windowText);
        if (!hasSf && !hasClass && !isNativeInputType && !passedToHelper) {
          found.add(`${rel}:<${tag}>:${varName}`);
        }
      }
    }
    const unexpected = [...found].filter((k) => !LEGACY_PARENT_STYLED_CONTROLS.has(k)).sort();
    assert.deepEqual(
      unexpected,
      [],
      `New unstyled/ad-hoc DOM control(s) detected (attach dataset.sf = sf(...) or a sanctioned Starfall primitive class):\n  ${unexpected.join("\n  ")}`,
    );
    // Ratchet check: if a legacy control was migrated to Starfall, remove it from LEGACY_PARENT_STYLED_CONTROLS.
    const stale = [...LEGACY_PARENT_STYLED_CONTROLS].filter((k) => !found.has(k)).sort();
    assert.deepEqual(
      stale,
      [],
      `Migrated legacy control(s) can now be tightened out of LEGACY_PARENT_STYLED_CONTROLS:\n  ${stale.join("\n  ")}`,
    );
  },
);

// ---------------------------------------------------------------------------
// 3b. Zero NEW bespoke hand-rolled button/tab/control chrome in @layer sf.utilities
// ---------------------------------------------------------------------------
// Flags any @layer sf.utilities rule that defines a full hand-rolled interactive control box
// (cursor: pointer + border-radius + padding) without reusing a shared @macro (@include xl-*).
const MAX_HAND_ROLLED_UTILITY_CONTROLS = 25;

runTest(
  "hand-rolled utility control chrome stays strictly ratcheted (reuse @template / @macro instead)",
  () => {
    let handRolled = [];
    for (const file of SANCTIONED_SF_MODULES) {
      if (file === "primitives.sf.css" || file === "modals.sf.css" || file === "surfaces.sf.css") {
        continue;
      }
      const text = readFileSync(path.join(sfDir, file), "utf8");
      const utilIdx = text.indexOf("@layer sf.utilities");
      if (utilIdx < 0) continue;
      const utilBody = text.slice(utilIdx);
      for (const m of utilBody.matchAll(/([^{}@]+)\{([^{}]+)\}/g)) {
        const sel = m[1].trim().replace(/\s+/g, " ");
        const body = m[2];
        if (body.includes("@include ")) continue;
        if (
          /cursor\s*:\s*pointer\b/.test(body) &&
          /border-radius\s*:/.test(body) &&
          /padding(?:-[a-z-]+)?\s*:/.test(body)
        ) {
          handRolled.push(`${file} :: ${sel}`);
        }
      }
    }
    assert.ok(
      handRolled.length <= MAX_HAND_ROLLED_UTILITY_CONTROLS,
      `Hand-rolled interactive utility control rules grew to ${handRolled.length} (max ${MAX_HAND_ROLLED_UTILITY_CONTROLS}). Reuse @macro xl-pill-tab-rules / xl-icon-btn-rules / xl-btn / xl-field instead of writing bespoke control CSS:\n  ${handRolled.join("\n  ")}`,
    );
  },
);

// ---------------------------------------------------------------------------
// 4. Strict starfall.config.json DRY & safelist hygiene
// ---------------------------------------------------------------------------
runTest(
  "starfall.config.json keeps strict DRY lint rules active and forbids broad feature wildcards",
  () => {
    const lint = sfConfig.lint;
    assert.equal(lint.noImportant, true);
    assert.equal(lint.noRawColors?.enabled, true);
    assert.equal(lint.noRawZIndex, true);
    assert.equal(lint.noInlineStyles?.enabled, true);
    assert.equal(lint.noDeadClasses?.enabled, true);
    assert.equal(lint.unusedCssSelectors?.enabled, true);
    assert.equal(lint.noDuplicates?.enabled, true);
    assert.equal(lint.noDuplicates?.checkMacroMatches, true);
    assert.ok(lint.noDuplicates?.minDeclarations <= 3);
    assert.equal(lint.unusedTokens, true);
    assert.equal(lint.unusedTemplates, true);
    assert.equal(lint.unusedMacros, true);
    assert.equal(lint.cascadeShadowing, true);
    assert.equal(lint.layoutSafety, true);

    const safelist = lint.unusedCssSelectors?.safelist ?? [];
    const forbiddenBroadWildcards = [
      ".depgraph-*",
      ".procgraph-*",
      ".modal-*",
      ".settings-*",
      ".codestyle-*",
      ".pq-*",
      ".panel-*",
      ".explorer-*",
    ];
    for (const bad of forbiddenBroadWildcards) {
      assert.ok(
        !safelist.includes(bad),
        `Broad wildcard '${bad}' in unusedCssSelectors.safelist masks dead/duplicate styles; safelist only exact dynamic patterns`,
      );
    }
    assert.ok(
      safelist.length <= 26,
      `unusedCssSelectors.safelist grew to ${safelist.length} entries (max 26); remove dead rules or migrate to @template`,
    );
  },
);

// ---------------------------------------------------------------------------
// 5. Dependency Graph cross-view DRY parity contract (Modules <-> Procedures)
// ---------------------------------------------------------------------------
runTest(
  "Dependency Graph Modules and Procedures tabs share unified DRY card, header, scope, and popup primitives",
  () => {
    const depDialog = readFileSync(path.join(srcDir, "depgraphdialog.ts"), "utf8");
    const procSvg = readFileSync(path.join(srcDir, "procgraphsvg.ts"), "utf8");
    const depCss = readFileSync(path.join(sfDir, "dialogs-depgraph.sf.css"), "utf8");

    // Both Modules and Procedures render the exact unified node card anatomy.
    for (const [label, src] of [
      ["depgraphdialog.ts (Modules)", depDialog],
      ["procgraphsvg.ts (Procedures)", procSvg],
    ]) {
      assert.ok(
        src.includes('"depgraph-node-bg"'),
        `${label} must render unified depgraph-node-bg mask`,
      );
      assert.ok(
        src.includes('"depgraph-node-card"'),
        `${label} must render unified depgraph-node-card rect`,
      );
      assert.ok(src.includes('"rx", "6"'), `${label} must use unified rx="6" card corner radius`);
    }

    // Zero resurrected duplicate procedure card classes or legacy redundant scope checkboxes.
    for (const legacy of [
      "procgraph-rect",
      "procgraph-mod-bar",
      "procgraph-rect-bg",
      "depgraph-proc-direct",
      "depgraph-proc-hide-unrelated",
    ]) {
      assert.ok(
        !depCss.includes(legacy) && !procSvg.includes(legacy) && !depDialog.includes(legacy),
        `Legacy duplicate style/control '${legacy}' must not be reintroduced; reuse unified depgraph primitives`,
      );
    }

    // Shared Starfall macros and templates are reused instead of hand-rolled control CSS.
    assert.ok(
      depCss.includes("@include xl-pill-tab-rules()"),
      "depgraph tabs must reuse @macro xl-pill-tab-rules",
    );
    assert.ok(
      depCss.includes("@include xl-control-hover-rules()"),
      "depgraph tabs must reuse @macro xl-control-hover-rules",
    );
    assert.ok(
      depCss.includes("@include xl-option-active-rules()"),
      "depgraph active controls must reuse @macro xl-option-active-rules",
    );
    assert.ok(
      depDialog.includes('sf("xl-menu-dropdown")'),
      "depgraph search dropdown must reuse @template xl-menu-dropdown",
    );
    assert.ok(
      depDialog.includes('sf("xl-modal-close")'),
      "depgraph header refresh button must reuse @template xl-modal-close",
    );
  },
);
