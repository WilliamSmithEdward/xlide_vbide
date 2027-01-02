import assert from "node:assert/strict";
import { importTsModule } from "./_bundle.mjs";

const mod = await importTsModule("src/customthemes.ts");

// 1. Slug generation deduplicates cleanly
const existing = {
  "my-theme": { name: "My Theme", base: "dark", accent: "#007acc", tokens: {}, colors: {} },
};
assert.equal(mod.slugifyThemeName("My Theme", {}), "my-theme");
assert.equal(mod.slugifyThemeName("My Theme", existing), "my-theme-2");
assert.equal(mod.slugifyThemeName("日本語テーマ", {}), "custom-theme");
console.log("ok   slugifyThemeName normalizes and deduplicates slugs");

// 2. Resolving built-in presets (including new VS Code-style presets)
const monokai = mod.resolveThemeDraft("monokai", {});
assert.equal(monokai.name, "Monokai");
assert.equal(monokai.base, "dark");
assert.match(monokai.colors.background, /^#[0-9a-f]{6}$/);
assert.match(monokai.tokens.keyword.color, /^#[0-9a-f]{6}$/);
console.log("ok   resolveThemeDraft resolves built-in palettes cleanly");

// 3. Round-trip custom theme with bold/italic tokens + editor/debug/indent colors
monokai.name = "Monokai Bold";
monokai.tokens.keyword.bold = true;
monokai.tokens.comment.italic = true;
monokai.colors.breakpoint = "#ff00aa";
monokai.colors.executionLine = "#00ff88";
monokai.colors.codeLens = "#77ccff";
monokai.colors.indentGuide = "#334455";
monokai.colors.indentGuideActive = "#88aacc";
monokai.colors.badgeError = "#cc2244";
monokai.colors.badgeWarn = "#ffe066";
monokai.colors.badgeInfo = "#2266cc";
monokai.colors.badgeDebug = "#994411";
monokai.colors.badgeSuccess = "#1e7e34";
monokai.colors.error = "#ff5566";
monokai.colors.warning = "#ffbb33";
monokai.colors.info = "#44aaff";
monokai.colors.success = "#55dd88";
monokai.colors.gitAdded = "#22cc66";
monokai.colors.gitModified = "#eeaa22";
monokai.colors.gitDeleted = "#dd3344";
monokai.colors.gitConflict = "#ff2266";
monokai.colors.tagTodo = "#ff9900";
monokai.colors.tagBug = "#ee2233";
monokai.colors.tagFixme = "#ff6622";
monokai.colors.tagHack = "#cc66ff";
monokai.colors.tagNote = "#33bbff";

const def = mod.draftToCustomThemeDefinition(monokai);
const store = { "monokai-bold": def };
const reloaded = mod.resolveThemeDraft("custom:monokai-bold", store);
assert.equal(reloaded.name, "Monokai Bold");
assert.equal(reloaded.tokens.keyword.bold, true);
assert.equal(reloaded.tokens.comment.italic, true);
assert.equal(reloaded.colors.breakpoint, "#ff00aa");
assert.equal(reloaded.colors.executionLine, "#00ff88");
assert.equal(reloaded.colors.codeLens, "#77ccff");
assert.equal(reloaded.colors.badgeWarn, "#ffe066");
assert.equal(reloaded.colors.badgeInfo, "#2266cc");
assert.equal(reloaded.colors.error, "#ff5566");
assert.equal(reloaded.colors.success, "#55dd88");
assert.equal(reloaded.colors.gitAdded, "#22cc66");
assert.equal(reloaded.colors.gitModified, "#eeaa22");
assert.equal(reloaded.colors.gitDeleted, "#dd3344");
assert.equal(reloaded.colors.gitConflict, "#ff2266");
assert.equal(reloaded.colors.tagTodo, "#ff9900");
assert.equal(reloaded.colors.tagBug, "#ee2233");
assert.equal(reloaded.colors.tagFixme, "#ff6622");
assert.equal(reloaded.colors.tagHack, "#cc66ff");
assert.equal(reloaded.colors.tagNote, "#33bbff");

const editorData = mod.customThemeEditorData(reloaded);
assert.equal(editorData.base, "vs-dark");
assert.equal(editorData.rules.find((r) => r.token === "keyword")?.fontStyle, "bold");
assert.equal(editorData.colors["editorCodeLens.foreground"], "#77ccff");
assert.equal(editorData.colors["editorIndentGuide.background1"], "#334455");
assert.equal(editorData.colors["editorIndentGuide.activeBackground1"], "#88aacc");
assert.equal(editorData.colors["editorError.foreground"], "#ff5566");
assert.equal(editorData.colors["editorWarning.foreground"], "#ffbb33");
assert.equal(editorData.colors["editorInfo.foreground"], "#44aaff");
assert.equal(editorData.rules.find((r) => r.token === "comment.tag")?.foreground, "ff9900");
assert.equal(editorData.rules.find((r) => r.token === "comment.tag.bug")?.foreground, "ee2233");
assert.equal(editorData.rules.find((r) => r.token === "comment.tag.fixme")?.foreground, "ff6622");
assert.equal(editorData.rules.find((r) => r.token === "comment.tag.hack")?.foreground, "cc66ff");
assert.equal(editorData.rules.find((r) => r.token === "comment.tag.note")?.foreground, "33bbff");

const cssVars = mod.customThemeCssVariables(reloaded);
assert.equal(cssVars["--vscode-editorCodeLens-foreground"], "#77ccff");
assert.equal(cssVars["--xl-breakpoint-color"], "#ff00aa");
assert.equal(cssVars["--xl-execution-line-color"], "#00ff88");
assert.match(cssVars["--xl-execution-line-bg"], /^rgba\(0, 255, 136,/);
assert.equal(cssVars["--xl-badge-error-bg"], "#cc2244");
assert.equal(cssVars["--xl-badge-error-fg"], "#ffffff");
assert.equal(cssVars["--xl-badge-warn-bg"], "#ffe066");
assert.equal(cssVars["--xl-badge-warn-fg"], "#1b1b1f");
assert.equal(cssVars["--xl-badge-info-bg"], "#2266cc");
assert.equal(cssVars["--xl-badge-info-fg"], "#ffffff");
assert.equal(cssVars["--xl-badge-debug-bg"], "#994411");
assert.equal(cssVars["--xl-badge-success-bg"], "#1e7e34");
assert.equal(cssVars["--vscode-editorError-foreground"], "#ff5566");
assert.equal(cssVars["--vscode-editorWarning-foreground"], "#ffbb33");
assert.equal(cssVars["--vscode-editorInfo-foreground"], "#44aaff");
assert.equal(cssVars["--vscode-testing-iconPassed"], "#55dd88");
assert.equal(cssVars["--vscode-gitDecoration-addedResourceForeground"], "#22cc66");
assert.equal(cssVars["--vscode-gitDecoration-modifiedResourceForeground"], "#eeaa22");
assert.equal(cssVars["--vscode-gitDecoration-deletedResourceForeground"], "#dd3344");
assert.equal(cssVars["--vscode-gitDecoration-conflictingResourceForeground"], "#ff2266");
assert.equal(cssVars["--xl-tag-todo"], "#ff9900");
assert.equal(cssVars["--xl-tag-bug"], "#ee2233");
assert.equal(cssVars["--xl-tag-fixme"], "#ff6622");
assert.equal(cssVars["--xl-tag-hack"], "#cc66ff");
assert.equal(cssVars["--xl-tag-note"], "#33bbff");
console.log(
  "ok   customThemeEditorData and customThemeCssVariables preserve all granular overrides",
);

// 4. Cloning High Contrast themes preserves highContrast chrome (button border & contrast)
const hcDraft = mod.resolveThemeDraft("high-contrast-dark", {});
assert.equal(hcDraft.highContrast, true);
const hcSaved = mod.draftToCustomThemeDefinition(hcDraft);
assert.equal(hcSaved.highContrast, true);
const hcVars = mod.customThemeCssVariables(mod.resolveThemeDraft("custom:hc", { hc: hcSaved }));
assert.ok(
  hcVars["--vscode-button-border"],
  "high-contrast custom theme preserves button border variable",
);
console.log("ok   high-contrast custom themes preserve contrast chrome variables");

// 5. Switching Base mode from dark -> high-contrast light adapts surface colors & never yields black-on-black
const flipDraft = mod.resolveThemeDraft("high-contrast-dark", {});
mod.adaptDraftToBaseMode(flipDraft, "light", true);
assert.equal(flipDraft.base, "light");
assert.equal(flipDraft.highContrast, true);
assert.equal(mod.isLightBackground(flipDraft.colors.background), true);
// Even if background is manually forced dark while base is light, chrome foreground stays light (readable)
flipDraft.colors.background = "#000000";
const safeVars = mod.customThemeCssVariables(flipDraft);
assert.ok(
  mod.hexLuminance(safeVars["--vscode-dropdown-foreground"]) > 0.5,
  "dropdown text stays bright on dark ground",
);
console.log("ok   base mode switching and luminance guard prevent black-on-black chrome");

// 6. Editing a single syntax token on standard Dark/Light does not overwrite workbench chrome CSS vars
const darkTweak = mod.resolveThemeDraft("dark", {});
darkTweak.tokens.keyword.color = "#f033e0";
const darkTweakVars = mod.customThemeCssVariables(darkTweak);
assert.equal(darkTweakVars["--vscode-sideBar-background"], undefined);
assert.equal(darkTweakVars["--vscode-list-activeSelectionBackground"], undefined);
assert.equal(darkTweakVars["--vscode-panel-background"], undefined);
console.log("ok   syntax-only edits on standard Dark/Light preserve workbench chrome");

// 7. Changing UI accent on standard Dark/Light propagates active option border without shifting chrome
const accentTweak = mod.resolveThemeDraft("dark", {});
accentTweak.accent = "#10b981";
const accentTweakVars = mod.customThemeCssVariables(accentTweak);
assert.ok(accentTweakVars["--vscode-focusBorder"], "custom accent sets focusBorder");
assert.equal(
  accentTweakVars["--vscode-inputOption-activeBorder"],
  accentTweakVars["--vscode-focusBorder"],
  "custom accent propagates inputOption-activeBorder for segmented toggles",
);
assert.equal(accentTweakVars["--vscode-sideBar-background"], undefined);
console.log("ok   custom accent propagates inputOption-activeBorder cleanly");
