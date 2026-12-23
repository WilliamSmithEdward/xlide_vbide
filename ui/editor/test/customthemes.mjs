import assert from "node:assert/strict";
import { build } from "esbuild";
import { mkdtemp, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { fileURLToPath, pathToFileURL } from "node:url";
import path from "node:path";

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const scratch = await mkdtemp(path.join(tmpdir(), "xlide-customthemes-"));
const compiled = path.join(scratch, "customthemes.mjs");
await build({
  entryPoints: [path.join(root, "src/customthemes.ts")],
  outfile: compiled,
  bundle: true,
  format: "esm",
  platform: "node",
  logLevel: "silent",
});

try {
  const mod = await import(pathToFileURL(compiled).href);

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

  const def = mod.draftToCustomThemeDefinition(monokai);
  const store = { "monokai-bold": def };
  const reloaded = mod.resolveThemeDraft("custom:monokai-bold", store);
  assert.equal(reloaded.name, "Monokai Bold");
  assert.equal(reloaded.tokens.keyword.bold, true);
  assert.equal(reloaded.tokens.comment.italic, true);
  assert.equal(reloaded.colors.breakpoint, "#ff00aa");
  assert.equal(reloaded.colors.executionLine, "#00ff88");
  assert.equal(reloaded.colors.codeLens, "#77ccff");

  const editorData = mod.customThemeEditorData(reloaded);
  assert.equal(editorData.base, "vs-dark");
  assert.equal(editorData.rules.find((r) => r.token === "keyword")?.fontStyle, "bold");
  assert.equal(editorData.colors["editorCodeLens.foreground"], "#77ccff");
  assert.equal(editorData.colors["editorIndentGuide.background1"], "#334455");
  assert.equal(editorData.colors["editorIndentGuide.activeBackground1"], "#88aacc");

  const cssVars = mod.customThemeCssVariables(reloaded);
  assert.equal(cssVars["--vscode-editorCodeLens-foreground"], "#77ccff");
  assert.equal(cssVars["--xl-breakpoint-color"], "#ff00aa");
  assert.match(cssVars["--xl-execution-line-bg"], /^rgba\(0, 255, 136,/);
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
} finally {
  await rm(scratch, { recursive: true, force: true });
}
