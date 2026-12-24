import assert from "node:assert/strict";
import { execFileSync } from "node:child_process";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { buildSync } from "esbuild";

const here = path.dirname(fileURLToPath(import.meta.url));
const root = path.resolve(here, "../../..");
const generator = path.join(root, "tools/generate-llms-index.mjs");

// 1. Verify llms.txt matches the live sources of truth.
execFileSync(process.execPath, [generator, "--check"], { stdio: "inherit" });

// 2. Bundle and test ui/editor/src/aihelp.ts in isolation.
const built = buildSync({
  entryPoints: [path.join(here, "../src/aihelp.ts")],
  bundle: true,
  format: "esm",
  platform: "node",
  write: false,
});
const aihelp = await import(
  "data:text/javascript;base64," + Buffer.from(built.outputFiles[0].text).toString("base64")
);
const settingsBuilt = buildSync({
  entryPoints: [path.join(here, "../src/settings.ts")],
  bundle: true,
  format: "esm",
  platform: "node",
  write: false,
});
const settingsMod = await import(
  "data:text/javascript;base64," + Buffer.from(settingsBuilt.outputFiles[0].text).toString("base64")
);

const defaults = { ...settingsMod.DEFAULT_SETTINGS };
assert.deepEqual(aihelp.nonDefaultSafeSettings(defaults), {});

const customized = {
  ...defaults,
  theme: "dracula",
  toolPaneFontSize: 14,
  explorerPersonalWorkbookMode: "hidden",
  ignoredProjects: ["C:\\Secret\\Payroll.xlsm"],
  installedMonospaceFonts: ["Consolas", "Cascadia Mono"],
  customThemes: {
    "custom:my": { id: "custom:my", label: "My", base: "dark", colors: {}, tokens: {} },
  },
  toolbarPinnedCommands: ["nativeVbeOptions"],
  editorKeybindings: { openImmediate: "Ctrl+Alt+G" },
};

const safe = aihelp.nonDefaultSafeSettings(customized);
assert.equal(safe["appearance.theme"], "dracula");
assert.equal(safe["ui.toolPaneFontSize"], 14);
assert.equal(safe["explorer.personalWorkbookMode"], "hidden");
assert.deepEqual(safe["toolbar.pinnedCommands"], ["nativeVbeOptions"]);
assert.deepEqual(safe["editor.keybindings"], { openImmediate: "Ctrl+Alt+G" });
assert.equal("ignoredProjects" in safe, false);
assert.equal("installedMonospaceFonts" in safe, false);
assert.equal("customThemes" in safe, false);

const prompt = aihelp.buildAiHelpContext({
  version: "1.8.0",
  buildNumber: 1900,
  uiLanguage: "ja",
  settings: customized,
});
assert.ok(prompt.includes("v1.8.0"));
assert.ok(prompt.includes("UI Language: ja"));
assert.ok(prompt.includes("locales/ui.ja.json"));
assert.ok(prompt.includes("llms.txt"));
assert.ok(prompt.includes('"appearance.theme": "dracula"'));
assert.ok(!prompt.includes("Payroll.xlsm"));
assert.ok(!prompt.includes("Cascadia Mono"));
console.log("ok   buildAiHelpContext omits sensitive data and formats read-only support prompt");
