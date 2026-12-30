import assert from "node:assert/strict";
import { execFileSync } from "node:child_process";
import fs from "node:fs";
import path from "node:path";
import { editorRoot, importTsModule } from "./_bundle.mjs";

const root = path.resolve(editorRoot, "../..");
const generator = path.join(root, "tools/generate-llms-index.mjs");

// 1. Verify llms.txt matches the live sources of truth.
execFileSync(process.execPath, [generator, "--check"], { stdio: "inherit" });

// 1b. Verify every concrete repo path in llms.txt's Code Map exists on disk.
const llmsText = fs.readFileSync(path.join(root, "llms.txt"), "utf8");
const codeMapStart = llmsText.indexOf("## Code Map");
const codeMapEnd = llmsText.indexOf("\n## ", codeMapStart + 1);
assert.ok(
  codeMapStart >= 0 && codeMapEnd > codeMapStart,
  "Could not locate Code Map section in llms.txt",
);
const codeMapSection = llmsText.slice(codeMapStart, codeMapEnd);
const checkedPaths = [];
for (const line of codeMapSection.split(/\r?\n/)) {
  if (!line.startsWith("|") || line.startsWith("| ---") || line.startsWith("| Surface")) continue;
  const cells = line.split("|").map((c) => c.trim());
  const keyFilesCell = cells[2] ?? "";
  for (const match of keyFilesCell.matchAll(/`([^`]+)`/g)) {
    const rel = match[1];
    if (!rel.includes("/") || rel.includes("*") || rel.includes("<") || rel.includes(">")) continue;
    checkedPaths.push(rel);
    assert.ok(
      fs.existsSync(path.join(root, rel)),
      `llms.txt Code Map references missing path: ${rel}`,
    );
  }
}
assert.ok(
  checkedPaths.length >= 20,
  `Expected at least 20 verified Code Map paths, got ${checkedPaths.length}`,
);
console.log(`ok   llms.txt Code Map paths (${checkedPaths.length}) all exist on disk`);

// 2. Bundle and test ui/editor/src/aihelp.ts in isolation.
const aihelp = await importTsModule("src/aihelp.ts");
const settingsMod = await importTsModule("src/settings.ts");

const defaults = { ...settingsMod.DEFAULT_SETTINGS };
assert.deepEqual(aihelp.nonDefaultSafeSettings(defaults), {});

const customized = {
  ...defaults,
  theme: "dracula",
  highlightOccurrences: false,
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
assert.equal(safe["editor.highlightOccurrences"], false);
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
