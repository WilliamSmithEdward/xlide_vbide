// Localization catalog, A-to-Z language ordering, detection, key coverage, and bundle hygiene (#438).

import assert from "node:assert/strict";
import { build } from "esbuild";
import { existsSync, readdirSync, readFileSync } from "node:fs";
import { mkdtemp, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import path from "node:path";
import { fileURLToPath, pathToFileURL } from "node:url";

const editorRoot = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const repoRoot = path.resolve(editorRoot, "..", "..");
const localesDir = path.join(repoRoot, "locales");
const distLocalesDir = path.join(editorRoot, "dist", "locales");

const scratch = await mkdtemp(path.join(tmpdir(), "xlide-i18n-"));

const compile = async (name) => {
  const outfile = path.join(scratch, `${name}.mjs`);
  await build({
    entryPoints: [path.join(editorRoot, "src", `${name}.ts`)],
    outfile,
    bundle: true,
    format: "esm",
    platform: "node",
    logLevel: "silent",
  });
  return import(pathToFileURL(outfile).href);
};

// Bundle i18nCatalog + i18n together in one module instance so canonical keys are registered.
const bundleOut = path.join(scratch, "i18n_bundle.mjs");
await build({
  stdin: {
    contents: `export * from "./i18n.ts";\nexport * from "./i18nCatalog.ts";\n`,
    resolveDir: path.join(editorRoot, "src"),
    loader: "ts",
  },
  outfile: bundleOut,
  bundle: true,
  format: "esm",
  platform: "node",
  logLevel: "silent",
});
const i18n = await import(pathToFileURL(bundleOut).href);

const checks = [];
const check = (name, body) => checks.push([name, body]);

const NON_ENGLISH_CODES = i18n.XLIDE_LANGUAGE_VALUES.filter((code) => code !== "en");

const SCRIPT_PATTERNS = {
  ar: /[\u0600-\u06FF]/,
  arz: /[\u0600-\u06FF]/,
  bn: /[\u0980-\u09FF]/,
  he: /[\u0590-\u05FF]/,
  hi: /[\u0900-\u097F]/,
  ja: /[\u3040-\u30FF\u4E00-\u9FFF]/,
  ko: /[\uAC00-\uD7AF]/,
  mr: /[\u0900-\u097F]/,
  ru: /[\u0400-\u04FF]/,
  te: /[\u0C00-\u0C7F]/,
  ur: /[\u0600-\u06FF]/,
  "zh-cn": /[\u4E00-\u9FFF]/,
  "zh-tw": /[\u4E00-\u9FFF]/,
};

const PRESERVED_TOKENS = [
  "Option Explicit",
  "Power Query",
  "UserForm",
  "(General)",
  "(Declarations)",
  "XLIDE",
  "VBE",
  "VBA",
];

function walkTsFiles(dir) {
  const out = [];
  for (const entry of readdirSync(dir, { withFileTypes: true })) {
    const full = path.join(dir, entry.name);
    if (entry.isDirectory()) {
      out.push(...walkTsFiles(full));
    } else if (entry.isFile() && entry.name.endsWith(".ts")) {
      out.push(full);
    }
  }
  return out;
}

check("24 supported languages are strictly sorted A to Z by English spelling everywhere", () => {
  assert.equal(i18n.XLIDE_LANGUAGE_OPTIONS.length, 24);
  const englishNames = i18n.XLIDE_LANGUAGE_OPTIONS.map((opt) => opt.label);
  const sortedEnglishNames = [...englishNames].sort((a, b) => (a < b ? -1 : a > b ? 1 : 0));
  assert.deepEqual(englishNames, sortedEnglishNames, "XLIDE_LANGUAGE_OPTIONS must be sorted A-Z by English label");

  const expectedCodes = i18n.XLIDE_LANGUAGE_OPTIONS.map((opt) => opt.code);
  assert.deepEqual([...i18n.XLIDE_LANGUAGE_VALUES], expectedCodes);

  // Verify C# ProductSettings.SupportedLanguages matches the exact A-to-Z order.
  const csSource = readFileSync(
    path.join(repoRoot, "src", "Xlide.Vbe.Core", "Editor", "ProductSettings.cs"),
    "utf8",
  );
  const csBlock = csSource.match(/SupportedLanguages\s*=\s*\[([\s\S]*?)\];/);
  assert.ok(csBlock, "Could not locate ProductSettings.SupportedLanguages");
  const csCodes = [...csBlock[1].matchAll(/"([a-z-]+)"/g)].map((m) => m[1]);
  assert.deepEqual(csCodes, expectedCodes, "ProductSettings.SupportedLanguages order mismatch");

  // Verify engine ENGINE_LANGUAGE_CODES matches the exact A-to-Z order.
  const engineSource = readFileSync(path.join(repoRoot, "engine", "src", "engineI18n.ts"), "utf8");
  const engineBlock = engineSource.match(/ENGINE_LANGUAGE_CODES\s*=\s*\[([\s\S]*?)\]\s*as const/);
  assert.ok(engineBlock, "Could not locate ENGINE_LANGUAGE_CODES");
  const engineCodes = [...engineBlock[1].matchAll(/'([a-z-]+)'/g)].map((m) => m[1]);
  assert.deepEqual(engineCodes, expectedCodes, "ENGINE_LANGUAGE_CODES order mismatch");

  // Verify locales/README.md table lists all 24 languages in exact A-to-Z English-name order.
  const readme = readFileSync(path.join(localesDir, "README.md"), "utf8");
  const tableCodes = [...readme.matchAll(/^\|\s*`([a-z-]+)`\s*\|/gm)].map((m) => m[1]);
  assert.deepEqual(tableCodes, expectedCodes, "locales/README.md language table order mismatch");
});

check("Office and OS locale detection maps regional aliases and falls back to English", () => {
  assert.equal(i18n.detectPreferredXlideLanguage("ja-JP"), "ja");
  assert.equal(i18n.detectPreferredXlideLanguage("zh-Hans-CN"), "zh-cn");
  assert.equal(i18n.detectPreferredXlideLanguage("zh-SG"), "zh-cn");
  assert.equal(i18n.detectPreferredXlideLanguage("zh-Hant-HK"), "zh-tw");
  assert.equal(i18n.detectPreferredXlideLanguage("zh-MO"), "zh-tw");
  assert.equal(i18n.detectPreferredXlideLanguage("pt-PT"), "pt-br");
  assert.equal(i18n.detectPreferredXlideLanguage("pt-BR"), "pt-br");
  assert.equal(i18n.detectPreferredXlideLanguage("ar-EG"), "arz");
  assert.equal(i18n.detectPreferredXlideLanguage("ar-SA"), "ar");
  assert.equal(i18n.detectPreferredXlideLanguage("iw-IL"), "he");
  assert.equal(i18n.detectPreferredXlideLanguage("in-ID"), "id");
  assert.equal(i18n.detectPreferredXlideLanguage("fr-CA"), "fr");
  assert.equal(i18n.detectPreferredXlideLanguage("tlh-KL"), "en");
  assert.equal(i18n.detectPreferredXlideLanguage(""), "en");
  assert.equal(i18n.detectPreferredXlideLanguage(undefined), "en");

  assert.equal(i18n.resolveInitialPopupLanguage("", "de-DE"), "de");
  assert.equal(i18n.resolveInitialPopupLanguage("ko", "de-DE"), "ko");
  assert.equal(i18n.resolveInitialPopupLanguage("", "tlh-KL"), "en");

  for (const rtl of ["ar", "arz", "he", "ur"]) {
    assert.equal(i18n.textDirectionForLanguage(rtl), "rtl");
  }
  for (const code of i18n.XLIDE_LANGUAGE_VALUES) {
    if (!["ar", "arz", "he", "ur"].includes(code)) {
      assert.equal(i18n.textDirectionForLanguage(code), "ltr");
    }
    const copy = i18n.LOCALIZATION_POPUP_COPY[code];
    assert.ok(copy && copy.title && copy.applyButton && copy.closeButton, `missing popup copy for ${code}`);
    assert.equal(copy.bannerLinkText, "locales/README.md");
    assert.equal(copy.disclaimerLinkText, "WilliamSmithEdward/xlide_vbide");
  }
});

check("every static uiT(...) and engineUiT(...) key in source exists in CANONICAL_VBIDE_UI_MESSAGES", () => {
  const canonical = i18n.CANONICAL_VBIDE_UI_MESSAGES;
  const sourceFiles = [
    ...walkTsFiles(path.join(editorRoot, "src")),
    ...walkTsFiles(path.join(repoRoot, "engine", "src")),
  ];
  const missing = [];
  for (const file of sourceFiles) {
    const text = readFileSync(file, "utf8");
    for (const match of text.matchAll(/\b(?:uiT|engineUiT)\(\s*["'](ui\.[A-Za-z0-9_.]+)["']/g)) {
      const key = match[1];
      if (!(key in canonical)) {
        missing.push(`${path.relative(repoRoot, file)}: ${key}`);
      }
    }
    // Also check data-i18n / StaticDomBinding string keys in staticDomI18n.ts.
    if (file.endsWith("staticDomI18n.ts")) {
      for (const match of text.matchAll(/["'](ui\.vbide\.[A-Za-z0-9_.]+)["']/g)) {
        const key = match[1];
        if (!(key in canonical)) {
          missing.push(`${path.relative(repoRoot, file)}: ${key}`);
        }
      }
    }
  }
  assert.deepEqual(missing, [], `Unregistered UI keys:\n${missing.join("\n")}`);
});

check("repository root has zero loose localization files and locales/ holds all 46 packs + README.md", () => {
  const rootEntries = readdirSync(repoRoot);
  const looseRootFiles = rootEntries.filter(
    (name) => /^package\.nls/i.test(name) || /^ui\.[a-z-]+\.json$/i.test(name),
  );
  assert.deepEqual(looseRootFiles, [], `Unexpected loose localization files at repo root: ${looseRootFiles.join(", ")}`);

  const localeFiles = readdirSync(localesDir).sort();
  const expectedFiles = [
    "README.md",
    ...NON_ENGLISH_CODES.map((c) => `${c}.json`),
    ...NON_ENGLISH_CODES.map((c) => `ui.${c}.json`),
  ].sort();
  assert.deepEqual(localeFiles, expectedFiles);
});

check("all 23 UI packs and 23 analyzer packs pass UTF-8 no-BOM, placeholder, token, script, and no-em-dash checks", () => {
  const canonical = i18n.CANONICAL_VBIDE_UI_MESSAGES;
  const canonicalKeys = Object.keys(canonical);
  assert.ok(canonicalKeys.length >= 500, `expected >= 500 canonical UI keys, got ${canonicalKeys.length}`);

  // Check canonical TS files and README for em dashes or stray control chars.
  for (const rel of ["locales/README.md", "ui/editor/src/i18n.ts", "ui/editor/src/i18nCatalog.ts"]) {
    const raw = readFileSync(path.join(repoRoot, rel));
    assert.ok(!(raw[0] === 0xef && raw[1] === 0xbb && raw[2] === 0xbf), `UTF-8 BOM in ${rel}`);
    const text = raw.toString("utf8");
    assert.ok(!text.includes("\u2014"), `Em dash (U+2014) found in ${rel}`);
    assert.ok(!/[\x00-\x08\x0B\x0C\x0E-\x1F\uFFFD]/.test(text), `Control/replacement char in ${rel}`);
  }

  for (const code of NON_ENGLISH_CODES) {
    // 1. Analyzer pack (`locales/<code>.json`)
    const analyzerPath = path.join(localesDir, `${code}.json`);
    const analyzerRaw = readFileSync(analyzerPath);
    assert.ok(!(analyzerRaw[0] === 0xef && analyzerRaw[1] === 0xbb && analyzerRaw[2] === 0xbf), `BOM in ${code}.json`);
    const analyzerText = analyzerRaw.toString("utf8");
    assert.ok(!analyzerText.includes("\u2014"), `Em dash in locales/${code}.json`);
    assert.ok(!/[\x00-\x08\x0B\x0C\x0E-\x1F\uFFFD]/.test(analyzerText), `Control char in locales/${code}.json`);
    const analyzerJson = JSON.parse(analyzerText);
    assert.ok(Object.keys(analyzerJson).length > 500, `Analyzer catalog ${code}.json looks incomplete`);

    // 2. UI pack (`locales/ui.<code>.json`)
    const uiPath = path.join(localesDir, `ui.${code}.json`);
    const uiRaw = readFileSync(uiPath);
    assert.ok(!(uiRaw[0] === 0xef && uiRaw[1] === 0xbb && uiRaw[2] === 0xbf), `BOM in ui.${code}.json`);
    const uiText = uiRaw.toString("utf8");
    assert.ok(!uiText.includes("\u2014"), `Em dash in locales/ui.${code}.json`);
    assert.ok(!/[\x00-\x08\x0B\x0C\x0E-\x1F\uFFFD]/.test(uiText), `Control char in locales/ui.${code}.json`);
    const uiJson = JSON.parse(uiText);

    const issues = i18n.validateUiLocaleCatalog(uiJson);
    assert.deepEqual(issues, [], `Validation issues in ui.${code}.json: ${JSON.stringify(issues.slice(0, 5))}`);

    for (const key of canonicalKeys) {
      assert.ok(
        typeof uiJson[key] === "string" && uiJson[key].trim().length > 0,
        `Missing key ${key} in ui.${code}.json`,
      );
      for (const token of PRESERVED_TOKENS) {
        if (canonical[key].includes(token)) {
          assert.ok(
            uiJson[key].includes(token),
            `Key ${key} in ui.${code}.json dropped technical token "${token}": ${uiJson[key]}`,
          );
        }
      }
    }

    const scriptRe = SCRIPT_PATTERNS[code];
    if (scriptRe) {
      let scriptMatches = 0;
      for (const val of Object.values(uiJson)) {
        if (scriptRe.test(val)) {
          scriptMatches++;
        }
      }
      assert.ok(
        scriptMatches >= Math.floor(canonicalKeys.length * 0.75),
        `ui.${code}.json has too few target-script entries (${scriptMatches}/${canonicalKeys.length})`,
      );
    }

    if (existsSync(distLocalesDir)) {
      assert.ok(existsSync(path.join(distLocalesDir, `${code}.json`)), `Missing dist/locales/${code}.json`);
      assert.ok(existsSync(path.join(distLocalesDir, `ui.${code}.json`)), `Missing dist/locales/ui.${code}.json`);
    }
  }

  // Test runtime switching and interpolation across one pack.
  const jaJson = JSON.parse(readFileSync(path.join(localesDir, "ui.ja.json"), "utf8"));
  i18n.setUiMessages(jaJson, "ja");
  assert.equal(i18n.getActiveUiLanguage(), "ja");
  const tagMsg = i18n.uiT("ui.vbide.tags.buttonPickedOf", { picked: 2, total: 5 });
  assert.ok(tagMsg.includes("2") && tagMsg.includes("5"), `Expected interpolated numbers in ${tagMsg}`);
  i18n.resetUiMessages();
  assert.equal(i18n.getActiveUiLanguage(), "en");
  assert.equal(i18n.uiT("ui.vbide.tags.buttonPickedOf", { picked: 2, total: 3 }), "Tags: 2 of 3");
});

let failed = 0;
for (const [name, body] of checks) {
  try {
    body();
    console.log(`ok   ${name}`);
  } catch (error) {
    failed++;
    console.log(`FAIL ${name}\n     ${error.message.split("\n").join("\n     ")}`);
  }
}

await rm(scratch, { recursive: true, force: true });
console.log(`${checks.length - failed}/${checks.length} passed`);
process.exit(failed ? 1 : 0);
