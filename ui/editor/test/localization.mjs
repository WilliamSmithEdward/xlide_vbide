// Localization catalog, A-to-Z language ordering, detection, key coverage, and bundle hygiene (#438).

import assert from "node:assert/strict";
import { existsSync, readdirSync, readFileSync } from "node:fs";
import path from "node:path";
import { editorRoot, importTsSource } from "./_bundle.mjs";

const repoRoot = path.resolve(editorRoot, "..", "..");
const localesDir = path.join(repoRoot, "locales");
const distLocalesDir = path.join(editorRoot, "dist", "locales");

// Bundle i18nCatalog + i18n together in one module instance so canonical keys are registered.
const i18n = await importTsSource(
  `export * from "./i18n.ts";\nexport * from "./i18nCatalog.ts";\n`,
  { resolveDir: path.join(editorRoot, "src") },
);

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

// Technical tokens that stay untranslated across every UI locale.
// "UserForm" is intentionally omitted (#618): localized Microsoft Office VBE editions
// translate it in UI menus and labels (for example Japanese "ユーザー フォーム",
// Simplified Chinese "用户窗体", Traditional Chinese "使用者表單", Korean "사용자 정의 폼"),
// so each locale pack may localize it or keep "UserForm" to match native VBE.
const PRESERVED_TOKENS = [
  "Option Explicit",
  "Power Query",
  "(General)",
  "(Declarations)",
  "XLIDE",
  "VBE",
  "VBA",
];

// Disallow bidi overrides/isolates/marks, BOM, zero-width space, ASCII control chars, and U+FFFD.
const DISALLOWED_CHAR_RE =
  // eslint-disable-next-line no-control-regex
  /[\x00-\x08\x0B\x0C\x0E-\x1F\u200B\u200E\u200F\u202A-\u202E\u2066-\u2069\uFEFF\uFFFD]/;

function walkFiles(dir, ext) {
  const out = [];
  for (const entry of readdirSync(dir, { withFileTypes: true })) {
    if (entry.name === "bin" || entry.name === "obj" || entry.name === "node_modules") {
      continue;
    }
    const full = path.join(dir, entry.name);
    if (entry.isDirectory()) {
      out.push(...walkFiles(full, ext));
    } else if (entry.isFile() && entry.name.endsWith(ext)) {
      out.push(full);
    }
  }
  return out;
}

function walkTsFiles(dir) {
  return walkFiles(dir, ".ts");
}

check("24 supported languages are strictly sorted A to Z by English spelling everywhere", () => {
  assert.equal(i18n.XLIDE_LANGUAGE_OPTIONS.length, 24);
  const englishNames = i18n.XLIDE_LANGUAGE_OPTIONS.map((opt) => opt.label);
  const sortedEnglishNames = [...englishNames].sort((a, b) => (a < b ? -1 : a > b ? 1 : 0));
  assert.deepEqual(
    englishNames,
    sortedEnglishNames,
    "XLIDE_LANGUAGE_OPTIONS must be sorted A-Z by English label",
  );

  const expectedCodes = i18n.XLIDE_LANGUAGE_OPTIONS.map((opt) => opt.code);
  assert.deepEqual([...i18n.XLIDE_LANGUAGE_VALUES], expectedCodes);

  const csSource = readFileSync(
    path.join(repoRoot, "src", "Xlide.Vbe.Core", "Editor", "ProductSettings.cs"),
    "utf8",
  );
  const csBlock = csSource.match(/SupportedLanguages\s*=\s*\[([\s\S]*?)\];/);
  assert.ok(csBlock, "Could not locate ProductSettings.SupportedLanguages");
  const csCodes = [...csBlock[1].matchAll(/"([a-z-]+)"/g)].map((m) => m[1]);
  assert.deepEqual(csCodes, expectedCodes, "ProductSettings.SupportedLanguages order mismatch");

  const engineSource = readFileSync(path.join(repoRoot, "engine", "src", "engineI18n.ts"), "utf8");
  const engineBlock = engineSource.match(/ENGINE_LANGUAGE_CODES\s*=\s*\[([\s\S]*?)\]\s*as const/);
  assert.ok(engineBlock, "Could not locate ENGINE_LANGUAGE_CODES");
  const engineCodes = [...engineBlock[1].matchAll(/'([a-z-]+)'/g)].map((m) => m[1]);
  assert.deepEqual(engineCodes, expectedCodes, "ENGINE_LANGUAGE_CODES order mismatch");

  const readme = readFileSync(path.join(localesDir, "README.md"), "utf8");
  const tableCodes = [...readme.matchAll(/^\|\s*`([a-z-]+)`\s*\|/gm)].map((m) => m[1]);
  assert.deepEqual(tableCodes, expectedCodes, "locales/README.md language table order mismatch");
});

check(
  "Office and OS locale detection maps regional aliases, guards Object.prototype keys, and falls back to English",
  () => {
    assert.equal(i18n.detectPreferredXlideLanguage("ja-JP"), "ja");
    assert.equal(i18n.detectPreferredXlideLanguage("zh"), "zh-cn");
    assert.equal(i18n.detectPreferredXlideLanguage("zh-Hans-CN"), "zh-cn");
    assert.equal(i18n.detectPreferredXlideLanguage("zh-SG"), "zh-cn");
    assert.equal(i18n.detectPreferredXlideLanguage("zh-Hant-HK"), "zh-tw");
    assert.equal(i18n.detectPreferredXlideLanguage("zh-MO"), "zh-tw");
    assert.equal(i18n.detectPreferredXlideLanguage("pt-PT"), "pt-br");
    assert.equal(i18n.detectPreferredXlideLanguage("pt-BR"), "pt-br");
    assert.equal(i18n.detectPreferredXlideLanguage("ar-EG"), "arz");
    assert.equal(i18n.detectPreferredXlideLanguage("arz-EG"), "arz");
    assert.equal(i18n.detectPreferredXlideLanguage("ar-SA"), "ar");
    assert.equal(i18n.detectPreferredXlideLanguage("iw-IL"), "he");
    assert.equal(i18n.detectPreferredXlideLanguage("in-ID"), "id");
    assert.equal(i18n.detectPreferredXlideLanguage("pcm-NG"), "pcm");
    assert.equal(i18n.detectPreferredXlideLanguage("fr-CA"), "fr");
    assert.equal(i18n.detectPreferredXlideLanguage("tlh-KL"), "en");
    assert.equal(i18n.detectPreferredXlideLanguage(""), "en");
    assert.equal(i18n.detectPreferredXlideLanguage(undefined), "en");

    for (const protoKey of ["constructor", "__proto__", "toString", "valueOf", "hasOwnProperty"]) {
      assert.equal(i18n.normalizeConfiguredLanguage(protoKey), "");
      assert.equal(i18n.normalizeXlideLanguage(protoKey), "en");
      assert.equal(i18n.detectPreferredXlideLanguage(protoKey), "en");
      assert.equal(i18n.resolveInitialPopupLanguage(protoKey, "de-DE"), "de");
      assert.equal(i18n.textDirectionForLanguage(protoKey), "ltr");
    }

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
      assert.ok(
        copy && copy.title && copy.applyButton && copy.closeButton,
        `missing popup copy for ${code}`,
      );
      assert.equal(copy.bannerLinkText, "locales/README.md");
      assert.equal(copy.disclaimerLinkText, "WilliamSmithEdward/xlide_vbide");
    }
  },
);

check(
  "every UI key in source exists in CANONICAL_VBIDE_UI_MESSAGES and zero canonical keys sit unused",
  () => {
    const canonical = i18n.CANONICAL_VBIDE_UI_MESSAGES;
    const sourceFiles = [
      ...walkTsFiles(path.join(editorRoot, "src")).filter((f) => !f.endsWith("i18nCatalog.ts")),
      ...walkTsFiles(path.join(repoRoot, "engine", "src")),
      ...walkFiles(path.join(repoRoot, "src", "Xlide.Vbe.Shim"), ".cs"),
    ];
    const missing = [];
    const referenced = new Set();
    for (const file of sourceFiles) {
      const text = readFileSync(file, "utf8");
      for (const match of text.matchAll(
        /\b(?:uiT|engineUiT|HostText|HostTitleText)\(\s*["'](ui\.[A-Za-z0-9_.]+)["']/g,
      )) {
        const key = match[1];
        referenced.add(key);
        if (!(key in canonical)) {
          missing.push(`${path.relative(repoRoot, file)}: ${key}`);
        }
      }
      for (const match of text.matchAll(
        /["'](ui\.(?:vbide|views|webviews|commands|engine)\.[A-Za-z0-9_.]+)["']/g,
      )) {
        const key = match[1];
        referenced.add(key);
        if (file.endsWith("staticDomI18n.ts") && !(key in canonical)) {
          missing.push(`${path.relative(repoRoot, file)}: ${key}`);
        }
      }
    }
    assert.deepEqual(missing, [], `Unregistered UI keys:\n${missing.join("\n")}`);

    const unused = Object.keys(canonical).filter((key) => !referenced.has(key));
    assert.deepEqual(unused, [], `Unused canonical UI keys:\n${unused.join("\n")}`);
  },
);

check(
  "validateUiLocaleCatalog detects unknown keys, missing/extra placeholders, and malformed stray braces",
  () => {
    const bad = i18n.validateUiLocaleCatalog({
      "ui.vbide.unknown.fake": "Hello",
      "ui.vbide.status.position": "Ln {line}, Col {col}",
      "ui.vbide.pane.closeNamed": "Close {title",
    });
    assert.ok(bad.some((one) => one.kind === "unknown-key" && one.key === "ui.vbide.unknown.fake"));
    assert.ok(
      bad.some(
        (one) => one.kind === "placeholder-mismatch" && one.key === "ui.vbide.status.position",
      ),
    );
    assert.ok(
      bad.some(
        (one) => one.kind === "malformed-placeholder" && one.key === "ui.vbide.pane.closeNamed",
      ),
    );
  },
);

check(
  "loadAndApplyUiLanguage recovers from transient fetch failure and deduplicates repeated calls",
  async () => {
    const prevFetch = globalThis.fetch;
    const prevDoc = globalThis.document;
    let fetchCalls = 0;
    let shouldFail = true;
    const fakeDocElement = { lang: "en", dir: "ltr" };
    globalThis.document = {
      baseURI: "https://xlide.local/index.html",
      documentElement: fakeDocElement,
    };
    globalThis.fetch = async () => {
      fetchCalls++;
      if (shouldFail) {
        throw new Error("simulated network failure");
      }
      return {
        ok: true,
        json: async () => ({ "ui.vbide.pane.explorer": "مستكشف" }),
      };
    };

    try {
      i18n.resetUiMessages();
      let notifications = 0;
      const stop = i18n.onDidChangeUiLanguage(() => {
        notifications++;
      });

      // 1. Transient failure for RTL Arabic keeps active language English LTR (never RTL English).
      const first = await i18n.loadAndApplyUiLanguage("ar");
      assert.equal(first, "en");
      assert.equal(i18n.getActiveUiLanguage(), "en");
      assert.equal(fakeDocElement.dir, "ltr");
      assert.equal(notifications, 0);

      // 2. Subsequent retry succeeds, flips dir=rtl, and notifies listeners.
      shouldFail = false;
      const second = await i18n.loadAndApplyUiLanguage("ar");
      assert.equal(second, "ar");
      assert.equal(i18n.getActiveUiLanguage(), "ar");
      assert.equal(fakeDocElement.dir, "rtl");
      assert.equal(i18n.uiT("ui.vbide.pane.explorer"), "مستكشف");
      assert.equal(notifications, 1);

      // 3. Repeated settings echo for the same loaded language is a fast-path no-op.
      const callsBeforeRepeat = fetchCalls;
      const third = await i18n.loadAndApplyUiLanguage("ar");
      assert.equal(third, "ar");
      assert.equal(fetchCalls, callsBeforeRepeat);
      assert.equal(notifications, 1);

      stop();
      await i18n.loadAndApplyUiLanguage("en");
    } finally {
      i18n.resetUiMessages();
      globalThis.fetch = prevFetch;
      globalThis.document = prevDoc;
    }
  },
);

check(
  "repository root has zero loose localization files and locales/ holds all 46 packs + README.md",
  () => {
    const rootEntries = readdirSync(repoRoot);
    const looseRootFiles = rootEntries.filter(
      (name) => /^package\.nls/i.test(name) || /^ui\.[a-z-]+\.json$/i.test(name),
    );
    assert.deepEqual(
      looseRootFiles,
      [],
      `Unexpected loose localization files at repo root: ${looseRootFiles.join(", ")}`,
    );

    const localeFiles = readdirSync(localesDir).sort();
    const expectedFiles = [
      "README.md",
      ...NON_ENGLISH_CODES.map((c) => `${c}.json`),
      ...NON_ENGLISH_CODES.map((c) => `ui.${c}.json`),
    ].sort();
    assert.deepEqual(localeFiles, expectedFiles);
  },
);

check(
  "all 23 UI packs and 23 analyzer packs pass UTF-8 no-BOM, key parity, placeholder, token, script, and character hygiene checks",
  () => {
    const canonical = i18n.CANONICAL_VBIDE_UI_MESSAGES;
    const canonicalKeys = Object.keys(canonical);
    assert.equal(
      canonicalKeys.length,
      3767,
      `expected 3767 canonical UI keys, got ${canonicalKeys.length}`,
    );
    const readmeText = readFileSync(path.join(localesDir, "README.md"), "utf8");
    const expectedCountLabel = `${canonicalKeys.length.toLocaleString("en-US")} keys`;
    assert.ok(
      readmeText.includes(expectedCountLabel),
      `locales/README.md must document current UI catalog count (${expectedCountLabel})`,
    );

    for (const rel of [
      "locales/README.md",
      "ui/editor/src/i18n.ts",
      "ui/editor/src/i18nCatalog.ts",
    ]) {
      const raw = readFileSync(path.join(repoRoot, rel));
      assert.ok(!(raw[0] === 0xef && raw[1] === 0xbb && raw[2] === 0xbf), `UTF-8 BOM in ${rel}`);
      const text = raw.toString("utf8");
      assert.ok(!text.includes("\u2014"), `Em dash (U+2014) found in ${rel}`);
      assert.ok(!DISALLOWED_CHAR_RE.test(text), `Disallowed control/bidi char in ${rel}`);
    }

    let referenceAnalyzerKeys = null;
    let referenceAnalyzerPlaceholders = null;

    for (const code of NON_ENGLISH_CODES) {
      // 1. Analyzer pack (`locales/<code>.json`)
      const analyzerPath = path.join(localesDir, `${code}.json`);
      const analyzerRaw = readFileSync(analyzerPath);
      assert.ok(
        !(analyzerRaw[0] === 0xef && analyzerRaw[1] === 0xbb && analyzerRaw[2] === 0xbf),
        `BOM in ${code}.json`,
      );
      const analyzerText = analyzerRaw.toString("utf8");
      assert.ok(!analyzerText.includes("\u2014"), `Em dash in locales/${code}.json`);
      assert.ok(
        !DISALLOWED_CHAR_RE.test(analyzerText),
        `Disallowed control/bidi char in locales/${code}.json`,
      );
      const analyzerJson = JSON.parse(analyzerText);
      const analyzerKeys = Object.keys(analyzerJson).sort();
      assert.equal(
        analyzerKeys.length,
        2444,
        `Expected 2444 keys in locales/${code}.json, got ${analyzerKeys.length}`,
      );

      if (!referenceAnalyzerKeys) {
        referenceAnalyzerKeys = analyzerKeys;
        referenceAnalyzerPlaceholders = new Map(
          analyzerKeys.map((k) => [
            k,
            [...i18n.extractUiPlaceholders(analyzerJson[k])].sort().join(","),
          ]),
        );
      } else {
        assert.deepEqual(
          analyzerKeys,
          referenceAnalyzerKeys,
          `Analyzer key set mismatch in locales/${code}.json`,
        );
        for (const k of analyzerKeys) {
          const val = analyzerJson[k];
          assert.ok(
            typeof val === "string" && val.trim().length > 0,
            `Empty value for ${k} in locales/${code}.json`,
          );
          const stripped = val.replace(/\{[A-Za-z_][A-Za-z0-9_]*\}/g, "");
          assert.ok(
            !stripped.includes("{") && !stripped.includes("}"),
            `Malformed brace in locales/${code}.json [${k}]`,
          );
          const actualPh = [...i18n.extractUiPlaceholders(val)].sort().join(",");
          assert.equal(
            actualPh,
            referenceAnalyzerPlaceholders.get(k),
            `Placeholder mismatch in locales/${code}.json [${k}]: expected {${referenceAnalyzerPlaceholders.get(k)}}, got {${actualPh}}`,
          );
        }
      }

      // Regression guard (#582): Word.Selection.MoveRight Unit permits 1, 2, 3, 12, and 16
      // (wdCharacter, wdWord, wdSentence, wdCell, wdItem) in order (either grouped or paired).
      const moveRightUnit = analyzerJson["vba.phrase.hostArgumentsLimits.runsMoveRightUnit"];
      assert.match(
        moveRightUnit,
        /\b1\b[\s\S]*\b3\b[\s\S]*\b12\b[\s\S]*\b16\b/,
        `runsMoveRightUnit numeric values mismatch in locales/${code}.json: ${moveRightUnit}`,
      );
      assert.match(
        moveRightUnit,
        /\bwdCharacter\b[\s\S]*\bwdWord\b[\s\S]*\bwdSentence\b[\s\S]*\bwdCell\b[\s\S]*\bwdItem\b/,
        `runsMoveRightUnit WdUnits constants mismatch in locales/${code}.json: ${moveRightUnit}`,
      );

      // 2. UI pack (`locales/ui.<code>.json`)
      const uiPath = path.join(localesDir, `ui.${code}.json`);
      const uiRaw = readFileSync(uiPath);
      assert.ok(
        !(uiRaw[0] === 0xef && uiRaw[1] === 0xbb && uiRaw[2] === 0xbf),
        `BOM in ui.${code}.json`,
      );
      const uiText = uiRaw.toString("utf8");
      assert.ok(!uiText.includes("\u2014"), `Em dash in locales/ui.${code}.json`);
      assert.ok(
        !DISALLOWED_CHAR_RE.test(uiText),
        `Disallowed control/bidi char in locales/ui.${code}.json`,
      );
      assert.ok(!uiText.includes("\u200C"), `Unexpected U+200C in locales/ui.${code}.json`);
      const uiJson = JSON.parse(uiText);

      const issues = i18n.validateUiLocaleCatalog(uiJson);
      assert.deepEqual(
        issues,
        [],
        `Validation issues in ui.${code}.json: ${JSON.stringify(issues.slice(0, 5))}`,
      );
      assert.equal(
        Object.keys(uiJson).length,
        canonicalKeys.length,
        `Key count mismatch in ui.${code}.json`,
      );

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
        let uiScriptMatches = 0;
        for (const val of Object.values(uiJson)) {
          if (scriptRe.test(val)) uiScriptMatches++;
        }
        assert.ok(
          uiScriptMatches >= Math.floor(canonicalKeys.length * 0.75),
          `ui.${code}.json has too few target-script entries (${uiScriptMatches}/${canonicalKeys.length})`,
        );

        let analyzerScriptMatches = 0;
        for (const val of Object.values(analyzerJson)) {
          if (scriptRe.test(val)) analyzerScriptMatches++;
        }
        assert.ok(
          analyzerScriptMatches >= Math.floor(analyzerKeys.length * 0.75),
          `${code}.json has too few target-script entries (${analyzerScriptMatches}/${analyzerKeys.length})`,
        );
      }

      if (existsSync(distLocalesDir)) {
        assert.ok(
          existsSync(path.join(distLocalesDir, `${code}.json`)),
          `Missing dist/locales/${code}.json`,
        );
        assert.ok(
          existsSync(path.join(distLocalesDir, `ui.${code}.json`)),
          `Missing dist/locales/ui.${code}.json`,
        );
      }
    }

    const jaJson = JSON.parse(readFileSync(path.join(localesDir, "ui.ja.json"), "utf8"));
    i18n.setUiMessages(jaJson, "ja");
    assert.equal(i18n.getActiveUiLanguage(), "ja");
    const tagMsg = i18n.uiT("ui.vbide.tags.buttonPickedOf", { picked: 2, total: 5 });
    assert.ok(
      tagMsg.includes("2") && tagMsg.includes("5"),
      `Expected interpolated numbers in ${tagMsg}`,
    );
    i18n.resetUiMessages();
    assert.equal(i18n.getActiveUiLanguage(), "en");
    assert.equal(i18n.uiT("ui.vbide.tags.buttonPickedOf", { picked: 2, total: 3 }), "Tags: 2 of 3");
  },
);

check(
  "isImeComposing guards CJK IME composition events and locale formatters follow active UI language",
  () => {
    assert.equal(i18n.isImeComposing({ isComposing: true, keyCode: 13 }), true);
    assert.equal(i18n.isImeComposing({ isComposing: false, keyCode: 229 }), true);
    assert.equal(i18n.isImeComposing({ isComposing: false, keyCode: 13 }), false);

    const sampleDate = new Date(2026, 11, 25, 14, 30, 0);
    i18n.setUiMessages({ "ui.vbide.pane.explorer": "Explorer" }, "de");
    const deNum = i18n.formatLocaleNumber(12345);
    assert.equal(deNum, (12345).toLocaleString("de"));
    assert.ok(i18n.formatLocaleDate(sampleDate, { month: "short", day: "numeric" }).length > 0);
    assert.ok(i18n.formatLocaleTime(sampleDate, { hour: "numeric", minute: "2-digit" }).length > 0);
    assert.ok(i18n.formatLocaleDateTime(sampleDate).length > 0);
    assert.equal(
      i18n.uiTPlural("ui.vbide.bookmarks.summaryOne", "ui.vbide.bookmarks.summary", 1),
      "1 bookmark",
    );
    assert.equal(
      i18n.uiTPlural("ui.vbide.bookmarks.summaryOne", "ui.vbide.bookmarks.summary", 3),
      "3 bookmarks",
    );
    assert.ok(i18n.compareLocaleStrings("alpha", "Beta") < 0);
    assert.ok(i18n.compareLocaleStringsNumeric("Row 2", "Row 10") < 0);
    i18n.resetUiMessages();
  },
);

check(
  "Monaco Code Action menu headers localize dynamically without mutating frozen descriptors (#606)",
  async () => {
    const monacoNls = await importTsSource(`export * from "./monacoNls.ts";\n`, {
      resolveDir: path.join(editorRoot, "src"),
    });
    const ruleLabel = await importTsSource(`export * from "./rulelabel.ts";\n`, {
      resolveDir: path.join(editorRoot, "src"),
    });

    const frozenQuickFix = Object.freeze({ title: "Quick Fix", kind: "quickfix" });
    const frozenMore = Object.freeze({ title: "More Actions...", kind: "" });
    const items = [
      { kind: "header", group: frozenQuickFix },
      { kind: "action", label: "Fix item", group: frozenQuickFix },
      { kind: "header", group: Object.freeze({ title: "Extract" }) },
      { kind: "header", group: Object.freeze({ title: "Inline" }) },
      { kind: "header", group: Object.freeze({ title: "Rewrite" }) },
      { kind: "header", group: Object.freeze({ title: "Move" }) },
      { kind: "header", group: Object.freeze({ title: "Surround With" }) },
      { kind: "header", group: Object.freeze({ title: "Source Action" }) },
      { kind: "header", group: frozenMore },
    ];

    const jaJson = JSON.parse(readFileSync(path.join(localesDir, "ui.ja.json"), "utf8"));
    i18n.setUiMessages(jaJson, "ja");
    monacoNls.setMonacoNlsTranslator((key, params) => i18n.uiT(key, params));

    const jaItems = monacoNls.localizeActionWidgetItems(items);
    assert.equal(jaItems[0].group.title, "クイック修正");
    assert.equal(jaItems[1].group.title, "クイック修正");
    assert.equal(jaItems[1].label, "Fix item");
    assert.equal(jaItems[2].group.title, jaJson["ui.vbide.monaco.extract"]);
    assert.equal(jaItems[3].group.title, jaJson["ui.vbide.monaco.inline"]);
    assert.equal(jaItems[4].group.title, jaJson["ui.vbide.monaco.rewrite"]);
    assert.equal(jaItems[5].group.title, jaJson["ui.vbide.monaco.move"]);
    assert.equal(jaItems[6].group.title, jaJson["ui.vbide.monaco.surroundWith"]);
    assert.equal(jaItems[7].group.title, jaJson["ui.vbide.monaco.sourceAction"]);
    assert.equal(jaItems[8].group.title, jaJson["ui.vbide.monaco.moreActions"]);
    // Frozen original descriptors remain untouched so subsequent language switches re-translate cleanly.
    assert.equal(frozenQuickFix.title, "Quick Fix");
    assert.equal(frozenMore.title, "More Actions...");

    const deJson = JSON.parse(readFileSync(path.join(localesDir, "ui.de.json"), "utf8"));
    i18n.setUiMessages(deJson, "de");
    const deItems = monacoNls.localizeActionWidgetItems(items);
    assert.equal(deItems[0].group.title, deJson["ui.vbide.monaco.quickFix"]);
    assert.equal(deItems[8].group.title, deJson["ui.vbide.monaco.moreActions"]);

    i18n.resetUiMessages();
    const enItems = monacoNls.localizeActionWidgetItems(items);
    assert.equal(enItems[0].group.title, "Quick Fix");
    monacoNls.setMonacoNlsTranslator(null);

    // formatDiagnosticRuleLabel matches upstream `<localized title> (<code>)` format (#606).
    const jaAnalyzer = JSON.parse(readFileSync(path.join(localesDir, "ja.json"), "utf8"));
    assert.equal(
      ruleLabel.formatDiagnosticRuleLabel(
        "unused-variable",
        jaAnalyzer["rule.unused-variable.title"],
      ),
      "使用されていない変数または定数 (unused-variable)",
    );
    assert.equal(
      ruleLabel.formatDiagnosticRuleLabel("unused-variable", "Unused variable or constant"),
      "Unused variable or constant (unused-variable)",
    );
    assert.equal(ruleLabel.formatDiagnosticRuleLabel("unused-variable", ""), "unused-variable");
    assert.equal(
      ruleLabel.formatDiagnosticRuleLabel("unused-variable", undefined),
      "unused-variable",
    );
    assert.equal(
      ruleLabel.formatDiagnosticRuleLabel("unused-variable", "UNUSED-VARIABLE"),
      "unused-variable",
    );
  },
);

check(
  "UI locales may localize UserForm to match native VBE terminology without tripping PRESERVED_TOKENS (#618)",
  () => {
    assert.equal(PRESERVED_TOKENS.includes("UserForm"), false);

    const expectedLocalizedKinds = {
      ar: "نموذج مستخدم",
      arz: "نموذج مستخدم",
      bn: "ইউজারফর্ম",
      he: "טופס משתמש",
      hi: "यूज़रफ़ॉर्म",
      id: "Formulir Pengguna",
      ja: "ユーザー フォーム",
      ko: "사용자 정의 폼",
      mr: "युजरफॉर्म",
      sw: "Fomu ya Mtumiaji",
      te: "యూజర్ ఫారమ్",
      ur: "یوزر فارم",
      vi: "Biểu mẫu người dùng",
      "zh-cn": "用户窗体",
      "zh-tw": "使用者表單",
    };

    for (const [code, expected] of Object.entries(expectedLocalizedKinds)) {
      const uiJson = JSON.parse(readFileSync(path.join(localesDir, `ui.${code}.json`), "utf8"));
      assert.equal(
        uiJson["ui.vbide.props.kind.userform"],
        expected,
        `Expected localized UserForm kind in ui.${code}.json`,
      );
      assert.equal(
        uiJson["ui.vbide.explorer.newUserForm"].includes("UserForm"),
        false,
        `Expected localized newUserForm label in ui.${code}.json`,
      );
    }

    const jaJson = JSON.parse(readFileSync(path.join(localesDir, "ui.ja.json"), "utf8"));
    assert.equal(jaJson["ui.vbide.explorer.kind.userform"], "ユーザー フォーム");
    assert.equal(jaJson["ui.vbide.explorer.newUserForm"], "新しいユーザー フォーム");
    assert.equal(jaJson["ui.vbide.action.runSubUserForm"], "Sub/ユーザー フォームの実行");
    assert.equal(jaJson["ui.vbide.native.filter.vbaUserForm"], "VBA ユーザー フォーム");
    assert.equal(jaJson["ui.vbide.explorer.kind.module"], "標準モジュール");
    assert.equal(jaJson["ui.vbide.explorer.newModule"], "新しい標準モジュール");
    assert.equal(jaJson["ui.vbide.codestyle.opt.blankLines"], "空白行");
    assert.equal(jaJson["ui.vbide.pq.load.connectionOnly"], "接続の作成のみ");
    assert.equal(jaJson["ui.vbide.pq.preview.evaluateLive"], "クエリを直接評価");
    assert.equal(jaJson["ui.vbide.designer.hideDocument"], "ユーザー フォームの XML を非表示");

    // Locales whose native VBE keeps UserForm continue passing unchanged.
    for (const code of ["de", "es", "fr", "it", "pt-br", "ru"]) {
      const uiJson = JSON.parse(readFileSync(path.join(localesDir, `ui.${code}.json`), "utf8"));
      assert.equal(uiJson["ui.vbide.props.kind.userform"], "UserForm");
    }
  },
);

let failed = 0;
for (const [name, body] of checks) {
  try {
    await body();
    console.log(`ok   ${name}`);
  } catch (error) {
    failed++;
    console.log(`FAIL ${name}\n     ${error.message.split("\n").join("\n     ")}`);
  }
}

console.log(`${checks.length - failed}/${checks.length} passed`);
process.exit(failed ? 1 : 0);
