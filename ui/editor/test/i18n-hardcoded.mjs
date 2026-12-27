// Static ratchet check for uncataloged English UI strings in ui/editor/src/**/*.ts (#523).
//
// Parses every TypeScript source file with the TypeScript compiler API and flags string
// literals (or static template segments) written to user-visible DOM sinks (.textContent,
// .innerText, .title, .placeholder, setAttribute("aria-label"|"title"|"placeholder", ...))
// without going through uiT(...).
//
// Existing legacy occurrences are tracked in i18n-hardcoded-baseline.json so unrelated PRs
// are not blocked, while any NEW hardcoded UI string fails CI immediately. Removing a
// hardcoded string requires tightening the baseline via:
//   node test/i18n-hardcoded.mjs --update-baseline

import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";
import ts from "typescript";

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const editorDir = path.resolve(__dirname, "..");
const srcDir = path.join(editorDir, "src");
const baselinePath = path.join(__dirname, "i18n-hardcoded-baseline.json");
const updateBaseline = process.argv.includes("--update-baseline");

const EXCLUDED_REL_PREFIXES = [
  "i18n.ts",
  "i18nCatalog.ts",
  "devsurface.ts",
  "devsurface/",
  "bridgeDemo.ts",
  "spec/",
  "powerquery/mCatalogData.ts",
];

const DOM_PROP_SINKS = new Set(["textContent", "innerText", "title", "placeholder", "ariaLabel"]);
const DOM_ATTR_SINKS = new Set(["aria-label", "title", "placeholder"]);

// Technical tokens, acronyms, key chords, and symbol names that remain untranslated across locales.
const PRESERVED_TOKEN_RE =
  /^(?:XLIDE|VBA|VBE|Git|UTF-8|UTF-16|BOM|CRLF|LF|CR|JSON|XML|CSV|HTML|CSS|URL|URI|HTTP|HTTPS|API|CLI|UI|IDE|COM|DLL|OCX|TLB|GUID|UUID|CLSID|IID|REG|SQL|ODBC|OLEDB|N\/A|NaN|True|False|Nothing|Null|Empty|Sub|Function|Property|Class|Module|UserForm|Power Query|Excel|Word|Access|PowerPoint|Outlook|Visio|Publisher|Office|Windows|Visual Studio|VS Code|Monaco|GitHub|StarfallCSS|Vim|HEAD|main|master|origin|0x[0-9A-Fa-f]+)$/i;

// All-caps status badges, short codes, and tag prefixes are preserved only when written in ALL CAPS
// so normal English prose words like "command", "line", "text", or "type" are never silently skipped.
const PRESERVED_CAPS_TOKEN_RE =
  /^(?:PQ|M|OK|ID|PR|CI|OS|RTL|LTR|NORMAL|INSERT|VISUAL|REPLACE|COMMAND|LINE|BLOCK|BG|KEY|FUNC|TYPE|TEXT|TODO|FIXME|NOTE|HACK|BUG|XXX)$/;

const SHORTCUT_RE =
  /^(?:(?:Ctrl|Alt|Shift|Meta|Cmd|Win|Fn)\+)+(?:[A-Za-z0-9]|F\d{1,2}|Space|Enter|Tab|Esc|Escape|Backspace|Delete|Insert|Home|End|PageUp|PageDown|Up|Down|Left|Right|Click|Drag|[[\]\\;',./`-])(?:\s*\/\s*(?:(?:Ctrl|Alt|Shift|Meta|Cmd|Win|Fn)\+)+[A-Za-z0-9]+)*$/i;

function isUserFacingEnglish(raw) {
  const text = raw.replace(/\s+/g, " ").trim();
  if (text.length < 2) return false;
  if (/^https?:\/\//i.test(text) || /^mailto:/i.test(text)) return false;
  if (/^(?:codicon-|xl-|ui\.[a-z0-9_.]+$)/i.test(text)) return false;
  if (/^\.[a-z0-9]{1,6}$/i.test(text)) return false;
  if (SHORTCUT_RE.test(text)) return false;
  if (PRESERVED_TOKEN_RE.test(text) || PRESERVED_CAPS_TOKEN_RE.test(text)) return false;
  // Pure CSS/code punctuation, arrows, format placeholders, or numeric counters
  const stripped = text
    .replace(/\{[A-Za-z0-9_]+\}/g, " ")
    .replace(/%[sdif]/g, " ")
    .replace(/[\d.,:;_+\-*/=<>!?()[\]{}'"`~@#$%^&|\\·•…×—–→←↑↓]/g, " ")
    .trim();
  if (!stripped) return false;
  const words = stripped.split(/\s+/).filter(Boolean);
  const meaningful = words.filter(
    (w) =>
      /[A-Za-z]{2,}/.test(w) &&
      !PRESERVED_TOKEN_RE.test(w) &&
      !PRESERVED_CAPS_TOKEN_RE.test(w) &&
      !SHORTCUT_RE.test(w),
  );
  return meaningful.length > 0;
}

function walkTsFiles(dir, out = []) {
  for (const entry of fs.readdirSync(dir, { withFileTypes: true })) {
    const full = path.join(dir, entry.name);
    if (entry.isDirectory()) {
      walkTsFiles(full, out);
    } else if (entry.isFile() && entry.name.endsWith(".ts") && !entry.name.endsWith(".d.ts")) {
      const rel = path.relative(srcDir, full).replace(/\\/g, "/");
      if (EXCLUDED_REL_PREFIXES.some((p) => rel === p || rel.startsWith(p))) {
        continue;
      }
      out.push({ full, rel });
    }
  }
  return out;
}

function isLocalizedCall(node) {
  if (!ts.isCallExpression(node)) return false;
  const expr = node.expression;
  if (
    ts.isIdentifier(expr) &&
    (expr.text === "uiT" || expr.text === "uiTPlural" || expr.text === "t")
  ) {
    return true;
  }
  if (
    ts.isPropertyAccessExpression(expr) &&
    (expr.name.text === "uiT" || expr.name.text === "localize")
  ) {
    return true;
  }
  return false;
}

function collectHardcodedStrings(expr, out) {
  if (!expr) return;
  if (isLocalizedCall(expr)) return;

  if (ts.isStringLiteral(expr) || ts.isNoSubstitutionTemplateLiteral(expr)) {
    if (isUserFacingEnglish(expr.text)) {
      out.push(expr.text.replace(/\s+/g, " ").trim());
    }
    return;
  }

  if (ts.isTemplateExpression(expr)) {
    const parts = [expr.head.text];
    for (const span of expr.templateSpans) {
      parts.push("{...}");
      parts.push(span.literal.text);
      collectHardcodedStrings(span.expression, out);
    }
    const staticOnly = [expr.head.text, ...expr.templateSpans.map((s) => s.literal.text)].join(" ");
    if (isUserFacingEnglish(staticOnly)) {
      out.push(parts.join("").replace(/\s+/g, " ").trim());
    }
    return;
  }

  if (
    ts.isParenthesizedExpression(expr) ||
    ts.isAsExpression(expr) ||
    ts.isNonNullExpression(expr)
  ) {
    collectHardcodedStrings(expr.expression, out);
    return;
  }

  if (ts.isConditionalExpression(expr)) {
    collectHardcodedStrings(expr.whenTrue, out);
    collectHardcodedStrings(expr.whenFalse, out);
    return;
  }

  if (ts.isBinaryExpression(expr)) {
    const op = expr.operatorToken.kind;
    if (
      op === ts.SyntaxKind.PlusToken ||
      op === ts.SyntaxKind.BarBarToken ||
      op === ts.SyntaxKind.QuestionQuestionToken ||
      op === ts.SyntaxKind.AmpersandAmpersandToken
    ) {
      collectHardcodedStrings(expr.left, out);
      collectHardcodedStrings(expr.right, out);
    }
  }
}

function scanFile(fullPath, relPath) {
  const sourceText = fs.readFileSync(fullPath, "utf8");
  const sf = ts.createSourceFile(fullPath, sourceText, ts.ScriptTarget.Latest, true);
  const hits = [];

  function record(node, sink, valueNode) {
    const found = [];
    collectHardcodedStrings(valueNode, found);
    if (found.length === 0) return;
    const { line } = sf.getLineAndCharacterOfPosition(node.getStart(sf));
    for (const text of found) {
      hits.push({ file: relPath, line: line + 1, sink, text });
    }
  }

  function visit(node) {
    // 1. el.textContent = ..., el.title = ..., el.placeholder = ..., el.innerText = ...
    if (
      ts.isBinaryExpression(node) &&
      node.operatorToken.kind === ts.SyntaxKind.EqualsToken &&
      ts.isPropertyAccessExpression(node.left) &&
      DOM_PROP_SINKS.has(node.left.name.text)
    ) {
      record(node, `.${node.left.name.text}`, node.right);
    }

    // 2. el.setAttribute("aria-label" | "title" | "placeholder", ...)
    if (
      ts.isCallExpression(node) &&
      ts.isPropertyAccessExpression(node.expression) &&
      node.expression.name.text === "setAttribute" &&
      node.arguments.length >= 2 &&
      ts.isStringLiteral(node.arguments[0]) &&
      DOM_ATTR_SINKS.has(node.arguments[0].text)
    ) {
      record(node, `setAttribute(${node.arguments[0].text})`, node.arguments[1]);
    }

    // 3. document.createTextNode(...)
    if (
      ts.isCallExpression(node) &&
      ts.isPropertyAccessExpression(node.expression) &&
      node.expression.name.text === "createTextNode" &&
      node.arguments.length >= 1
    ) {
      record(node, "createTextNode", node.arguments[0]);
    }

    // 4. Toast / status sinks: notify(...), setStatus(...)
    if (ts.isCallExpression(node) && node.arguments.length >= 1) {
      const callee = ts.isIdentifier(node.expression)
        ? node.expression.text
        : ts.isPropertyAccessExpression(node.expression)
          ? node.expression.name.text
          : "";
      if (callee === "notify" || callee === "setStatus") {
        record(node, `${callee}()`, node.arguments[0]);
      }
    }

    ts.forEachChild(node, visit);
  }

  visit(sf);
  return hits;
}

const files = walkTsFiles(srcDir).sort((a, b) => a.rel.localeCompare(b.rel));
const allHits = [];
for (const f of files) {
  allHits.push(...scanFile(f.full, f.rel));
}

// Canonicalize into multiset key counts so duplicates in the same file are tracked accurately
// while line-number shifts from unrelated edits never cause false positives.
const currentCounts = new Map();
const hitByKey = new Map();
for (const h of allHits) {
  const key = `${h.file}|${h.sink}|${h.text}`;
  currentCounts.set(key, (currentCounts.get(key) ?? 0) + 1);
  if (!hitByKey.has(key)) hitByKey.set(key, h);
}

const sortedEntries = [...currentCounts.entries()]
  .sort((a, b) => a[0].localeCompare(b[0]))
  .map(([key, count]) => (count === 1 ? key : `${key} (x${count})`));

if (updateBaseline) {
  const payload = {
    $comment:
      "Ratchet baseline for uncataloged English DOM strings in ui/editor/src/**/*.ts (#523). Do not add new entries; localize new UI strings via uiT(...) and i18nCatalog.ts. Run `node test/i18n-hardcoded.mjs --update-baseline` after localizing existing strings to tighten the ratchet.",
    total: allHits.length,
    entries: sortedEntries,
  };
  fs.writeFileSync(baselinePath, JSON.stringify(payload, null, 2) + "\n", "utf8");
  console.log(
    `Updated ${path.relative(editorDir, baselinePath)} (${allHits.length} occurrences across ${files.length} scanned files).`,
  );
  process.exit(0);
}

if (!fs.existsSync(baselinePath)) {
  console.error(
    `FAIL: missing ${path.relative(editorDir, baselinePath)}. Run: node test/i18n-hardcoded.mjs --update-baseline`,
  );
  process.exit(1);
}

const baseline = JSON.parse(fs.readFileSync(baselinePath, "utf8"));
const baselineCounts = new Map();
for (const entry of baseline.entries ?? []) {
  const match = /^(.*) \(x(\d+)\)$/.exec(entry);
  if (match) {
    baselineCounts.set(match[1], Number(match[2]));
  } else {
    baselineCounts.set(entry, 1);
  }
}

const regressions = [];
for (const [key, count] of currentCounts.entries()) {
  const allowed = baselineCounts.get(key) ?? 0;
  if (count > allowed) {
    const sample = hitByKey.get(key);
    regressions.push({ key, count, allowed, line: sample.line });
  }
}

const stale = [];
for (const [key, allowed] of baselineCounts.entries()) {
  const count = currentCounts.get(key) ?? 0;
  if (count < allowed) {
    stale.push({ key, count, allowed });
  }
}

if (regressions.length > 0) {
  console.error(
    `FAIL: ${regressions.length} new uncataloged English UI string(s) detected (add to i18nCatalog.ts and use uiT(...)):`,
  );
  for (const r of regressions) {
    const [file, sink, text] = r.key.split("|");
    console.error(
      `  ${file}:${r.line} [${sink}] "${text}" (found ${r.count}, baseline ${r.allowed})`,
    );
  }
  process.exit(1);
}

if (stale.length > 0) {
  console.error(
    `FAIL: ${stale.length} baseline entry/entries were localized or removed! Tighten the ratchet with: node test/i18n-hardcoded.mjs --update-baseline`,
  );
  for (const s of stale.slice(0, 15)) {
    console.error(`  - ${s.key} (now ${s.count}, baseline ${s.allowed})`);
  }
  process.exit(1);
}

console.log(
  `ok   i18n-hardcoded: 0 new uncataloged UI strings (${allHits.length} baselined across ${files.length} files)`,
);
