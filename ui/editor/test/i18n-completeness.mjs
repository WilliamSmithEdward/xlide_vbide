// Localization completeness static gates:
//   1. Every static text node, title, aria-label, and placeholder in ui/editor/index.html
//      is bound in ui/editor/src/staticDomI18n.ts (or explicitly non-translatable).
//   2. Every C# host UI-boundary string literal sent via Notify(), Hold(), ShowImmediateResult(),
//      ImmediateEvaluator.Result, ImmediateAnswer, ImmediateReader.Evaluate, and TestRunService
//      maps to a ui.vbide.* key in ui/editor/src/hostmessagei18n.ts.

import assert from "node:assert/strict";
import { readdirSync, readFileSync } from "node:fs";
import path from "node:path";
import { editorRoot, importTsModule } from "./_bundle.mjs";

const repoRoot = path.resolve(editorRoot, "..", "..");
const { localizeHostMessage } = await importTsModule("src/hostmessagei18n.ts");

const mockT = (key, params) => `⟪${key}${params ? ":" + JSON.stringify(params) : ""}⟫`;
const isTranslated = (sample) => localizeHostMessage(sample, mockT).includes("⟪");

// ---------------------------------------------------------------------------
// Gate 1: ui/editor/index.html -> ui/editor/src/staticDomI18n.ts
// ---------------------------------------------------------------------------
function checkHtmlStaticBindings() {
  const html = readFileSync(path.join(editorRoot, "index.html"), "utf8");
  const binder = readFileSync(path.join(editorRoot, "src", "staticDomI18n.ts"), "utf8");

  // Collect IDs bound in staticDomI18n.ts by kind.
  const boundText = new Set();
  const boundTitle = new Set();
  const boundAria = new Set();
  const boundPlaceholder = new Set();

  for (const m of binder.matchAll(/setText\(\s*["']#([a-z0-9-]+)(?:\s|>|["'])/gi)) {
    boundText.add(m[1]);
  }
  for (const m of binder.matchAll(/setAttr\(\s*["']#([a-z0-9-]+)["']\s*,\s*["']([^"']+)["']/gi)) {
    const [, id, attr] = m;
    if (attr === "title") boundTitle.add(id);
    else if (attr === "aria-label") boundAria.add(id);
    else if (attr === "placeholder") boundPlaceholder.add(id);
  }
  for (const m of binder.matchAll(/setTitleAndAria\(\s*["']#([a-z0-9-]+)["']/gi)) {
    boundTitle.add(m[1]);
    boundAria.add(m[1]);
  }
  for (const m of binder.matchAll(
    /setButtonLabelKeepIcon\(\s*["']#([a-z0-9-]+)["']\s*,\s*[^,]+,\s*[^,)]+(?:,\s*([^,)]+))?,?\s*\)/gi,
  )) {
    boundText.add(m[1]);
    if (m[2] && m[2].trim().length > 0) {
      boundTitle.add(m[1]);
    }
  }
  // Explicit DOM queries in staticDomI18n.ts:
  if (binder.includes("#empty-view-message > p")) boundText.add("empty-view-message");
  if (binder.includes('getElementById("changes-summary")')) boundTitle.add("changes-summary");
  if (binder.includes('#tags-group option[value="tag"]')) boundText.add("tags-group");
  if (binder.includes('#profiler-timeout option[value="10000"]')) boundText.add("profiler-timeout");

  // Intentionally non-localized static attributes/placeholders in index.html:
  // - immediate-buffer placeholder is a VBA code expression (`? 1 + 1`), replaced per-host in shell.ts.
  // - scm-fetch / scm-push titles are literal `git fetch` / `git push` commands.
  // - brand-name ("XLIDE") and immediate-prompt (">") are brand/symbol literals.
  // - problems-filters initial labels ("0 Errors"...) and status-position ("Ln 1, Col 1")
  //   are immediately overwritten on boot by problemsPanel.ts / shell.ts.
  const ALLOW_ATTR = new Set(["immediate-buffer:placeholder", "scm-fetch:title", "scm-push:title"]);
  const ALLOW_TEXT = new Set([
    "brand-name",
    "immediate-prompt",
    "status-position",
    "problems-filters",
  ]);

  // Linear-time index walker to skip comments, <style>, and <script> blocks without regex filtering.
  const stripHtmlNonContent = (source) => {
    const lower = source.toLowerCase();
    const out = [];
    let pos = 0;
    while (pos < source.length) {
      const lt = source.indexOf("<", pos);
      if (lt === -1) {
        out.push(source.slice(pos));
        break;
      }
      if (lt > pos) {
        out.push(source.slice(pos, lt));
      }
      if (source.startsWith("!" + "--", lt + 1)) {
        const end = source.indexOf("--" + ">", lt + 4);
        pos = end === -1 ? source.length : end + 3;
        continue;
      }
      const skipRawBlock = (name) => {
        if (!lower.startsWith(name, lt + 1)) return false;
        const afterName = lower[lt + 1 + name.length] ?? "";
        if (afterName !== ">" && afterName !== "/" && !/\s/.test(afterName)) return false;
        const openEnd = source.indexOf(">", lt + 1 + name.length);
        if (openEnd === -1) {
          pos = source.length;
          return true;
        }
        let search = openEnd + 1;
        while (search < source.length) {
          const closeStart = lower.indexOf(`</${name}`, search);
          if (closeStart === -1) {
            pos = source.length;
            return true;
          }
          const afterClose = lower[closeStart + name.length + 2] ?? "";
          if (afterClose !== ">" && !/\s/.test(afterClose)) {
            search = closeStart + name.length + 2;
            continue;
          }
          const closeEnd = source.indexOf(">", closeStart + name.length + 2);
          pos = closeEnd === -1 ? source.length : closeEnd + 1;
          return true;
        }
        pos = source.length;
        return true;
      };
      if (skipRawBlock("style") || skipRawBlock("script")) {
        continue;
      }
      out.push("<");
      pos = lt + 1;
    }
    return out.join("");
  };

  const stripped = stripHtmlNonContent(html);

  const issues = [];

  // Check every tag with title, aria-label, or placeholder.
  const tagRe = /<([a-z][a-z0-9-]*)\b([^>]*)>/gi;
  let tagMatch;
  while ((tagMatch = tagRe.exec(stripped)) !== null) {
    const [, tag, attrs] = tagMatch;
    if (tag === "meta" || tag === "link" || tag === "html" || tag === "head") continue;
    const idMatch = /\bid="([^"]+)"/i.exec(attrs);
    const id = idMatch ? idMatch[1] : null;
    for (const attr of ["title", "aria-label", "placeholder"]) {
      const m = new RegExp(`\\b${attr}="([^"]+)"`, "i").exec(attrs);
      if (!m) continue;
      const val = m[1].trim();
      if (!val) continue;
      if (id && ALLOW_ATTR.has(`${id}:${attr}`)) continue;
      const set =
        attr === "title" ? boundTitle : attr === "aria-label" ? boundAria : boundPlaceholder;
      if (!id || !set.has(id)) {
        issues.push(
          `index.html <${tag}${id ? "#" + id : ""}> ${attr}="${val}" is not bound in staticDomI18n.ts`,
        );
      }
    }
  }

  // Check static elements carrying visible text between tags (outside <title>).
  const body = /<body[\s\S]*<\/body>/i.exec(stripped)?.[0] ?? "";
  // Track nearest enclosing element id via a lightweight tag stack.
  const stack = [];
  const tokenRe = /<\/?([a-z][a-z0-9-]*)\b([^>]*)>|([^<]+)/gi;
  let tok;
  while ((tok = tokenRe.exec(body)) !== null) {
    const [raw, tag, attrs, text] = tok;
    if (text !== undefined) {
      const trimmed = text.replace(/\s+/g, " ").trim();
      if (!trimmed || /^(&gt;|&lt;|·|-)$/.test(trimmed)) continue;
      const ids = stack.map((s) => s.id).filter(Boolean);
      const nearestId = ids[ids.length - 1] ?? "(no-id)";
      const covered = ids.some((id) => boundText.has(id) || ALLOW_TEXT.has(id));
      if (!covered) {
        issues.push(
          `index.html visible text "${trimmed}" under #${nearestId} is not bound in staticDomI18n.ts`,
        );
      }
      continue;
    }
    if (raw.startsWith("</")) {
      for (let i = stack.length - 1; i >= 0; i--) {
        if (stack[i].tag === tag.toLowerCase()) {
          stack.splice(i, 1);
          break;
        }
      }
    } else if (!raw.endsWith("/>") && !/^(input|br|hr|img|meta|link)$/i.test(tag)) {
      const idMatch = /\bid="([^"]+)"/i.exec(attrs ?? "");
      stack.push({ tag: tag.toLowerCase(), id: idMatch ? idMatch[1] : null });
    }
  }

  return issues;
}

// ---------------------------------------------------------------------------
// Gate 2: C# Host UI-Boundary String Literals -> hostmessagei18n.ts
// ---------------------------------------------------------------------------
function walkCsFiles(dir) {
  const out = [];
  for (const entry of readdirSync(dir, { withFileTypes: true })) {
    if (entry.name === "bin" || entry.name === "obj") continue;
    const full = path.join(dir, entry.name);
    if (entry.isDirectory()) out.push(...walkCsFiles(full));
    else if (entry.isFile() && entry.name.endsWith(".cs")) out.push(full);
  }
  return out;
}

/**
 * Extracts concatenated C# string literal(s) starting right after `(` at `startIdx`,
 * turning C# interpolated holes `{expr}` into realistic sample values for matcher testing.
 */
function extractCsStringExpression(src, startIdx) {
  let i = startIdx;
  const skipWs = () => {
    while (i < src.length) {
      if (/\s/.test(src[i])) {
        i++;
      } else if (src[i] === "/" && src[i + 1] === "/") {
        while (i < src.length && src[i] !== "\n") i++;
      } else {
        break;
      }
    }
  };

  let combined = "";
  let sawLiteral = false;
  let sawDynamicOnly = false;

  while (i < src.length) {
    skipWs();
    const isInterp = src[i] === "$" && src[i + 1] === '"';
    const isPlain = src[i] === '"';
    if (!isInterp && !isPlain) {
      if (!sawLiteral) sawDynamicOnly = true;
      break;
    }
    sawLiteral = true;
    i += isInterp ? 2 : 1;
    let piece = "";
    while (i < src.length) {
      const ch = src[i];
      if (ch === "\\") {
        const next = src[i + 1] ?? "";
        if (next === "n") piece += "\n";
        else if (next === "r") piece += "\r";
        else if (next === "t") piece += "\t";
        else piece += next;
        i += 2;
        continue;
      }
      if (ch === '"') {
        i++;
        break;
      }
      if (isInterp && ch === "{") {
        if (src[i + 1] === "{") {
          piece += "{";
          i += 2;
          continue;
        }
        let depth = 1;
        let exprStart = i + 1;
        i++;
        while (i < src.length && depth > 0) {
          if (src[i] === "{") depth++;
          else if (src[i] === "}") depth--;
          i++;
        }
        const expr = src.slice(exprStart, i - 1).trim();
        piece += sampleForCsInterpolation(expr);
        continue;
      }
      piece += ch;
      i++;
    }
    combined += piece;
    skipWs();
    if (src[i] === "+") {
      i++;
      continue;
    }
    break;
  }

  // Only treat as a pure literal/interpolated expression if followed by `,` or `)` or `;`.
  skipWs();
  const nextChar = src[i] ?? "";
  if (!sawLiteral || sawDynamicOnly || !/^[,);]$/.test(nextChar)) {
    return null;
  }
  return combined;
}

function sampleForCsInterpolation(expr) {
  const e = expr.toLowerCase();
  if (e.includes("hostapp") || e.includes("hostdisplayname")) return "Excel";
  if (e.includes("describe()")) return "'Δ' (U+0394)";
  if (
    e.includes("line") ||
    e.includes("count") ||
    e.includes("max") ||
    e.includes("length") ||
    e.includes("boundary") ||
    e.includes("round")
  ) {
    return "12";
  }
  if (e.includes("front") && e.includes("back")) return "front";
  if (e.includes("re-pointed") && e.includes("added")) return "added";
  if (e.endsWith(".action") || e === "action") return "fetch";
  if (e.includes("version")) return "1.10.2";
  if (e.includes("error") || e.includes("ex.message")) return "COM failure";
  return "SampleName";
}

function extractCsConstStrings(src) {
  const map = new Map();
  const re = /\bconst\s+string\s+([A-Za-z_][A-Za-z0-9_]*)\s*=\s*/g;
  let m;
  while ((m = re.exec(src)) !== null) {
    const val = extractCsStringExpression(src, m.index + m[0].length);
    if (val !== null) map.set(m[1], val);
  }
  return map;
}

function extractCsStringOrConst(src, startIdx, constMap) {
  const direct = extractCsStringExpression(src, startIdx);
  if (direct !== null) return direct;
  let i = startIdx;
  while (i < src.length && /\s/.test(src[i])) i++;
  const ident = /^([A-Za-z_][A-Za-z0-9_]*)\s*[,);]/.exec(src.slice(i));
  if (ident && constMap.has(ident[1])) {
    return constMap.get(ident[1]);
  }
  return null;
}

function checkCsHostBoundaryMessages() {
  const csFiles = walkCsFiles(path.join(repoRoot, "src"));
  const sinks = [
    { name: "Notify", re: /\b(?:_editorSurface\?\.|surface\.|_editorSurface\.)Notify\(\s*/g },
    { name: "Hold", re: /\b(?:_editorSurface\?\.|surface\.|_editorSurface\.)Hold\(\s*/g },
    { name: "FailUpdate", re: /\bFailUpdate\(\s*[^,]+,\s*/g },
    { name: "ImmediateResult", re: /\bnew\s+ImmediateEvaluator\.Result\(\s*/g },
    { name: "ImmediateAnswer", re: /\bnew\s+ImmediateAnswer\(\s*(?:true|false)\s*,\s*/g },
    { name: "ImmediateReaderReturn", re: /\breturn\s+new\(\s*/g },
    { name: "ShowSetLocalValueResult", re: /\bShowSetLocalValueResult\(\s*[^,]+,\s*false\s*,\s*/g },
    { name: "RestoreRefused", re: /\bRestoreRefused\(\s*[^,]+,\s*/g },
    { name: "ScmError", re: /\bScmError\(\s*/g },
    { name: "ScmSkippedReply", re: /\bnew\s+ScmSkippedReply\(\s*[^,]+,\s*/g },
    { name: "SyncErrorReply", re: /\bSyncErrorReply\(\s*/g },
  ];

  // Call sites intentionally passing dynamic passthrough text (e.g., `${name}: ${ex.Message}`
  // where `name` is an arbitrary VBA property name and `ex.Message` is arbitrary COM text),
  // or empty strings used to clear a sticky notice.
  const IGNORE_PATTERNS = [
    /^$/,
    /^SampleName: (?:SampleName|COM failure)$/,
    /^SampleName - SampleName, line 12\.$/,
  ];

  const issues = [];
  let checkedCount = 0;

  for (const file of csFiles) {
    const rel = path.relative(repoRoot, file).replace(/\\/g, "/");
    const src = readFileSync(file, "utf8");
    const constMap = extractCsConstStrings(src);
    const isImmediateFile =
      rel.includes("Immediate") || rel.endsWith("AddInSession.LanguageFeatures.cs");

    for (const sink of sinks) {
      if (sink.name === "ImmediateReaderReturn" && !isImmediateFile) continue;
      sink.re.lastIndex = 0;
      let m;
      while ((m = sink.re.exec(src)) !== null) {
        const start = m.index + m[0].length;
        const sample = extractCsStringOrConst(src, start, constMap);
        if (sample === null) continue;
        const trimmed = sample.trim();
        if (IGNORE_PATTERNS.some((p) => p.test(trimmed))) continue;
        checkedCount++;
        if (!isTranslated(trimmed)) {
          const lineNum = src.slice(0, m.index).split("\n").length;
          issues.push(`${rel}:${lineNum} [${sink.name}] unlocalized: ${JSON.stringify(trimmed)}`);
        }
      }
    }
  }

  return { checkedCount, issues };
}

const htmlIssues = checkHtmlStaticBindings();
const { checkedCount, issues: csIssues } = checkCsHostBoundaryMessages();

if (htmlIssues.length > 0) {
  console.error(
    `FAIL index.html static i18n gaps (${htmlIssues.length}):\n  - ${htmlIssues.join("\n  - ")}`,
  );
}
if (csIssues.length > 0) {
  console.error(
    `FAIL C# host UI-boundary i18n gaps (${csIssues.length}):\n  - ${csIssues.join("\n  - ")}`,
  );
}
assert.deepEqual(htmlIssues, [], `index.html static i18n gaps (${htmlIssues.length})`);
console.log(
  "ok   index.html static text/title/aria-label/placeholder bindings are 100% covered by staticDomI18n.ts",
);

assert.deepEqual(csIssues, [], `C# host UI-boundary i18n gaps (${csIssues.length})`);
console.log(
  `ok   C# host UI-boundary literals (${checkedCount} Notify/Hold/Immediate call sites) are 100% localized by hostmessagei18n.ts`,
);

// ---------------------------------------------------------------------------
// Gate 3: Guard pseudolocale crawler's isAllowedResidue against bare-word wildcards (#553)
// ---------------------------------------------------------------------------
function checkPseudolocaleResidueGuard() {
  const probeSrc = readFileSync(
    path.join(repoRoot, "tools", "harness", "i18n-completeness-probe.mjs"),
    "utf8",
  );
  const codeReMatch = probeSrc.match(/const CODE_OR_DATA_RE =\s*(\/[^\n]+\/[a-z]*);/);
  assert.ok(codeReMatch, "Could not locate CODE_OR_DATA_RE in i18n-completeness-probe.mjs");
  const codeOrDataRe = new Function(`return ${codeReMatch[1]};`)();
  const mustReject = [
    "document",
    "standard",
    "class",
    "userform",
    "designer",
    "module",
    "Documents",
    "Forms",
    "Modules",
    "Class Modules",
    "Module",
    "Hello",
    "warning",
  ];
  for (const sample of mustReject) {
    assert.equal(
      codeOrDataRe.test(sample),
      false,
      `CODE_OR_DATA_RE must NOT allow bare English UI word ${JSON.stringify(sample)}`,
    );
  }
  const mustAllow = [
    "Application.Run",
    "Cells(1, 1)",
    "XL0001",
    "v1.10.3",
    "#1e1e1e",
    "Book1.xlsm",
  ];
  for (const sample of mustAllow) {
    assert.equal(
      codeOrDataRe.test(sample),
      true,
      `CODE_OR_DATA_RE should still recognize technical code/data token ${JSON.stringify(sample)}`,
    );
  }
}

checkPseudolocaleResidueGuard();
console.log("ok   i18n-completeness-probe.mjs CODE_OR_DATA_RE rejects bare English words (#553)");
