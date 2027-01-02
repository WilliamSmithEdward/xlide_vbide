/*
 * Interactive Code Style modal (#570):
 * - 3 built-in presets (Default, Full, Minimal), master Auto-style toggle, and Custom Presets
 * - All 27 XLIDE Code Style rules with inline options and selective on-Enter auto-styling toggles
 * - Global formatting dimensions, auto-styling triggers (Save, Enter, Quick Fix), typing & Smart
 *   Enter preferences, and portable xlide-codestyle.json export/import
 * - Focused single-view live VBA preview (one slide per setting + Active Module)
 */

import {
  CODE_STYLE_GLOBAL_SLIDES,
  CODE_STYLE_PRESETS,
  CODE_STYLE_SLIDES,
  CUSTOM_PRESET_PREFIX,
  FIXABLE_RULE_CODES,
  HOSTS,
  LINE_COMMIT_SAFE_RULES,
  MAX_CUSTOM_PRESETS,
  RULES,
  RULES_BY_CODE,
  activeCustomPresetOf,
  applyPresetToConfig,
  basePresetOf,
  cloneCodeStyleConfig,
  deleteCustomPreset,
  deriveRuleSyncedSettings,
  disableAllRulesInConfig,
  ensureCodeStyleNamesLoaded,
  evaluateGlobalSlidePreview,
  formatVbaCodeStyle,
  globalSlideAt,
  isCustomizedFromPreset,
  isFullNamesTableLoaded,
  isLegacyAutoAlignActive,
  normalizeCodeStyleConfig,
  parseXlideCodeStyleJson,
  presetRulesFor,
  renameCustomPreset,
  resetConfigToPreset,
  resolveCodeStyleSettings,
  resolveConfiguredRules,
  saveAsCustomPreset,
  scopeConfigToRules,
  slideIndexForGlobal,
  slideIndexForRule,
  toXlideCodeStyleJson,
  updateActiveCustomPreset,
  type CodeStyleConfig,
  type CodeStylePreset,
  type GlobalSlideId,
  type GlobalSlideSection,
  type HostLibrary,
  type OptionSpec,
  type OptionValue,
  type RuleCategory,
  type RuleDescriptor,
} from "./codestyle/index.js";
import "./i18nCatalog.js";
import { onDidChangeUiLanguage, uiT, uiTPlural } from "./i18n.js";
import { installSplitterDrag } from "./livedrag.js";
import { createModalCloseButton, focusExistingModal, openModal } from "./modal.js";
import { currentSettings, onSettingsApplied, type EditorSettings } from "./settings.js";
import { sf, sfSlot } from "./sf.js";

export interface CodeStyleDialogOptions {
  /** Posts atomic setting updates to the host (persisted immediately). */
  changeSettings: (patch: Partial<EditorSettings>) => void;
  /** Returns the currently active VBA module's name and source, or null when none is open. */
  activeModuleSource?: () => { name: string; source: string } | null;
  /** Optional rule code to focus and scroll to immediately on open (e.g. from Problems menu). */
  focusRuleCode?: string;
  /** Runs after the dialog closes. */
  closed?: () => void;
}

type ConfigTab = "rules" | "global" | "io";

const SPLIT_WIDTH_STORAGE_KEY = "xlide.codeStyle.splitWidth";
const DEFAULT_SPLIT_WIDTH = 468;
const MIN_CONFIG_PANE_WIDTH = 280;
const MIN_PREVIEW_PANE_WIDTH = 280;
const SPLITTER_WIDTH = 6;
const EXPORT_FILENAME = "xlide-codestyle.json";

type SaveFilePickerWindow = Window & {
  showSaveFilePicker?: (options?: {
    suggestedName?: string;
    types?: readonly { description?: string; accept: Record<string, readonly string[]> }[];
  }) => Promise<{
    createWritable: () => Promise<{
      write: (data: string) => Promise<void>;
      close: () => Promise<void>;
    }>;
  }>;
};

async function exportJsonFile(json: string, filename: string): Promise<"saved" | "cancelled"> {
  const picker = (window as SaveFilePickerWindow).showSaveFilePicker;
  if (typeof picker === "function") {
    try {
      const handle = await picker({
        suggestedName: filename,
        types: [{ description: "JSON", accept: { "application/json": [".json"] } }],
      });
      const writable = await handle.createWritable();
      await writable.write(json);
      await writable.close();
      return "saved";
    } catch (err) {
      if (err instanceof DOMException && err.name === "AbortError") {
        return "cancelled";
      }
      // Fall through to Blob download when showSaveFilePicker is unavailable or blocked.
    }
  }
  const blob = new Blob([json], { type: "application/json;charset=utf-8" });
  const url = URL.createObjectURL(blob);
  try {
    const link = document.createElement("a");
    link.href = url;
    link.download = filename;
    link.hidden = true;
    document.body.appendChild(link);
    link.click();
    link.remove();
  } finally {
    window.setTimeout(() => URL.revokeObjectURL(url), 1000);
  }
  return "saved";
}

function loadSavedSplitWidth(): number {
  try {
    const raw = window.localStorage.getItem(SPLIT_WIDTH_STORAGE_KEY);
    if (!raw) return DEFAULT_SPLIT_WIDTH;
    const parsed = Number(raw);
    if (Number.isFinite(parsed) && parsed >= MIN_CONFIG_PANE_WIDTH) {
      return Math.round(parsed);
    }
  } catch {
    /* localStorage may be unavailable in restricted contexts */
  }
  return DEFAULT_SPLIT_WIDTH;
}

function saveSplitWidth(width: number): void {
  try {
    window.localStorage.setItem(SPLIT_WIDTH_STORAGE_KEY, String(Math.round(width)));
  } catch {
    /* ignore storage errors */
  }
}
type CategoryFilter = "all" | RuleCategory;

const CATEGORIES: readonly CategoryFilter[] = [
  "all",
  "layout",
  "casing",
  "spacing",
  "statements",
  "comments",
  "literals",
  "meta",
];

const HOST_LABELS: Readonly<Record<HostLibrary, string>> = {
  excel: "Excel",
  word: "Word",
  powerpoint: "PowerPoint",
  access: "Access",
};

export const PRESET_NAME_KEY: Readonly<Record<CodeStylePreset, string>> = {
  default: "ui.vbide.codestyle.preset.default.name",
  full: "ui.vbide.codestyle.preset.full.name",
  minimal: "ui.vbide.codestyle.preset.minimal.name",
};

const PRESET_DESC_KEY: Readonly<Record<CodeStylePreset, string>> = {
  default: "ui.vbide.codestyle.preset.default.desc",
  full: "ui.vbide.codestyle.preset.full.desc",
  minimal: "ui.vbide.codestyle.preset.minimal.desc",
};

/** Returns the localized display label for a built-in or user-saved custom preset. */
export function codeStylePresetDisplayName(config: CodeStyleConfig): string {
  const custom = activeCustomPresetOf(config);
  if (custom) {
    return custom.preset.name;
  }
  return uiT(PRESET_NAME_KEY[basePresetOf(config)]);
}

const CATEGORY_LABEL_KEY: Readonly<Record<CategoryFilter, string>> = {
  all: "ui.vbide.codestyle.cat.all",
  layout: "ui.vbide.codestyle.cat.layout",
  casing: "ui.vbide.codestyle.cat.casing",
  spacing: "ui.vbide.codestyle.cat.spacing",
  statements: "ui.vbide.codestyle.cat.statements",
  comments: "ui.vbide.codestyle.cat.comments",
  literals: "ui.vbide.codestyle.cat.literals",
  meta: "ui.vbide.codestyle.cat.meta",
};

const RULE_TITLE_KEY: Readonly<Record<string, string>> = {
  "line-endings": "ui.vbide.codestyle.rule.lineEndings.title",
  "option-explicit": "ui.vbide.codestyle.rule.optionExplicit.title",
  "rem-comments": "ui.vbide.codestyle.rule.remComments.title",
  "comment-space": "ui.vbide.codestyle.rule.commentSpace.title",
  "let-keyword": "ui.vbide.codestyle.rule.letKeyword.title",
  "next-variable": "ui.vbide.codestyle.rule.nextVariable.title",
  "keyword-case": "ui.vbide.codestyle.rule.keywordCase.title",
  "identifier-case": "ui.vbide.codestyle.rule.identifierCase.title",
  "numeric-literals": "ui.vbide.codestyle.rule.numericLiterals.title",
  "date-literals": "ui.vbide.codestyle.rule.dateLiterals.title",
  "statement-form": "ui.vbide.codestyle.rule.statementForm.title",
  "call-keyword": "ui.vbide.codestyle.rule.callKeyword.title",
  "split-statements": "ui.vbide.codestyle.rule.splitStatements.title",
  "one-declaration-per-line": "ui.vbide.codestyle.rule.oneDeclarationPerLine.title",
  "declaration-placement": "ui.vbide.codestyle.rule.declarationPlacement.title",
  "collapse-if": "ui.vbide.codestyle.rule.collapseIf.title",
  spacing: "ui.vbide.codestyle.rule.spacing.title",
  indent: "ui.vbide.codestyle.rule.indent.title",
  "wrap-lines": "ui.vbide.codestyle.rule.wrapLines.title",
  "continuation-indent": "ui.vbide.codestyle.rule.continuationIndent.title",
  "align-declarations": "ui.vbide.codestyle.rule.alignDeclarations.title",
  "trailing-comments": "ui.vbide.codestyle.rule.trailingComments.title",
  "trailing-whitespace": "ui.vbide.codestyle.rule.trailingWhitespace.title",
  "blank-lines": "ui.vbide.codestyle.rule.blankLines.title",
  "end-of-file": "ui.vbide.codestyle.rule.endOfFile.title",
  "max-line-length": "ui.vbide.codestyle.rule.maxLineLength.title",
  "suppression-directive": "ui.vbide.codestyle.rule.suppressionDirective.title",
};

const RULE_DESC_KEY: Readonly<Record<string, string>> = {
  "line-endings": "ui.vbide.codestyle.rule.lineEndings.desc",
  "option-explicit": "ui.vbide.codestyle.rule.optionExplicit.desc",
  "rem-comments": "ui.vbide.codestyle.rule.remComments.desc",
  "comment-space": "ui.vbide.codestyle.rule.commentSpace.desc",
  "let-keyword": "ui.vbide.codestyle.rule.letKeyword.desc",
  "next-variable": "ui.vbide.codestyle.rule.nextVariable.desc",
  "keyword-case": "ui.vbide.codestyle.rule.keywordCase.desc",
  "identifier-case": "ui.vbide.codestyle.rule.identifierCase.desc",
  "numeric-literals": "ui.vbide.codestyle.rule.numericLiterals.desc",
  "date-literals": "ui.vbide.codestyle.rule.dateLiterals.desc",
  "statement-form": "ui.vbide.codestyle.rule.statementForm.desc",
  "call-keyword": "ui.vbide.codestyle.rule.callKeyword.desc",
  "split-statements": "ui.vbide.codestyle.rule.splitStatements.desc",
  "one-declaration-per-line": "ui.vbide.codestyle.rule.oneDeclarationPerLine.desc",
  "declaration-placement": "ui.vbide.codestyle.rule.declarationPlacement.desc",
  "collapse-if": "ui.vbide.codestyle.rule.collapseIf.desc",
  spacing: "ui.vbide.codestyle.rule.spacing.desc",
  indent: "ui.vbide.codestyle.rule.indent.desc",
  "wrap-lines": "ui.vbide.codestyle.rule.wrapLines.desc",
  "continuation-indent": "ui.vbide.codestyle.rule.continuationIndent.desc",
  "align-declarations": "ui.vbide.codestyle.rule.alignDeclarations.desc",
  "trailing-comments": "ui.vbide.codestyle.rule.trailingComments.desc",
  "trailing-whitespace": "ui.vbide.codestyle.rule.trailingWhitespace.desc",
  "blank-lines": "ui.vbide.codestyle.rule.blankLines.desc",
  "end-of-file": "ui.vbide.codestyle.rule.endOfFile.desc",
  "max-line-length": "ui.vbide.codestyle.rule.maxLineLength.desc",
  "suppression-directive": "ui.vbide.codestyle.rule.suppressionDirective.desc",
};

const OPTION_LABEL_KEY: Readonly<Record<string, string>> = {
  style: "ui.vbide.codestyle.opt.style",
  "min-gap": "ui.vbide.codestyle.opt.minGap",
  "max-column": "ui.vbide.codestyle.opt.maxColumn",
  "expand-endif": "ui.vbide.codestyle.opt.expandEndif",
  builtins: "ui.vbide.codestyle.opt.builtins",
  apply: "ui.vbide.codestyle.opt.apply",
  scope: "ui.vbide.codestyle.opt.scope",
  undeclared: "ui.vbide.codestyle.opt.undeclared",
  library: "ui.vbide.codestyle.opt.library",
  members: "ui.vbide.codestyle.opt.members",
  position: "ui.vbide.codestyle.opt.position",
  hoist: "ui.vbide.codestyle.opt.hoist",
  ignore: "ui.vbide.codestyle.opt.ignore",
  reindent: "ui.vbide.codestyle.opt.reindent",
  "procedure-body": "ui.vbide.codestyle.opt.procedureBody",
  case: "ui.vbide.codestyle.opt.case",
  "type-members": "ui.vbide.codestyle.opt.typeMembers",
  directives: "ui.vbide.codestyle.opt.directives",
  comments: "ui.vbide.codestyle.opt.comments",
  "debug-column-zero": "ui.vbide.codestyle.opt.debugColumnZero",
  "column-zero": "ui.vbide.codestyle.opt.columnZero",
  hanging: "ui.vbide.codestyle.opt.hanging",
  "closing-paren": "ui.vbide.codestyle.opt.closingParen",
  "max-consecutive": "ui.vbide.codestyle.opt.maxConsecutive",
  "between-procedures": "ui.vbide.codestyle.opt.betweenProcedures",
  "trim-procedures": "ui.vbide.codestyle.opt.trimProcedures",
  "pad-blocks": "ui.vbide.codestyle.opt.padBlocks",
  leading: "ui.vbide.codestyle.opt.leading",
  "blank-lines": "ui.vbide.codestyle.opt.blankLines",
  "final-newline": "ui.vbide.codestyle.opt.finalNewline",
  "trailing-blank-lines": "ui.vbide.codestyle.opt.trailingBlankLines",
  "report-precision-loss": "ui.vbide.codestyle.opt.reportPrecisionLoss",
  max: "ui.vbide.codestyle.opt.max",
  "ignore-comment-lines": "ui.vbide.codestyle.opt.ignoreCommentLines",
  collapse: "ui.vbide.codestyle.opt.collapse",
  labels: "ui.vbide.codestyle.opt.labels",
};

const CHOICE_LABEL_KEY: Readonly<Record<string, string>> = {
  auto: "ui.vbide.codestyle.choice.auto",
  compact: "ui.vbide.codestyle.choice.compact",
  column: "ui.vbide.codestyle.choice.column",
  procedure: "ui.vbide.codestyle.choice.procedure",
  module: "ui.vbide.codestyle.choice.module",
  keep: "ui.vbide.codestyle.choice.keep",
  last: "ui.vbide.codestyle.choice.last",
  all: "ui.vbide.codestyle.choice.all",
  globals: "ui.vbide.codestyle.choice.globals",
  respell: "ui.vbide.codestyle.choice.respell",
  "keep-column": "ui.vbide.codestyle.choice.keepColumn",
  "one-space": "ui.vbide.codestyle.choice.oneSpace",
  align: "ui.vbide.codestyle.choice.align",
  indent: "ui.vbide.codestyle.choice.indent",
  flat: "ui.vbide.codestyle.choice.flat",
  "column-zero": "ui.vbide.codestyle.choice.columnZero",
  preserve: "ui.vbide.codestyle.choice.preserve",
  code: "ui.vbide.codestyle.choice.code",
  next: "ui.vbide.codestyle.choice.next",
  "on-error-goto": "ui.vbide.codestyle.choice.onErrorGoto",
  "application-assignments": "ui.vbide.codestyle.choice.applicationAssignments",
  relative: "ui.vbide.codestyle.choice.relative",
  hanging: "ui.vbide.codestyle.choice.hanging",
  remove: "ui.vbide.codestyle.choice.remove",
  split: "ui.vbide.codestyle.choice.split",
  "new-modules": "ui.vbide.codestyle.choice.newModules",
  "all-modules": "ui.vbide.codestyle.choice.allModules",
  top: "ui.vbide.settings.declareVariablePosition.top",
  aboveUsage: "ui.vbide.settings.declareVariablePosition.aboveUsage",
  omit: "ui.vbide.codestyle.choice.omit",
  explicit: "ui.vbide.codestyle.choice.explicit",
};

function splitLines(text: string): string[] {
  if (text.length === 0) return [];
  return text.split(/\r\n|\r|\n/);
}

function diffSignature(line: string): string {
  const t = line.trim();
  if (t.length === 0) return "";
  return t
    .toLowerCase()
    .replace(/^rem(?=\s|$)/, "'")
    .replace(/^let\s+/, "")
    .replace(/^call\s+/, "")
    .replace(/\bendif\b/g, "end if")
    .replace(/\s+/g, "");
}

/**
 * Returns the 1-based line numbers in `after` that were added or modified compared to `before`,
 * using a formatter-aware weighted LCS so blank lines never steal alignment from code lines.
 */
function computeChangedAfterLines(before: string, after: string): Set<number> {
  const changed = new Set<number>();
  if (before === after) return changed;

  const a = splitLines(before);
  const b = splitLines(after);
  const m = a.length;
  const n = b.length;

  let prefix = 0;
  while (prefix < m && prefix < n && a[prefix] === b[prefix]) {
    prefix++;
  }
  let suffix = 0;
  while (suffix < m - prefix && suffix < n - prefix && a[m - 1 - suffix] === b[n - 1 - suffix]) {
    suffix++;
  }

  const midM = m - prefix - suffix;
  const midN = n - prefix - suffix;
  if (midM === 0 && midN === 0) {
    // Only line-ending bytes differed (for example LF -> CRLF): highlight only lines whose EOL changed.
    const aEol = splitLinesWithEol(before);
    const bEol = splitLinesWithEol(after);
    const len = Math.min(aEol.length, bEol.length);
    for (let k = 0; k < len; k++) {
      if (aEol[k]!.eol !== bEol[k]!.eol) {
        changed.add(k + 1);
      }
    }
    return changed;
  }

  if (midM * midN > 250_000) {
    for (let j = 0; j < midN; j++) {
      if (j >= midM || a[prefix + j] !== b[prefix + j]) {
        changed.add(prefix + j + 1);
      }
    }
    return changed;
  }

  const sigA = new Array<string>(midM);
  for (let i = 0; i < midM; i++) sigA[i] = diffSignature(a[prefix + i]!);
  const sigB = new Array<string>(midN);
  for (let j = 0; j < midN; j++) sigB[j] = diffSignature(b[prefix + j]!);

  const stride = midN + 1;
  const dp = new Int32Array((midM + 1) * stride);
  for (let i = midM - 1; i >= 0; i--) {
    const ai = a[prefix + i]!;
    const sa = sigA[i]!;
    const row = i * stride;
    const nextRow = (i + 1) * stride;
    for (let j = midN - 1; j >= 0; j--) {
      const bj = b[prefix + j]!;
      let best = dp[nextRow + j]!;
      const right = dp[row + j + 1]!;
      if (right > best) best = right;
      if (ai === bj) {
        const score = dp[nextRow + j + 1]! + (sa.length > 0 ? 100 : 1);
        if (score > best) best = score;
      } else if (sa.length > 0 && sa === sigB[j]) {
        const score = dp[nextRow + j + 1]! + 60;
        if (score > best) best = score;
      }
      dp[row + j] = best;
    }
  }

  let i = 0;
  let j = 0;
  while (i < midM && j < midN) {
    const ai = a[prefix + i]!;
    const bj = b[prefix + j]!;
    const sa = sigA[i]!;
    const cur = dp[i * stride + j]!;
    const diag = dp[(i + 1) * stride + j + 1]!;
    if (ai === bj && cur === diag + (sa.length > 0 ? 100 : 1)) {
      i++;
      j++;
    } else if (sa.length > 0 && sa === sigB[j] && cur === diag + 60) {
      changed.add(prefix + j + 1);
      i++;
      j++;
    } else if (dp[(i + 1) * stride + j]! > dp[i * stride + j + 1]!) {
      i++;
    } else {
      changed.add(prefix + j + 1);
      j++;
    }
  }
  while (j < midN) {
    changed.add(prefix + j + 1);
    j++;
  }
  return changed;
}

function splitLinesWithEol(text: string): { text: string; eol: string }[] {
  if (text.length === 0) return [{ text: "", eol: "" }];
  const out: { text: string; eol: string }[] = [];
  let start = 0;
  for (let i = 0; i < text.length; i++) {
    const ch = text[i]!;
    if (ch === "\r") {
      const isCrlf = text[i + 1] === "\n";
      out.push({ text: text.slice(start, i), eol: isCrlf ? "\r\n" : "\r" });
      if (isCrlf) i++;
      start = i + 1;
    } else if (ch === "\n") {
      out.push({ text: text.slice(start, i), eol: "\n" });
      start = i + 1;
    }
  }
  if (start <= text.length) {
    out.push({ text: text.slice(start), eol: "" });
  }
  return out;
}

function eolGlyph(eol: string): string {
  if (eol === "\r\n") return "\u21B5";
  if (eol === "\n") return "\u23CE";
  if (eol === "\r") return "\u240D";
  return "";
}

function appendVisibleLineText(
  container: HTMLElement,
  text: string,
  showWhitespace: boolean,
  tabWidth: number,
  eolMarker?: string,
): void {
  const safeTab = Math.max(1, Math.min(16, Math.round(tabWidth) || 4));
  if (!showWhitespace) {
    if (!text.includes("\t")) {
      container.textContent = text.length > 0 ? text : " ";
      return;
    }
    let expanded = "";
    let col = 0;
    for (const ch of text) {
      if (ch === "\t") {
        const step = safeTab - (col % safeTab);
        expanded += " ".repeat(step);
        col += step;
      } else {
        expanded += ch;
        col += 1;
      }
    }
    container.textContent = expanded.length > 0 ? expanded : " ";
    return;
  }
  const len = text.length;
  let i = 0;
  let col = 0;
  while (i < len) {
    const ch = text[i]!;
    if (ch === " " || ch === "\t" || ch === "\u3000") {
      // Batch consecutive whitespace characters into one glyph span (cuts DOM nodes by >10x).
      let glyphs = "";
      while (i < len) {
        const w = text[i]!;
        if (w === " ") {
          glyphs += "\u00B7";
          col += 1;
        } else if (w === "\t") {
          const step = safeTab - (col % safeTab);
          glyphs += "\u2192" + " ".repeat(Math.max(0, step - 1));
          col += step;
        } else if (w === "\u3000") {
          glyphs += "\u25A1";
          col += 2;
        } else {
          break;
        }
        i++;
      }
      const ws = document.createElement("span");
      ws.className = "cs-ws-glyph";
      ws.textContent = glyphs;
      container.appendChild(ws);
    } else {
      const start = i;
      i++;
      col++;
      while (i < len && text[i] !== " " && text[i] !== "\t" && text[i] !== "\u3000") {
        i++;
        col++;
      }
      container.appendChild(document.createTextNode(text.slice(start, i)));
    }
  }
  if (eolMarker) {
    const eol = document.createElement("span");
    eol.className = "cs-ws-glyph";
    eol.textContent = eolMarker;
    container.appendChild(eol);
  }
}

const PRESET_RULE_COUNTS: Readonly<Record<CodeStylePreset, number>> = {
  default: Object.values(presetRulesFor("default")).filter((v) => v !== null).length,
  full: Object.values(presetRulesFor("full")).filter((v) => v !== null).length,
  minimal: Object.values(presetRulesFor("minimal")).filter((v) => v !== null).length,
};

function presetRuleCount(preset: CodeStylePreset): number {
  return PRESET_RULE_COUNTS[preset];
}

function ruleTitle(code: string): string {
  const key = RULE_TITLE_KEY[code];
  return key ? uiT(key) : code;
}

function ruleDesc(code: string): string {
  const key = RULE_DESC_KEY[code];
  return key ? uiT(key) : "";
}

function optionLabel(optName: string): string {
  const key = OPTION_LABEL_KEY[optName];
  return key ? uiT(key) : optName;
}

function choiceLabel(choice: string): string {
  if (choice === "crlf") return "CRLF";
  if (choice === "lf") return "LF";
  const key = CHOICE_LABEL_KEY[choice];
  return key ? uiT(key) : choice;
}

/** Opens the interactive Code Style modal (singleton). */
export function openCodeStyleDialog(options: CodeStyleDialogOptions): void {
  const initialFocusRule =
    options.focusRuleCode && RULES_BY_CODE.has(options.focusRuleCode)
      ? options.focusRuleCode
      : null;
  if (focusExistingModal("codestyle-backdrop", "#codestyle-search")) {
    if (initialFocusRule) {
      const target = document.querySelector<HTMLElement>(
        `#codestyle-rules-list [data-rule-code="${initialFocusRule}"]`,
      );
      target?.scrollIntoView({ block: "nearest", behavior: "smooth" });
      target?.querySelector<HTMLInputElement>(".cs-rule-checkbox")?.focus();
    }
    return;
  }

  let alive = true;
  let config: CodeStyleConfig = cloneCodeStyleConfig(currentSettings().codeStyle);
  let activeTab: ConfigTab = "rules";
  let activeCategory: CategoryFilter = "all";
  let searchQuery = "";
  let highlightedSlideId: string | null = initialFocusRule ?? "indent";
  let slideIndex = slideIndexForRule(initialFocusRule ?? "indent");
  let showWhitespaceOverride: boolean | null = null;
  let namePromptMode: "saveAs" | "rename" | null = null;
  let statusOverride: string | null = null;
  let statusTimer: number | null = null;
  let importDraftText = "";
  let splitWidth = loadSavedSplitWidth();
  let lastHostJson = JSON.stringify(config);
  let lastCommittedJson = lastHostJson;
  const inFlightCommits: Array<{ json: string; timer: number }> = [];
  let cachedActiveModule: { name: string; source: string } | null | undefined = undefined;

  const clearInFlightCommits = (): void => {
    for (const entry of inFlightCommits) {
      window.clearTimeout(entry.timer);
    }
    inFlightCommits.length = 0;
  };

  const recordInFlightCommit = (json: string): void => {
    lastCommittedJson = json;
    const entry = {
      json,
      timer: window.setTimeout(() => {
        const idx = inFlightCommits.indexOf(entry);
        if (idx >= 0) {
          inFlightCommits.splice(idx, 1);
        }
      }, 2500),
    };
    inFlightCommits.push(entry);
  };

  let stopSettings: (() => void) | null = null;
  let stopLang: (() => void) | null = null;
  let stopSplitterDrag: (() => void) | null = null;
  let splitObserver: ResizeObserver | null = null;
  let keyHandler: ((e: KeyboardEvent) => void) | null = null;
  let dismissInfoTooltip: (() => void) | null = null;
  let isInfoTooltipOpen = (): boolean => false;
  let dismissNamePromptOnEscape: (() => boolean) | null = null;
  let resizeTooltipHandler: (() => void) | null = null;

  const modal = openModal({
    backdropId: "codestyle-backdrop",
    cardId: "codestyle-card",
    label: uiT("ui.vbide.codestyle.title"),
    shouldDismissOnEscape: (event) => {
      if (isInfoTooltipOpen()) {
        event.preventDefault();
        event.stopPropagation();
        dismissInfoTooltip?.();
        return false;
      }
      if (dismissNamePromptOnEscape?.()) {
        event.preventDefault();
        event.stopPropagation();
        return false;
      }
      return true;
    },
    resizable: {
      preferenceKey: "codeStyleDialog",
      minWidth: 720,
      minHeight: 480,
      handleId: "codestyle-resize-handle",
      viewportMargin: 24,
    },
    closed: () => {
      alive = false;
      stopSettings?.();
      stopLang?.();
      stopSplitterDrag?.();
      splitObserver?.disconnect();
      dismissInfoTooltip?.();
      dismissInfoTooltip = null;
      isInfoTooltipOpen = () => false;
      dismissNamePromptOnEscape = null;
      if (resizeTooltipHandler) window.removeEventListener("resize", resizeTooltipHandler);
      if (keyHandler) document.removeEventListener("keydown", keyHandler);
      if (statusTimer !== null) window.clearTimeout(statusTimer);
      clearInFlightCommits();
      options.closed?.();
    },
  });

  modal.card.dataset.sf = sf("xl-codestyle-card", "resizable");

  const setTransientStatus = (text: string): void => {
    statusOverride = text;
    if (statusTimer !== null) window.clearTimeout(statusTimer);
    renderFooterStatus();
    statusTimer = window.setTimeout(() => {
      statusOverride = null;
      statusTimer = null;
      if (alive) renderFooterStatus();
    }, 3200);
  };

  const commitCodeStyle = (next: CodeStyleConfig, syncIndent = false): void => {
    config = normalizeCodeStyleConfig(next);
    recordInFlightCommit(JSON.stringify(config));
    const synced = deriveRuleSyncedSettings(config);
    const patch: Partial<EditorSettings> = {
      codeStyle: config,
      autoAlignAsKeywords: isLegacyAutoAlignActive(config),
      insertOptionExplicit: synced.insertOptionExplicit,
      declareVariablePosition: synced.declareVariablePosition,
      smartEnterOmitNextVariable: synced.smartEnterOmitNextVariable,
    };
    if (syncIndent) {
      patch.formatIndentSize = Math.min(8, Math.max(1, config.indentWidth));
    }
    options.changeSettings(patch);
    renderAll();
  };

  const refreshActiveModuleCache = (): { name: string; source: string } | null => {
    cachedActiveModule = options.activeModuleSource?.() ?? null;
    return cachedActiveModule;
  };

  const getActiveModule = (): { name: string; source: string } | null => {
    if (cachedActiveModule === undefined) {
      return refreshActiveModuleCache();
    }
    return cachedActiveModule;
  };

  const staticSlideCount = CODE_STYLE_SLIDES.length + CODE_STYLE_GLOBAL_SLIDES.length;

  const totalSlides = (): number => staticSlideCount + (getActiveModule() !== null ? 1 : 0);

  const isActiveModuleSlide = (): boolean =>
    slideIndex === staticSlideCount && getActiveModule() !== null;

  const currentGlobalSlide = () => globalSlideAt(slideIndex);

  const slideIdAt = (idx: number): string | null => {
    if (idx < CODE_STYLE_SLIDES.length) {
      return CODE_STYLE_SLIDES[idx]?.ruleCode ?? null;
    }
    return globalSlideAt(idx)?.id ?? null;
  };

  const currentSlideSource = (): string => {
    if (isActiveModuleSlide()) {
      return getActiveModule()?.source ?? "";
    }
    const globalSlide = currentGlobalSlide();
    if (globalSlide) return globalSlide.source;
    return CODE_STYLE_SLIDES[slideIndex]?.source ?? "";
  };

  // --- Structure slots ---

  const headSlot = document.createElement("div");
  headSlot.id = "codestyle-head";
  headSlot.dataset.sf = sfSlot("xl-codestyle-card", "@head");

  const headTitleGroup = document.createElement("div");
  headTitleGroup.className = "cs-head-title-group";

  const headTitle = document.createElement("span");
  headTitle.className = "cs-head-title";

  const headBadge = document.createElement("span");
  headBadge.id = "codestyle-summary-badge";
  headBadge.dataset.sf = sf("xl-badge", "info");

  headTitleGroup.append(headTitle, headBadge);

  const headActions = document.createElement("div");
  headActions.className = "cs-head-actions";

  const resetPresetBtn = document.createElement("button");
  resetPresetBtn.type = "button";
  resetPresetBtn.id = "codestyle-reset-preset";
  resetPresetBtn.dataset.sf = sf("xl-btn", "compact");

  const closeBtn = createModalCloseButton({
    id: "codestyle-close",
    onClose: () => modal.dismiss(),
  });

  headActions.append(resetPresetBtn, closeBtn);
  headSlot.append(headTitleGroup, headActions);

  // Preset strip slot
  const presetsSlot = document.createElement("div");
  presetsSlot.id = "codestyle-presets";
  presetsSlot.dataset.sf = sfSlot("xl-codestyle-card", "@presets");

  const presetBar = document.createElement("div");
  presetBar.className = "cs-preset-bar";

  const presetRow = document.createElement("div");
  presetRow.className = "cs-preset-row";
  presetRow.setAttribute("role", "radiogroup");

  const presetControls = document.createElement("div");
  presetControls.className = "cs-preset-controls";

  const masterToggleLabel = document.createElement("label");
  masterToggleLabel.className = "cs-master-toggle";
  masterToggleLabel.htmlFor = "codestyle-master-toggle";

  const masterToggleInput = document.createElement("input");
  masterToggleInput.type = "checkbox";
  masterToggleInput.id = "codestyle-master-toggle";
  masterToggleInput.className = "cs-rule-checkbox";

  const masterToggleText = document.createElement("span");
  masterToggleLabel.append(masterToggleInput, masterToggleText);

  const presetActions = document.createElement("div");
  presetActions.className = "cs-preset-actions";

  const savePresetBtn = document.createElement("button");
  savePresetBtn.type = "button";
  savePresetBtn.id = "codestyle-preset-save";
  savePresetBtn.dataset.sf = sf("xl-btn", "compact", "primary");

  const saveAsPresetBtn = document.createElement("button");
  saveAsPresetBtn.type = "button";
  saveAsPresetBtn.id = "codestyle-preset-save-as";
  saveAsPresetBtn.dataset.sf = sf("xl-btn", "compact");

  const renamePresetBtn = document.createElement("button");
  renamePresetBtn.type = "button";
  renamePresetBtn.id = "codestyle-preset-rename";
  renamePresetBtn.dataset.sf = sf("xl-btn", "compact");

  const deletePresetBtn = document.createElement("button");
  deletePresetBtn.type = "button";
  deletePresetBtn.id = "codestyle-preset-delete";
  deletePresetBtn.dataset.sf = sf("xl-btn", "compact", "danger");

  presetActions.append(savePresetBtn, saveAsPresetBtn, renamePresetBtn, deletePresetBtn);
  presetControls.append(masterToggleLabel, presetActions);
  presetBar.append(presetRow, presetControls);

  // Inline custom preset name bar (for Save As / Rename)
  const presetNameBar = document.createElement("div");
  presetNameBar.id = "codestyle-preset-name-bar";
  presetNameBar.className = "cs-preset-name-bar";
  presetNameBar.hidden = true;

  const presetNameInput = document.createElement("input");
  presetNameInput.type = "text";
  presetNameInput.id = "codestyle-preset-name-input";
  presetNameInput.className = "cs-preset-name-input";
  presetNameInput.dataset.sf = sf("xl-field", "compact");
  presetNameInput.maxLength = 60;

  const presetNameConfirmBtn = document.createElement("button");
  presetNameConfirmBtn.type = "button";
  presetNameConfirmBtn.id = "codestyle-preset-name-confirm";
  presetNameConfirmBtn.dataset.sf = sf("xl-btn", "compact", "primary");

  const presetNameCancelBtn = document.createElement("button");
  presetNameCancelBtn.type = "button";
  presetNameCancelBtn.id = "codestyle-preset-name-cancel";
  presetNameCancelBtn.dataset.sf = sf("xl-btn", "compact");

  presetNameBar.append(presetNameInput, presetNameConfirmBtn, presetNameCancelBtn);

  const presetDesc = document.createElement("p");
  presetDesc.className = "cs-preset-desc";

  presetsSlot.append(presetBar, presetNameBar, presetDesc);

  // Body 2-column slot
  const bodySlot = document.createElement("div");
  bodySlot.dataset.sf = sfSlot("xl-codestyle-card", "@body");

  // Left: Config pane
  const configPane = document.createElement("div");
  configPane.dataset.sf = sfSlot("xl-codestyle-card", "@config-pane");

  const pausedBanner = document.createElement("div");
  pausedBanner.id = "codestyle-paused-banner";
  pausedBanner.className = "cs-paused-banner";
  pausedBanner.hidden = true;

  const pausedText = document.createElement("span");
  pausedText.className = "cs-paused-text";

  const pausedEnableBtn = document.createElement("button");
  pausedEnableBtn.type = "button";
  pausedEnableBtn.id = "codestyle-paused-enable";
  pausedEnableBtn.dataset.sf = sf("xl-btn", "compact", "primary");

  pausedBanner.append(pausedText, pausedEnableBtn);

  const subtabsBar = document.createElement("div");
  subtabsBar.className = "cs-subtabs";
  subtabsBar.setAttribute("role", "tablist");

  const tabRulesBtn = document.createElement("button");
  tabRulesBtn.type = "button";
  tabRulesBtn.id = "codestyle-tab-rules";
  tabRulesBtn.className = "cs-subtab";
  tabRulesBtn.setAttribute("role", "tab");

  const tabGlobalBtn = document.createElement("button");
  tabGlobalBtn.type = "button";
  tabGlobalBtn.id = "codestyle-tab-global";
  tabGlobalBtn.className = "cs-subtab";
  tabGlobalBtn.setAttribute("role", "tab");

  const tabIoBtn = document.createElement("button");
  tabIoBtn.type = "button";
  tabIoBtn.id = "codestyle-tab-io";
  tabIoBtn.className = "cs-subtab";
  tabIoBtn.setAttribute("role", "tab");

  subtabsBar.append(tabRulesBtn, tabGlobalBtn, tabIoBtn);

  // Rules panel
  const rulesPanel = document.createElement("div");
  rulesPanel.id = "codestyle-rules-panel";
  rulesPanel.className = "cs-panel";
  rulesPanel.setAttribute("role", "tabpanel");

  const rulesToolbar = document.createElement("div");
  rulesToolbar.className = "cs-rules-toolbar";

  const searchRow = document.createElement("div");
  searchRow.className = "cs-search-row";

  const searchInput = document.createElement("input");
  searchInput.type = "search";
  searchInput.id = "codestyle-search";
  searchInput.className = "cs-search-input";
  searchInput.dataset.sf = sf("xl-field", "compact");
  searchInput.dataset.escapeClear = "true";

  const catSelect = document.createElement("select");
  catSelect.id = "codestyle-cat-select";
  catSelect.className = "cs-cat-select";
  catSelect.dataset.sf = sf("xl-select", "dense");

  const disableAllRulesBtn = document.createElement("button");
  disableAllRulesBtn.type = "button";
  disableAllRulesBtn.id = "codestyle-disable-all";
  disableAllRulesBtn.dataset.sf = sf("xl-btn", "compact");

  searchRow.append(searchInput, catSelect, disableAllRulesBtn);

  const triggersBar = document.createElement("div");
  triggersBar.id = "codestyle-triggers-bar";
  triggersBar.className = "cs-triggers-bar";

  rulesToolbar.append(searchRow, triggersBar);

  const rulesList = document.createElement("div");
  rulesList.id = "codestyle-rules-list";
  rulesList.className = "cs-rules-list";

  rulesPanel.append(rulesToolbar, rulesList);

  // Global panel
  const globalPanel = document.createElement("div");
  globalPanel.id = "codestyle-global-panel";
  globalPanel.className = "cs-panel";
  globalPanel.setAttribute("role", "tabpanel");
  globalPanel.hidden = true;

  const globalScroll = document.createElement("div");
  globalScroll.className = "cs-global-scroll";
  globalPanel.appendChild(globalScroll);

  // Import / Export panel
  const ioPanel = document.createElement("div");
  ioPanel.id = "codestyle-io-panel";
  ioPanel.className = "cs-panel";
  ioPanel.setAttribute("role", "tabpanel");
  ioPanel.hidden = true;

  const ioScroll = document.createElement("div");
  ioScroll.className = "cs-global-scroll";
  ioPanel.appendChild(ioScroll);

  configPane.append(pausedBanner, subtabsBar, rulesPanel, globalPanel, ioPanel);

  // Vertical splitter between config pane and live preview pane
  const bodySplitter = document.createElement("div");
  bodySplitter.id = "codestyle-body-splitter";
  bodySplitter.className = "cs-body-splitter";
  bodySplitter.setAttribute("role", "separator");
  bodySplitter.setAttribute("aria-orientation", "vertical");
  bodySplitter.tabIndex = 0;

  const bodySplitterGrip = document.createElement("div");
  bodySplitterGrip.className = "cs-body-splitter-grip";
  bodySplitter.appendChild(bodySplitterGrip);

  // Right: Live Slideshow Preview pane
  const previewPane = document.createElement("div");
  previewPane.dataset.sf = sfSlot("xl-codestyle-card", "@preview-pane");

  const slideBar = document.createElement("div");
  slideBar.id = "codestyle-slideshow";
  slideBar.className = "cs-slide-bar";

  const prevSlideBtn = document.createElement("button");
  prevSlideBtn.type = "button";
  prevSlideBtn.id = "codestyle-slide-prev";
  prevSlideBtn.dataset.sf = sf("xl-icon-btn", "md");
  prevSlideBtn.innerHTML = '<span class="codicon codicon-chevron-left" aria-hidden="true"></span>';

  const slideSelect = document.createElement("select");
  slideSelect.id = "codestyle-slide-select";
  slideSelect.className = "cs-slide-select";
  slideSelect.dataset.sf = sf("xl-select", "dense");

  const nextSlideBtn = document.createElement("button");
  nextSlideBtn.type = "button";
  nextSlideBtn.id = "codestyle-slide-next";
  nextSlideBtn.dataset.sf = sf("xl-icon-btn", "md");
  nextSlideBtn.innerHTML = '<span class="codicon codicon-chevron-right" aria-hidden="true"></span>';

  const previewTools = document.createElement("div");
  previewTools.className = "cs-preview-tools";

  const wsToggleBtn = document.createElement("button");
  wsToggleBtn.type = "button";
  wsToggleBtn.id = "codestyle-toggle-ws";
  wsToggleBtn.className = "cs-mode-btn";

  const diffStatBadge = document.createElement("span");
  diffStatBadge.id = "codestyle-diff-stat";
  diffStatBadge.dataset.sf = sf("xl-badge", "muted");

  previewTools.append(wsToggleBtn, diffStatBadge);
  slideBar.append(prevSlideBtn, slideSelect, nextSlideBtn, previewTools);

  const slideMeta = document.createElement("div");
  slideMeta.className = "cs-slide-meta";

  const slideDesc = document.createElement("p");
  slideDesc.className = "cs-slide-desc";

  const focusRulesRow = document.createElement("div");
  focusRulesRow.className = "cs-focus-rules";

  slideMeta.append(slideDesc, focusRulesRow);

  const safetyBanner = document.createElement("div");
  safetyBanner.id = "codestyle-safety-banner";
  safetyBanner.className = "cs-safety-banner";
  safetyBanner.hidden = true;

  const diffSurface = document.createElement("div");
  diffSurface.id = "codestyle-preview-output";
  diffSurface.className = "cs-diff-surface";
  diffSurface.dir = "ltr";

  const findingsWrap = document.createElement("div");
  findingsWrap.id = "codestyle-findings";
  findingsWrap.className = "cs-findings";
  findingsWrap.hidden = true;

  previewPane.append(slideBar, slideMeta, safetyBanner, diffSurface, findingsWrap);

  bodySlot.append(configPane, bodySplitter, previewPane);

  // Footer slot
  const footSlot = document.createElement("div");
  footSlot.dataset.sf = sfSlot("xl-codestyle-card", "@foot");

  const footStatus = document.createElement("span");
  footStatus.id = "codestyle-foot-status";
  footStatus.className = "cs-foot-status";

  const doneBtn = document.createElement("button");
  doneBtn.type = "button";
  doneBtn.id = "codestyle-done";
  doneBtn.dataset.sf = sf("xl-btn", "primary");

  footSlot.append(footStatus, doneBtn);

  modal.card.append(headSlot, presetsSlot, bodySlot, footSlot);

  // --- Preview selection & mutation helpers ---

  const updateHighlightedCard = (): void => {
    for (const card of rulesList.querySelectorAll<HTMLElement>(".cs-rule-card")) {
      card.classList.toggle("highlighted", card.dataset.ruleCode === highlightedSlideId);
    }
    for (const row of globalScroll.querySelectorAll<HTMLElement>(".cs-global-row[data-slide-id]")) {
      row.classList.toggle("previewed", row.dataset.slideId === highlightedSlideId);
    }
  };

  const selectSlideForRule = (ruleCode: string): void => {
    const nextIdx = slideIndexForRule(ruleCode);
    const changed = highlightedSlideId !== ruleCode || slideIndex !== nextIdx;
    highlightedSlideId = ruleCode;
    slideIndex = nextIdx;
    showWhitespaceOverride = null;
    updateHighlightedCard();
    if (changed) {
      renderSlideshowControls();
      renderPreview();
    }
  };

  const selectSlideForGlobal = (globalId: GlobalSlideId): void => {
    const nextIdx = slideIndexForGlobal(globalId);
    const changed = highlightedSlideId !== globalId || slideIndex !== nextIdx;
    highlightedSlideId = globalId;
    slideIndex = nextIdx;
    showWhitespaceOverride = null;
    updateHighlightedCard();
    if (changed) {
      renderSlideshowControls();
      renderPreview();
    }
  };

  const setRuleEnabled = (code: string, enabled: boolean): void => {
    highlightedSlideId = code;
    slideIndex = slideIndexForRule(code);
    showWhitespaceOverride = null;
    const next = cloneCodeStyleConfig(config);
    const existing = next.rules[code];
    next.rules[code] = existing?.options ? { enabled, options: existing.options } : { enabled };
    if (enabled) {
      if (next.autoStyle.saveRules.includes(code)) {
        next.autoStyle.formatOnSave = true;
      }
      if (next.autoStyle.lineCommitRules.includes(code)) {
        next.autoStyle.onLineCommit = true;
      }
    } else {
      const nextConfigured = resolveConfiguredRules(next);
      if (code === "align-declarations") {
        next.autoStyle.onQuickFix = false;
      }
      if (
        next.autoStyle.formatOnSave &&
        !next.autoStyle.saveRules.some((c) => nextConfigured[c] !== undefined)
      ) {
        next.autoStyle.formatOnSave = false;
      }
      if (
        next.autoStyle.onLineCommit &&
        !next.autoStyle.lineCommitRules.some((c) => nextConfigured[c] !== undefined)
      ) {
        next.autoStyle.onLineCommit = false;
      }
    }
    commitCodeStyle(next);
  };

  const setRuleOption = (code: string, optName: string, value: OptionValue): void => {
    highlightedSlideId = code;
    slideIndex = slideIndexForRule(code);
    showWhitespaceOverride = null;
    const next = cloneCodeStyleConfig(config);
    const configured = resolveConfiguredRules(next);
    const curOpts = { ...(configured[code] ?? {}), ...(next.rules[code]?.options ?? {}) };
    curOpts[optName] = Array.isArray(value) ? [...value] : value;
    next.rules[code] = { enabled: true, options: curOpts };
    if (
      code === "line-endings" &&
      optName === "style" &&
      (value === "auto" || value === "crlf" || value === "lf")
    ) {
      next.lineEnding = value;
    }
    commitCodeStyle(next);
  };

  const toggleLineCommitRule = (code: string): void => {
    highlightedSlideId = code;
    slideIndex = slideIndexForRule(code);
    showWhitespaceOverride = null;
    const next = cloneCodeStyleConfig(config);
    const cur = new Set(next.autoStyle.lineCommitRules);
    const wasActive = next.autoStyle.onLineCommit && cur.has(code);
    if (wasActive) {
      cur.delete(code);
      const nextConfigured = resolveConfiguredRules(next);
      const hasRemainingEnabled = [...cur].some((c) => nextConfigured[c] !== undefined);
      if (!hasRemainingEnabled) {
        next.autoStyle.onLineCommit = false;
      }
    } else {
      cur.add(code);
      next.autoStyle.onLineCommit = true;
    }
    next.autoStyle.lineCommitRules = [...cur].sort();
    commitCodeStyle(next);
  };

  const toggleSaveRule = (code: string): void => {
    highlightedSlideId = code;
    slideIndex = slideIndexForRule(code);
    showWhitespaceOverride = null;
    const next = cloneCodeStyleConfig(config);
    const cur = new Set(next.autoStyle.saveRules);
    const wasActive = next.autoStyle.formatOnSave && cur.has(code);
    if (wasActive) {
      cur.delete(code);
      const nextConfigured = resolveConfiguredRules(next);
      const hasRemainingEnabled = [...cur].some((c) => nextConfigured[c] !== undefined);
      if (!hasRemainingEnabled) {
        next.autoStyle.formatOnSave = false;
      }
    } else {
      cur.add(code);
      next.autoStyle.formatOnSave = true;
    }
    next.autoStyle.saveRules = [...cur].sort();
    commitCodeStyle(next);
  };

  const toggleProblemRule = (code: string): void => {
    highlightedSlideId = code;
    slideIndex = slideIndexForRule(code);
    showWhitespaceOverride = null;
    const next = cloneCodeStyleConfig(config);
    const cur = new Set(next.autoStyle.problemRules);
    if (cur.has(code)) {
      cur.delete(code);
    } else {
      cur.add(code);
    }
    next.autoStyle.problemRules = [...cur].sort();
    commitCodeStyle(next);
  };

  const toggleQuickFixAlign = (checked: boolean): void => {
    highlightedSlideId = "align-declarations";
    slideIndex = slideIndexForRule("align-declarations");
    showWhitespaceOverride = null;
    const next = cloneCodeStyleConfig(config);
    next.autoStyle.onQuickFix = checked;
    if (checked) {
      const nextConfigured = resolveConfiguredRules(next);
      if (!nextConfigured["align-declarations"]) {
        const existing = next.rules["align-declarations"];
        next.rules["align-declarations"] = existing?.options
          ? { enabled: true, options: existing.options }
          : { enabled: true };
      }
    }
    commitCodeStyle(next);
  };

  const openNamePrompt = (mode: "saveAs" | "rename"): void => {
    namePromptMode = mode;
    presetNameBar.hidden = false;
    const activeCustom = activeCustomPresetOf(config);
    presetNameInput.value =
      mode === "rename" && activeCustom
        ? activeCustom.preset.name
        : activeCustom
          ? `${activeCustom.preset.name} (2)`
          : "";
    presetNameInput.focus();
    presetNameInput.select();
  };

  const closeNamePrompt = (): void => {
    namePromptMode = null;
    presetNameBar.hidden = true;
    presetNameInput.value = "";
  };

  dismissNamePromptOnEscape = (): boolean => {
    if (presetNameBar.hidden) return false;
    closeNamePrompt();
    return true;
  };

  const commitNamePrompt = (): void => {
    const raw = presetNameInput.value.trim();
    if (raw.length === 0) {
      presetNameInput.focus();
      return;
    }
    if (namePromptMode === "saveAs") {
      const saved = saveAsCustomPreset(config, raw);
      closeNamePrompt();
      if (saved) {
        commitCodeStyle(saved.config, true);
        const created = saved.config.customPresets[saved.slug];
        setTransientStatus(
          uiT("ui.vbide.codestyle.statusSavedCustom", { name: created?.name ?? raw }),
        );
      }
      return;
    }
    if (namePromptMode === "rename") {
      const activeCustom = activeCustomPresetOf(config);
      if (activeCustom) {
        const renamed = renameCustomPreset(config, activeCustom.slug, raw);
        if (renamed) {
          closeNamePrompt();
          commitCodeStyle(renamed);
          setTransientStatus(
            uiT("ui.vbide.codestyle.statusRenamedCustom", {
              name: renamed.customPresets[activeCustom.slug]?.name ?? raw,
            }),
          );
        }
      }
    }
  };

  // --- Renderers ---

  const renderFooterStatus = (): void => {
    footStatus.textContent = statusOverride ?? uiT("ui.vbide.codestyle.statusImmediate");
  };

  const hasTypingCustomization = (): boolean => {
    const s = currentSettings();
    return (
      s.blockLayout !== "comfy" ||
      s.smartEnterAutoOnErrorGoto0 !== false ||
      s.continueCommentOnNewline !== true ||
      s.mirrorCommentSpacing !== true
    );
  };

  const renderHeaderAndPresets = (): void => {
    const masterEnabled = config.enabled !== false;
    const configuredRules = resolveConfiguredRules(config);
    const configuredCount = Object.keys(configuredRules).length;
    const activeCount = masterEnabled ? configuredCount : 0;
    const customized = isCustomizedFromPreset(config);
    const canReset = customized || !masterEnabled || hasTypingCustomization();
    const activeCustom = activeCustomPresetOf(config);
    const presetLabel = codeStylePresetDisplayName(config);

    modal.card.setAttribute("aria-label", uiT("ui.vbide.codestyle.title"));
    headTitle.textContent = uiT("ui.vbide.codestyle.title");
    if (!masterEnabled) {
      headBadge.dataset.sf = sf("xl-badge", "muted");
      headBadge.textContent = uiT("ui.vbide.codestyle.allRulesOff");
    } else {
      headBadge.dataset.sf = sf("xl-badge", "info");
      headBadge.textContent = customized
        ? uiT("ui.vbide.codestyle.summaryCustom", {
            preset: presetLabel,
            enabled: activeCount,
            total: RULES.length,
          })
        : uiT("ui.vbide.codestyle.summaryPreset", {
            preset: presetLabel,
            enabled: activeCount,
            total: RULES.length,
          });
    }

    resetPresetBtn.textContent = uiT("ui.vbide.codestyle.resetToPreset");
    resetPresetBtn.disabled = !canReset;

    closeBtn.title = uiT("ui.vbide.settings.closeEsc");
    closeBtn.setAttribute("aria-label", uiT("ui.vbide.tabs.menuClose"));
    doneBtn.textContent = uiT("ui.vbide.tabs.menuClose");

    masterToggleInput.checked = masterEnabled;
    masterToggleText.textContent = uiT("ui.vbide.codestyle.masterToggle");
    masterToggleLabel.title = uiT("ui.vbide.codestyle.masterToggleHint");
    masterToggleLabel.className = masterEnabled ? "cs-master-toggle" : "cs-master-toggle off";

    savePresetBtn.textContent = uiT("ui.vbide.codestyle.preset.save");
    savePresetBtn.hidden = activeCustom === null;
    savePresetBtn.disabled = activeCustom === null || !customized;

    saveAsPresetBtn.textContent = uiT("ui.vbide.codestyle.preset.saveAs");
    saveAsPresetBtn.disabled = Object.keys(config.customPresets).length >= MAX_CUSTOM_PRESETS;

    renamePresetBtn.textContent = uiT("ui.vbide.codestyle.preset.rename");
    renamePresetBtn.hidden = activeCustom === null;

    deletePresetBtn.textContent = uiT("ui.vbide.codestyle.preset.delete");
    deletePresetBtn.hidden = activeCustom === null;

    presetNameInput.placeholder = uiT("ui.vbide.codestyle.preset.namePlaceholder");
    presetNameInput.setAttribute("aria-label", uiT("ui.vbide.codestyle.preset.namePlaceholder"));
    presetNameConfirmBtn.textContent = uiT("ui.vbide.codestyle.preset.save");
    presetNameCancelBtn.textContent = uiT("ui.vbide.confirm.cancel");

    pausedBanner.hidden = masterEnabled;
    pausedText.textContent = uiT("ui.vbide.codestyle.pausedBanner");
    pausedEnableBtn.textContent = uiT("ui.vbide.codestyle.turnOn");

    presetRow.setAttribute("aria-label", uiT("ui.vbide.codestyle.presetsLabel"));
    presetRow.replaceChildren();
    for (const preset of CODE_STYLE_PRESETS) {
      const btn = document.createElement("button");
      btn.type = "button";
      btn.className = preset === config.preset ? "cs-preset-btn active" : "cs-preset-btn";
      btn.dataset.preset = preset;
      btn.setAttribute("role", "radio");
      btn.setAttribute("aria-checked", preset === config.preset ? "true" : "false");
      btn.title = uiT(PRESET_DESC_KEY[preset]);

      const nameSpan = document.createElement("span");
      nameSpan.textContent = uiT(PRESET_NAME_KEY[preset]);

      const countSpan = document.createElement("span");
      countSpan.className = "cs-preset-count";
      countSpan.textContent = String(presetRuleCount(preset));

      btn.append(nameSpan, countSpan);
      btn.addEventListener("click", () => {
        closeNamePrompt();
        const next = applyPresetToConfig(config, preset);
        commitCodeStyle(next);
        setTransientStatus(
          uiT("ui.vbide.codestyle.statusPresetApplied", {
            preset: uiT(PRESET_NAME_KEY[preset]),
          }),
        );
      });
      presetRow.appendChild(btn);
    }

    const customEntries = Object.entries(config.customPresets).sort(([, a], [, b]) =>
      a.name.localeCompare(b.name),
    );
    for (const [slug, customDef] of customEntries) {
      const presetId = `${CUSTOM_PRESET_PREFIX}${slug}`;
      const isActive = config.preset === presetId;
      const customRuleCount = Object.keys(
        resolveConfiguredRules(applyPresetToConfig(config, presetId)),
      ).length;

      const btn = document.createElement("button");
      btn.type = "button";
      btn.className = isActive ? "cs-preset-btn custom active" : "cs-preset-btn custom";
      btn.dataset.preset = presetId;
      btn.setAttribute("role", "radio");
      btn.setAttribute("aria-checked", isActive ? "true" : "false");
      btn.title = uiT("ui.vbide.codestyle.preset.customDesc", {
        base: uiT(PRESET_NAME_KEY[customDef.base]),
        enabled: customRuleCount,
        total: RULES.length,
      });

      const nameSpan = document.createElement("span");
      nameSpan.textContent = customDef.name;

      const countSpan = document.createElement("span");
      countSpan.className = "cs-preset-count";
      countSpan.textContent = String(customRuleCount);

      btn.append(nameSpan, countSpan);
      btn.addEventListener("click", () => {
        closeNamePrompt();
        const next = applyPresetToConfig(config, presetId);
        commitCodeStyle(next, true);
        setTransientStatus(
          uiT("ui.vbide.codestyle.statusPresetApplied", {
            preset: customDef.name,
          }),
        );
      });
      presetRow.appendChild(btn);
    }

    if (activeCustom) {
      presetDesc.textContent = uiT("ui.vbide.codestyle.preset.customDesc", {
        base: uiT(PRESET_NAME_KEY[activeCustom.preset.base]),
        enabled: configuredCount,
        total: RULES.length,
      });
    } else {
      presetDesc.textContent = uiT(PRESET_DESC_KEY[basePresetOf(config)]);
    }

    tabRulesBtn.textContent = uiT("ui.vbide.codestyle.tab.rules", {
      enabled: activeCount,
      total: RULES.length,
    });
    tabRulesBtn.className = activeTab === "rules" ? "cs-subtab active" : "cs-subtab";
    tabRulesBtn.setAttribute("aria-selected", activeTab === "rules" ? "true" : "false");

    tabGlobalBtn.textContent = uiT("ui.vbide.codestyle.tab.global");
    tabGlobalBtn.className = activeTab === "global" ? "cs-subtab active" : "cs-subtab";
    tabGlobalBtn.setAttribute("aria-selected", activeTab === "global" ? "true" : "false");

    tabIoBtn.textContent = uiT("ui.vbide.codestyle.tab.io");
    tabIoBtn.className = activeTab === "io" ? "cs-subtab active" : "cs-subtab";
    tabIoBtn.setAttribute("aria-selected", activeTab === "io" ? "true" : "false");

    rulesPanel.hidden = activeTab !== "rules";
    globalPanel.hidden = activeTab !== "global";
    ioPanel.hidden = activeTab !== "io";

    bodySplitter.setAttribute("aria-label", uiT("ui.vbide.codestyle.dividerResizeAria"));
    bodySplitter.title = uiT("ui.vbide.codestyle.dividerResizeTitle");

    searchInput.placeholder = uiT("ui.vbide.codestyle.searchPlaceholder");
    searchInput.setAttribute("aria-label", uiT("ui.vbide.codestyle.searchPlaceholder"));

    disableAllRulesBtn.textContent = uiT("ui.vbide.codestyle.disableAllRules");
    disableAllRulesBtn.title = uiT("ui.vbide.codestyle.disableAllRulesHint");
    disableAllRulesBtn.disabled = !masterEnabled || configuredCount === 0;

    catSelect.setAttribute("aria-label", uiT("ui.vbide.codestyle.cat.all"));
    catSelect.replaceChildren();
    for (const cat of CATEGORIES) {
      const opt = document.createElement("option");
      opt.value = cat;
      opt.textContent = uiT(CATEGORY_LABEL_KEY[cat]);
      catSelect.appendChild(opt);
    }
    catSelect.value = activeCategory;
  };

  const buildOptionControl = (
    rule: RuleDescriptor,
    spec: OptionSpec,
    value: OptionValue,
  ): HTMLElement => {
    const row = document.createElement("div");
    row.className = "cs-opt-row";

    const label = document.createElement("label");
    label.className = "cs-opt-label";
    label.textContent = optionLabel(spec.name);
    const controlId = `codestyle-opt-${rule.code}-${spec.name}`;
    label.htmlFor = controlId;
    label.addEventListener("click", () => selectSlideForRule(rule.code));

    if (spec.kind === "boolean") {
      const check = document.createElement("input");
      check.type = "checkbox";
      check.id = controlId;
      check.className = "cs-rule-checkbox";
      check.checked = Boolean(value);
      check.addEventListener("change", () => setRuleOption(rule.code, spec.name, check.checked));
      row.append(label, check);
      return row;
    }

    if (spec.kind === "choice" && spec.choices) {
      const select = document.createElement("select");
      select.id = controlId;
      select.className = "cs-opt-select";
      select.dataset.sf = sf("xl-select", "dense");
      for (const ch of spec.choices) {
        const opt = document.createElement("option");
        opt.value = ch;
        opt.textContent = choiceLabel(ch);
        select.appendChild(opt);
      }
      select.value = String(value);
      select.addEventListener("focus", () => selectSlideForRule(rule.code));
      select.addEventListener("change", () => setRuleOption(rule.code, spec.name, select.value));
      row.append(label, select);
      return row;
    }

    if (spec.kind === "number") {
      const num = document.createElement("input");
      num.type = "number";
      num.id = controlId;
      num.dataset.sf = sf("xl-field", "compact", "num");
      if (spec.minimum !== undefined) num.min = String(spec.minimum);
      if (spec.maximum !== undefined) num.max = String(spec.maximum);
      num.value = String(value);
      const commitNum = (): void => {
        const parsed = Math.round(Number(num.value));
        if (!Number.isFinite(parsed)) {
          num.value = String(value);
          return;
        }
        const lo = spec.minimum ?? 0;
        const hi = spec.maximum ?? 1000;
        const clamped = Math.min(hi, Math.max(lo, parsed));
        num.value = String(clamped);
        if (clamped !== value) {
          setRuleOption(rule.code, spec.name, clamped);
        }
      };
      num.addEventListener("focus", () => selectSlideForRule(rule.code));
      num.addEventListener("change", commitNum);
      row.append(label, num);
      return row;
    }

    if (spec.kind === "enum-list" && spec.choices) {
      const selected = new Set(Array.isArray(value) ? value : []);
      const chips = document.createElement("div");
      chips.className = "cs-opt-chips";
      for (const ch of spec.choices) {
        const chipLabel = document.createElement("label");
        chipLabel.className = "cs-chip-check";
        const cb = document.createElement("input");
        cb.type = "checkbox";
        cb.checked = selected.has(ch);
        cb.addEventListener("change", () => {
          const updated = new Set(selected);
          if (cb.checked) updated.add(ch);
          else updated.delete(ch);
          const ordered = spec.choices!.filter((choice) => updated.has(choice));
          setRuleOption(rule.code, spec.name, ordered);
        });
        const span = document.createElement("span");
        span.textContent = choiceLabel(ch);
        chipLabel.append(cb, span);
        chips.appendChild(chipLabel);
      }
      row.append(label, chips);
      return row;
    }

    // string-list (comma-separated)
    const textInput = document.createElement("input");
    textInput.type = "text";
    textInput.id = controlId;
    textInput.className = "cs-opt-text";
    textInput.dataset.sf = sf("xl-field", "compact");
    textInput.value = Array.isArray(value) ? value.join(", ") : "";
    textInput.placeholder = uiT("ui.vbide.codestyle.commaSeparatedHint");
    const commitList = (): void => {
      const items = textInput.value
        .split(",")
        .map((part) => part.trim())
        .filter((part) => part.length > 0);
      setRuleOption(rule.code, spec.name, items);
    };
    textInput.addEventListener("focus", () => selectSlideForRule(rule.code));
    textInput.addEventListener("change", commitList);
    row.append(label, textInput);
    return row;
  };

  const renderTriggersBar = (): void => {
    dismissInfoTooltip?.();
    dismissInfoTooltip = null;
    isInfoTooltipOpen = () => false;

    const masterEnabled = config.enabled !== false;
    const configuredRules = resolveConfiguredRules(config);

    const enabledFixableCodes = FIXABLE_RULE_CODES.filter(
      (code) => configuredRules[code] !== undefined,
    );
    const saveSet = new Set(config.autoStyle.saveRules);
    const activeSaveCodes = config.autoStyle.formatOnSave
      ? enabledFixableCodes.filter((code) => saveSet.has(code))
      : [];

    const enabledLineCommitCodes = LINE_COMMIT_SAFE_RULES.filter(
      (r) => configuredRules[r.code] !== undefined,
    ).map((r) => r.code);
    const commitSet = new Set(config.autoStyle.lineCommitRules);
    const activeCommitCodes = config.autoStyle.onLineCommit
      ? enabledLineCommitCodes.filter((code) => commitSet.has(code))
      : [];

    const enabledProblemCodes = RULES.filter(
      (r) => r.problemsEligible !== false && configuredRules[r.code] !== undefined,
    ).map((r) => r.code);
    const problemSet = new Set(config.autoStyle.problemRules);
    const activeProblemCodes = enabledProblemCodes.filter((code) => problemSet.has(code));

    triggersBar.replaceChildren();

    const makeBulkCard = (opts: {
      titleText: string;
      countId: string;
      activeCount: number;
      enabledCount: number;
      allId: string;
      allHint: string;
      allDisabled: boolean;
      onAll: () => void;
      noneId: string;
      noneHint: string;
      noneDisabled: boolean;
      onNone: () => void;
      extraHeadNodes?: HTMLElement[];
    }): HTMLElement => {
      const cardEl = document.createElement("div");
      cardEl.className = "cs-trigger-bulk-card";

      const headRow = document.createElement("div");
      headRow.className = "cs-trigger-bulk-head";

      const titleWrap = document.createElement("div");
      titleWrap.className = "cs-head-title-group";

      const titleEl = document.createElement("span");
      titleEl.className = "cs-trigger-bulk-title";
      titleEl.textContent = opts.titleText;
      titleWrap.appendChild(titleEl);
      if (opts.extraHeadNodes) {
        for (const node of opts.extraHeadNodes) {
          titleWrap.appendChild(node);
        }
      }

      const countEl = document.createElement("span");
      countEl.id = opts.countId;
      countEl.className = "cs-preset-count";
      countEl.textContent = uiT("ui.vbide.codestyle.auto.lineCommitActiveCount", {
        active: masterEnabled ? opts.activeCount : 0,
        enabled: opts.enabledCount,
      });

      headRow.append(titleWrap, countEl);

      const actionsRow = document.createElement("div");
      actionsRow.className = "cs-trigger-bulk-actions";

      const allBtn = document.createElement("button");
      allBtn.type = "button";
      allBtn.id = opts.allId;
      allBtn.dataset.sf = sf("xl-btn", "compact");
      allBtn.textContent = uiT("ui.vbide.codestyle.trigger.all");
      allBtn.title = opts.allHint;
      allBtn.disabled = opts.allDisabled;
      allBtn.addEventListener("click", opts.onAll);

      const noneBtn = document.createElement("button");
      noneBtn.type = "button";
      noneBtn.id = opts.noneId;
      noneBtn.dataset.sf = sf("xl-btn", "compact");
      noneBtn.textContent = uiT("ui.vbide.codestyle.trigger.none");
      noneBtn.title = opts.noneHint;
      noneBtn.disabled = opts.noneDisabled;
      noneBtn.addEventListener("click", opts.onNone);

      actionsRow.append(allBtn, noneBtn);
      cardEl.append(headRow, actionsRow);
      return cardEl;
    };

    // Info glyph + viewport-clamped tooltip factory shared by On Save, On Enter, and Problems.
    const tooltipControllers: Array<{ isOpen: () => boolean; close: () => void }> = [];
    const makeTriggerInfo = (opts: {
      btnId: string;
      tipId: string;
      ariaLabel: string;
      tooltipText: string;
    }): [HTMLButtonElement, HTMLDivElement] => {
      const infoBtn = document.createElement("button");
      infoBtn.type = "button";
      infoBtn.id = opts.btnId;
      infoBtn.className = "cs-info-btn";
      infoBtn.dataset.sf = sf("xl-info-btn");
      infoBtn.setAttribute("aria-label", opts.ariaLabel);
      infoBtn.setAttribute("aria-expanded", "false");
      infoBtn.setAttribute("aria-controls", opts.tipId);
      infoBtn.dataset.escapeFirst = "true";

      const infoGlyph = document.createElement("span");
      infoGlyph.setAttribute("aria-hidden", "true");
      infoGlyph.textContent = "i";
      infoBtn.appendChild(infoGlyph);

      const infoTip = document.createElement("div");
      infoTip.id = opts.tipId;
      infoTip.className = "cs-info-tooltip";
      infoTip.dataset.sf = sf("xl-info-tooltip", "fixed");
      infoTip.setAttribute("role", "tooltip");
      infoTip.hidden = true;
      infoTip.textContent = opts.tooltipText;

      let infoHideTimer = 0;
      const cancelInfoHide = (): void => {
        if (infoHideTimer !== 0) {
          window.clearTimeout(infoHideTimer);
          infoHideTimer = 0;
        }
      };

      const controller = {
        isOpen: () => infoBtn.getAttribute("aria-expanded") === "true",
        close: () => {
          cancelInfoHide();
          infoBtn.setAttribute("aria-expanded", "false");
          infoTip.hidden = true;
        },
      };
      tooltipControllers.push(controller);

      const showInfoTip = (open: boolean): void => {
        cancelInfoHide();
        if (!open) {
          controller.close();
          return;
        }
        for (const other of tooltipControllers) {
          if (other !== controller) other.close();
        }
        infoBtn.setAttribute("aria-expanded", "true");
        infoTip.hidden = false;
        const btnRect = infoBtn.getBoundingClientRect();
        const cardRect = modal.card.getBoundingClientRect();
        const tipRect = infoTip.getBoundingClientRect();
        const minLeft = Math.max(8, cardRect.left + 8);
        const maxRight = Math.min(window.innerWidth - 8, cardRect.right - 8);
        const maxLeft = Math.max(minLeft, maxRight - tipRect.width);
        const isRtl = document.documentElement.dir === "rtl";
        const preferredLeft = isRtl ? btnRect.right - tipRect.width : btnRect.left;
        const clampedLeft = Math.min(maxLeft, Math.max(minLeft, preferredLeft));

        const limitBottom = Math.min(window.innerHeight - 8, cardRect.bottom - 8);
        const limitTop = Math.max(8, cardRect.top + 8);
        let top = btnRect.bottom + 6;
        if (top + tipRect.height > limitBottom) {
          const aboveTop = btnRect.top - tipRect.height - 6;
          if (aboveTop >= limitTop) {
            top = aboveTop;
          } else {
            top = Math.max(limitTop, limitBottom - tipRect.height);
          }
        }
        const inlineOffset = isRtl ? window.innerWidth - clampedLeft - tipRect.width : clampedLeft;
        infoTip.style.insetInlineStart = `${Math.round(inlineOffset)}px`;
        infoTip.style.insetBlockStart = `${Math.round(top)}px`;
      };

      infoBtn.addEventListener("pointerenter", () => showInfoTip(true));
      infoTip.addEventListener("pointerenter", cancelInfoHide);
      infoBtn.addEventListener("focus", () => showInfoTip(true));
      infoBtn.addEventListener("blur", () => showInfoTip(false));
      infoBtn.addEventListener("click", () => showInfoTip(!controller.isOpen()));

      const onInfoLeave = (event: PointerEvent): void => {
        const to = event.relatedTarget;
        if (!(to instanceof Node) || (!infoBtn.contains(to) && !infoTip.contains(to))) {
          if (document.activeElement !== infoBtn) {
            cancelInfoHide();
            infoHideTimer = window.setTimeout(() => {
              infoHideTimer = 0;
              if (
                document.activeElement !== infoBtn &&
                !infoBtn.matches(":hover") &&
                !infoTip.matches(":hover")
              ) {
                showInfoTip(false);
              }
            }, 120);
          }
        }
      };

      infoBtn.addEventListener("pointerleave", onInfoLeave);
      infoTip.addEventListener("pointerleave", onInfoLeave);
      infoBtn.addEventListener("keydown", (event) => {
        if (event.key === "Escape" && controller.isOpen()) {
          event.preventDefault();
          event.stopPropagation();
          showInfoTip(false);
        }
      });

      return [infoBtn, infoTip];
    };

    const saveInfoNodes = makeTriggerInfo({
      btnId: "codestyle-save-info",
      tipId: "codestyle-save-info-detail",
      ariaLabel: uiT("ui.vbide.codestyle.trigger.saveInfoAria"),
      tooltipText: uiT("ui.vbide.codestyle.trigger.saveInfoTooltip"),
    });
    const commitInfoNodes = makeTriggerInfo({
      btnId: "codestyle-commit-info",
      tipId: "codestyle-commit-info-detail",
      ariaLabel: uiT("ui.vbide.codestyle.trigger.infoAria"),
      tooltipText: uiT("ui.vbide.codestyle.auto.lineCommitInfoTooltip"),
    });
    const problemInfoNodes = makeTriggerInfo({
      btnId: "codestyle-problem-info",
      tipId: "codestyle-problem-info-detail",
      ariaLabel: uiT("ui.vbide.codestyle.trigger.problemInfoAria"),
      tooltipText: uiT("ui.vbide.codestyle.trigger.problemInfoTooltip"),
    });

    dismissInfoTooltip = () => {
      for (const ctrl of tooltipControllers) ctrl.close();
    };
    isInfoTooltipOpen = () => tooltipControllers.some((ctrl) => ctrl.isOpen());

    triggersBar.append(
      makeBulkCard({
        titleText: uiT("ui.vbide.codestyle.trigger.onSave"),
        countId: "codestyle-save-count",
        activeCount: activeSaveCodes.length,
        enabledCount: enabledFixableCodes.length,
        allId: "codestyle-save-all",
        allHint: uiT("ui.vbide.codestyle.trigger.saveAllHint"),
        allDisabled:
          !masterEnabled ||
          enabledFixableCodes.length === 0 ||
          (config.autoStyle.formatOnSave && activeSaveCodes.length === enabledFixableCodes.length),
        onAll: () => {
          selectSlideForGlobal("auto-format-on-save");
          const next = cloneCodeStyleConfig(config);
          const merged = new Set(next.autoStyle.saveRules);
          for (const code of enabledFixableCodes) merged.add(code);
          next.autoStyle.saveRules = [...merged].sort();
          next.autoStyle.formatOnSave = true;
          commitCodeStyle(next);
        },
        noneId: "codestyle-save-none",
        noneHint: uiT("ui.vbide.codestyle.trigger.saveNoneHint"),
        noneDisabled: !masterEnabled || activeSaveCodes.length === 0,
        onNone: () => {
          selectSlideForGlobal("auto-format-on-save");
          const next = cloneCodeStyleConfig(config);
          const enabledSet = new Set(enabledFixableCodes);
          next.autoStyle.saveRules = next.autoStyle.saveRules.filter(
            (code) => !enabledSet.has(code),
          );
          next.autoStyle.formatOnSave = false;
          commitCodeStyle(next);
        },
        extraHeadNodes: saveInfoNodes,
      }),
      makeBulkCard({
        titleText: uiT("ui.vbide.codestyle.trigger.onEnter"),
        countId: "codestyle-commit-count",
        activeCount: activeCommitCodes.length,
        enabledCount: enabledLineCommitCodes.length,
        allId: "codestyle-commit-all",
        allHint: uiT("ui.vbide.codestyle.auto.selectAllHint"),
        allDisabled:
          !masterEnabled ||
          enabledLineCommitCodes.length === 0 ||
          (config.autoStyle.onLineCommit &&
            activeCommitCodes.length === enabledLineCommitCodes.length),
        onAll: () => {
          selectSlideForGlobal("auto-on-line-commit");
          const next = cloneCodeStyleConfig(config);
          const merged = new Set(next.autoStyle.lineCommitRules);
          for (const code of enabledLineCommitCodes) merged.add(code);
          next.autoStyle.lineCommitRules = [...merged].sort();
          next.autoStyle.onLineCommit = true;
          commitCodeStyle(next);
        },
        noneId: "codestyle-commit-none",
        noneHint: uiT("ui.vbide.codestyle.auto.clearAllHint"),
        noneDisabled: !masterEnabled || activeCommitCodes.length === 0,
        onNone: () => {
          selectSlideForGlobal("auto-on-line-commit");
          const next = cloneCodeStyleConfig(config);
          const enabledSet = new Set(enabledLineCommitCodes);
          next.autoStyle.lineCommitRules = next.autoStyle.lineCommitRules.filter(
            (code) => !enabledSet.has(code),
          );
          next.autoStyle.onLineCommit = false;
          commitCodeStyle(next);
        },
        extraHeadNodes: commitInfoNodes,
      }),
      makeBulkCard({
        titleText: uiT("ui.vbide.codestyle.trigger.problems"),
        countId: "codestyle-problem-count",
        activeCount: activeProblemCodes.length,
        enabledCount: enabledProblemCodes.length,
        allId: "codestyle-problem-all",
        allHint: uiT("ui.vbide.codestyle.trigger.problemAllHint"),
        allDisabled:
          !masterEnabled ||
          enabledProblemCodes.length === 0 ||
          activeProblemCodes.length === enabledProblemCodes.length,
        onAll: () => {
          const next = cloneCodeStyleConfig(config);
          const merged = new Set(next.autoStyle.problemRules);
          for (const code of enabledProblemCodes) merged.add(code);
          next.autoStyle.problemRules = [...merged].sort();
          commitCodeStyle(next);
        },
        noneId: "codestyle-problem-none",
        noneHint: uiT("ui.vbide.codestyle.trigger.problemNoneHint"),
        noneDisabled: !masterEnabled || activeProblemCodes.length === 0,
        onNone: () => {
          const next = cloneCodeStyleConfig(config);
          const enabledSet = new Set(enabledProblemCodes);
          next.autoStyle.problemRules = next.autoStyle.problemRules.filter(
            (code) => !enabledSet.has(code),
          );
          commitCodeStyle(next);
        },
        extraHeadNodes: problemInfoNodes,
      }),
    );
  };

  const renderRulesList = (): void => {
    renderTriggersBar();
    const masterEnabled = config.enabled !== false;
    const configuredRules = resolveConfiguredRules(config);
    const query = searchQuery.trim().toLowerCase();
    const saveSet = new Set(config.autoStyle.saveRules);
    const commitSet = new Set(config.autoStyle.lineCommitRules);
    const problemSet = new Set(config.autoStyle.problemRules);

    rulesList.className = masterEnabled ? "cs-rules-list" : "cs-rules-list paused";
    rulesList.replaceChildren();
    let shown = 0;

    for (const rule of RULES) {
      if (activeCategory !== "all" && rule.category !== activeCategory) {
        continue;
      }
      const title = ruleTitle(rule.code);
      const desc = ruleDesc(rule.code);
      if (query.length > 0) {
        const hay = `${rule.code} ${title} ${desc} ${rule.category}`.toLowerCase();
        if (!hay.includes(query)) continue;
      }
      shown++;

      const activeOpts = configuredRules[rule.code];
      const enabled = activeOpts !== undefined;
      const isHighlighted = highlightedSlideId === rule.code;

      const card = document.createElement("div");
      card.className = [
        "cs-rule-card",
        enabled && masterEnabled ? "enabled" : "",
        isHighlighted ? "highlighted" : "",
      ]
        .filter(Boolean)
        .join(" ");
      card.dataset.ruleCode = rule.code;

      const top = document.createElement("div");
      top.className = "cs-rule-top";

      const toggleGroup = document.createElement("div");
      toggleGroup.className = "cs-rule-toggle-label";

      const cb = document.createElement("input");
      cb.type = "checkbox";
      cb.id = `codestyle-rule-toggle-${rule.code}`;
      cb.className = "cs-rule-checkbox";
      cb.setAttribute("aria-label", title);
      cb.checked = enabled;
      cb.disabled = !masterEnabled;
      cb.addEventListener("change", () => setRuleEnabled(rule.code, cb.checked));

      const selectBtn = document.createElement("button");
      selectBtn.type = "button";
      selectBtn.className = "cs-rule-select-btn";
      selectBtn.title = uiT("ui.vbide.codestyle.previewRuleHint");
      selectBtn.addEventListener("click", () => selectSlideForRule(rule.code));

      const titleSpan = document.createElement("span");
      titleSpan.className = "cs-rule-title";
      titleSpan.textContent = title;

      const previewCue = document.createElement("span");
      previewCue.className = "codicon codicon-eye cs-preview-cue";
      previewCue.setAttribute("aria-hidden", "true");

      const codeSpan = document.createElement("span");
      codeSpan.className = "cs-rule-code";
      codeSpan.dir = "ltr";
      codeSpan.textContent = rule.code;

      selectBtn.append(titleSpan, previewCue, codeSpan);
      toggleGroup.append(cb, selectBtn);

      const tags = document.createElement("div");
      tags.className = "cs-rule-tags";

      if (rule.vbeCanonical) {
        const vbeBadge = document.createElement("span");
        vbeBadge.dataset.sf = sf("xl-badge", "muted");
        vbeBadge.textContent = "VBE";
        vbeBadge.title = uiT("ui.vbide.codestyle.badge.vbeHint");
        tags.appendChild(vbeBadge);
      }

      if (!rule.fixable) {
        const repBadge = document.createElement("span");
        repBadge.dataset.sf = sf("xl-badge", "warn");
        repBadge.textContent = uiT("ui.vbide.codestyle.badge.reportOnly");
        tags.appendChild(repBadge);
      }

      top.append(toggleGroup, tags);
      card.appendChild(top);

      const descEl = document.createElement("p");
      descEl.className = "cs-rule-desc";
      descEl.textContent = desc;
      descEl.addEventListener("click", () => selectSlideForRule(rule.code));
      card.appendChild(descEl);

      // Per-rule trigger checkboxes: On Save (fixable), On Enter (line-commit-safe),
      // Problems (all 27 rules), and On Quick Fix (align-declarations).
      const triggersRow = document.createElement("div");
      triggersRow.className = "cs-opt-chips";
      const triggerDisabled = !masterEnabled || !enabled;

      const addTriggerCheckbox = (opts: {
        id: string;
        label: string;
        checked: boolean;
        active: boolean;
        hint: string;
        onChange: (checked: boolean) => void;
      }): void => {
        const lbl = document.createElement("label");
        lbl.className = [
          "cs-chip-check",
          triggerDisabled ? "disabled" : "",
          opts.active && !triggerDisabled ? "active" : "",
        ]
          .filter(Boolean)
          .join(" ");
        lbl.title = opts.hint;
        const tcb = document.createElement("input");
        tcb.type = "checkbox";
        tcb.id = opts.id;
        tcb.checked = opts.checked;
        tcb.disabled = triggerDisabled;
        tcb.addEventListener("change", () => opts.onChange(tcb.checked));
        const txt = document.createElement("span");
        txt.textContent = opts.label;
        lbl.append(tcb, txt);
        triggersRow.appendChild(lbl);
      };

      if (rule.fixable) {
        const saveSaved = saveSet.has(rule.code);
        const saveActive = config.autoStyle.formatOnSave && saveSaved;
        const saveHint = !masterEnabled
          ? uiT("ui.vbide.codestyle.autoOnEnterPausedHint")
          : !enabled
            ? saveSaved
              ? uiT("ui.vbide.codestyle.trigger.onSaveDisabledSavedHint")
              : uiT("ui.vbide.codestyle.trigger.onSaveDisabledHint")
            : uiT("ui.vbide.codestyle.trigger.onSaveHint");
        addTriggerCheckbox({
          id: `codestyle-rule-save-${rule.code}`,
          label: uiT("ui.vbide.codestyle.trigger.onSave"),
          checked: enabled ? saveActive : saveSaved,
          active: saveActive,
          hint: saveHint,
          onChange: () => toggleSaveRule(rule.code),
        });
      }

      if (rule.lineCommitSafe) {
        const enterSaved = commitSet.has(rule.code);
        const enterActive = config.autoStyle.onLineCommit && enterSaved;
        const enterHint = !masterEnabled
          ? uiT("ui.vbide.codestyle.autoOnEnterPausedHint")
          : !enabled
            ? enterSaved
              ? uiT("ui.vbide.codestyle.autoOnEnterDisabledSavedHint")
              : uiT("ui.vbide.codestyle.autoOnEnterDisabledHint")
            : uiT("ui.vbide.codestyle.autoOnEnterHint");
        addTriggerCheckbox({
          id: `codestyle-rule-enter-${rule.code}`,
          label: uiT("ui.vbide.codestyle.trigger.onEnter"),
          checked: enabled ? enterActive : enterSaved,
          active: enterActive,
          hint: enterHint,
          onChange: () => toggleLineCommitRule(rule.code),
        });
      }

      if (rule.problemsEligible !== false) {
        const problemSaved = problemSet.has(rule.code);
        const problemHint = !masterEnabled
          ? uiT("ui.vbide.codestyle.autoOnEnterPausedHint")
          : !enabled
            ? problemSaved
              ? uiT("ui.vbide.codestyle.trigger.problemsDisabledSavedHint")
              : uiT("ui.vbide.codestyle.trigger.problemsDisabledHint")
            : uiT("ui.vbide.codestyle.trigger.problemsHint");
        addTriggerCheckbox({
          id: `codestyle-rule-problem-${rule.code}`,
          label: uiT("ui.vbide.codestyle.trigger.problems"),
          checked: problemSaved,
          active: problemSaved,
          hint: problemHint,
          onChange: () => toggleProblemRule(rule.code),
        });
      }

      if (rule.code === "align-declarations") {
        const qfActive = config.autoStyle.onQuickFix && enabled;
        const qfHint = !masterEnabled
          ? uiT("ui.vbide.codestyle.autoOnEnterPausedHint")
          : !enabled
            ? uiT("ui.vbide.codestyle.trigger.onQuickFixDisabledHint")
            : uiT("ui.vbide.codestyle.auto.onQuickFixDesc");
        addTriggerCheckbox({
          id: "codestyle-rule-quickfix-align-declarations",
          label: uiT("ui.vbide.codestyle.trigger.onQuickFix"),
          checked: qfActive,
          active: qfActive,
          hint: qfHint,
          onChange: (checked) => toggleQuickFixAlign(checked),
        });
      }

      card.appendChild(triggersRow);

      const isRuleOptionDisabled = (optName: string): boolean => {
        if (!activeOpts) return false;
        if (rule.code === "declaration-placement" && optName === "hoist") {
          return activeOpts["position"] !== "top";
        }
        if (rule.code === "identifier-case" && optName === "library") {
          return activeOpts["builtins"] === false;
        }
        if (
          rule.code === "align-declarations" &&
          (optName === "min-gap" || optName === "max-column")
        ) {
          return activeOpts["style"] === "column";
        }
        if (rule.code === "indent" && optName !== "reindent") {
          return activeOpts["reindent"] === false;
        }
        if (
          rule.code === "continuation-indent" &&
          (optName === "hanging" || optName === "closing-paren")
        ) {
          return activeOpts["style"] === "preserve";
        }
        if (rule.code === "blank-lines" && optName === "trim-procedures") {
          return activeOpts["pad-blocks"] === true;
        }
        return false;
      };

      if (enabled && (rule.options.length > 0 || rule.code === "identifier-case") && activeOpts) {
        const optBox = document.createElement("div");
        optBox.className = "cs-rule-options";
        for (const spec of rule.options) {
          const val = activeOpts[spec.name] ?? spec.default;
          const row = buildOptionControl(rule, spec, val);
          const optDisabled = !masterEnabled || isRuleOptionDisabled(spec.name);
          if (optDisabled) {
            for (const input of row.querySelectorAll<HTMLInputElement | HTMLSelectElement>(
              "input, select",
            )) {
              input.disabled = true;
            }
            for (const chip of row.querySelectorAll<HTMLElement>(".cs-chip-check")) {
              chip.classList.add("disabled");
            }
          }
          optBox.appendChild(row);
        }
        if (rule.code === "identifier-case") {
          const hostsDisabled = !masterEnabled || activeOpts["builtins"] === false;
          const hostsOptRow = document.createElement("div");
          hostsOptRow.className = "cs-opt-row";
          const hostsLbl = document.createElement("span");
          hostsLbl.className = "cs-opt-label";
          hostsLbl.textContent = uiT("ui.vbide.codestyle.global.hosts");
          const hostChips = document.createElement("div");
          hostChips.className = "cs-opt-chips";
          const activeHosts = new Set(config.hosts);
          for (const host of HOSTS) {
            const chip = document.createElement("label");
            chip.className = hostsDisabled ? "cs-chip-check disabled" : "cs-chip-check";
            const hostCb = document.createElement("input");
            hostCb.type = "checkbox";
            hostCb.checked = activeHosts.has(host);
            hostCb.disabled = hostsDisabled;
            hostCb.addEventListener("change", () => {
              highlightedSlideId = "identifier-case";
              slideIndex = slideIndexForRule("identifier-case");
              const next = cloneCodeStyleConfig(config);
              const set = new Set(next.hosts);
              if (hostCb.checked) set.add(host);
              else set.delete(host);
              next.hosts = HOSTS.filter((h) => set.has(h));
              commitCodeStyle(next);
            });
            const span = document.createElement("span");
            span.textContent = HOST_LABELS[host];
            chip.append(hostCb, span);
            hostChips.appendChild(chip);
          }
          hostsOptRow.append(hostsLbl, hostChips);
          optBox.appendChild(hostsOptRow);
        }
        card.appendChild(optBox);
      }

      rulesList.appendChild(card);
    }

    if (shown === 0) {
      const empty = document.createElement("div");
      empty.className = "cs-empty-state";
      empty.textContent = uiT("ui.vbide.codestyle.noMatchingRules");
      rulesList.appendChild(empty);
    }
  };

  const makeClickableGlobalLabel = (
    labelText: string,
    globalSlideId?: GlobalSlideId,
  ): HTMLElement => {
    if (!globalSlideId) {
      const span = document.createElement("span");
      span.className = "cs-global-label";
      span.textContent = labelText;
      return span;
    }
    const btn = document.createElement("button");
    btn.type = "button";
    btn.className = "cs-global-label-btn";
    btn.title = uiT("ui.vbide.codestyle.previewRuleHint");
    const txt = document.createElement("span");
    txt.className = "cs-global-label";
    txt.textContent = labelText;
    const cue = document.createElement("span");
    cue.className = "codicon codicon-eye cs-preview-cue";
    cue.setAttribute("aria-hidden", "true");
    btn.append(txt, cue);
    btn.addEventListener("click", () => selectSlideForGlobal(globalSlideId));
    return btn;
  };

  const makeGlobalToggleRow = (
    id: string,
    labelText: string,
    descText: string,
    checked: boolean,
    onChange: (val: boolean) => void,
    globalSlideId?: GlobalSlideId,
    rowOpts: { disabled?: boolean; disabledTitle?: string } = {},
  ): HTMLElement => {
    const isDisabled = rowOpts.disabled === true;
    const row = document.createElement("div");
    row.className = [
      "cs-global-row",
      globalSlideId && highlightedSlideId === globalSlideId ? "previewed" : "",
      isDisabled ? "disabled" : "",
    ]
      .filter(Boolean)
      .join(" ");
    if (globalSlideId) row.dataset.slideId = globalSlideId;
    if (isDisabled && rowOpts.disabledTitle) {
      row.title = rowOpts.disabledTitle;
    }

    const text = document.createElement("div");
    text.className = "cs-global-text";

    const lbl = makeClickableGlobalLabel(labelText, globalSlideId);

    const desc = document.createElement("span");
    desc.className = "cs-global-desc";
    desc.textContent = descText;
    if (globalSlideId) {
      desc.addEventListener("click", () => selectSlideForGlobal(globalSlideId));
    }

    text.append(lbl, desc);

    const cb = document.createElement("input");
    cb.type = "checkbox";
    cb.id = id;
    cb.className = "cs-rule-checkbox";
    cb.setAttribute("aria-label", labelText);
    cb.checked = checked;
    cb.disabled = isDisabled;
    if (isDisabled && rowOpts.disabledTitle) {
      cb.title = rowOpts.disabledTitle;
    }
    cb.addEventListener("change", () => {
      if (globalSlideId) selectSlideForGlobal(globalSlideId);
      onChange(cb.checked);
    });

    row.append(text, cb);
    return row;
  };

  const makeGlobalSelectRow = (
    id: string,
    labelText: string,
    descText: string,
    value: string,
    choices: readonly { value: string; label: string }[],
    onChange: (val: string) => void,
    globalSlideId?: GlobalSlideId,
  ): HTMLElement => {
    const row = document.createElement("div");
    row.className =
      globalSlideId && highlightedSlideId === globalSlideId
        ? "cs-global-row stacked previewed"
        : "cs-global-row stacked";
    if (globalSlideId) row.dataset.slideId = globalSlideId;

    const text = document.createElement("div");
    text.className = "cs-global-text";

    const lbl = makeClickableGlobalLabel(labelText, globalSlideId);

    const desc = document.createElement("span");
    desc.className = "cs-global-desc";
    desc.textContent = descText;
    if (globalSlideId) {
      desc.addEventListener("click", () => selectSlideForGlobal(globalSlideId));
    }

    text.append(lbl, desc);

    const select = document.createElement("select");
    select.id = id;
    select.className = "cs-opt-select";
    select.dataset.sf = sf("xl-select", "dense");
    select.setAttribute("aria-label", labelText);
    for (const ch of choices) {
      const opt = document.createElement("option");
      opt.value = ch.value;
      opt.textContent = ch.label;
      select.appendChild(opt);
    }
    select.value = value;
    select.addEventListener("focus", () => {
      if (globalSlideId) selectSlideForGlobal(globalSlideId);
    });
    select.addEventListener("change", () => {
      if (globalSlideId) selectSlideForGlobal(globalSlideId);
      onChange(select.value);
    });

    row.append(text, select);
    return row;
  };

  const makeGlobalNumberRow = (
    id: string,
    labelText: string,
    descText: string,
    value: number,
    min: number,
    max: number,
    onChange: (val: number) => void,
    globalSlideId?: GlobalSlideId,
    rowOpts: { disabled?: boolean; disabledTitle?: string } = {},
  ): HTMLElement => {
    const isDisabled = rowOpts.disabled === true;
    const row = document.createElement("div");
    row.className = [
      "cs-global-row",
      globalSlideId && highlightedSlideId === globalSlideId ? "previewed" : "",
      isDisabled ? "disabled" : "",
    ]
      .filter(Boolean)
      .join(" ");
    if (globalSlideId) row.dataset.slideId = globalSlideId;
    if (isDisabled && rowOpts.disabledTitle) {
      row.title = rowOpts.disabledTitle;
    }

    const text = document.createElement("div");
    text.className = "cs-global-text";

    const lbl = makeClickableGlobalLabel(labelText, globalSlideId);

    const desc = document.createElement("span");
    desc.className = "cs-global-desc";
    desc.textContent = descText;
    if (globalSlideId) {
      desc.addEventListener("click", () => selectSlideForGlobal(globalSlideId));
    }

    text.append(lbl, desc);

    const input = document.createElement("input");
    input.type = "number";
    input.id = id;
    input.dataset.sf = sf("xl-field", "compact", "num");
    input.setAttribute("aria-label", labelText);
    input.min = String(min);
    input.max = String(max);
    input.value = String(value);
    input.disabled = isDisabled;
    if (isDisabled && rowOpts.disabledTitle) {
      input.title = rowOpts.disabledTitle;
    }
    input.addEventListener("focus", () => {
      if (globalSlideId) selectSlideForGlobal(globalSlideId);
    });
    input.addEventListener("change", () => {
      const parsed = Math.round(Number(input.value));
      if (!Number.isFinite(parsed)) {
        input.value = String(value);
        return;
      }
      const clamped = Math.min(max, Math.max(min, parsed));
      input.value = String(clamped);
      if (globalSlideId) selectSlideForGlobal(globalSlideId);
      if (clamped !== value) onChange(clamped);
    });

    row.append(text, input);
    return row;
  };

  const renderGlobalPanel = (): void => {
    const settings = currentSettings();
    const masterEnabled = config.enabled !== false;
    const pausedHint = uiT("ui.vbide.codestyle.autoOnEnterPausedHint");
    globalScroll.replaceChildren();

    // Section 1: Global Formatting Options
    const fmtGroup = document.createElement("div");
    fmtGroup.className = "cs-global-group";

    const fmtHead = document.createElement("div");
    fmtHead.dataset.sf = sf("xl-section-head");
    fmtHead.textContent = uiT("ui.vbide.codestyle.section.formatting");
    fmtGroup.appendChild(fmtHead);

    const indentMax = Math.max(8, Math.min(16, config.indentWidth));
    fmtGroup.appendChild(
      makeGlobalNumberRow(
        "codestyle-indent-width",
        uiT("ui.vbide.settings.indentSize.label"),
        uiT("ui.vbide.settings.indentSize.description"),
        Math.min(indentMax, Math.max(1, config.indentWidth)),
        1,
        indentMax,
        (val) => {
          const next = cloneCodeStyleConfig(config);
          next.indentWidth = val;
          commitCodeStyle(next, true);
        },
        "global-indent-width",
      ),
    );

    fmtGroup.appendChild(
      makeGlobalNumberRow(
        "codestyle-tab-width",
        uiT("ui.vbide.codestyle.global.tabWidth"),
        uiT("ui.vbide.codestyle.global.tabWidthDesc"),
        config.tabWidth,
        1,
        16,
        (val) => {
          const next = cloneCodeStyleConfig(config);
          next.tabWidth = val;
          commitCodeStyle(next);
        },
        "global-tab-width",
        { disabled: !masterEnabled, disabledTitle: pausedHint },
      ),
    );

    globalScroll.appendChild(fmtGroup);

    // Section 3: Typing & Smart Enter Style
    const typingGroup = document.createElement("div");
    typingGroup.className = "cs-global-group";

    const typingHead = document.createElement("div");
    typingHead.dataset.sf = sf("xl-section-head");
    typingHead.textContent = uiT("ui.vbide.codestyle.section.typing");
    typingGroup.appendChild(typingHead);

    typingGroup.appendChild(
      makeGlobalSelectRow(
        "codestyle-block-layout",
        uiT("ui.vbide.settings.blockLayout.label"),
        uiT("ui.vbide.settings.blockLayout.description"),
        settings.blockLayout,
        [
          { value: "comfy", label: uiT("ui.vbide.settings.blockLayout.comfy") },
          { value: "compact", label: uiT("ui.vbide.settings.blockLayout.compact") },
        ],
        (val) =>
          options.changeSettings({
            blockLayout: val === "compact" ? "compact" : "comfy",
          }),
        "typing-block-layout",
      ),
    );

    typingGroup.appendChild(
      makeGlobalToggleRow(
        "codestyle-auto-onerror-goto0",
        uiT("ui.vbide.settings.smartEnterAutoOnErrorGoto0.label"),
        uiT("ui.vbide.settings.smartEnterAutoOnErrorGoto0.description"),
        settings.smartEnterAutoOnErrorGoto0,
        (val) => options.changeSettings({ smartEnterAutoOnErrorGoto0: val }),
        "typing-auto-onerror-goto0",
      ),
    );

    typingGroup.appendChild(
      makeGlobalToggleRow(
        "codestyle-continue-comment",
        uiT("ui.vbide.settings.continueComment.label"),
        uiT("ui.vbide.settings.continueComment.description"),
        settings.continueCommentOnNewline,
        (val) => options.changeSettings({ continueCommentOnNewline: val }),
        "typing-continue-comment",
      ),
    );

    typingGroup.appendChild(
      makeGlobalToggleRow(
        "codestyle-mirror-comment",
        uiT("ui.vbide.settings.mirrorComment.label"),
        uiT("ui.vbide.settings.mirrorComment.description"),
        settings.mirrorCommentSpacing,
        (val) => options.changeSettings({ mirrorCommentSpacing: val }),
        "typing-mirror-comment",
        {
          disabled: !settings.continueCommentOnNewline,
          disabledTitle: uiT("ui.vbide.codestyle.mirrorCommentRequiresContinueHint"),
        },
      ),
    );

    globalScroll.appendChild(typingGroup);
  };

  const renderIoPanel = (): void => {
    ioScroll.replaceChildren();

    const jsonText = toXlideCodeStyleJson(config);

    // Section 1: Export xlide-codestyle.json
    const exportGroup = document.createElement("div");
    exportGroup.className = "cs-global-group";

    const exportHead = document.createElement("div");
    exportHead.dataset.sf = sf("xl-section-head");
    exportHead.textContent = uiT("ui.vbide.codestyle.export.title");

    const exportDesc = document.createElement("span");
    exportDesc.className = "cs-global-desc";
    exportDesc.textContent = uiT("ui.vbide.codestyle.export.desc");

    const exportArea = document.createElement("textarea");
    exportArea.id = "codestyle-export-textarea";
    exportArea.className = "cs-io-textarea";
    exportArea.dir = "ltr";
    exportArea.readOnly = true;
    exportArea.spellcheck = false;
    exportArea.rows = 8;
    exportArea.value = jsonText;
    exportArea.setAttribute("aria-label", uiT("ui.vbide.codestyle.export.title"));

    const exportActions = document.createElement("div");
    exportActions.className = "cs-export-actions";

    const exportJsonBtn = document.createElement("button");
    exportJsonBtn.type = "button";
    exportJsonBtn.id = "codestyle-export-json";
    exportJsonBtn.dataset.sf = sf("xl-btn", "primary");
    exportJsonBtn.textContent = uiT("ui.vbide.codestyle.export.exportJson");
    exportJsonBtn.addEventListener("click", () => {
      void exportJsonFile(toXlideCodeStyleJson(config), EXPORT_FILENAME)
        .then((outcome) => {
          if (alive && outcome === "saved") {
            setTransientStatus(uiT("ui.vbide.codestyle.statusExportedJson"));
          }
        })
        .catch(() => {
          if (alive) setTransientStatus(uiT("ui.vbide.codestyle.statusExportFailed"));
        });
    });

    const copyJsonBtn = document.createElement("button");
    copyJsonBtn.type = "button";
    copyJsonBtn.id = "codestyle-copy-json";
    copyJsonBtn.dataset.sf = sf("xl-btn");
    copyJsonBtn.textContent = uiT("ui.vbide.codestyle.export.copyJson");
    copyJsonBtn.addEventListener("click", () => {
      const json = toXlideCodeStyleJson(config);
      void navigator.clipboard
        ?.writeText(json)
        .then(() => {
          if (alive) setTransientStatus(uiT("ui.vbide.codestyle.statusCopiedJson"));
        })
        .catch(() => {
          if (alive) setTransientStatus(uiT("ui.vbide.codestyle.statusCopyFailed"));
        });
    });

    exportActions.append(exportJsonBtn, copyJsonBtn);
    exportGroup.append(exportHead, exportDesc, exportArea, exportActions);
    ioScroll.appendChild(exportGroup);

    // Section 2: Import xlide-codestyle.json
    const importGroup = document.createElement("div");
    importGroup.className = "cs-global-group";

    const importHead = document.createElement("div");
    importHead.dataset.sf = sf("xl-section-head");
    importHead.textContent = uiT("ui.vbide.codestyle.import.title");

    const importDesc = document.createElement("span");
    importDesc.className = "cs-global-desc";
    importDesc.textContent = uiT("ui.vbide.codestyle.import.desc");

    const importArea = document.createElement("textarea");
    importArea.id = "codestyle-import-textarea";
    importArea.className = "cs-io-textarea";
    importArea.dir = "ltr";
    importArea.spellcheck = false;
    importArea.rows = 7;
    importArea.value = importDraftText;
    importArea.placeholder = uiT("ui.vbide.codestyle.export.importPlaceholder");
    importArea.setAttribute("aria-label", uiT("ui.vbide.codestyle.import.title"));

    const importFileInput = document.createElement("input");
    importFileInput.type = "file";
    importFileInput.id = "codestyle-import-file";
    importFileInput.className = "cs-io-file-input";
    importFileInput.accept = ".json,application/json";

    const importActions = document.createElement("div");
    importActions.className = "cs-export-actions";

    const importApplyBtn = document.createElement("button");
    importApplyBtn.type = "button";
    importApplyBtn.id = "codestyle-import-apply";
    importApplyBtn.dataset.sf = sf("xl-btn", "primary");
    importApplyBtn.textContent = uiT("ui.vbide.codestyle.export.applyImport");
    importApplyBtn.disabled = importDraftText.trim().length === 0;

    const importFileBtn = document.createElement("button");
    importFileBtn.type = "button";
    importFileBtn.id = "codestyle-import-file-btn";
    importFileBtn.dataset.sf = sf("xl-btn");
    importFileBtn.textContent = uiT("ui.vbide.codestyle.import.loadFile");

    const importClearBtn = document.createElement("button");
    importClearBtn.type = "button";
    importClearBtn.id = "codestyle-import-clear";
    importClearBtn.dataset.sf = sf("xl-btn");
    importClearBtn.textContent = uiT("ui.vbide.common.clear");
    importClearBtn.disabled = importDraftText.trim().length === 0;

    const applyImportText = (rawText: string): void => {
      const result = parseXlideCodeStyleJson(rawText, config);
      if ("error" in result) {
        setTransientStatus(uiT("ui.vbide.codestyle.statusImportInvalid"));
        importArea.focus();
        return;
      }
      importDraftText = "";
      importArea.value = "";
      importApplyBtn.disabled = true;
      importClearBtn.disabled = true;
      commitCodeStyle(result.config, true);
      setTransientStatus(uiT("ui.vbide.codestyle.statusImportedJson"));
    };

    importArea.addEventListener("input", () => {
      importDraftText = importArea.value;
      const isEmpty = importDraftText.trim().length === 0;
      importApplyBtn.disabled = isEmpty;
      importClearBtn.disabled = isEmpty;
    });

    importApplyBtn.addEventListener("click", () => applyImportText(importArea.value));

    importFileBtn.addEventListener("click", () => importFileInput.click());

    importFileInput.addEventListener("change", () => {
      const file = importFileInput.files?.[0];
      importFileInput.value = "";
      if (!file) return;
      void file
        .text()
        .then((text) => {
          if (!alive) return;
          importDraftText = text;
          importArea.value = text;
          const isEmpty = text.trim().length === 0;
          importApplyBtn.disabled = isEmpty;
          importClearBtn.disabled = isEmpty;
          applyImportText(text);
        })
        .catch(() => {
          if (alive) setTransientStatus(uiT("ui.vbide.codestyle.statusImportInvalid"));
        });
    });

    importClearBtn.addEventListener("click", () => {
      importDraftText = "";
      importArea.value = "";
      importApplyBtn.disabled = true;
      importClearBtn.disabled = true;
      importArea.focus();
    });

    importActions.append(importApplyBtn, importFileBtn, importClearBtn);
    importGroup.append(importHead, importDesc, importArea, importFileInput, importActions);
    ioScroll.appendChild(importGroup);
  };

  const effectiveShowWhitespace = (): boolean => {
    if (showWhitespaceOverride !== null) return showWhitespaceOverride;
    if (isActiveModuleSlide()) return false;
    const globalSlide = currentGlobalSlide();
    if (globalSlide) return globalSlide.autoWhitespace === true;
    return CODE_STYLE_SLIDES[slideIndex]?.autoWhitespace === true;
  };

  const renderSlideshowControls = (): void => {
    const count = totalSlides();
    if (slideIndex >= count) {
      slideIndex = Math.max(0, count - 1);
    }

    prevSlideBtn.title = uiT("ui.vbide.codestyle.prevSlide");
    prevSlideBtn.setAttribute("aria-label", uiT("ui.vbide.codestyle.prevSlide"));
    nextSlideBtn.title = uiT("ui.vbide.codestyle.nextSlide");
    nextSlideBtn.setAttribute("aria-label", uiT("ui.vbide.codestyle.nextSlide"));

    const resolved = resolveCodeStyleSettings(config);
    const activeRuleCount = Object.keys(resolved.rules).length;

    slideSelect.setAttribute("aria-label", uiT("ui.vbide.codestyle.slideSelectLabel"));
    slideSelect.replaceChildren();

    const rulesGroup = document.createElement("optgroup");
    rulesGroup.label = uiT("ui.vbide.codestyle.tab.rules", {
      enabled: activeRuleCount,
      total: RULES.length,
    });
    CODE_STYLE_SLIDES.forEach((slide, idx) => {
      const opt = document.createElement("option");
      opt.value = String(idx);
      opt.textContent = uiT("ui.vbide.codestyle.slideOption", {
        index: idx + 1,
        total: count,
        title: uiT(slide.titleKey),
      });
      rulesGroup.appendChild(opt);
    });
    slideSelect.appendChild(rulesGroup);

    const sectionGroups: readonly { section: GlobalSlideSection; labelKey: string }[] = [
      { section: "autoStyle", labelKey: "ui.vbide.codestyle.section.autoStyle" },
      { section: "formatting", labelKey: "ui.vbide.codestyle.section.formatting" },
      { section: "typing", labelKey: "ui.vbide.codestyle.section.typing" },
    ];
    for (const grp of sectionGroups) {
      const og = document.createElement("optgroup");
      og.label = uiT(grp.labelKey);
      CODE_STYLE_GLOBAL_SLIDES.forEach((slide, offset) => {
        if (slide.section !== grp.section) return;
        const idx = CODE_STYLE_SLIDES.length + offset;
        const opt = document.createElement("option");
        opt.value = String(idx);
        opt.textContent = uiT("ui.vbide.codestyle.slideOption", {
          index: idx + 1,
          total: count,
          title: uiT(slide.titleKey),
        });
        og.appendChild(opt);
      });
      slideSelect.appendChild(og);
    }

    const activeMod = getActiveModule();
    if (activeMod) {
      const opt = document.createElement("option");
      opt.value = String(staticSlideCount);
      opt.textContent = uiT("ui.vbide.codestyle.slideOptionActive", {
        index: staticSlideCount + 1,
        total: count,
        module: activeMod.name,
      });
      slideSelect.appendChild(opt);
    }
    slideSelect.value = String(slideIndex);

    focusRulesRow.replaceChildren();
    const globalSlide = currentGlobalSlide();
    if (isActiveModuleSlide()) {
      slideDesc.textContent = uiT("ui.vbide.codestyle.slide.activeModule.desc", {
        module: activeMod?.name ?? "",
      });
      focusRulesRow.hidden = true;
    } else {
      const slideMetaSrc = globalSlide ?? CODE_STYLE_SLIDES[slideIndex]!;
      slideDesc.textContent = uiT(slideMetaSrc.descriptionKey);
      if (slideMetaSrc.focusRules.length === 0) {
        focusRulesRow.hidden = true;
      } else {
        focusRulesRow.hidden = false;

        const rulesPrefix = document.createElement("span");
        rulesPrefix.className = "cs-focus-label";
        rulesPrefix.textContent = uiT("ui.vbide.codestyle.slideRulesLabel");
        focusRulesRow.appendChild(rulesPrefix);

        for (const code of slideMetaSrc.focusRules) {
          const chip = document.createElement("button");
          chip.type = "button";
          chip.className = resolved.rules[code] ? "cs-focus-chip active" : "cs-focus-chip";
          chip.dir = "ltr";
          chip.textContent = code;
          chip.title = uiT("ui.vbide.codestyle.jumpToRule", { rule: ruleTitle(code) });
          chip.addEventListener("click", () => {
            activeTab = "rules";
            activeCategory = "all";
            searchQuery = "";
            searchInput.value = "";
            highlightedSlideId = code;
            slideIndex = slideIndexForRule(code);
            showWhitespaceOverride = null;
            renderHeaderAndPresets();
            renderRulesList();
            renderSlideshowControls();
            renderPreview();
            const target = rulesList.querySelector<HTMLElement>(`[data-rule-code="${code}"]`);
            target?.scrollIntoView({ block: "nearest", behavior: "smooth" });
          });
          focusRulesRow.appendChild(chip);
        }
      }
    }

    const wsActive = effectiveShowWhitespace();
    wsToggleBtn.textContent = uiT("ui.vbide.codestyle.view.whitespace");
    wsToggleBtn.setAttribute("aria-pressed", wsActive ? "true" : "false");
  };

  const renderPreview = (): void => {
    const globalSlide = currentGlobalSlide();
    const settings = currentSettings();

    let before: string;
    let after: string;
    let changed: boolean;
    let appliedRules: readonly string[];
    let violations: readonly {
      line: number;
      column: number;
      rule: string;
      message: string;
      fixable: boolean;
    }[];
    let safetyRefused: string | undefined;

    if (globalSlide) {
      const preview = evaluateGlobalSlidePreview(globalSlide, config, {
        blockLayout: settings.blockLayout,
        smartEnterAutoOnErrorGoto0: settings.smartEnterAutoOnErrorGoto0,
        continueCommentOnNewline: settings.continueCommentOnNewline,
        mirrorCommentSpacing: settings.mirrorCommentSpacing,
      });
      before = preview.before;
      after = preview.after;
      changed = preview.changed;
      appliedRules = preview.appliedRules;
      violations = preview.violations;
      safetyRefused = preview.safetyRefused;
    } else if (isActiveModuleSlide()) {
      before = currentSlideSource();
      const result = formatVbaCodeStyle(before, config, { forceSpaces: true });
      after = result.output;
      changed = result.changed;
      appliedRules = result.appliedRules;
      violations = result.violations;
      safetyRefused = result.safetyRefused;
    } else {
      const ruleSlide = CODE_STYLE_SLIDES[slideIndex];
      before = currentSlideSource();
      const scopedConfig = ruleSlide ? scopeConfigToRules(config, ruleSlide.focusRules) : config;
      const result = formatVbaCodeStyle(before, scopedConfig, { forceSpaces: true });
      after = result.output;
      changed = result.changed;
      appliedRules = result.appliedRules;
      violations = result.violations;
      safetyRefused = result.safetyRefused;
    }

    const showWs = effectiveShowWhitespace();

    // Safety banner
    if (safetyRefused) {
      safetyBanner.hidden = false;
      safetyBanner.textContent = uiT("ui.vbide.codestyle.safetyRefusedNotice", {
        reason: safetyRefused,
      });
    } else {
      safetyBanner.hidden = true;
      safetyBanner.textContent = "";
    }

    // Live changed-line calculation & status badge
    const changedAfterLines = computeChangedAfterLines(before, after);
    const changedLineCount = Math.max(
      1,
      changedAfterLines.size,
      Math.abs(splitLines(before).length - splitLines(after).length),
    );
    const nonFixable = violations.filter((v) => !v.fixable);
    const isTypingSlide = globalSlide?.section === "typing";

    if (!isTypingSlide && config.enabled === false) {
      diffStatBadge.dataset.sf = sf("xl-badge", "muted");
      diffStatBadge.textContent = uiT("ui.vbide.codestyle.allRulesOff");
    } else if (changed) {
      diffStatBadge.dataset.sf = sf("xl-badge", "info");
      if (appliedRules.length > 0) {
        diffStatBadge.textContent = uiT("ui.vbide.codestyle.diffSummary", {
          changes: uiTPlural(
            "ui.vbide.codestyle.changeCountOne",
            "ui.vbide.codestyle.changeCountMany",
            changedLineCount,
          ),
          rules: uiTPlural(
            "ui.vbide.codestyle.ruleCountOne",
            "ui.vbide.codestyle.ruleCountMany",
            appliedRules.length,
          ),
        });
      } else {
        diffStatBadge.textContent = uiTPlural(
          "ui.vbide.codestyle.changeCountOne",
          "ui.vbide.codestyle.changeCountMany",
          changedLineCount,
        );
      }
    } else {
      diffStatBadge.dataset.sf = sf("xl-badge", "muted");
      diffStatBadge.textContent = uiT("ui.vbide.codestyle.noChanges");
    }

    // Single clean formatted VBA view with subtle accent markers on modified lines
    diffSurface.replaceChildren();
    const afterLines = splitLinesWithEol(after);
    const frag = document.createDocumentFragment();
    afterLines.forEach((lineInfo, idx) => {
      const lineNum = idx + 1;
      const row = document.createElement("div");
      row.className = changedAfterLines.has(lineNum) ? "cs-code-line changed" : "cs-code-line";

      const num = document.createElement("span");
      num.className = "cs-line-num";
      num.textContent = String(lineNum);

      const textSpan = document.createElement("span");
      textSpan.className = "cs-line-text";
      const lineEol = showWs ? eolGlyph(lineInfo.eol) : undefined;
      appendVisibleLineText(textSpan, lineInfo.text, showWs, config.tabWidth, lineEol || undefined);

      row.append(num, textSpan);
      frag.appendChild(row);
    });
    diffSurface.appendChild(frag);

    // Non-fixable findings (max-line-length, numeric precision loss, suppression-directive)
    findingsWrap.replaceChildren();
    if (nonFixable.length > 0) {
      findingsWrap.hidden = false;
      const head = document.createElement("div");
      head.dataset.sf = sf("xl-section-head");
      head.textContent = uiT("ui.vbide.codestyle.findingsHeading", {
        count: nonFixable.length,
      });
      findingsWrap.appendChild(head);

      const frag = document.createDocumentFragment();
      for (const item of nonFixable) {
        const row = document.createElement("div");
        row.className = "cs-finding-row";

        const loc = document.createElement("span");
        loc.className = "cs-finding-loc";
        loc.dir = "ltr";
        loc.textContent = `${item.line}:${item.column}`;

        const codePill = document.createElement("span");
        codePill.className = "cs-rule-code";
        codePill.dir = "ltr";
        codePill.textContent = item.rule;

        const msg = document.createElement("span");
        msg.className = "cs-finding-msg";
        msg.textContent = item.message;

        row.append(loc, codePill, msg);
        frag.appendChild(row);
      }
      findingsWrap.appendChild(frag);
    } else {
      findingsWrap.hidden = true;
    }
  };

  const renderAll = (): void => {
    renderHeaderAndPresets();
    if (activeTab === "rules") {
      renderRulesList();
    } else if (activeTab === "global") {
      renderGlobalPanel();
    } else {
      renderIoPanel();
    }
    renderSlideshowControls();
    renderPreview();
    renderFooterStatus();
  };

  // --- Vertical pane splitter ---

  const maxConfigPaneWidth = (): number => {
    const bodyWidth = bodySlot.getBoundingClientRect().width;
    if (bodyWidth <= 0) return Math.max(MIN_CONFIG_PANE_WIDTH, DEFAULT_SPLIT_WIDTH);
    return Math.max(
      MIN_CONFIG_PANE_WIDTH,
      Math.floor(bodyWidth - SPLITTER_WIDTH - MIN_PREVIEW_PANE_WIDTH),
    );
  };

  const applySplitWidth = (rawWidth: number): void => {
    const maxW = maxConfigPaneWidth();
    const clamped = Math.min(maxW, Math.max(MIN_CONFIG_PANE_WIDTH, Math.round(rawWidth)));
    splitWidth = clamped;
    bodySlot.style.setProperty("--cs-config-width", `${clamped}px`);
    bodySplitter.setAttribute("aria-valuemin", String(MIN_CONFIG_PANE_WIDTH));
    bodySplitter.setAttribute("aria-valuemax", String(maxW));
    bodySplitter.setAttribute("aria-valuenow", String(clamped));
  };

  stopSplitterDrag = installSplitterDrag(bodySplitter, {
    positionOf: (event) => event.clientX,
    onStart: () => {
      bodySplitter.classList.add("dragging");
    },
    apply: (delta) => {
      const dirSign = document.documentElement.dir === "rtl" ? -1 : 1;
      applySplitWidth(splitWidth + delta * dirSign);
    },
    settle: () => {
      bodySplitter.classList.remove("dragging");
    },
    persist: () => saveSplitWidth(splitWidth),
  });

  bodySplitter.addEventListener("dblclick", () => {
    applySplitWidth(DEFAULT_SPLIT_WIDTH);
    saveSplitWidth(splitWidth);
  });

  bodySplitter.addEventListener("keydown", (event) => {
    const dirSign = document.documentElement.dir === "rtl" ? -1 : 1;
    const step = event.shiftKey ? 48 : 24;
    if (event.key === "ArrowLeft") {
      event.preventDefault();
      applySplitWidth(splitWidth - step * dirSign);
      saveSplitWidth(splitWidth);
    } else if (event.key === "ArrowRight") {
      event.preventDefault();
      applySplitWidth(splitWidth + step * dirSign);
      saveSplitWidth(splitWidth);
    } else if (event.key === "Home") {
      event.preventDefault();
      applySplitWidth(MIN_CONFIG_PANE_WIDTH);
      saveSplitWidth(splitWidth);
    } else if (event.key === "End") {
      event.preventDefault();
      applySplitWidth(maxConfigPaneWidth());
      saveSplitWidth(splitWidth);
    }
  });

  if (typeof ResizeObserver === "function") {
    splitObserver = new ResizeObserver(() => {
      if (alive) applySplitWidth(splitWidth);
    });
    splitObserver.observe(bodySlot);
  }

  // --- Wire event handlers ---

  resetPresetBtn.addEventListener("click", () => {
    closeNamePrompt();
    dismissInfoTooltip?.();
    const next = resetConfigToPreset(config);
    config = normalizeCodeStyleConfig(next);
    recordInFlightCommit(JSON.stringify(config));
    const synced = deriveRuleSyncedSettings(config);
    options.changeSettings({
      codeStyle: config,
      formatIndentSize: Math.min(8, Math.max(1, config.indentWidth)),
      autoAlignAsKeywords: isLegacyAutoAlignActive(config),
      blockLayout: "comfy",
      smartEnterOmitNextVariable: synced.smartEnterOmitNextVariable,
      smartEnterAutoOnErrorGoto0: false,
      continueCommentOnNewline: true,
      mirrorCommentSpacing: true,
      insertOptionExplicit: synced.insertOptionExplicit,
      declareVariablePosition: synced.declareVariablePosition,
    });
    renderAll();
    setTransientStatus(
      uiT("ui.vbide.codestyle.statusResetPreset", {
        preset: codeStylePresetDisplayName(next),
      }),
    );
  });

  const setMasterEnabled = (enabled: boolean): void => {
    const next = cloneCodeStyleConfig(config);
    next.enabled = enabled;
    commitCodeStyle(next);
    setTransientStatus(
      enabled
        ? uiT("ui.vbide.codestyle.statusRulesEnabled")
        : uiT("ui.vbide.codestyle.statusRulesDisabled"),
    );
  };

  masterToggleInput.addEventListener("change", () => setMasterEnabled(masterToggleInput.checked));
  pausedEnableBtn.addEventListener("click", () => setMasterEnabled(true));

  disableAllRulesBtn.addEventListener("click", () => {
    const next = disableAllRulesInConfig(config);
    commitCodeStyle(next);
  });

  savePresetBtn.addEventListener("click", () => {
    const activeCustom = activeCustomPresetOf(config);
    if (!activeCustom) return;
    const updated = updateActiveCustomPreset(config);
    if (updated) {
      commitCodeStyle(updated);
      setTransientStatus(
        uiT("ui.vbide.codestyle.statusSavedCustom", { name: activeCustom.preset.name }),
      );
    }
  });

  saveAsPresetBtn.addEventListener("click", () => openNamePrompt("saveAs"));
  renamePresetBtn.addEventListener("click", () => openNamePrompt("rename"));

  deletePresetBtn.addEventListener("click", () => {
    const activeCustom = activeCustomPresetOf(config);
    if (!activeCustom) return;
    closeNamePrompt();
    const removedName = activeCustom.preset.name;
    const next = deleteCustomPreset(config, activeCustom.slug);
    commitCodeStyle(next, true);
    setTransientStatus(uiT("ui.vbide.codestyle.statusDeletedCustom", { name: removedName }));
  });

  presetNameConfirmBtn.addEventListener("click", () => commitNamePrompt());
  presetNameCancelBtn.addEventListener("click", () => closeNamePrompt());
  presetNameInput.addEventListener("keydown", (event) => {
    if (event.key === "Enter") {
      event.preventDefault();
      event.stopPropagation();
      commitNamePrompt();
    } else if (event.key === "Escape") {
      event.preventDefault();
      event.stopPropagation();
      closeNamePrompt();
    }
  });

  tabRulesBtn.addEventListener("click", () => {
    dismissInfoTooltip?.();
    activeTab = "rules";
    renderHeaderAndPresets();
    renderRulesList();
  });

  tabGlobalBtn.addEventListener("click", () => {
    dismissInfoTooltip?.();
    activeTab = "global";
    renderHeaderAndPresets();
    renderGlobalPanel();
  });

  tabIoBtn.addEventListener("click", () => {
    dismissInfoTooltip?.();
    activeTab = "io";
    renderHeaderAndPresets();
    renderIoPanel();
  });

  rulesList.addEventListener("scroll", () => dismissInfoTooltip?.(), { passive: true });
  globalScroll.addEventListener("scroll", () => dismissInfoTooltip?.(), { passive: true });
  resizeTooltipHandler = () => dismissInfoTooltip?.();
  window.addEventListener("resize", resizeTooltipHandler);

  catSelect.addEventListener("change", () => {
    activeCategory = catSelect.value as CategoryFilter;
    renderRulesList();
  });

  searchInput.addEventListener("input", () => {
    searchQuery = searchInput.value;
    highlightedSlideId = null;
    renderRulesList();
  });

  searchInput.addEventListener("keydown", (event) => {
    if (event.key === "Escape" && searchInput.value.length > 0) {
      event.preventDefault();
      event.stopPropagation();
      searchInput.value = "";
      searchQuery = "";
      renderRulesList();
    }
  });

  const stepSlide = (delta: number): void => {
    const count = totalSlides();
    if (count === 0) return;
    slideIndex = (slideIndex + delta + count) % count;
    highlightedSlideId = slideIdAt(slideIndex);
    showWhitespaceOverride = null;
    updateHighlightedCard();
    renderSlideshowControls();
    renderPreview();
  };

  prevSlideBtn.addEventListener("click", () => stepSlide(-1));
  nextSlideBtn.addEventListener("click", () => stepSlide(1));

  slideSelect.addEventListener("change", () => {
    const parsed = Number(slideSelect.value);
    if (Number.isFinite(parsed) && parsed >= 0 && parsed < totalSlides()) {
      slideIndex = parsed;
      highlightedSlideId = slideIdAt(slideIndex);
      showWhitespaceOverride = null;
      updateHighlightedCard();
      renderSlideshowControls();
      renderPreview();
    }
  });

  wsToggleBtn.addEventListener("click", () => {
    showWhitespaceOverride = !effectiveShowWhitespace();
    renderSlideshowControls();
    renderPreview();
  });

  doneBtn.addEventListener("click", () => modal.dismiss());

  keyHandler = (event: KeyboardEvent) => {
    if (!alive || !event.altKey || event.ctrlKey || event.metaKey) return;
    const tag = (event.target as HTMLElement | null)?.tagName;
    if (tag === "INPUT" || tag === "TEXTAREA" || tag === "SELECT") return;
    if (event.key === "ArrowLeft") {
      event.preventDefault();
      stepSlide(-1);
    } else if (event.key === "ArrowRight") {
      event.preventDefault();
      stepSlide(1);
    }
  };
  document.addEventListener("keydown", keyHandler);

  stopSettings = onSettingsApplied((next) => {
    if (!alive) return;
    const incomingJson = JSON.stringify(next.codeStyle);
    const ackIdx = inFlightCommits.findIndex((entry) => entry.json === incomingJson);
    if (ackIdx >= 0) {
      for (const done of inFlightCommits.splice(0, ackIdx + 1)) {
        window.clearTimeout(done.timer);
      }
      lastHostJson = incomingJson;
      if (inFlightCommits.length > 0) {
        // Newer local edits are still in flight; ignore this superseded echo.
        return;
      }
      if (activeTab === "rules") {
        renderHeaderAndPresets();
        if (currentGlobalSlide()?.section === "typing") {
          renderPreview();
        }
      } else {
        renderAll();
      }
      return;
    }
    if (inFlightCommits.length > 0 && incomingJson === lastHostJson) {
      // Non-codeStyle host echo arrived while our local codeStyle commit is still in flight.
      if (activeTab === "global") {
        renderGlobalPanel();
      }
      renderHeaderAndPresets();
      return;
    }
    clearInFlightCommits();
    lastHostJson = incomingJson;
    if (incomingJson === lastCommittedJson && activeTab === "rules") {
      renderHeaderAndPresets();
      return;
    }
    config = cloneCodeStyleConfig(next.codeStyle);
    lastCommittedJson = incomingJson;
    renderAll();
  });

  stopLang = onDidChangeUiLanguage(() => {
    if (!alive) return;
    if (statusTimer !== null) {
      window.clearTimeout(statusTimer);
      statusTimer = null;
    }
    statusOverride = null;
    renderAll();
  });

  renderAll();
  applySplitWidth(splitWidth);
  if (initialFocusRule) {
    const target = rulesList.querySelector<HTMLElement>(`[data-rule-code="${initialFocusRule}"]`);
    target?.scrollIntoView({ block: "nearest" });
    const targetCb = target?.querySelector<HTMLInputElement>(".cs-rule-checkbox");
    if (targetCb && !targetCb.disabled) {
      targetCb.focus();
    } else {
      searchInput.focus();
    }
  } else {
    searchInput.focus();
  }

  if (!isFullNamesTableLoaded()) {
    void ensureCodeStyleNamesLoaded().then((loaded) => {
      if (alive && loaded) renderPreview();
    });
  }
}
