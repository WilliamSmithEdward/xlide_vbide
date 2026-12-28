/*
 * Interactive Code Style modal (#570):
 * - All 7 pyPrettyVBA presets (XLIDE, Default, VBE, Strict, Author, Minimal, None)
 * - All 24 pyPrettyVBA rules with inline options and selective on-Enter auto-styling toggles
 * - Global formatting options, auto-styling triggers (Save, Enter, Quick Fix), migrated
 *   typing & Smart Enter code-style preferences, and pyprettyvba.toml export
 * - Live VBA slideshow preview (10 curated slides + Active Module + editable sandbox) with
 *   Side-by-Side, Unified Diff, Formatted modes, visible whitespace, and non-fixable findings
 */

import {
  CODE_STYLE_PRESETS,
  CODE_STYLE_SLIDES,
  CUSTOM_PRESET_PREFIX,
  HOSTS,
  LINE_COMMIT_SAFE_RULES,
  RULES,
  activeCustomPresetOf,
  applyPresetToConfig,
  basePresetOf,
  cloneCodeStyleConfig,
  deleteCustomPreset,
  disableAllRulesInConfig,
  ensureCodeStyleNamesLoaded,
  formatVbaCodeStyle,
  isCustomizedFromPreset,
  isFullNamesTableLoaded,
  presetRulesFor,
  renameCustomPreset,
  resolveCodeStyleSettings,
  resolveConfiguredRules,
  saveAsCustomPreset,
  toPyPrettyVbaToml,
  updateActiveCustomPreset,
  type CodeStyleConfig,
  type CodeStylePreset,
  type HostLibrary,
  type LineEndingStyle,
  type OptionSpec,
  type OptionValue,
  type RuleCategory,
  type RuleDescriptor,
} from "./codestyle/index.js";
import "./i18nCatalog.js";
import { onDidChangeUiLanguage, uiT, uiTPlural } from "./i18n.js";
import { createModalCloseButton, focusExistingModal, openModal } from "./modal.js";
import { currentSettings, onSettingsApplied, type EditorSettings } from "./settings.js";
import { sf, sfSlot } from "./sf.js";

export interface CodeStyleDialogOptions {
  /** Posts atomic setting updates to the host (persisted immediately). */
  changeSettings: (patch: Partial<EditorSettings>) => void;
  /** Returns the currently active VBA module's name and source, or null when none is open. */
  activeModuleSource?: () => { name: string; source: string } | null;
  /** Formats the active VBA module using the current Code Style settings. Returns true if formatted. */
  formatActiveModule?: () => boolean;
  /** Runs after the dialog closes. */
  closed?: () => void;
}

type ConfigTab = "rules" | "global";
type CategoryFilter = "all" | RuleCategory;
type PreviewMode = "sideBySide" | "unified" | "formatted";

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
  author: "ui.vbide.codestyle.preset.author.name",
  minimal: "ui.vbide.codestyle.preset.minimal.name",
};

const PRESET_DESC_KEY: Readonly<Record<CodeStylePreset, string>> = {
  default: "ui.vbide.codestyle.preset.default.desc",
  author: "ui.vbide.codestyle.preset.author.desc",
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
  "rem-comments": "ui.vbide.codestyle.rule.remComments.title",
  "comment-space": "ui.vbide.codestyle.rule.commentSpace.title",
  "let-keyword": "ui.vbide.codestyle.rule.letKeyword.title",
  "keyword-case": "ui.vbide.codestyle.rule.keywordCase.title",
  "identifier-case": "ui.vbide.codestyle.rule.identifierCase.title",
  "numeric-literals": "ui.vbide.codestyle.rule.numericLiterals.title",
  "date-literals": "ui.vbide.codestyle.rule.dateLiterals.title",
  "statement-form": "ui.vbide.codestyle.rule.statementForm.title",
  "call-keyword": "ui.vbide.codestyle.rule.callKeyword.title",
  "split-statements": "ui.vbide.codestyle.rule.splitStatements.title",
  "one-declaration-per-line": "ui.vbide.codestyle.rule.oneDeclarationPerLine.title",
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
  "rem-comments": "ui.vbide.codestyle.rule.remComments.desc",
  "comment-space": "ui.vbide.codestyle.rule.commentSpace.desc",
  "let-keyword": "ui.vbide.codestyle.rule.letKeyword.desc",
  "keyword-case": "ui.vbide.codestyle.rule.keywordCase.desc",
  "identifier-case": "ui.vbide.codestyle.rule.identifierCase.desc",
  "numeric-literals": "ui.vbide.codestyle.rule.numericLiterals.desc",
  "date-literals": "ui.vbide.codestyle.rule.dateLiterals.desc",
  "statement-form": "ui.vbide.codestyle.rule.statementForm.desc",
  "call-keyword": "ui.vbide.codestyle.rule.callKeyword.desc",
  "split-statements": "ui.vbide.codestyle.rule.splitStatements.desc",
  "one-declaration-per-line": "ui.vbide.codestyle.rule.oneDeclarationPerLine.desc",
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
  scope: "ui.vbide.codestyle.opt.scope",
  undeclared: "ui.vbide.codestyle.opt.undeclared",
  library: "ui.vbide.codestyle.opt.library",
  members: "ui.vbide.codestyle.opt.members",
  position: "ui.vbide.codestyle.opt.position",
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
};

interface DiffOp {
  kind: "same" | "del" | "add";
  text: string;
  oldLine: number | null;
  newLine: number | null;
}

interface SideBySideRow {
  leftNum: number | null;
  leftText: string | null;
  leftKind: "same" | "removed" | "empty";
  rightNum: number | null;
  rightText: string | null;
  rightKind: "same" | "added" | "empty";
}

function splitLines(text: string): string[] {
  if (text.length === 0) return [];
  return text.split(/\r\n|\r|\n/);
}

/** Computes a line-level diff between `before` and `after` using LCS with a safe size guard. */
function computeLineDiff(before: string, after: string): DiffOp[] {
  const a = splitLines(before);
  const b = splitLines(after);
  const m = a.length;
  const n = b.length;

  // Trim common prefix and suffix before running DP so large Active Modules stay instant.
  let prefix = 0;
  while (prefix < m && prefix < n && a[prefix] === b[prefix]) {
    prefix++;
  }
  let suffix = 0;
  while (suffix < m - prefix && suffix < n - prefix && a[m - 1 - suffix] === b[n - 1 - suffix]) {
    suffix++;
  }

  const out: DiffOp[] = [];
  for (let i = 0; i < prefix; i++) {
    out.push({ kind: "same", text: a[i]!, oldLine: i + 1, newLine: i + 1 });
  }

  const midM = m - prefix - suffix;
  const midN = n - prefix - suffix;

  if (midM === 0 && midN === 0) {
    return out;
  }

  if (midM * midN > 250_000) {
    const shared = Math.max(midM, midN);
    for (let k = 0; k < shared; k++) {
      const hasA = k < midM;
      const hasB = k < midN;
      if (hasA && hasB && a[prefix + k] === b[prefix + k]) {
        out.push({
          kind: "same",
          text: a[prefix + k]!,
          oldLine: prefix + k + 1,
          newLine: prefix + k + 1,
        });
      } else {
        if (hasA) {
          out.push({ kind: "del", text: a[prefix + k]!, oldLine: prefix + k + 1, newLine: null });
        }
        if (hasB) {
          out.push({ kind: "add", text: b[prefix + k]!, oldLine: null, newLine: prefix + k + 1 });
        }
      }
    }
  } else {
    const stride = midN + 1;
    const dp = new Int32Array((midM + 1) * stride);
    for (let i = midM - 1; i >= 0; i--) {
      const ai = a[prefix + i]!;
      const row = i * stride;
      const nextRow = (i + 1) * stride;
      for (let j = midN - 1; j >= 0; j--) {
        if (ai === b[prefix + j]) {
          dp[row + j] = dp[nextRow + j + 1]! + 1;
        } else {
          const down = dp[nextRow + j]!;
          const right = dp[row + j + 1]!;
          dp[row + j] = down >= right ? down : right;
        }
      }
    }

    let i = 0;
    let j = 0;
    while (i < midM && j < midN) {
      if (a[prefix + i] === b[prefix + j]) {
        out.push({
          kind: "same",
          text: a[prefix + i]!,
          oldLine: prefix + i + 1,
          newLine: prefix + j + 1,
        });
        i++;
        j++;
      } else if (dp[(i + 1) * stride + j]! >= dp[i * stride + j + 1]!) {
        out.push({ kind: "del", text: a[prefix + i]!, oldLine: prefix + i + 1, newLine: null });
        i++;
      } else {
        out.push({ kind: "add", text: b[prefix + j]!, oldLine: null, newLine: prefix + j + 1 });
        j++;
      }
    }
    while (i < midM) {
      out.push({ kind: "del", text: a[prefix + i]!, oldLine: prefix + i + 1, newLine: null });
      i++;
    }
    while (j < midN) {
      out.push({ kind: "add", text: b[prefix + j]!, oldLine: null, newLine: prefix + j + 1 });
      j++;
    }
  }

  for (let k = 0; k < suffix; k++) {
    const oldIdx = m - suffix + k;
    const newIdx = n - suffix + k;
    out.push({ kind: "same", text: a[oldIdx]!, oldLine: oldIdx + 1, newLine: newIdx + 1 });
  }

  return out;
}

function pairSideBySide(ops: readonly DiffOp[]): SideBySideRow[] {
  const rows: SideBySideRow[] = [];
  let idx = 0;
  while (idx < ops.length) {
    const op = ops[idx]!;
    if (op.kind === "same") {
      rows.push({
        leftNum: op.oldLine,
        leftText: op.text,
        leftKind: "same",
        rightNum: op.newLine,
        rightText: op.text,
        rightKind: "same",
      });
      idx++;
      continue;
    }
    const dels: DiffOp[] = [];
    const adds: DiffOp[] = [];
    while (idx < ops.length && ops[idx]!.kind !== "same") {
      if (ops[idx]!.kind === "del") dels.push(ops[idx]!);
      else adds.push(ops[idx]!);
      idx++;
    }
    const pairs = Math.max(dels.length, adds.length);
    for (let k = 0; k < pairs; k++) {
      const d = dels[k];
      const a = adds[k];
      rows.push({
        leftNum: d?.oldLine ?? null,
        leftText: d?.text ?? null,
        leftKind: d ? "removed" : "empty",
        rightNum: a?.newLine ?? null,
        rightText: a?.text ?? null,
        rightKind: a ? "added" : "empty",
      });
    }
  }
  return rows;
}

function appendVisibleLineText(
  container: HTMLElement,
  text: string,
  showWhitespace: boolean,
  eolMarker?: string,
): void {
  if (!showWhitespace) {
    container.textContent = text.length > 0 ? text : " ";
    return;
  }
  const len = text.length;
  let i = 0;
  while (i < len) {
    const ch = text[i]!;
    if (ch === " " || ch === "\t" || ch === "\u3000") {
      // Batch consecutive whitespace characters into one glyph span (cuts DOM nodes by >10x).
      let glyphs = "";
      while (i < len) {
        const w = text[i]!;
        if (w === " ") glyphs += "\u00B7";
        else if (w === "\t") glyphs += "\u2192   ";
        else if (w === "\u3000") glyphs += "\u25A1";
        else break;
        i++;
      }
      const ws = document.createElement("span");
      ws.className = "cs-ws-glyph";
      ws.textContent = glyphs;
      container.appendChild(ws);
    } else {
      const start = i;
      i++;
      while (i < len && text[i] !== " " && text[i] !== "\t" && text[i] !== "\u3000") {
        i++;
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
  author: Object.values(presetRulesFor("author")).filter((v) => v !== null).length,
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
  const key = CHOICE_LABEL_KEY[choice];
  return key ? uiT(key) : choice;
}

/** Opens the interactive Code Style modal (singleton). */
export function openCodeStyleDialog(options: CodeStyleDialogOptions): void {
  if (focusExistingModal("codestyle-backdrop", "#codestyle-search")) {
    return;
  }

  let alive = true;
  let config: CodeStyleConfig = cloneCodeStyleConfig(currentSettings().codeStyle);
  let activeTab: ConfigTab = "rules";
  let activeCategory: CategoryFilter = "all";
  let searchQuery = "";
  let highlightedRuleCode: string | null = null;
  let slideIndex = 0; // 0..CODE_STYLE_SLIDES.length-1, or CODE_STYLE_SLIDES.length for Active Module
  let previewMode: PreviewMode = "sideBySide";
  let showWhitespace = false;
  let editingSandbox = false;
  let customSlideSource: string | null = null;
  let namePromptMode: "saveAs" | "rename" | null = null;
  let statusOverride: string | null = null;
  let statusTimer: number | null = null;
  let sandboxDebounceTimer: number | null = null;
  let lastCommittedJson = JSON.stringify(config);
  let cachedActiveModule: { name: string; source: string } | null | undefined = undefined;

  let stopSettings: (() => void) | null = null;
  let stopLang: (() => void) | null = null;
  let keyHandler: ((e: KeyboardEvent) => void) | null = null;

  const modal = openModal({
    backdropId: "codestyle-backdrop",
    cardId: "codestyle-card",
    label: uiT("ui.vbide.codestyle.title"),
    closed: () => {
      alive = false;
      stopSettings?.();
      stopLang?.();
      if (keyHandler) document.removeEventListener("keydown", keyHandler);
      if (statusTimer !== null) window.clearTimeout(statusTimer);
      if (sandboxDebounceTimer !== null) window.clearTimeout(sandboxDebounceTimer);
      options.closed?.();
    },
  });

  modal.card.dataset.sf = sf("xl-codestyle-card");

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
    config = cloneCodeStyleConfig(next);
    lastCommittedJson = JSON.stringify(config);
    const patch: Partial<EditorSettings> = { codeStyle: config };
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

  const totalSlides = (): number =>
    CODE_STYLE_SLIDES.length + (getActiveModule() !== null ? 1 : 0);

  const isActiveModuleSlide = (): boolean =>
    slideIndex === CODE_STYLE_SLIDES.length && getActiveModule() !== null;

  const currentSlideSource = (): string => {
    if (customSlideSource !== null) return customSlideSource;
    if (isActiveModuleSlide()) {
      return getActiveModule()?.source ?? "";
    }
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

  const formatActiveBtn = document.createElement("button");
  formatActiveBtn.type = "button";
  formatActiveBtn.id = "codestyle-format-active";
  formatActiveBtn.dataset.sf = sf("xl-btn", "compact", "primary");

  const resetPresetBtn = document.createElement("button");
  resetPresetBtn.type = "button";
  resetPresetBtn.id = "codestyle-reset-preset";
  resetPresetBtn.dataset.sf = sf("xl-btn", "compact");

  const closeBtn = createModalCloseButton({
    id: "codestyle-close",
    onClose: () => modal.dismiss(),
  });

  headActions.append(formatActiveBtn, resetPresetBtn, closeBtn);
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

  subtabsBar.append(tabRulesBtn, tabGlobalBtn);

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

  const disableAllRulesBtn = document.createElement("button");
  disableAllRulesBtn.type = "button";
  disableAllRulesBtn.id = "codestyle-disable-all";
  disableAllRulesBtn.dataset.sf = sf("xl-btn", "compact");

  searchRow.append(searchInput, disableAllRulesBtn);

  const catPills = document.createElement("div");
  catPills.className = "cs-cat-pills";

  rulesToolbar.append(searchRow, catPills);

  const rulesList = document.createElement("div");
  rulesList.id = "codestyle-rules-list";
  rulesList.className = "cs-rules-list";

  rulesPanel.append(rulesToolbar, rulesList);

  // Global & Auto-Style panel
  const globalPanel = document.createElement("div");
  globalPanel.id = "codestyle-global-panel";
  globalPanel.className = "cs-panel";
  globalPanel.setAttribute("role", "tabpanel");
  globalPanel.hidden = true;

  const globalScroll = document.createElement("div");
  globalScroll.className = "cs-global-scroll";
  globalPanel.appendChild(globalScroll);

  configPane.append(pausedBanner, subtabsBar, rulesPanel, globalPanel);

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
  slideSelect.dataset.sf = sf("xl-select", "inline");

  const nextSlideBtn = document.createElement("button");
  nextSlideBtn.type = "button";
  nextSlideBtn.id = "codestyle-slide-next";
  nextSlideBtn.dataset.sf = sf("xl-icon-btn", "md");
  nextSlideBtn.innerHTML = '<span class="codicon codicon-chevron-right" aria-hidden="true"></span>';

  const slideDots = document.createElement("div");
  slideDots.className = "cs-slide-dots";

  slideBar.append(prevSlideBtn, slideSelect, nextSlideBtn, slideDots);

  const slideMeta = document.createElement("div");
  slideMeta.className = "cs-slide-meta";

  const slideDesc = document.createElement("p");
  slideDesc.className = "cs-slide-desc";

  const focusRulesRow = document.createElement("div");
  focusRulesRow.className = "cs-focus-rules";

  slideMeta.append(slideDesc, focusRulesRow);

  const previewBar = document.createElement("div");
  previewBar.className = "cs-preview-bar";

  const viewModes = document.createElement("div");
  viewModes.className = "cs-view-modes";

  const modeSbsBtn = document.createElement("button");
  modeSbsBtn.type = "button";
  modeSbsBtn.id = "codestyle-mode-sbs";
  modeSbsBtn.className = "cs-mode-btn";

  const modeUnifiedBtn = document.createElement("button");
  modeUnifiedBtn.type = "button";
  modeUnifiedBtn.id = "codestyle-mode-unified";
  modeUnifiedBtn.className = "cs-mode-btn";

  const modeFormattedBtn = document.createElement("button");
  modeFormattedBtn.type = "button";
  modeFormattedBtn.id = "codestyle-mode-formatted";
  modeFormattedBtn.className = "cs-mode-btn";

  viewModes.append(modeSbsBtn, modeUnifiedBtn, modeFormattedBtn);

  const previewTools = document.createElement("div");
  previewTools.className = "cs-preview-tools";

  const wsToggleBtn = document.createElement("button");
  wsToggleBtn.type = "button";
  wsToggleBtn.id = "codestyle-toggle-ws";
  wsToggleBtn.className = "cs-mode-btn";

  const sandboxToggleBtn = document.createElement("button");
  sandboxToggleBtn.type = "button";
  sandboxToggleBtn.id = "codestyle-toggle-sandbox";
  sandboxToggleBtn.className = "cs-mode-btn";

  const diffStatBadge = document.createElement("span");
  diffStatBadge.id = "codestyle-diff-stat";
  diffStatBadge.dataset.sf = sf("xl-badge", "muted");

  previewTools.append(wsToggleBtn, sandboxToggleBtn, diffStatBadge);
  previewBar.append(viewModes, previewTools);

  const safetyBanner = document.createElement("div");
  safetyBanner.id = "codestyle-safety-banner";
  safetyBanner.className = "cs-safety-banner";
  safetyBanner.hidden = true;

  const sandboxWrap = document.createElement("div");
  sandboxWrap.className = "cs-sandbox-wrap";
  sandboxWrap.hidden = true;

  const sandboxHead = document.createElement("div");
  sandboxHead.className = "cs-sandbox-head";

  const sandboxLabel = document.createElement("span");
  sandboxLabel.className = "cs-global-label";

  const sandboxResetBtn = document.createElement("button");
  sandboxResetBtn.type = "button";
  sandboxResetBtn.id = "codestyle-sandbox-reset";
  sandboxResetBtn.dataset.sf = sf("xl-btn", "compact");

  sandboxHead.append(sandboxLabel, sandboxResetBtn);

  const sandboxInput = document.createElement("textarea");
  sandboxInput.id = "codestyle-sandbox-input";
  sandboxInput.className = "cs-sandbox-input";
  sandboxInput.dir = "ltr";
  sandboxInput.spellcheck = false;

  sandboxWrap.append(sandboxHead, sandboxInput);

  const diffSurface = document.createElement("div");
  diffSurface.id = "codestyle-preview-output";
  diffSurface.className = "cs-diff-surface";
  diffSurface.dir = "ltr";

  const findingsWrap = document.createElement("div");
  findingsWrap.id = "codestyle-findings";
  findingsWrap.className = "cs-findings";
  findingsWrap.hidden = true;

  previewPane.append(
    slideBar,
    slideMeta,
    previewBar,
    safetyBanner,
    sandboxWrap,
    diffSurface,
    findingsWrap,
  );

  bodySlot.append(configPane, previewPane);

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

  // --- Mutation helpers ---

  const setRuleEnabled = (code: string, enabled: boolean): void => {
    const next = cloneCodeStyleConfig(config);
    const existing = next.rules[code];
    next.rules[code] = existing?.options
      ? { enabled, options: existing.options }
      : { enabled };
    commitCodeStyle(next);
  };

  const setRuleOption = (code: string, optName: string, value: OptionValue): void => {
    const next = cloneCodeStyleConfig(config);
    const configured = resolveConfiguredRules(next);
    const curOpts = { ...(configured[code] ?? {}), ...(next.rules[code]?.options ?? {}) };
    curOpts[optName] = Array.isArray(value) ? [...value] : value;
    next.rules[code] = { enabled: true, options: curOpts };
    commitCodeStyle(next);
  };

  const toggleLineCommitRule = (code: string): void => {
    const next = cloneCodeStyleConfig(config);
    const cur = new Set(next.autoStyle.lineCommitRules);
    if (cur.has(code)) {
      cur.delete(code);
    } else {
      cur.add(code);
      // Ensure the rule itself is enabled so selecting it for Enter auto-style takes effect immediately.
      const configured = resolveConfiguredRules(next);
      if (!configured[code]) {
        const existing = next.rules[code];
        next.rules[code] = existing?.options
          ? { enabled: true, options: existing.options }
          : { enabled: true };
      }
      next.autoStyle.onLineCommit = true;
    }
    next.autoStyle.lineCommitRules = [...cur].sort();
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

  const commitNamePrompt = (): void => {
    const raw = presetNameInput.value.trim();
    if (raw.length === 0) {
      presetNameInput.focus();
      return;
    }
    if (namePromptMode === "saveAs") {
      const saved = saveAsCustomPreset(config, raw);
      if (saved) {
        closeNamePrompt();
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

  const renderHeaderAndPresets = (): void => {
    const masterEnabled = config.enabled !== false;
    const configuredRules = resolveConfiguredRules(config);
    const configuredCount = Object.keys(configuredRules).length;
    const activeCount = masterEnabled ? configuredCount : 0;
    const customized = isCustomizedFromPreset(config);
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

    const activeMod = getActiveModule();
    formatActiveBtn.textContent = activeMod
      ? uiT("ui.vbide.codestyle.formatActiveModule", { module: activeMod.name })
      : uiT("ui.vbide.codestyle.formatActiveModuleNone");
    formatActiveBtn.disabled = !masterEnabled || activeMod === null || !options.formatActiveModule;

    resetPresetBtn.textContent = uiT("ui.vbide.codestyle.resetToPreset");
    resetPresetBtn.disabled = !customized;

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

    rulesPanel.hidden = activeTab !== "rules";
    globalPanel.hidden = activeTab !== "global";

    searchInput.placeholder = uiT("ui.vbide.codestyle.searchPlaceholder");
    searchInput.setAttribute("aria-label", uiT("ui.vbide.codestyle.searchPlaceholder"));

    disableAllRulesBtn.textContent = uiT("ui.vbide.codestyle.disableAllRules");
    disableAllRulesBtn.title = uiT("ui.vbide.codestyle.disableAllRulesHint");
    disableAllRulesBtn.disabled = !masterEnabled || configuredCount === 0;

    catPills.replaceChildren();
    for (const cat of CATEGORIES) {
      const pill = document.createElement("button");
      pill.type = "button";
      pill.className = cat === activeCategory ? "cs-cat-pill active" : "cs-cat-pill";
      pill.dataset.category = cat;
      pill.textContent = uiT(CATEGORY_LABEL_KEY[cat]);
      pill.addEventListener("click", () => {
        activeCategory = cat;
        renderHeaderAndPresets();
        renderRulesList();
      });
      catPills.appendChild(pill);
    }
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
      select.dataset.sf = sf("xl-select", "inline");
      for (const ch of spec.choices) {
        const opt = document.createElement("option");
        opt.value = ch;
        opt.textContent = choiceLabel(ch);
        select.appendChild(opt);
      }
      select.value = String(value);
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
          setRuleOption(rule.code, spec.name, [...updated]);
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
    textInput.addEventListener("change", commitList);
    row.append(label, textInput);
    return row;
  };

  const renderRulesList = (): void => {
    const masterEnabled = config.enabled !== false;
    const configuredRules = resolveConfiguredRules(config);
    const query = searchQuery.trim().toLowerCase();
    const commitSet = new Set(config.autoStyle.lineCommitRules);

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
      const isHighlighted = highlightedRuleCode === rule.code;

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

      const toggleLabel = document.createElement("label");
      toggleLabel.className = "cs-rule-toggle-label";

      const cb = document.createElement("input");
      cb.type = "checkbox";
      cb.id = `codestyle-rule-toggle-${rule.code}`;
      cb.className = "cs-rule-checkbox";
      cb.checked = enabled;
      cb.disabled = !masterEnabled;
      cb.addEventListener("change", () => setRuleEnabled(rule.code, cb.checked));

      const titleSpan = document.createElement("span");
      titleSpan.className = "cs-rule-title";
      titleSpan.textContent = title;

      const codeSpan = document.createElement("span");
      codeSpan.className = "cs-rule-code";
      codeSpan.dir = "ltr";
      codeSpan.textContent = rule.code;

      toggleLabel.append(cb, titleSpan, codeSpan);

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

      if (rule.lineCommitSafe) {
        const autoBtn = document.createElement("button");
        autoBtn.type = "button";
        autoBtn.id = `codestyle-rule-auto-${rule.code}`;
        autoBtn.className = "cs-auto-pill";
        const autoActive =
          masterEnabled && config.autoStyle.onLineCommit && enabled && commitSet.has(rule.code);
        autoBtn.setAttribute("aria-pressed", autoActive ? "true" : "false");
        autoBtn.disabled = !masterEnabled || !config.autoStyle.onLineCommit;
        autoBtn.textContent = uiT("ui.vbide.codestyle.autoOnEnterPill");
        autoBtn.title = uiT("ui.vbide.codestyle.autoOnEnterHint");
        autoBtn.addEventListener("click", () => toggleLineCommitRule(rule.code));
        tags.appendChild(autoBtn);
      }

      top.append(toggleLabel, tags);
      card.appendChild(top);

      const descEl = document.createElement("p");
      descEl.className = "cs-rule-desc";
      descEl.textContent = desc;
      card.appendChild(descEl);

      if (enabled && rule.options.length > 0 && activeOpts) {
        const optBox = document.createElement("div");
        optBox.className = "cs-rule-options";
        for (const spec of rule.options) {
          const val = activeOpts[spec.name] ?? spec.default;
          optBox.appendChild(buildOptionControl(rule, spec, val));
        }
        if (!masterEnabled) {
          for (const input of optBox.querySelectorAll<HTMLInputElement | HTMLSelectElement>(
            "input, select",
          )) {
            input.disabled = true;
          }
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

  const makeGlobalToggleRow = (
    id: string,
    labelText: string,
    descText: string,
    checked: boolean,
    onChange: (val: boolean) => void,
  ): HTMLElement => {
    const row = document.createElement("div");
    row.className = "cs-global-row";

    const text = document.createElement("div");
    text.className = "cs-global-text";

    const lbl = document.createElement("label");
    lbl.className = "cs-global-label";
    lbl.htmlFor = id;
    lbl.textContent = labelText;

    const desc = document.createElement("span");
    desc.className = "cs-global-desc";
    desc.textContent = descText;

    text.append(lbl, desc);

    const cb = document.createElement("input");
    cb.type = "checkbox";
    cb.id = id;
    cb.className = "cs-rule-checkbox";
    cb.checked = checked;
    cb.addEventListener("change", () => onChange(cb.checked));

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
  ): HTMLElement => {
    const row = document.createElement("div");
    row.className = "cs-global-row";

    const text = document.createElement("div");
    text.className = "cs-global-text";

    const lbl = document.createElement("label");
    lbl.className = "cs-global-label";
    lbl.htmlFor = id;
    lbl.textContent = labelText;

    const desc = document.createElement("span");
    desc.className = "cs-global-desc";
    desc.textContent = descText;

    text.append(lbl, desc);

    const select = document.createElement("select");
    select.id = id;
    select.className = "cs-opt-select";
    select.dataset.sf = sf("xl-select", "inline");
    for (const ch of choices) {
      const opt = document.createElement("option");
      opt.value = ch.value;
      opt.textContent = ch.label;
      select.appendChild(opt);
    }
    select.value = value;
    select.addEventListener("change", () => onChange(select.value));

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
  ): HTMLElement => {
    const row = document.createElement("div");
    row.className = "cs-global-row";

    const text = document.createElement("div");
    text.className = "cs-global-text";

    const lbl = document.createElement("label");
    lbl.className = "cs-global-label";
    lbl.htmlFor = id;
    lbl.textContent = labelText;

    const desc = document.createElement("span");
    desc.className = "cs-global-desc";
    desc.textContent = descText;

    text.append(lbl, desc);

    const input = document.createElement("input");
    input.type = "number";
    input.id = id;
    input.dataset.sf = sf("xl-field", "compact", "num");
    input.min = String(min);
    input.max = String(max);
    input.value = String(value);
    input.addEventListener("change", () => {
      const parsed = Math.round(Number(input.value));
      if (!Number.isFinite(parsed)) {
        input.value = String(value);
        return;
      }
      const clamped = Math.min(max, Math.max(min, parsed));
      input.value = String(clamped);
      if (clamped !== value) onChange(clamped);
    });

    row.append(text, input);
    return row;
  };

  const renderGlobalPanel = (): void => {
    const settings = currentSettings();
    const masterEnabled = config.enabled !== false;
    const configuredRules = resolveConfiguredRules(config);
    globalScroll.replaceChildren();

    // Section 1: Auto-Styling Triggers
    const autoGroup = document.createElement("div");
    autoGroup.className = "cs-global-group";

    const autoHead = document.createElement("div");
    autoHead.dataset.sf = sf("xl-section-head");
    autoHead.textContent = uiT("ui.vbide.codestyle.section.autoStyle");
    autoGroup.appendChild(autoHead);

    autoGroup.appendChild(
      makeGlobalToggleRow(
        "codestyle-auto-save",
        uiT("ui.vbide.codestyle.auto.formatOnSave"),
        uiT("ui.vbide.codestyle.auto.formatOnSaveDesc"),
        config.autoStyle.formatOnSave,
        (val) => {
          const next = cloneCodeStyleConfig(config);
          next.autoStyle.formatOnSave = val;
          commitCodeStyle(next);
        },
      ),
    );

    autoGroup.appendChild(
      makeGlobalToggleRow(
        "codestyle-auto-enter",
        uiT("ui.vbide.codestyle.auto.onLineCommit"),
        uiT("ui.vbide.codestyle.auto.onLineCommitDesc"),
        config.autoStyle.onLineCommit,
        (val) => {
          const next = cloneCodeStyleConfig(config);
          next.autoStyle.onLineCommit = val;
          commitCodeStyle(next);
        },
      ),
    );

    // Selective line-commit rules chip selector
    const commitHead = document.createElement("div");
    commitHead.className = "cs-commit-header";

    const commitTitle = document.createElement("span");
    commitTitle.className = "cs-global-desc";
    commitTitle.textContent = uiT("ui.vbide.codestyle.auto.lineCommitRulesLabel");

    const commitActions = document.createElement("div");
    commitActions.className = "cs-commit-actions";

    const allCommitBtn = document.createElement("button");
    allCommitBtn.type = "button";
    allCommitBtn.id = "codestyle-commit-all";
    allCommitBtn.dataset.sf = sf("xl-btn", "compact");
    allCommitBtn.textContent = uiT("ui.vbide.settings.paneBadges.showAll");
    allCommitBtn.disabled = !masterEnabled || !config.autoStyle.onLineCommit;
    allCommitBtn.addEventListener("click", () => {
      const next = cloneCodeStyleConfig(config);
      const nextConfigured = resolveConfiguredRules(next);
      next.autoStyle.lineCommitRules = LINE_COMMIT_SAFE_RULES.filter(
        (r) => nextConfigured[r.code] !== undefined,
      )
        .map((r) => r.code)
        .sort();
      commitCodeStyle(next);
    });

    const noneCommitBtn = document.createElement("button");
    noneCommitBtn.type = "button";
    noneCommitBtn.id = "codestyle-commit-none";
    noneCommitBtn.dataset.sf = sf("xl-btn", "compact");
    noneCommitBtn.textContent = uiT("ui.vbide.codestyle.auto.clearAll");
    noneCommitBtn.disabled =
      !masterEnabled || !config.autoStyle.onLineCommit || config.autoStyle.lineCommitRules.length === 0;
    noneCommitBtn.addEventListener("click", () => {
      const next = cloneCodeStyleConfig(config);
      next.autoStyle.lineCommitRules = [];
      commitCodeStyle(next);
    });

    commitActions.append(allCommitBtn, noneCommitBtn);
    commitHead.append(commitTitle, commitActions);
    autoGroup.appendChild(commitHead);

    const commitChips = document.createElement("div");
    commitChips.className = "cs-opt-chips";
    const activeCommitSet = new Set(config.autoStyle.lineCommitRules);
    for (const rule of LINE_COMMIT_SAFE_RULES) {
      const chip = document.createElement("label");
      chip.className = "cs-chip-check";
      const cb = document.createElement("input");
      cb.type = "checkbox";
      cb.checked =
        masterEnabled &&
        config.autoStyle.onLineCommit &&
        configuredRules[rule.code] !== undefined &&
        activeCommitSet.has(rule.code);
      cb.disabled = !masterEnabled || !config.autoStyle.onLineCommit;
      cb.addEventListener("change", () => toggleLineCommitRule(rule.code));
      const span = document.createElement("span");
      span.textContent = rule.code;
      chip.title = ruleTitle(rule.code);
      chip.append(cb, span);
      commitChips.appendChild(chip);
    }
    autoGroup.appendChild(commitChips);

    autoGroup.appendChild(
      makeGlobalToggleRow(
        "codestyle-auto-quickfix",
        uiT("ui.vbide.codestyle.auto.onQuickFix"),
        uiT("ui.vbide.codestyle.auto.onQuickFixDesc"),
        config.autoStyle.onQuickFix,
        (val) => {
          const next = cloneCodeStyleConfig(config);
          next.autoStyle.onQuickFix = val;
          commitCodeStyle(next);
        },
      ),
    );

    globalScroll.appendChild(autoGroup);

    // Section 2: Global Formatting Options (pyPrettyVBA)
    const fmtGroup = document.createElement("div");
    fmtGroup.className = "cs-global-group";

    const fmtHead = document.createElement("div");
    fmtHead.dataset.sf = sf("xl-section-head");
    fmtHead.textContent = uiT("ui.vbide.codestyle.section.formatting");
    fmtGroup.appendChild(fmtHead);

    fmtGroup.appendChild(
      makeGlobalNumberRow(
        "codestyle-indent-width",
        uiT("ui.vbide.settings.indentSize.label"),
        uiT("ui.vbide.settings.indentSize.description"),
        config.indentWidth,
        1,
        16,
        (val) => {
          const next = cloneCodeStyleConfig(config);
          next.indentWidth = val;
          commitCodeStyle(next, true);
        },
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
      ),
    );

    fmtGroup.appendChild(
      makeGlobalSelectRow(
        "codestyle-line-ending",
        uiT("ui.vbide.codestyle.global.lineEnding"),
        uiT("ui.vbide.codestyle.global.lineEndingDesc"),
        config.lineEnding,
        [
          { value: "auto", label: uiT("ui.vbide.codestyle.choice.auto") },
          { value: "crlf", label: "CRLF" },
          { value: "lf", label: "LF" },
        ],
        (val) => {
          const next = cloneCodeStyleConfig(config);
          next.lineEnding = val as LineEndingStyle;
          commitCodeStyle(next);
        },
      ),
    );

    const hostsRow = document.createElement("div");
    hostsRow.className = "cs-global-row";
    const hostsText = document.createElement("div");
    hostsText.className = "cs-global-text";
    const hostsLabel = document.createElement("span");
    hostsLabel.className = "cs-global-label";
    hostsLabel.textContent = uiT("ui.vbide.codestyle.global.hosts");
    const hostsDesc = document.createElement("span");
    hostsDesc.className = "cs-global-desc";
    hostsDesc.textContent = uiT("ui.vbide.codestyle.global.hostsDesc");
    hostsText.append(hostsLabel, hostsDesc);

    const hostChips = document.createElement("div");
    hostChips.className = "cs-opt-chips";
    const activeHosts = new Set(config.hosts);
    for (const host of HOSTS) {
      const chip = document.createElement("label");
      chip.className = "cs-chip-check";
      const cb = document.createElement("input");
      cb.type = "checkbox";
      cb.checked = activeHosts.has(host);
      cb.addEventListener("change", () => {
        const next = cloneCodeStyleConfig(config);
        const set = new Set(next.hosts);
        if (cb.checked) set.add(host);
        else set.delete(host);
        next.hosts = HOSTS.filter((h) => set.has(h));
        commitCodeStyle(next);
      });
      const span = document.createElement("span");
      span.textContent = HOST_LABELS[host];
      chip.append(cb, span);
      hostChips.appendChild(chip);
    }
    hostsRow.append(hostsText, hostChips);
    fmtGroup.appendChild(hostsRow);

    globalScroll.appendChild(fmtGroup);

    // Section 3: Typing & Smart Enter Style (migrated from Settings)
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
      ),
    );

    typingGroup.appendChild(
      makeGlobalToggleRow(
        "codestyle-omit-next-var",
        uiT("ui.vbide.settings.smartEnterOmitNextVariable.label"),
        uiT("ui.vbide.settings.smartEnterOmitNextVariable.description"),
        settings.smartEnterOmitNextVariable,
        (val) => options.changeSettings({ smartEnterOmitNextVariable: val }),
      ),
    );

    typingGroup.appendChild(
      makeGlobalToggleRow(
        "codestyle-auto-onerror-goto0",
        uiT("ui.vbide.settings.smartEnterAutoOnErrorGoto0.label"),
        uiT("ui.vbide.settings.smartEnterAutoOnErrorGoto0.description"),
        settings.smartEnterAutoOnErrorGoto0,
        (val) => options.changeSettings({ smartEnterAutoOnErrorGoto0: val }),
      ),
    );

    typingGroup.appendChild(
      makeGlobalToggleRow(
        "codestyle-continue-comment",
        uiT("ui.vbide.settings.continueComment.label"),
        uiT("ui.vbide.settings.continueComment.description"),
        settings.continueCommentOnNewline,
        (val) => options.changeSettings({ continueCommentOnNewline: val }),
      ),
    );

    typingGroup.appendChild(
      makeGlobalToggleRow(
        "codestyle-mirror-comment",
        uiT("ui.vbide.settings.mirrorComment.label"),
        uiT("ui.vbide.settings.mirrorComment.description"),
        settings.mirrorCommentSpacing,
        (val) => options.changeSettings({ mirrorCommentSpacing: val }),
      ),
    );

    typingGroup.appendChild(
      makeGlobalToggleRow(
        "codestyle-option-explicit",
        uiT("ui.vbide.settings.optionExplicit.label"),
        uiT("ui.vbide.settings.optionExplicit.description"),
        settings.insertOptionExplicit,
        (val) => options.changeSettings({ insertOptionExplicit: val }),
      ),
    );

    typingGroup.appendChild(
      makeGlobalSelectRow(
        "codestyle-declare-var-pos",
        uiT("ui.vbide.settings.declareVariablePosition.label"),
        uiT("ui.vbide.settings.declareVariablePosition.description"),
        settings.declareVariablePosition,
        [
          { value: "top", label: uiT("ui.vbide.settings.declareVariablePosition.top") },
          {
            value: "aboveUsage",
            label: uiT("ui.vbide.settings.declareVariablePosition.aboveUsage"),
          },
        ],
        (val) =>
          options.changeSettings({
            declareVariablePosition: val === "aboveUsage" ? "aboveUsage" : "top",
          }),
      ),
    );

    globalScroll.appendChild(typingGroup);

    // Section 4: Portable pyprettyvba.toml export
    const exportGroup = document.createElement("div");
    exportGroup.className = "cs-global-group";

    const exportRow = document.createElement("div");
    exportRow.className = "cs-global-row";

    const exportText = document.createElement("div");
    exportText.className = "cs-global-text";

    const exportTitle = document.createElement("span");
    exportTitle.className = "cs-global-label";
    exportTitle.textContent = uiT("ui.vbide.codestyle.export.title");

    const exportDesc = document.createElement("span");
    exportDesc.className = "cs-global-desc";
    exportDesc.textContent = uiT("ui.vbide.codestyle.export.desc");
    exportText.append(exportTitle, exportDesc);

    const copyTomlBtn = document.createElement("button");
    copyTomlBtn.type = "button";
    copyTomlBtn.id = "codestyle-copy-toml";
    copyTomlBtn.dataset.sf = sf("xl-btn", "compact");
    copyTomlBtn.textContent = uiT("ui.vbide.codestyle.export.copyToml");
    copyTomlBtn.addEventListener("click", () => {
      const toml = toPyPrettyVbaToml(config);
      void navigator.clipboard
        ?.writeText(toml)
        .then(() => setTransientStatus(uiT("ui.vbide.codestyle.statusCopiedToml")))
        .catch(() => setTransientStatus(uiT("ui.vbide.codestyle.statusCopyFailed")));
    });

    exportRow.append(exportText, copyTomlBtn);
    exportGroup.appendChild(exportRow);
    globalScroll.appendChild(exportGroup);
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

    slideSelect.setAttribute("aria-label", uiT("ui.vbide.codestyle.slideSelectLabel"));
    slideSelect.replaceChildren();
    CODE_STYLE_SLIDES.forEach((slide, idx) => {
      const opt = document.createElement("option");
      opt.value = String(idx);
      opt.textContent = uiT("ui.vbide.codestyle.slideOption", {
        index: idx + 1,
        total: count,
        title: uiT(slide.titleKey),
      });
      slideSelect.appendChild(opt);
    });
    const activeMod = getActiveModule();
    if (activeMod) {
      const opt = document.createElement("option");
      opt.value = String(CODE_STYLE_SLIDES.length);
      opt.textContent = uiT("ui.vbide.codestyle.slideOptionActive", {
        index: CODE_STYLE_SLIDES.length + 1,
        total: count,
        module: activeMod.name,
      });
      slideSelect.appendChild(opt);
    }
    slideSelect.value = String(slideIndex);

    slideDots.replaceChildren();
    for (let i = 0; i < count; i++) {
      const dot = document.createElement("button");
      dot.type = "button";
      dot.className = i === slideIndex ? "cs-slide-dot active" : "cs-slide-dot";
      const label =
        i < CODE_STYLE_SLIDES.length
          ? uiT(CODE_STYLE_SLIDES[i]!.titleKey)
          : uiT("ui.vbide.codestyle.activeModuleTitle", {
              module: activeMod?.name ?? "",
            });
      dot.title = label;
      dot.setAttribute("aria-label", label);
      dot.addEventListener("click", () => {
        slideIndex = i;
        customSlideSource = null;
        renderSlideshowControls();
        renderPreview();
      });
      slideDots.appendChild(dot);
    }

    const resolved = resolveCodeStyleSettings(config);
    focusRulesRow.replaceChildren();
    if (isActiveModuleSlide()) {
      slideDesc.textContent = uiT("ui.vbide.codestyle.slide.activeModule.desc", {
        module: activeMod?.name ?? "",
      });
    } else {
      const slide = CODE_STYLE_SLIDES[slideIndex]!;
      slideDesc.textContent = uiT(slide.descriptionKey);
      for (const code of slide.focusRules) {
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
          highlightedRuleCode = code;
          renderHeaderAndPresets();
          renderRulesList();
          const target = rulesList.querySelector<HTMLElement>(`[data-rule-code="${code}"]`);
          target?.scrollIntoView({ block: "nearest", behavior: "smooth" });
        });
        focusRulesRow.appendChild(chip);
      }
    }

    modeSbsBtn.textContent = uiT("ui.vbide.codestyle.view.sideBySide");
    modeSbsBtn.setAttribute("aria-pressed", previewMode === "sideBySide" ? "true" : "false");

    modeUnifiedBtn.textContent = uiT("ui.vbide.codestyle.view.unified");
    modeUnifiedBtn.setAttribute("aria-pressed", previewMode === "unified" ? "true" : "false");

    modeFormattedBtn.textContent = uiT("ui.vbide.codestyle.view.formatted");
    modeFormattedBtn.setAttribute("aria-pressed", previewMode === "formatted" ? "true" : "false");

    wsToggleBtn.textContent = uiT("ui.vbide.codestyle.view.whitespace");
    wsToggleBtn.setAttribute("aria-pressed", showWhitespace ? "true" : "false");

    sandboxToggleBtn.textContent = uiT("ui.vbide.codestyle.view.editCode");
    sandboxToggleBtn.setAttribute("aria-pressed", editingSandbox ? "true" : "false");

    sandboxLabel.textContent = uiT("ui.vbide.codestyle.sandbox.label");
    sandboxResetBtn.textContent = uiT("ui.vbide.codestyle.sandbox.reset");
    sandboxResetBtn.disabled = customSlideSource === null;
    sandboxWrap.hidden = !editingSandbox;
    if (editingSandbox && sandboxInput.value !== currentSlideSource()) {
      sandboxInput.value = currentSlideSource();
    }
  };

  const renderPreview = (): void => {
    const before = currentSlideSource();
    const result = formatVbaCodeStyle(before, config, { forceSpaces: true });
    const after = result.output;

    const eolMarker = showWhitespace ? (after.includes("\r\n") ? "\u21B5" : "\u23CE") : undefined;
    const beforeEolMarker = showWhitespace
      ? before.includes("\r\n")
        ? "\u21B5"
        : "\u23CE"
      : undefined;

    // Safety banner
    if (result.safetyRefused) {
      safetyBanner.hidden = false;
      safetyBanner.textContent = uiT("ui.vbide.codestyle.safetyRefusedNotice", {
        reason: result.safetyRefused,
      });
    } else {
      safetyBanner.hidden = true;
      safetyBanner.textContent = "";
    }

    // Live diff stats badge
    const ops = computeLineDiff(before, after);
    const changedLines = ops.filter((op) => op.kind !== "same").length;
    const nonFixable = result.violations.filter((v) => !v.fixable);

    if (config.enabled === false) {
      diffStatBadge.dataset.sf = sf("xl-badge", "muted");
      diffStatBadge.textContent = uiT("ui.vbide.codestyle.allRulesOff");
    } else if (result.changed) {
      diffStatBadge.dataset.sf = sf("xl-badge", "info");
      diffStatBadge.textContent = uiT("ui.vbide.codestyle.diffSummary", {
        changes: uiTPlural(
          "ui.vbide.codestyle.changeCountOne",
          "ui.vbide.codestyle.changeCountMany",
          Math.max(1, changedLines),
        ),
        rules: uiTPlural(
          "ui.vbide.codestyle.ruleCountOne",
          "ui.vbide.codestyle.ruleCountMany",
          result.appliedRules.length,
        ),
      });
    } else {
      diffStatBadge.dataset.sf = sf("xl-badge", "muted");
      diffStatBadge.textContent = uiT("ui.vbide.codestyle.noChanges");
    }

    diffSurface.replaceChildren();

    if (previewMode === "sideBySide") {
      const grid = document.createElement("div");
      grid.className = "cs-sbs-grid";

      const leftCol = document.createElement("div");
      leftCol.className = "cs-sbs-col";
      const leftHead = document.createElement("div");
      leftHead.className = "cs-sbs-col-head";
      leftHead.dir = "auto";
      leftHead.textContent = uiT("ui.vbide.codestyle.col.before");
      leftCol.appendChild(leftHead);

      const rightCol = document.createElement("div");
      rightCol.className = "cs-sbs-col";
      const rightHead = document.createElement("div");
      rightHead.className = "cs-sbs-col-head";
      rightHead.dir = "auto";
      rightHead.textContent = uiT("ui.vbide.codestyle.col.after");
      rightCol.appendChild(rightHead);

      const paired = pairSideBySide(ops);
      const leftFrag = document.createDocumentFragment();
      const rightFrag = document.createDocumentFragment();
      for (const row of paired) {
        const lLine = document.createElement("div");
        lLine.className =
          row.leftKind === "same" ? "cs-code-line" : `cs-code-line ${row.leftKind}`;
        const lNum = document.createElement("span");
        lNum.className = "cs-line-num";
        lNum.textContent = row.leftNum !== null ? String(row.leftNum) : "";
        const lText = document.createElement("span");
        lText.className = "cs-line-text";
        if (row.leftText !== null) {
          appendVisibleLineText(lText, row.leftText, showWhitespace, beforeEolMarker);
        }
        lLine.append(lNum, lText);
        leftFrag.appendChild(lLine);

        const rLine = document.createElement("div");
        rLine.className =
          row.rightKind === "same" ? "cs-code-line" : `cs-code-line ${row.rightKind}`;
        const rNum = document.createElement("span");
        rNum.className = "cs-line-num";
        rNum.textContent = row.rightNum !== null ? String(row.rightNum) : "";
        const rText = document.createElement("span");
        rText.className = "cs-line-text";
        if (row.rightText !== null) {
          appendVisibleLineText(rText, row.rightText, showWhitespace, eolMarker);
        }
        rLine.append(rNum, rText);
        rightFrag.appendChild(rLine);
      }

      leftCol.appendChild(leftFrag);
      rightCol.appendChild(rightFrag);
      grid.append(leftCol, rightCol);
      diffSurface.appendChild(grid);
    } else if (previewMode === "unified") {
      const frag = document.createDocumentFragment();
      for (const op of ops) {
        const row = document.createElement("div");
        row.className =
          op.kind === "add"
            ? "cs-code-line added"
            : op.kind === "del"
              ? "cs-code-line removed"
              : "cs-code-line";

        const oldNum = document.createElement("span");
        oldNum.className = "cs-line-num";
        oldNum.textContent = op.oldLine !== null ? String(op.oldLine) : "";

        const newNum = document.createElement("span");
        newNum.className = "cs-line-num";
        newNum.textContent = op.newLine !== null ? String(op.newLine) : "";

        const sign = document.createElement("span");
        sign.className =
          op.kind === "add"
            ? "cs-line-sign add"
            : op.kind === "del"
              ? "cs-line-sign del"
              : "cs-line-sign";
        sign.textContent = op.kind === "add" ? "+" : op.kind === "del" ? "-" : " ";

        const textSpan = document.createElement("span");
        textSpan.className = "cs-line-text";
        appendVisibleLineText(
          textSpan,
          op.text,
          showWhitespace,
          op.kind === "del" ? beforeEolMarker : eolMarker,
        );

        row.append(oldNum, newNum, sign, textSpan);
        frag.appendChild(row);
      }
      diffSurface.appendChild(frag);
    } else {
      const addedLines = new Set(
        ops.filter((op) => op.kind === "add" && op.newLine !== null).map((op) => op.newLine!),
      );
      const afterLines = splitLines(after);
      const frag = document.createDocumentFragment();
      afterLines.forEach((lineText, idx) => {
        const lineNum = idx + 1;
        const row = document.createElement("div");
        row.className = addedLines.has(lineNum) ? "cs-code-line added" : "cs-code-line";

        const num = document.createElement("span");
        num.className = "cs-line-num";
        num.textContent = String(lineNum);

        const textSpan = document.createElement("span");
        textSpan.className = "cs-line-text";
        appendVisibleLineText(textSpan, lineText, showWhitespace, eolMarker);

        row.append(num, textSpan);
        frag.appendChild(row);
      });
      diffSurface.appendChild(frag);
    }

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
    } else {
      renderGlobalPanel();
    }
    renderSlideshowControls();
    renderPreview();
    renderFooterStatus();
  };

  // --- Wire event handlers ---

  formatActiveBtn.addEventListener("click", () => {
    const activeMod = refreshActiveModuleCache();
    if (!activeMod || !options.formatActiveModule) return;
    const formatted = options.formatActiveModule();
    refreshActiveModuleCache();
    setTransientStatus(
      formatted
        ? uiT("ui.vbide.codestyle.statusFormattedModule", { module: activeMod.name })
        : uiT("ui.vbide.codestyle.statusAlreadyFormatted", { module: activeMod.name }),
    );
    if (isActiveModuleSlide() && customSlideSource === null) {
      renderPreview();
    }
  });

  resetPresetBtn.addEventListener("click", () => {
    const next = applyPresetToConfig(config, config.preset);
    commitCodeStyle(next, true);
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
    activeTab = "rules";
    renderHeaderAndPresets();
    renderRulesList();
  });

  tabGlobalBtn.addEventListener("click", () => {
    activeTab = "global";
    renderHeaderAndPresets();
    renderGlobalPanel();
  });

  searchInput.addEventListener("input", () => {
    searchQuery = searchInput.value;
    highlightedRuleCode = null;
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
    customSlideSource = null;
    renderSlideshowControls();
    renderPreview();
  };

  prevSlideBtn.addEventListener("click", () => stepSlide(-1));
  nextSlideBtn.addEventListener("click", () => stepSlide(1));

  slideSelect.addEventListener("change", () => {
    const parsed = Number(slideSelect.value);
    if (Number.isFinite(parsed) && parsed >= 0 && parsed < totalSlides()) {
      slideIndex = parsed;
      customSlideSource = null;
      renderSlideshowControls();
      renderPreview();
    }
  });

  modeSbsBtn.addEventListener("click", () => {
    previewMode = "sideBySide";
    renderSlideshowControls();
    renderPreview();
  });

  modeUnifiedBtn.addEventListener("click", () => {
    previewMode = "unified";
    renderSlideshowControls();
    renderPreview();
  });

  modeFormattedBtn.addEventListener("click", () => {
    previewMode = "formatted";
    renderSlideshowControls();
    renderPreview();
  });

  wsToggleBtn.addEventListener("click", () => {
    showWhitespace = !showWhitespace;
    renderSlideshowControls();
    renderPreview();
  });

  sandboxToggleBtn.addEventListener("click", () => {
    editingSandbox = !editingSandbox;
    renderSlideshowControls();
    if (editingSandbox) {
      sandboxInput.focus();
    }
  });

  sandboxInput.addEventListener("input", () => {
    customSlideSource = sandboxInput.value;
    sandboxResetBtn.disabled = false;
    if (sandboxDebounceTimer !== null) window.clearTimeout(sandboxDebounceTimer);
    sandboxDebounceTimer = window.setTimeout(() => {
      sandboxDebounceTimer = null;
      if (alive) renderPreview();
    }, 100);
  });

  sandboxResetBtn.addEventListener("click", () => {
    if (sandboxDebounceTimer !== null) {
      window.clearTimeout(sandboxDebounceTimer);
      sandboxDebounceTimer = null;
    }
    customSlideSource = null;
    sandboxInput.value = currentSlideSource();
    sandboxResetBtn.disabled = true;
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
    if (incomingJson === lastCommittedJson && activeTab === "rules") {
      return;
    }
    config = cloneCodeStyleConfig(next.codeStyle);
    lastCommittedJson = incomingJson;
    renderAll();
  });

  stopLang = onDidChangeUiLanguage(() => {
    if (!alive) return;
    renderAll();
  });

  renderAll();
  searchInput.focus();

  if (!isFullNamesTableLoaded()) {
    void ensureCodeStyleNamesLoaded().then((loaded) => {
      if (alive && loaded) renderPreview();
    });
  }
}
