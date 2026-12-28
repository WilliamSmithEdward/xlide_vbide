/*
 * Public barrel for XLIDE's pyPrettyVBA-compatible VBA Code Style engine.
 */

export {
  activeCustomPresetOf,
  applyPresetToConfig,
  basePresetOf,
  cloneCodeStyleConfig,
  CODE_STYLE_PRESETS,
  CUSTOM_PRESET_PREFIX,
  customPresetSlug,
  DEFAULT_CODE_STYLE_CONFIG,
  deleteCustomPreset,
  disableAllRulesInConfig,
  instantiateRules,
  isCodeStylePreset,
  isCustomizedFromPreset,
  isCustomPresetId,
  normalizeCodeStyleConfig,
  presetGlobalsFor,
  presetRulesFor,
  renameCustomPreset,
  resetConfigToPreset,
  resolveCodeStyleSettings,
  resolveConfiguredRules,
  sanitizeCustomPresetName,
  saveAsCustomPreset,
  slugifyPresetName,
  toPyPrettyVbaToml,
  uniqueCustomPresetSlug,
  updateActiveCustomPreset,
  type CodeStyleAutoStyleConfig,
  type CodeStyleConfig,
  type CodeStyleCustomPreset,
  type CodeStylePreset,
  type CodeStyleRuleOverride,
  type IndentStyle,
  type LineEndingStyle,
  type ResolvedCodeStyleSettings,
} from "./config.js";
export {
  autoStyleCommittedLine,
  formatVbaCodeStyle,
  formatVbaSelectionCodeStyle,
  runPipeline,
  SafetyError,
  UnstableFormattingError,
  type FormatResult,
  type FormatSourceOptions,
  type LineCommitPatch,
  type Violation,
} from "./engine.js";
export { CODE_STYLE_SLIDES, slideIndexForRule, type CodeStyleSlide } from "./examples.js";
export {
  builtinNames,
  ensureCodeStyleNamesLoaded,
  HOSTS,
  isFullNamesTableLoaded,
  libraryNames,
  loadCodeStyleNamesFromGzipBytes,
  memberNames,
  setCodeStyleNamesTable,
  type CompactNamesTable,
  type HostLibrary,
} from "./names.js";
export {
  KNOWN_RULE_CODES,
  LINE_COMMIT_SAFE_RULES,
  RULES,
  RULES_BY_CODE,
  type OptionSpec,
  type OptionValue,
  type RuleCategory,
  type RuleDescriptor,
} from "./rules/index.js";
export { firstDifference, signature } from "./safety.js";
export { DIRECTIVE_CODE, scanSuppressions } from "./suppression.js";
