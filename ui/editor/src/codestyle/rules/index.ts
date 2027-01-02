/*
 * The complete 27-rule Code Style catalog in fixed-point pipeline order.
 */

import { ALIGN_DECLARATIONS_RULE } from "./alignment.js";
import type { RuleDescriptor } from "./base.js";
import { IDENTIFIER_CASE_RULE, KEYWORD_CASE_RULE } from "./casing.js";
import { COMMENT_SPACE_RULE, REM_COMMENTS_RULE, TRAILING_COMMENTS_RULE } from "./comments.js";
import {
  BLANK_LINES_RULE,
  CONTINUATION_INDENT_RULE,
  END_OF_FILE_RULE,
  INDENT_RULE,
  LINE_ENDINGS_RULE,
  TRAILING_WHITESPACE_RULE,
} from "./layout.js";
import { DATE_LITERAL_RULE, NUMERIC_LITERAL_RULE } from "./literals.js";
import { MAX_LINE_LENGTH_RULE, SUPPRESSION_DIRECTIVE_RULE } from "./reporting.js";
import { SPACING_RULE } from "./spacing.js";
import {
  CALL_KEYWORD_RULE,
  COLLAPSE_IF_RULE,
  DECLARATION_PLACEMENT_RULE,
  LET_KEYWORD_RULE,
  NEXT_VARIABLE_RULE,
  ONE_DECLARATION_PER_LINE_RULE,
  OPTION_EXPLICIT_RULE,
  SPLIT_STATEMENTS_RULE,
  STATEMENT_FORM_RULE,
} from "./statements.js";
import { WRAP_LINES_RULE } from "./wrapping.js";

export {
  displayWidth,
  FormatContext,
  Origin,
  Rule,
  validateOptionValue,
  type Finding,
  type FormatContextInit,
  type OptionSpec,
  type OptionValue,
  type RuleCategory,
  type RuleDescriptor,
} from "./base.js";
export { detectNewline } from "./layout.js";

/** All 27 XLIDE Code Style rules in exact execution order. */
export const RULES: readonly RuleDescriptor[] = [
  LINE_ENDINGS_RULE,
  OPTION_EXPLICIT_RULE,
  REM_COMMENTS_RULE,
  COMMENT_SPACE_RULE,
  LET_KEYWORD_RULE,
  NEXT_VARIABLE_RULE,
  KEYWORD_CASE_RULE,
  IDENTIFIER_CASE_RULE,
  NUMERIC_LITERAL_RULE,
  DATE_LITERAL_RULE,
  STATEMENT_FORM_RULE,
  CALL_KEYWORD_RULE,
  SPLIT_STATEMENTS_RULE,
  ONE_DECLARATION_PER_LINE_RULE,
  DECLARATION_PLACEMENT_RULE,
  COLLAPSE_IF_RULE,
  SPACING_RULE,
  INDENT_RULE,
  WRAP_LINES_RULE,
  CONTINUATION_INDENT_RULE,
  ALIGN_DECLARATIONS_RULE,
  TRAILING_COMMENTS_RULE,
  TRAILING_WHITESPACE_RULE,
  BLANK_LINES_RULE,
  END_OF_FILE_RULE,
  MAX_LINE_LENGTH_RULE,
  SUPPRESSION_DIRECTIVE_RULE,
];

export const RULES_BY_CODE: ReadonlyMap<string, RuleDescriptor> = new Map(
  RULES.map((rule) => [rule.code, rule]),
);

export const KNOWN_RULE_CODES: ReadonlySet<string> = new Set(RULES.map((rule) => rule.code));

export const FIXABLE_RULE_CODES: readonly string[] = RULES.filter((rule) => rule.fixable)
  .map((rule) => rule.code)
  .sort();

export const LINE_COMMIT_SAFE_RULES: readonly RuleDescriptor[] = RULES.filter(
  (rule) => rule.lineCommitSafe,
);

export const PROBLEM_ELIGIBLE_RULE_CODES: readonly string[] = RULES.filter(
  (rule) => rule.problemsEligible !== false,
)
  .map((rule) => rule.code)
  .sort();

export const PROBLEM_ELIGIBLE_RULE_SET: ReadonlySet<string> = new Set(PROBLEM_ELIGIBLE_RULE_CODES);
