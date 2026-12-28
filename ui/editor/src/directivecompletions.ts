/*
 * Pure completion rules for VBA comment directives (`'@...`), kept free of Monaco/DOM imports
 * so every trigger context (first word, multi-word `'@End Region`, `@Ignore` inspection names,
 * and `@xlide-test` metadata keys) can be unit-tested directly.
 */

export interface DirectiveTemplate {
  label: string;
  insert: string;
  detailKey: string;
}

export type DirectiveSuggestionKind = "keyword" | "enumMember" | "property";

export interface DirectiveSuggestion {
  label: string;
  kind: DirectiveSuggestionKind;
  detailKey: string;
  insertText: string;
  isSnippet: boolean;
  startColumn: number;
  endColumn: number;
}

export const DIRECTIVES: readonly DirectiveTemplate[] = [
  {
    label: "@Region",
    insert: "@Region ${1:Name}",
    detailKey: "ui.vbide.directives.region",
  },
  {
    label: "@End Region",
    insert: "@End Region",
    detailKey: "ui.vbide.directives.endRegion",
  },
  {
    label: "@xlide-test",
    insert: "@xlide-test",
    detailKey: "ui.vbide.directives.xlideTest",
  },
  {
    label: "@xlide-test-skip",
    insert: '@xlide-test-skip reason="$1"',
    detailKey: "ui.vbide.directives.xlideTestSkip",
  },
  {
    label: "@xlide-test-xfail",
    insert: '@xlide-test-xfail reason="$1"',
    detailKey: "ui.vbide.directives.xlideTestXfail",
  },
  {
    label: "@EntryPoint",
    insert: "@EntryPoint",
    detailKey: "ui.vbide.directives.entryPoint",
  },
  {
    label: "@Description",
    insert: '@Description("$1")',
    detailKey: "ui.vbide.directives.description",
  },
  {
    label: "@VariableDescription",
    insert: '@VariableDescription("$1")',
    detailKey: "ui.vbide.directives.variableDescription",
  },
  {
    label: "@Folder",
    insert: '@Folder("$1")',
    detailKey: "ui.vbide.directives.folder",
  },
  {
    label: "@PredeclaredId",
    insert: "@PredeclaredId",
    detailKey: "ui.vbide.directives.predeclaredId",
  },
  {
    label: "@ModuleDescription",
    insert: '@ModuleDescription("$1")',
    detailKey: "ui.vbide.directives.moduleDescription",
  },
  {
    label: "@Exposed",
    insert: "@Exposed",
    detailKey: "ui.vbide.directives.exposed",
  },
  {
    label: "@DefaultMember",
    insert: "@DefaultMember",
    detailKey: "ui.vbide.directives.defaultMember",
  },
  {
    label: "@Enumerator",
    insert: "@Enumerator",
    detailKey: "ui.vbide.directives.enumerator",
  },
  {
    label: "@ExcelHotkey",
    insert: '@ExcelHotkey("$1")',
    detailKey: "ui.vbide.directives.excelHotkey",
  },
  {
    label: "@Ignore",
    insert: "@Ignore ${1:ProcedureNotUsed}",
    detailKey: "ui.vbide.directives.ignore",
  },
  {
    label: "@IgnoreModule",
    insert: "@IgnoreModule ${1:ProcedureNotUsed}",
    detailKey: "ui.vbide.directives.ignoreModule",
  },
  {
    label: "@TestModule",
    insert: "@TestModule",
    detailKey: "ui.vbide.directives.testModule",
  },
  {
    label: "@TestMethod",
    insert: '@TestMethod("$1")',
    detailKey: "ui.vbide.directives.testMethod",
  },
  {
    label: "@IgnoreTest",
    insert: '@IgnoreTest("$1")',
    detailKey: "ui.vbide.directives.ignoreTest",
  },
  {
    label: "@ModuleInitialize",
    insert: "@ModuleInitialize",
    detailKey: "ui.vbide.directives.moduleInitialize",
  },
  {
    label: "@ModuleCleanup",
    insert: "@ModuleCleanup",
    detailKey: "ui.vbide.directives.moduleCleanup",
  },
  {
    label: "@TestInitialize",
    insert: "@TestInitialize",
    detailKey: "ui.vbide.directives.testInitialize",
  },
  {
    label: "@TestCleanup",
    insert: "@TestCleanup",
    detailKey: "ui.vbide.directives.testCleanup",
  },
  {
    label: "@xlide-analysis-disable-next-line",
    insert: "@xlide-analysis-disable-next-line ${1:code}",
    detailKey: "ui.vbide.directives.disableNextLine",
  },
  {
    label: "@xlide-analysis-disable-line",
    insert: "@xlide-analysis-disable-line ${1:code}",
    detailKey: "ui.vbide.directives.disableLine",
  },
  {
    label: "@xlide-analysis-disable-next-member",
    insert: "@xlide-analysis-disable-next-member ${1:code}",
    detailKey: "ui.vbide.directives.disableNextMember",
  },
  {
    label: "@xlide-analysis-disable-file",
    insert: "@xlide-analysis-disable-file ${1:code}",
    detailKey: "ui.vbide.directives.disableFile",
  },
  {
    label: "@xlide-analysis-disable-block",
    insert: "@xlide-analysis-disable-block ${1:code}",
    detailKey: "ui.vbide.directives.disableBlock",
  },
  {
    label: "@xlide-analysis-enable-block",
    insert: "@xlide-analysis-enable-block ${1:code}",
    detailKey: "ui.vbide.directives.enableBlock",
  },
  {
    label: "@xlide-style-ignore",
    insert: "@xlide-style-ignore ${1:rule}",
    detailKey: "ui.vbide.directives.styleIgnore",
  },
  {
    label: "@xlide-style-ignore-next-line",
    insert: "@xlide-style-ignore-next-line ${1:rule}",
    detailKey: "ui.vbide.directives.styleIgnoreNextLine",
  },
  {
    label: "@xlide-style-ignore-start",
    insert: "@xlide-style-ignore-start ${1:rule}",
    detailKey: "ui.vbide.directives.styleIgnoreStart",
  },
  {
    label: "@xlide-style-ignore-end",
    insert: "@xlide-style-ignore-end",
    detailKey: "ui.vbide.directives.styleIgnoreEnd",
  },
  {
    label: "@xlide-style-ignore-file",
    insert: "@xlide-style-ignore-file ${1:rule}",
    detailKey: "ui.vbide.directives.styleIgnoreFile",
  },
];

export const STYLE_RULE_COMPLETIONS: readonly DirectiveTemplate[] = [
  { label: "all", insert: "all", detailKey: "ui.vbide.directives.styleRuleAll" },
  {
    label: "line-endings",
    insert: "line-endings",
    detailKey: "ui.vbide.codestyle.rule.lineEndings.title",
  },
  {
    label: "option-explicit",
    insert: "option-explicit",
    detailKey: "ui.vbide.codestyle.rule.optionExplicit.title",
  },
  {
    label: "rem-comments",
    insert: "rem-comments",
    detailKey: "ui.vbide.codestyle.rule.remComments.title",
  },
  {
    label: "comment-space",
    insert: "comment-space",
    detailKey: "ui.vbide.codestyle.rule.commentSpace.title",
  },
  {
    label: "let-keyword",
    insert: "let-keyword",
    detailKey: "ui.vbide.codestyle.rule.letKeyword.title",
  },
  {
    label: "next-variable",
    insert: "next-variable",
    detailKey: "ui.vbide.codestyle.rule.nextVariable.title",
  },
  {
    label: "keyword-case",
    insert: "keyword-case",
    detailKey: "ui.vbide.codestyle.rule.keywordCase.title",
  },
  {
    label: "identifier-case",
    insert: "identifier-case",
    detailKey: "ui.vbide.codestyle.rule.identifierCase.title",
  },
  {
    label: "numeric-literals",
    insert: "numeric-literals",
    detailKey: "ui.vbide.codestyle.rule.numericLiterals.title",
  },
  {
    label: "date-literals",
    insert: "date-literals",
    detailKey: "ui.vbide.codestyle.rule.dateLiterals.title",
  },
  {
    label: "statement-form",
    insert: "statement-form",
    detailKey: "ui.vbide.codestyle.rule.statementForm.title",
  },
  {
    label: "call-keyword",
    insert: "call-keyword",
    detailKey: "ui.vbide.codestyle.rule.callKeyword.title",
  },
  {
    label: "split-statements",
    insert: "split-statements",
    detailKey: "ui.vbide.codestyle.rule.splitStatements.title",
  },
  {
    label: "one-declaration-per-line",
    insert: "one-declaration-per-line",
    detailKey: "ui.vbide.codestyle.rule.oneDeclarationPerLine.title",
  },
  {
    label: "declaration-placement",
    insert: "declaration-placement",
    detailKey: "ui.vbide.codestyle.rule.declarationPlacement.title",
  },
  {
    label: "collapse-if",
    insert: "collapse-if",
    detailKey: "ui.vbide.codestyle.rule.collapseIf.title",
  },
  { label: "spacing", insert: "spacing", detailKey: "ui.vbide.codestyle.rule.spacing.title" },
  { label: "indent", insert: "indent", detailKey: "ui.vbide.codestyle.rule.indent.title" },
  {
    label: "wrap-lines",
    insert: "wrap-lines",
    detailKey: "ui.vbide.codestyle.rule.wrapLines.title",
  },
  {
    label: "continuation-indent",
    insert: "continuation-indent",
    detailKey: "ui.vbide.codestyle.rule.continuationIndent.title",
  },
  {
    label: "align-declarations",
    insert: "align-declarations",
    detailKey: "ui.vbide.codestyle.rule.alignDeclarations.title",
  },
  {
    label: "trailing-comments",
    insert: "trailing-comments",
    detailKey: "ui.vbide.codestyle.rule.trailingComments.title",
  },
  {
    label: "trailing-whitespace",
    insert: "trailing-whitespace",
    detailKey: "ui.vbide.codestyle.rule.trailingWhitespace.title",
  },
  {
    label: "blank-lines",
    insert: "blank-lines",
    detailKey: "ui.vbide.codestyle.rule.blankLines.title",
  },
  {
    label: "end-of-file",
    insert: "end-of-file",
    detailKey: "ui.vbide.codestyle.rule.endOfFile.title",
  },
  {
    label: "max-line-length",
    insert: "max-line-length",
    detailKey: "ui.vbide.codestyle.rule.maxLineLength.title",
  },
];

export const RUBBERDUCK_IGNORES: readonly DirectiveTemplate[] = [
  {
    label: "ProcedureNotUsed",
    insert: "ProcedureNotUsed",
    detailKey: "ui.vbide.directives.ignore.procedureNotUsed",
  },
  {
    label: "VariableNotUsed",
    insert: "VariableNotUsed",
    detailKey: "ui.vbide.directives.ignore.variableNotUsed",
  },
  {
    label: "ConstantNotUsed",
    insert: "ConstantNotUsed",
    detailKey: "ui.vbide.directives.ignore.constantNotUsed",
  },
  {
    label: "LineLabelNotUsed",
    insert: "LineLabelNotUsed",
    detailKey: "ui.vbide.directives.ignore.lineLabelNotUsed",
  },
  {
    label: "EmptyStringLiteral",
    insert: "EmptyStringLiteral",
    detailKey: "ui.vbide.directives.ignore.emptyStringLiteral",
  },
  {
    label: "UnreachableCode",
    insert: "UnreachableCode",
    detailKey: "ui.vbide.directives.ignore.unreachableCode",
  },
  {
    label: "OptionExplicit",
    insert: "OptionExplicit",
    detailKey: "ui.vbide.directives.ignore.optionExplicit",
  },
];

export const METADATA: readonly DirectiveTemplate[] = [
  {
    label: "tags",
    insert: 'tags="$1"',
    detailKey: "ui.vbide.directives.meta.tags",
  },
  { label: "owner", insert: "owner=$1", detailKey: "ui.vbide.directives.meta.owner" },
  {
    label: "requirement",
    insert: "requirement=$1",
    detailKey: "ui.vbide.directives.meta.requirement",
  },
  {
    label: "timeout",
    insert: "timeout=${1:30s}",
    detailKey: "ui.vbide.directives.meta.timeout",
  },
  {
    label: "expected-error",
    insert: "expected-error=${1:13}",
    detailKey: "ui.vbide.directives.meta.expectedError",
  },
  {
    label: "expected-error (any)",
    insert: "expected-error",
    detailKey: "ui.vbide.directives.meta.expectedErrorAny",
  },
  {
    label: "reason",
    insert: 'reason="$1"',
    detailKey: "ui.vbide.directives.meta.reason",
  },
];

const END_REGION_DIRECTIVE = DIRECTIVES.find((d) => d.label === "@End Region")!;
const INLINE_STYLE_IGNORE_DIRECTIVE = DIRECTIVES.find((d) => d.label === "@xlide-style-ignore")!;

function findTrailingCommentBody(before: string): string | null {
  let inString = false;
  for (let i = 0; i < before.length; i++) {
    const ch = before[i];
    if (ch === '"') {
      if (inString && before[i + 1] === '"') {
        i++;
      } else {
        inString = !inString;
      }
      continue;
    }
    if (!inString && ch === "'") {
      if (before.startsWith("'''", i)) return null;
      return before.slice(i + 1);
    }
  }
  return null;
}

function styleRuleSuggestions(
  afterHead: string,
  token: string,
  startColumn: number,
  endColumn: number,
): DirectiveSuggestion[] {
  if (afterHead.includes("--")) {
    return [];
  }
  const beforeToken = afterHead.slice(0, afterHead.length - token.length);
  const used = new Set(
    beforeToken
      .split(",")
      .map((part) => part.trim().toLowerCase())
      .filter(Boolean),
  );
  if (used.has("all")) {
    return [];
  }
  return STYLE_RULE_COMPLETIONS.filter((item) => {
    const lower = item.label.toLowerCase();
    if (lower === "all" && used.size > 0) return false;
    return !used.has(lower);
  }).map((item) => ({
    label: item.label,
    kind: "enumMember",
    detailKey: item.detailKey,
    insertText: item.insert,
    isSnippet: false,
    startColumn,
    endColumn,
  }));
}

/**
 * Computes comment directive completion items for a 1-based cursor column on `line`.
 */
export function computeDirectiveCompletions(line: string, column: number): DirectiveSuggestion[] {
  const before = line.slice(0, Math.max(0, column - 1));
  const comment = /^\s*'(?!'')(.*)$/.exec(before);
  if (!comment) {
    // Trailing inline comment on a code line: support `'@xlide-style-ignore` and its rule codes.
    const trailingBody = findTrailingCommentBody(before);
    if (trailingBody === null) {
      return [];
    }
    const token = /@?[A-Za-z0-9-]*$/.exec(trailingBody)?.[0] ?? "";
    const startColumn = column - token.length;
    if (trailingBody.slice(0, trailingBody.length - token.length).trim().length === 0) {
      if (/^@x[A-Za-z0-9-]*$/i.test(token)) {
        return [
          {
            label: INLINE_STYLE_IGNORE_DIRECTIVE.label,
            kind: "keyword",
            detailKey: INLINE_STYLE_IGNORE_DIRECTIVE.detailKey,
            insertText: INLINE_STYLE_IGNORE_DIRECTIVE.insert,
            isSnippet: true,
            startColumn,
            endColumn: column,
          },
        ];
      }
      return [];
    }
    const inlineIgnore = /^\s*@xlide-style-ignore(?::\s*|\s+)(.*)$/i.exec(trailingBody);
    if (inlineIgnore) {
      return styleRuleSuggestions(inlineIgnore[1] ?? "", token, startColumn, column);
    }
    return [];
  }

  const body = comment[1] ?? "";
  const token = /@?[A-Za-z0-9-]*$/.exec(body)?.[0] ?? "";
  const startColumn = column - token.length;

  // At the comment's first word: the directives and Rubberduck annotations.
  if (body.slice(0, body.length - token.length).trim().length === 0) {
    if (!token.startsWith("@")) {
      if (token.length === 0 || !"@xlide-test".startsWith(token.toLowerCase().slice(0, 11))) {
        return [];
      }
    }

    return DIRECTIVES.map((directive) => ({
      label: directive.label,
      kind: "keyword",
      detailKey: directive.detailKey,
      insertText: directive.insert,
      isSnippet: true,
      startColumn,
      endColumn: column,
    }));
  }

  // After '@xlide-style-ignore / -next-line / -start / -file: Code Style rule names and 'all'.
  const styleIgnore =
    /^\s*@xlide-style-ignore(?:-(?:next-line|start|file))?(?::\s*|\s+)(.*)$/i.exec(body);
  if (styleIgnore) {
    return styleRuleSuggestions(styleIgnore[1] ?? "", token, startColumn, column);
  }

  // Multi-word `'@End ` / `'@End R...` completion for `'@End Region` (#554).
  const endRegionMatch = /^\s*(@End[ \t]+[A-Za-z]*)$/i.exec(body);
  if (endRegionMatch) {
    const matched = endRegionMatch[1] ?? "";
    const endRegionStart = column - matched.length;
    return [
      {
        label: END_REGION_DIRECTIVE.label,
        kind: "keyword",
        detailKey: END_REGION_DIRECTIVE.detailKey,
        insertText: END_REGION_DIRECTIVE.insert,
        isSnippet: true,
        startColumn: endRegionStart,
        endColumn: column,
      },
    ];
  }

  // After '@Ignore or '@IgnoreModule: supported Rubberduck inspection names.
  const ignore = /^\s*@(ignoremodule|ignore)(?:\s+|\(\s*)(.*)$/i.exec(body);
  const afterHead = ignore?.[2];
  if (afterHead !== undefined && !afterHead.includes(")")) {
    const used = new Set(
      afterHead
        .slice(0, afterHead.length - token.length)
        .split(",")
        .map((part) => part.trim().toLowerCase())
        .filter(Boolean),
    );
    return RUBBERDUCK_IGNORES.filter((item) => !used.has(item.label.toLowerCase())).map((item) => ({
      label: item.label,
      kind: "enumMember",
      detailKey: item.detailKey,
      insertText: item.insert,
      isSnippet: false,
      startColumn,
      endColumn: column,
    }));
  }

  // After a test directive: its metadata keys, reason only where a reason means something.
  const directive = /^\s*@xlide-test(-(skip|xfail))?\b/i.exec(body.trimStart());
  if (!directive) {
    return [];
  }

  const withReason = directive[1] !== undefined;
  return METADATA.filter((key) => withReason || key.label !== "reason").map((key) => ({
    label: key.label,
    kind: "property",
    detailKey: key.detailKey,
    insertText: key.insert,
    isSnippet: true,
    startColumn,
    endColumn: column,
  }));
}
