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

/**
 * Computes comment directive completion items for a 1-based cursor column on `line`.
 */
export function computeDirectiveCompletions(line: string, column: number): DirectiveSuggestion[] {
  const before = line.slice(0, Math.max(0, column - 1));
  const comment = /^\s*'(?!'')(.*)$/.exec(before);
  if (!comment) {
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
