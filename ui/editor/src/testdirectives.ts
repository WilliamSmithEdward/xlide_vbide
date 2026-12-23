/*
 * Completion for the test runner's comment directives, the sibling product's ergonomics
 * ported: typing `@` in a comment offers the three directives as snippets, and typing after
 * a directive offers its metadata keys. Registered BESIDE the host completion provider -
 * Monaco merges providers - so a comment line gains these without costing the code lines
 * anything.
 */

import * as monaco from "monaco-editor/editor/editor.api.js";

interface DirectiveTemplate {
  label: string;
  insert: string;
  detail: string;
}

const DIRECTIVES: DirectiveTemplate[] = [
  {
    label: "@xlide-test",
    insert: "@xlide-test",
    detail: "Marks the zero-argument public Sub below as a test",
  },
  {
    label: "@xlide-test-skip",
    insert: '@xlide-test-skip reason="$1"',
    detail: "A test that is not run, with the reason shown in its row",
  },
  {
    label: "@xlide-test-xfail",
    insert: '@xlide-test-xfail reason="$1"',
    detail: "A test expected to fail: red reads as expected, a pass reads as news",
  },
  {
    label: "@EntryPoint",
    insert: "@EntryPoint",
    detail:
      "Rubberduck: marks a Private procedure as externally called (silences unused-procedure)",
  },
  {
    label: "@Description",
    insert: '@Description("$1")',
    detail: "Rubberduck: sets VB_Description and fallback hover docs on the following procedure",
  },
  {
    label: "@VariableDescription",
    insert: '@VariableDescription("$1")',
    detail: "Rubberduck: sets VB_VarDescription and fallback hover docs on a module variable",
  },
  {
    label: "@Folder",
    insert: '@Folder("$1")',
    detail: "Rubberduck: places the module in a virtual folder in the explorer",
  },
  {
    label: "@PredeclaredId",
    insert: "@PredeclaredId",
    detail: "Rubberduck: sets VB_PredeclaredId = True on a class module",
  },
  {
    label: "@ModuleDescription",
    insert: '@ModuleDescription("$1")',
    detail: "Rubberduck: sets VB_Description and fallback hover docs on the module",
  },
  {
    label: "@Exposed",
    insert: "@Exposed",
    detail: "Rubberduck: sets VB_Exposed = True on a class module",
  },
  {
    label: "@DefaultMember",
    insert: "@DefaultMember",
    detail: "Rubberduck: sets VB_UserMemId = 0 (class default member)",
  },
  {
    label: "@Enumerator",
    insert: "@Enumerator",
    detail: "Rubberduck: sets VB_UserMemId = -4 (For Each enumerator)",
  },
  {
    label: "@ExcelHotkey",
    insert: '@ExcelHotkey("$1")',
    detail: "Rubberduck: assigns a Ctrl / Ctrl+Shift macro shortcut",
  },
  {
    label: "@Ignore",
    insert: "@Ignore ${1:ProcedureNotUsed}",
    detail: "Rubberduck: suppresses named inspections on the next declaration or statement",
  },
  {
    label: "@IgnoreModule",
    insert: "@IgnoreModule ${1:ProcedureNotUsed}",
    detail: "Rubberduck: suppresses named inspections across the entire module",
  },
  {
    label: "@TestModule",
    insert: "@TestModule",
    detail: "Rubberduck: marks a standard module as a test module",
  },
  {
    label: "@TestMethod",
    insert: '@TestMethod("$1")',
    detail: "Rubberduck: marks the following zero-argument public Sub as a test",
  },
  {
    label: "@IgnoreTest",
    insert: '@IgnoreTest("$1")',
    detail: "Rubberduck: skips the following @TestMethod with an optional reason",
  },
  {
    label: "@ModuleInitialize",
    insert: "@ModuleInitialize",
    detail: "Rubberduck: test module setup hook",
  },
  {
    label: "@ModuleCleanup",
    insert: "@ModuleCleanup",
    detail: "Rubberduck: test module teardown hook",
  },
  {
    label: "@TestInitialize",
    insert: "@TestInitialize",
    detail: "Rubberduck: per-test setup hook",
  },
  {
    label: "@TestCleanup",
    insert: "@TestCleanup",
    detail: "Rubberduck: per-test teardown hook",
  },
  {
    label: "@xlide-analysis-disable-next-line",
    insert: "@xlide-analysis-disable-next-line ${1:code}",
    detail: "Suppresses XLIDE diagnostics on the next statement",
  },
  {
    label: "@xlide-analysis-disable-line",
    insert: "@xlide-analysis-disable-line ${1:code}",
    detail: "Suppresses XLIDE diagnostics on the current statement",
  },
  {
    label: "@xlide-analysis-disable-next-member",
    insert: "@xlide-analysis-disable-next-member ${1:code}",
    detail: "Suppresses XLIDE diagnostics for the entire next procedure, Type, or Enum",
  },
  {
    label: "@xlide-analysis-disable-file",
    insert: "@xlide-analysis-disable-file ${1:code}",
    detail: "Suppresses XLIDE diagnostics for the entire module",
  },
  {
    label: "@xlide-analysis-disable-block",
    insert: "@xlide-analysis-disable-block ${1:code}",
    detail: "Starts an XLIDE diagnostic suppression block",
  },
  {
    label: "@xlide-analysis-enable-block",
    insert: "@xlide-analysis-enable-block ${1:code}",
    detail: "Ends an XLIDE diagnostic suppression block",
  },
];

const RUBBERDUCK_IGNORES: DirectiveTemplate[] = [
  {
    label: "ProcedureNotUsed",
    insert: "ProcedureNotUsed",
    detail: "unused-procedure: suppresses unused Private procedure warnings",
  },
  {
    label: "VariableNotUsed",
    insert: "VariableNotUsed",
    detail: "unused-variable: suppresses unused variable warnings",
  },
  {
    label: "ConstantNotUsed",
    insert: "ConstantNotUsed",
    detail: "unused-variable: suppresses unused constant warnings",
  },
  {
    label: "LineLabelNotUsed",
    insert: "LineLabelNotUsed",
    detail: "unused-label: suppresses unused line label warnings",
  },
  {
    label: "EmptyStringLiteral",
    insert: "EmptyStringLiteral",
    detail: "empty-string-literal: suppresses empty string literal warnings",
  },
  {
    label: "UnreachableCode",
    insert: "UnreachableCode",
    detail: "unreachable-code: suppresses unreachable code warnings",
  },
  {
    label: "OptionExplicit",
    insert: "OptionExplicit",
    detail: "option-explicit-missing: suppresses missing Option Explicit warnings",
  },
];

const METADATA: DirectiveTemplate[] = [
  {
    label: "tags",
    insert: 'tags="$1"',
    detail: "Comma-separated labels, shown as chips and usable to select runs",
  },
  { label: "owner", insert: "owner=$1", detail: "Who answers for this test" },
  { label: "requirement", insert: "requirement=$1", detail: "The requirement this test pins" },
  {
    label: "timeout",
    insert: "timeout=${1:30s}",
    detail: "Advisory only in this product: in-process VBA cannot be preempted",
  },
  {
    label: "expected-error",
    insert: "expected-error=${1:13}",
    detail: "Passes only when this VBA error number is raised",
  },
  {
    label: "expected-error (any)",
    insert: "expected-error",
    detail: "Passes when any VBA error at all is raised",
  },
  {
    label: "reason",
    insert: 'reason="$1"',
    detail: "Why this test is skipped or expected to fail",
  },
];

export function registerTestDirectiveCompletion(languageId: string): void {
  monaco.languages.registerCompletionItemProvider(languageId, {
    triggerCharacters: ["@", "-", " ", ","],
    provideCompletionItems(model, position) {
      const line = model.getLineContent(position.lineNumber);
      const before = line.slice(0, position.column - 1);
      const comment = /^\s*'(?!'')(.*)$/.exec(before);
      if (!comment) {
        return { suggestions: [] };
      }

      const body = comment[1] ?? "";
      const token = /@?[A-Za-z0-9-]*$/.exec(body)?.[0] ?? "";
      const start = position.column - token.length;
      const range = new monaco.Range(
        position.lineNumber,
        start,
        position.lineNumber,
        position.column,
      );

      // At the comment's first word: the directives and Rubberduck annotations.
      if (body.slice(0, body.length - token.length).trim().length === 0) {
        if (!token.startsWith("@")) {
          if (token.length > 0 && !"@xlide-test".startsWith(token.toLowerCase().slice(0, 11))) {
            return { suggestions: [] };
          }
          if (token.length === 0) {
            return { suggestions: [] };
          }
        }

        return {
          suggestions: DIRECTIVES.map((directive) => ({
            label: directive.label,
            kind: monaco.languages.CompletionItemKind.Keyword,
            detail: directive.detail,
            insertText: directive.insert,
            insertTextRules: monaco.languages.CompletionItemInsertTextRule.InsertAsSnippet,
            range,
          })),
        };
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
        return {
          suggestions: RUBBERDUCK_IGNORES.filter((item) => !used.has(item.label.toLowerCase())).map(
            (item) => ({
              label: item.label,
              kind: monaco.languages.CompletionItemKind.EnumMember,
              detail: item.detail,
              insertText: item.insert,
              range,
            }),
          ),
        };
      }

      // After a test directive: its metadata keys, reason only where a reason means something.
      const directive = /^\s*@xlide-test(-(skip|xfail))?\b/i.exec(body.trimStart());
      if (!directive) {
        return { suggestions: [] };
      }

      const withReason = directive[1] !== undefined;
      return {
        suggestions: METADATA.filter((key) => withReason || key.label !== "reason").map((key) => ({
          label: key.label,
          kind: monaco.languages.CompletionItemKind.Property,
          detail: key.detail,
          insertText: key.insert,
          insertTextRules: monaco.languages.CompletionItemInsertTextRule.InsertAsSnippet,
          range,
        })),
      };
    },
  });
}
