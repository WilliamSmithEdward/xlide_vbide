/*
 * Completion for the test runner's comment directives, the sibling product's ergonomics
 * ported: typing `@` in a comment offers the three directives as snippets, and typing after
 * a directive offers its metadata keys. Registered BESIDE the host completion provider -
 * Monaco merges providers - so a comment line gains these without costing the code lines
 * anything.
 */

import * as monaco from "monaco-editor/editor/editor.api.js";
import { uiT } from "./i18n.js";

interface DirectiveTemplate {
  label: string;
  insert: string;
  detailKey: string;
}

const DIRECTIVES: DirectiveTemplate[] = [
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

const RUBBERDUCK_IGNORES: DirectiveTemplate[] = [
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

const METADATA: DirectiveTemplate[] = [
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
            detail: uiT(directive.detailKey),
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
              detail: uiT(item.detailKey),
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
          detail: uiT(key.detailKey),
          insertText: key.insert,
          insertTextRules: monaco.languages.CompletionItemInsertTextRule.InsertAsSnippet,
          range,
        })),
      };
    },
  });
}
