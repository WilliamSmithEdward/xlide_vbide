import type * as monaco from "monaco-editor/editor/editor.api.js";
import type { ProcedureRange } from "../procedureat.js";
import type { NonCodeSpan } from "../searchreplace.js";

export type SearchScope = "selection" | "procedure" | "module" | "project" | "all";

/** One search hit as the widget draws it; structurally what the host sends. */
export interface SearchMatch {
  project?: string | null;
  module: string;
  line: number;
  column: number;
  length: number;
  preview: string;
}

export interface SearchReplaceTarget {
  readonly project?: string | undefined;
  readonly module: string;
  readonly line: number;
  readonly column: number;
}

export type DeletePreviewTarget =
  | { readonly kind: "all" }
  | { readonly kind: "current" }
  | { readonly kind: "row"; readonly index: number }
  | { readonly kind: "group"; readonly groupKey: string };

export interface SearchWidgetHandlers {
  /** Ask the host's engine to search the scope. Returns the request id. */
  search(
    query: string,
    matchCase: boolean,
    wholeWord: boolean,
    regex: boolean,
    codeOnly: boolean,
    scope: string,
  ): number;
  /** Replace across the scope; answered like a search, plus the replaced count. */
  replaceAll(
    query: string,
    matchCase: boolean,
    wholeWord: boolean,
    regex: boolean,
    codeOnly: boolean,
    preserveCase: boolean,
    scope: string,
    replacement: string,
    targets?: readonly SearchReplaceTarget[],
    excludeTargets?: readonly SearchReplaceTarget[],
  ): number;
  /** Replace a single targeted match in Project or All scope and return that module's updated hits. */
  replaceMatch?(
    query: string,
    matchCase: boolean,
    wholeWord: boolean,
    regex: boolean,
    codeOnly: boolean,
    preserveCase: boolean,
    scope: string,
    replacement: string,
    target: SearchReplaceTarget,
  ): number;
  /** Jump to a result row's match span (or line when endColumn is omitted). */
  navigate(
    module: string,
    line: number,
    column: number,
    selectLine: boolean,
    project?: string,
    endColumn?: number,
  ): void;
  /** Optional display name of the active module/query for local Find All copy actions. */
  activeModuleName?: () => string;
  /** Optional identity of the active document so Project/All matches can decorate the open editor. */
  activeDocument?: () => {
    module: string;
    project: string | null;
    face?: string | undefined;
  } | null;
}

export interface SearchOptions {
  matchCase: boolean;
  wholeWord: boolean;
  regex: boolean;
  codeOnly: boolean;
  preserveCase: boolean;
}

export interface SearchWidgetState {
  open: boolean;
  query: string;
  replacement: string;
  scope: string;
  scopeLabel: string | null;
  matchCase: boolean;
  wholeWord: boolean;
  regex: boolean;
  codeOnly: boolean;
  preserveCase: boolean;
  invalid: boolean;
  matches: number;
  current: number;
  replaceShown: boolean;
  scopedMatches: number;
  scopedCurrent: number;
  scopedTruncated: boolean;
  scopedReplaced: number;
}

export interface RenderedMatchItem {
  readonly index: number;
  readonly active?: boolean | undefined;
  readonly module: string;
  readonly project?: string | null | undefined;
  readonly line: number;
  readonly column: number;
  readonly length: number;
  readonly preview: string;
  readonly replacementText: string | null;
  readonly onActivate: () => void;
  readonly onReplace?: (() => void) | undefined;
  readonly onDismiss?: (() => void) | undefined;
}

export interface ResolvedProcedureScope {
  readonly range: monaco.Range;
  readonly label: string;
  readonly isDeclarations: boolean;
}

export interface CachedProcedures {
  readonly uri: string;
  readonly versionId: number;
  readonly procedures: ProcedureRange[];
}

export interface CachedNonCodeSpans {
  readonly uri: string;
  readonly versionId: number;
  readonly languageId: string;
  readonly spans: NonCodeSpan[];
}

export interface ScopedPayload {
  readonly id: number;
  readonly matches: SearchMatch[];
  readonly truncated: boolean;
  readonly replaced: number;
  readonly invalid: boolean;
}
