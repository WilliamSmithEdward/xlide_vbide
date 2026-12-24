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
  ): number;
  /** Jump to a result row's line. */
  navigate(
    module: string,
    line: number,
    column: number,
    selectLine: boolean,
    project?: string,
  ): void;
  /** Optional display name of the active module/query for local Find All copy actions. */
  activeModuleName?: () => string;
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
  scopedTruncated: boolean;
  scopedReplaced: number;
}

export interface RenderedMatchItem {
  readonly module: string;
  readonly project?: string | null | undefined;
  readonly line: number;
  readonly column: number;
  readonly length: number;
  readonly preview: string;
  readonly replacementText: string | null;
  readonly onActivate: () => void;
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
