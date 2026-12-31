import * as monaco from "monaco-editor/editor/editor.api.js";
import type { EditorBridge, HostHoverPayload } from "../bridge.js";
import { reportSemanticMisfits } from "../devsurface.js";
import { localizeHostMessage } from "../hostmessagei18n.js";
import { isImmediateModel } from "../immediateentry.js";
import { uiT } from "../i18n.js";
import { formatHoverLiveValue } from "../inlinevalues.js";
import type { Lenses } from "../lenses.js";
import {
  captureCompletionRequestSnapshot,
  isCompletionResponseStillApplicable,
  isLineContinuationCursor,
  linePrefixIsInComment,
  shouldSkipAutoTrigger,
  toSuggestion,
} from "../mainEditorActions.js";
import {
  SEMANTIC_TOKEN_MODIFIERS,
  SEMANTIC_TOKEN_TYPES,
  emptyRangeAt,
  modifierBits,
  offeredTargets,
  renameSummary,
  toEditorLocations,
} from "../mainRefactorings.js";
import { tokensFitTheText } from "../semanticfit.js";
import { registerSnippetCompletion } from "../snippetcompletion.js";
import { registerTestDirectiveCompletion } from "../testdirectives.js";
import { VBA_LANGUAGE_ID } from "../vba.js";

export interface VbaLanguageProvidersDeps {
  bridge: EditorBridge;
  lenses: Lenses;
  scheduleOutlineRefresh: () => void;
  refreshExplorerOutline?: () => void;
}

export interface VbaLanguageProvidersResult {
  hoverProvider: monaco.languages.HoverProvider;
  completionProvider: monaco.languages.CompletionItemProvider;
  signatureProvider: monaco.languages.SignatureHelpProvider;
  definitionProvider: monaco.languages.DefinitionProvider;
  renameProvider: monaco.languages.RenameProvider;
}

export function registerVbaLanguageProviders(
  deps: VbaLanguageProvidersDeps,
): VbaLanguageProvidersResult {
  const { bridge, lenses, scheduleOutlineRefresh } = deps;

  // Completions come from the host's engine: the analyzer that verified the Excel object model
  // decides what a receiver offers, and the page only renders the answer. Triggered on the dot
  // for member access, and by ordinary typing for identifiers and keywords.
  //
  // Engine requests are offset-only against the HOST-ACTIVE module (decision 12), so every
  // provider answers only for its model. A background group's model gets no engine answers -
  // honest, where an answer computed against the wrong module's text would not be.
  const completionProvider: monaco.languages.CompletionItemProvider = {
    triggerCharacters: [".", ",", "(", "=", " ", "+", "#", "["],
    provideCompletionItems: async (model, position, context, token) => {
      const immediate = isImmediateModel(model);
      if (!immediate && model !== bridge.hostActiveModel()) {
        return { suggestions: [] };
      }

      const linePrefix = model.getLineContent(position.lineNumber).slice(0, position.column - 1);
      if (isLineContinuationCursor(linePrefix)) {
        return { suggestions: [] };
      }

      const triggerCharacter =
        context.triggerKind === monaco.languages.CompletionTriggerKind.TriggerCharacter
          ? context.triggerCharacter
          : undefined;
      if (triggerCharacter && shouldSkipAutoTrigger(linePrefix, triggerCharacter)) {
        return { suggestions: [] };
      }

      const snapshot = captureCompletionRequestSnapshot(model, position, immediate);
      // The Immediate entry line is answered in the scope it will run in (#97).
      const items = immediate
        ? await bridge.requestImmediateCompletions(
            model.getValue(),
            model.getOffsetAt(position),
            triggerCharacter,
          )
        : await bridge.requestCompletions(model.getOffsetAt(position), triggerCharacter);
      if (
        token.isCancellationRequested ||
        !isCompletionResponseStillApplicable(model, bridge.hostActiveModel(), snapshot)
      ) {
        return { suggestions: [] };
      }
      const { range } = snapshot;
      const bracketedRange =
        model.getLineContent(range.startLineNumber)[range.startColumn - 1] === "[";
      const incomplete =
        snapshot.tokenPrefixAtRequest.length === 0 &&
        Boolean(triggerCharacter && triggerCharacter !== "." && triggerCharacter !== "[");

      // A completion that cannot be typed is not a completion - `_CodeName` under ThisWorkbook
      // inserted a line the VBE refuses outright (the owner, 2026-08-30). The page filtered on
      // the leading underscore for one day; xlide_vscode#56 then gave the model the type
      // library's own hidden attribute and the analyzer's completion declines those members
      // itself, so the convention-keyed stopgap retired in favour of the real mechanism. The
      // behaviour stays pinned in language-features.mjs: if the upstream filter ever loses its
      // data, the gate goes red rather than the menu going wrong.
      return {
        suggestions: items.map((item) => toSuggestion(item, range, bracketedRange)),
        ...(incomplete ? { incomplete: true } : {}),
      };
    },
  };

  monaco.languages.registerCompletionItemProvider(VBA_LANGUAGE_ID, completionProvider);
  registerTestDirectiveCompletion(VBA_LANGUAGE_ID);
  // The developer's own snippets (#256), offered beside whatever the engine answers.
  registerSnippetCompletion(VBA_LANGUAGE_ID, isImmediateModel);

  // Client-side 32-entry LRU hover cache keyed by (uri, model version, analysis epoch).
  // Cleared whenever analysis semantics move so repeated hovers over the same symbol answer in 0ms.
  const HOVER_CACHE_MAX = 32;
  let hoverAnalysisEpoch = 0;
  interface HoverCacheEntry {
    key: string;
    start: number;
    end: number;
    hover: HostHoverPayload;
  }
  const hoverCache: HoverCacheEntry[] = [];
  const lookupHoverCache = (key: string, offset: number): HostHoverPayload | undefined => {
    for (let i = 0; i < hoverCache.length; i++) {
      const entry = hoverCache[i]!;
      // Half-open [start, end) matching Monaco's exclusive end offset so adjacent operators/dots
      // at offset === entry.end never inherit the preceding token's hover.
      if (entry.key === key && offset >= entry.start && offset < entry.end) {
        if (i > 0) {
          hoverCache.splice(i, 1);
          hoverCache.unshift(entry);
        }
        return entry.hover;
      }
    }
    return undefined;
  };
  const storeHoverCache = (key: string, hover: HostHoverPayload): void => {
    if (hover.end <= hover.start) {
      return;
    }
    hoverCache.unshift({ key, start: hover.start, end: hover.end, hover });
    if (hoverCache.length > HOVER_CACHE_MAX) {
      hoverCache.length = HOVER_CACHE_MAX;
    }
  };

  // Hovers come from the same engine: the identifier under the cursor described by its
  // declaration line, its origin, and its documentation. The signature renders as VBA code, the
  // way the extension renders it.
  const hoverProvider: monaco.languages.HoverProvider = {
    provideHover: async (model, position, token) => {
      if (token.isCancellationRequested) {
        return null;
      }

      if (isImmediateModel(model)) {
        // Quick info on the entry line, from the scope the line will run in (#97). The span is
        // the host's, mapped back into the line.
        const version = model.getVersionId();
        const hover = await bridge.requestImmediateHover(
          model.getValue(),
          model.getOffsetAt(position),
        );
        if (
          !hover ||
          model.isDisposed() ||
          token.isCancellationRequested ||
          model.getVersionId() !== version
        ) {
          return null;
        }
        const start = model.getPositionAt(hover.start);
        const end = model.getPositionAt(hover.end);
        const contents: monaco.IMarkdownString[] = [
          { value: "```vba\n" + hover.signature + "\n```" },
        ];
        if (hover.details.length > 0) {
          contents.push({ value: hover.details.join("  \n") });
        }
        if (hover.documentation) {
          contents.push({ value: hover.documentation });
        }
        return {
          range: new monaco.Range(start.lineNumber, start.column, end.lineNumber, end.column),
          contents,
        };
      }

      if (model !== bridge.hostActiveModel()) {
        return null;
      }

      // What the debugger says this is worth, when execution is stopped in this module.
      //
      // First in the hover and answered even when the analyzer has nothing: while stopped, the
      // value is the thing being looked for, and a local has no declaration the analyzer would
      // describe anyway. This is the reading the Locals panel is already showing, asked about
      // one name instead of all of them.
      const inBreak = bridge.isInBreakMode();
      const lineText = model.getLineContent(position.lineNumber);
      const word = model.getWordAtPosition(position);
      const precededByDot =
        word !== null && word.startColumn > 1 && lineText[word.startColumn - 2] === ".";
      const live =
        word && !precededByDot ? bridge.localValue(model, word.word, position.lineNumber) : null;

      // Client-side pre-gate: when the cursor is not on an identifier and there is no live debug
      // value, only lines with `@` (attribute/comment annotations), `"` (macro-name strings),
      // `$` (string-function suffix such as `Left$`), `#` (conditional compilation directives), or
      // Break-Mode `(` (literal array subscripts like `myarray(0, 0)`) can resolve a hover.
      if (!word && !live) {
        if (
          !lineText.includes("@") &&
          !lineText.includes('"') &&
          !lineText.includes("$") &&
          !lineText.includes("#") &&
          !(inBreak && lineText.includes("("))
        ) {
          return null;
        }
      }

      const watchFromHoverLink = (range: monaco.IRange): monaco.IMarkdownString => {
        const args = encodeURIComponent(
          JSON.stringify([
            range.startLineNumber,
            range.startColumn,
            range.endLineNumber,
            range.endColumn,
          ]),
        );
        return {
          value: `[${uiT("ui.vbide.shell.watchAddTitle")}](command:xlide.watch.quickFromHover?${args})`,
          isTrusted: { enabledCommands: ["xlide.watch.quickFromHover"] },
        };
      };

      const offset = model.getOffsetAt(position);
      const version = model.getVersionId();
      const cacheKey = `${model.uri.toString()}@${version}#${hoverAnalysisEpoch}`;
      // Skip the static hover cache during Break Mode so stepping (F8) always queries fresh
      // runtime values from the host (which caches per-step internally).
      const cached = inBreak ? undefined : lookupHoverCache(cacheKey, offset);
      let hover: HostHoverPayload | null;
      if (cached !== undefined) {
        hover = cached;
      } else {
        hover = await bridge.requestHover(offset);
        if (
          model.isDisposed() ||
          token.isCancellationRequested ||
          model.getVersionId() !== version ||
          model !== bridge.hostActiveModel()
        ) {
          return null;
        }
        // Only cache non-null static answers outside Break Mode that match the current model
        // version and analysis epoch (never poison the cache with null or step-specific values).
        const nowKey = `${model.uri.toString()}@${model.getVersionId()}#${hoverAnalysisEpoch}`;
        if (!inBreak && hover && !hover.liveValue && nowKey === cacheKey) {
          storeHoverCache(cacheKey, hover);
        }
      }

      if (!hover) {
        if (live && word) {
          const wordRange = new monaco.Range(
            position.lineNumber,
            word.startColumn,
            position.lineNumber,
            word.endColumn,
          );
          return {
            range: wordRange,
            contents: [
              {
                value:
                  "```vba\n" + formatHoverLiveValue(word.word, live.value, live.kind) + "\n```",
              },
              watchFromHoverLink(wordRange),
            ],
          };
        }
        return null;
      }

      const start = model.getPositionAt(hover.start);
      const end = model.getPositionAt(hover.end);
      const hoverRange = new monaco.Range(
        start.lineNumber,
        start.column,
        end.lineNumber,
        end.column,
      );
      const contents: monaco.IMarkdownString[] = [];

      const nonValueStatic =
        /^(?:(?:Public|Private|Friend|Global|Static|Declare|PtrSafe)\s+)*(?:Sub|Function|Method|Event|Type|Enum|Class|Module|Interface|Keyword|Property\s+(?:Let|Set))\b/i.test(
          hover.signature.trim(),
        );
      const liveExpr = hover.liveValue
        ? (hover.liveExpression ?? word?.word ?? "")
        : nonValueStatic
          ? ""
          : (word?.word ?? "");
      const liveVal = hover.liveValue ?? (nonValueStatic ? null : (live?.value ?? null));
      const liveKind = hover.liveValue ? "" : (live?.kind ?? "");
      if (liveVal !== null && liveExpr.length > 0) {
        contents.push({
          value: "```vba\n" + formatHoverLiveValue(liveExpr, liveVal, liveKind) + "\n```",
        });
        if (inBreak) {
          contents.push(watchFromHoverLink(hoverRange));
        }
      }

      if (hover.signature.length > 0) {
        contents.push({ value: "```vba\n" + hover.signature + "\n```" });
      }

      if (hover.details.length > 0) {
        contents.push({ value: hover.details.join("  \n") });
      }

      if (hover.documentation) {
        contents.push({ value: hover.documentation });
      }

      if (contents.length === 0) {
        return null;
      }

      return {
        range: hoverRange,
        contents,
      };
    },
  };

  monaco.editor.registerCommand(
    "xlide.watch.quickFromHover",
    (_accessor, startLine?: number, startCol?: number, endLine?: number, endCol?: number) => {
      const editor = bridge.workspace?.activeEditor?.();
      const model = editor?.getModel() ?? null;
      if (
        editor &&
        model &&
        model === bridge.hostActiveModel() &&
        typeof startLine === "number" &&
        typeof startCol === "number" &&
        typeof endLine === "number" &&
        typeof endCol === "number" &&
        startLine >= 1 &&
        endLine >= startLine
      ) {
        editor.setSelection(new monaco.Selection(startLine, startCol, endLine, endCol));
        bridge.announceCaret(true);
      }
      bridge.runCommand({
        id: "addWatchAtCursor",
        target: "host",
      });
    },
  );
  monaco.languages.registerHoverProvider(VBA_LANGUAGE_ID, hoverProvider);

  // Go to definition, across the modules of one project and never past it.
  //
  // Nothing but an answer comes out of here. Every command that asks - F12, Ctrl+click, Shift+F2,
  // and Peek Definition - comes through this one provider, and it cannot tell which is asking, so
  // acting on the answer here means acting the same way for all of them. Peek asked and was
  // taken to the definition instead (the developer, 2026-08-07). Going anywhere is the opener's
  // job, below.
  const definitionProvider: monaco.languages.DefinitionProvider = {
    provideDefinition: async (model, position) => {
      if (model !== bridge.hostActiveModel()) {
        return null;
      }

      const found = await bridge.requestNavigation(model.getOffsetAt(position), false);
      if (found.length === 0) {
        const status = bridge.analysisStatus();
        if (status === "unavailable") {
          const base = uiT("ui.vbide.host.pq.engineNotRunning");
          const detail = bridge.analysisStatusDetail();
          bridge.shell?.notify(detail ? `${base} (${detail})` : base);
        } else if (status === "starting" || status === "restarting") {
          bridge.shell?.notify(uiT("ui.vbide.problems.engineStarting"));
        }
        return [];
      }

      // The text is fetched before the answer is given, for any module the page does not already
      // hold. Peek draws each result by resolving it to a MODEL, and the page holds a module's
      // text once it has been ACTIVATED - not because its pane is open - so peeking into a module
      // nobody had opened drew an empty window (2026-08-07). Asked for without activating
      // anything, which is what makes a peek a peek.
      await Promise.all(
        found
          .filter((location) => !bridge.modelForLocation(location))
          .map((location) => bridge.ensureDocument(location.module, location.project ?? null)),
      );

      return toEditorLocations(bridge, found);
    },
  };

  monaco.languages.registerDefinitionProvider(VBA_LANGUAGE_ID, definitionProvider);

  // And where a location in another module is opened.
  //
  // The standalone editor's own open handler answers only for the model already attached to the
  // editor that asked; for every other document it returns null and the jump silently does not
  // happen. This is the seam the editor offers for exactly that, and the host fills it: the host
  // owns the modules, including the ones with no tab, so it opens the module, brings its group
  // forward and places the caret - the same path the tree and the references list already take.
  //
  // The answer MUST be true. Anything else is read as "not handled" and falls through to the
  // built-in handler, which then fails, so a navigation that worked reads as one that did nothing.
  monaco.editor.registerEditorOpener({
    openCodeEditor: (source, resource, selectionOrPosition) => {
      // The asking editor's own model stays the editor's business: moving within one module is a
      // move, and routing it through the host would make it a round trip that ends where it began.
      if (source.getModel()?.uri.toString() === resource.toString()) {
        return false;
      }

      const target = offeredTargets.get(resource.toString());
      if (!target) {
        return false;
      }

      const at =
        selectionOrPosition === undefined
          ? { lineNumber: target.line, column: target.column }
          : "lineNumber" in selectionOrPosition
            ? { lineNumber: selectionOrPosition.lineNumber, column: selectionOrPosition.column }
            : {
                lineNumber: selectionOrPosition.startLineNumber,
                column: selectionOrPosition.startColumn,
              };

      bridge.navigate(target.module, at.lineNumber, at.column, false, target.project ?? undefined);
      return true;
    },
  });

  // No reference provider is registered, deliberately.
  //
  // Registering one buys the editor's own Go to References and Peek References, and both draw
  // their results by resolving each one to a MODEL - which this surface only has for modules with
  // a tab open. So the use in a module nobody has opened, the one worth being shown, is the one
  // they cannot draw: the editor's window showed 3 of the 4 uses xlide's list showed (the
  // developer, 2026-08-06). Find All References below answers the same question over the same
  // engine answers, and renders the line the host sends, so an unopened module lists like any
  // other.
  //
  // Leaving the provider unregistered is also what takes those two commands off the right-click
  // menu and off Shift+F12: both are gated on there being a reference provider at all, so the
  // menu has no entry to duplicate and the key is free for xlide's (the developer, 2026-08-07).

  // Rename, across every module of the project that uses the symbol, whether its tab is open or
  // not (the developer, 2026-08-06).
  //
  // The HOST does the renaming, so this returns no edits. A module with no tab has no model to
  // edit, and those are exactly the ones a rename must not miss - so the work goes where the
  // modules are, and the open tabs are refreshed by the ordinary document sync that follows.
  const renameProvider: monaco.languages.RenameProvider = {
    resolveRenameLocation: (
      model,
      position,
    ): monaco.languages.RenameLocation & monaco.languages.Rejection => {
      if (model !== bridge.hostActiveModel()) {
        bridge.traceNotHostActive("rename", model);
        return {
          range: emptyRangeAt(position),
          text: "",
          rejectReason: uiT("ui.vbide.rename.activeModuleOnly"),
        };
      }

      const word = model.getWordAtPosition(position);
      if (!word) {
        return {
          range: emptyRangeAt(position),
          text: "",
          rejectReason: uiT("ui.vbide.rename.noSymbol"),
        };
      }

      return {
        range: new monaco.Range(
          position.lineNumber,
          word.startColumn,
          position.lineNumber,
          word.endColumn,
        ),
        text: word.word,
      };
    },
    provideRenameEdits: async (model, position, newName) => {
      if (model !== bridge.hostActiveModel()) {
        bridge.traceNotHostActive("rename", model);
        return { edits: [], rejectReason: uiT("ui.vbide.rename.activeModuleOnly") };
      }

      const answer = await bridge.requestRename(model.getOffsetAt(position), newName);
      if (answer.refused) {
        return { edits: [], rejectReason: localizeHostMessage(answer.refused, uiT) };
      }

      bridge.shell?.notify(renameSummary(answer, newName));
      return { edits: [] };
    },
  };

  monaco.languages.registerRenameProvider(VBA_LANGUAGE_ID, renameProvider);

  // The lenses' provider and the three commands a lens can carry. See lenses.ts.
  lenses.install(VBA_LANGUAGE_ID);

  // Semantic colouring, over the grammar rather than instead of it. The grammar already paints
  // the project's words from the lists project/open hands it; what it cannot do is tell a class
  // from an enum from a user-defined type, tell a host global from a local that shadows its
  // name, or know that a form's designer declares controls whose method calls should paint as
  // calls (xlide_vscode#20). Those need the analysis, and this is where it arrives.
  //
  // AND WHERE IT REFRESHES. Monaco re-queries tokens on edits and on this event, nothing else -
  // so a query that raced the project seed painted a form's control methods plain and STAYED
  // that way in an untouched module (caught 2026-08-19: NameBox.SetFocus blue while its hover
  // said "TextBox method"; reloading painted it). Diagnostics arriving is the analysis saying
  // something moved, debounced so a pass burst costs one re-query of the visible models.
  /** Token sets turned away for describing some other text. Read through the dev surface. */
  let semanticMisfits = 0;
  reportSemanticMisfits(() => semanticMisfits);

  const semanticRefresh = new monaco.Emitter<void>();
  let semanticRefreshTimer: ReturnType<typeof setTimeout> | undefined;
  bridge.semanticsMayHaveMoved = () => {
    // A use added or taken away anywhere in the project changes a count here, and the analysis
    // moving is the only word of it this page gets.
    hoverAnalysisEpoch++;
    hoverCache.length = 0;
    lenses.analysisMoved();
    scheduleOutlineRefresh();
    deps.refreshExplorerOutline?.();
    clearTimeout(semanticRefreshTimer);
    semanticRefreshTimer = setTimeout(() => semanticRefresh.fire(), 250);
  };

  monaco.languages.registerDocumentSemanticTokensProvider(VBA_LANGUAGE_ID, {
    onDidChange: semanticRefresh.event,
    getLegend: () => ({
      tokenTypes: SEMANTIC_TOKEN_TYPES,
      tokenModifiers: SEMANTIC_TOKEN_MODIFIERS,
    }),
    provideDocumentSemanticTokens: async (model) => {
      // THE OFFSETS ARE ABSOLUTE, AND THE TEXT UNDER THEM CAN MOVE.
      //
      // A token is a character range into the text the ANALYSER was given, and it is mapped here
      // against the model as it stands. Those are the same text almost always and not always: the
      // page holds an edit until typing stops before writing it to the module, and an agent
      // writing through the api moves the module while the analysis of the previous version is
      // still in flight. When they differ, every offset lands somewhere that means nothing - and
      // it does not look like an error, it looks like the colours have come apart. The owner
      // caught it mid-write and called it exactly that: "colors are glitched". Measured on the
      // spot: a comment painted as five spans in two colours, breaking at "Idemp|otent" and
      // "the ol|d on|e", the fragments in the colour of a type.
      const askedAt = model.getVersionId();
      const tokens = await bridge.requestSemanticTokens(model, (candidate) =>
        tokensFitTheText(
          {
            positionAt: (offset) => model.getPositionAt(offset),
            lineAt: (lineNumber) => model.getLineContent(lineNumber),
          },
          candidate,
        ),
      );
      if (!tokens || model.isDisposed()) {
        // Null keeps what is already painted. Returning an empty set would strip the colouring
        // from a module whose analysis merely took too long.
        return null;
      }

      if (model.getVersionId() !== askedAt) {
        // The text moved out from under the answer. Monaco re-queries on the edit that moved it,
        // so the right colouring is already on its way; painting this one first would put the
        // wrong colours on screen for exactly as long as it takes to be corrected.
        return null;
      }

      const fits = tokensFitTheText(
        {
          positionAt: (offset) => model.getPositionAt(offset),
          lineAt: (lineNumber) => model.getLineContent(lineNumber),
        },
        tokens,
      );

      if (!fits) {
        semanticMisfits += 1;
        return null;
      }

      // The editor's wire format: five numbers per token, each row relative to the row before.
      const data = new Uint32Array(tokens.length * 5);
      let previousLine = 1;
      let previousColumn = 1;
      let at = 0;

      for (const token of tokens) {
        const start = model.getPositionAt(token.start);
        const end = model.getPositionAt(token.end);
        if (end.lineNumber !== start.lineNumber) {
          // A token the editor cannot express: its rows are single-line by construction.
          continue;
        }

        const typeIndex = SEMANTIC_TOKEN_TYPES.indexOf(token.type);
        if (typeIndex < 0) {
          continue;
        }

        data[at++] = start.lineNumber - previousLine;
        data[at++] =
          start.lineNumber === previousLine ? start.column - previousColumn : start.column - 1;
        data[at++] = end.column - start.column;
        data[at++] = typeIndex;
        data[at++] = modifierBits(token.modifiers);

        previousLine = start.lineNumber;
        previousColumn = start.column;
      }

      return { data: data.subarray(0, at) };
    },
    releaseDocumentSemanticTokens: () => {},
  });

  // Call tips, triggered the way the extension triggers them: the opening paren, the comma, and
  // the space, because VBA calls procedures without parentheses too.
  const signatureProvider: monaco.languages.SignatureHelpProvider = {
    signatureHelpTriggerCharacters: ["(", ",", " "],
    signatureHelpRetriggerCharacters: [",", "=", " "],
    provideSignatureHelp: async (model, position, token) => {
      const immediate = isImmediateModel(model);
      if (!immediate && model !== bridge.hostActiveModel()) {
        return null;
      }

      const linePrefix = model.getLineContent(position.lineNumber).slice(0, position.column - 1);
      if (linePrefix.trim().length === 0 || linePrefixIsInComment(linePrefix)) {
        return null;
      }

      const version = model.getVersionId();
      const info = immediate
        ? await bridge.requestImmediateSignatureHelp(model.getValue(), model.getOffsetAt(position))
        : await bridge.requestSignatureHelp(model.getOffsetAt(position));
      if (
        !info ||
        token.isCancellationRequested ||
        model.isDisposed() ||
        model.getVersionId() !== version
      ) {
        return null;
      }

      const docParts: string[] = [];
      if (info.details && info.details.length > 0) {
        docParts.push(info.details.join("  \n"));
      }
      if (info.documentation) {
        docParts.push(info.documentation);
      }
      const combinedDoc = docParts.join("\n\n");

      const signature: monaco.languages.SignatureInformation = {
        label: info.label,
        parameters: info.parameters.map((parameter) => ({
          label: parameter.label,
          ...(parameter.documentation ? { documentation: { value: parameter.documentation } } : {}),
        })),
        ...(combinedDoc ? { documentation: { value: combinedDoc } } : {}),
      };

      return {
        value: {
          signatures: [signature],
          activeSignature: 0,
          activeParameter: info.activeParameter,
        },
        dispose: () => {},
      };
    },
  };

  monaco.languages.registerSignatureHelpProvider(VBA_LANGUAGE_ID, signatureProvider);

  return {
    hoverProvider,
    completionProvider,
    signatureProvider,
    definitionProvider,
    renameProvider,
  };
}
