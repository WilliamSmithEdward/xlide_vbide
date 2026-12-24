import type * as monaco from "monaco-editor";
import * as monacoApi from "monaco-editor/editor/editor.api.js";

import { extractDialogProbe } from "../extractdialog.js";
import { saveSnippets, snippetProblem, snippets, type Snippet } from "../snippets.js";
import type { DevSurfaceParts } from "../devsurfaceTypes.js";
import {
  EMPTY_CONTEXT,
  NO_CANCEL,
  flag,
  positionFrom,
  waitForExtractDialog,
  type ActionMap,
} from "./shared.js";

export function createLanguageActions(parts: DevSurfaceParts): ActionMap {
  const { workspace, bridge } = parts;

  return {
    /*
     * THE LANGUAGE FEATURES, asked the way the EDITOR asks them.
     *
     * Each calls the very provider object monaco calls, with the arguments monaco passes. That
     * is deliberate and it is the whole point: every one of these providers begins by refusing
     * to answer for anything but the host-active module, and an api that skipped that gate would
     * answer for a module the developer's editor stays silent on.
     *
     * The first version DID skip it, calling the bridge request underneath, and it reported
     * hover healthy through an entire session in which hover was dead on screen because the host
     * believed no module was active (2026-08-08). The coverage agreed with the code and
     * disagreed with the product.
     *
     * An api action must report what the same action through the UI would; where it cannot, it
     * says so.
     */

    hover: async (args) => {
      const where = positionFrom(workspace, args);
      if (!where) {
        return { did: false, detail: "nothing open, or no such word" };
      }

      const found = await parts.providers.hover.provideHover(
        where.model,
        where.position,
        NO_CANCEL,
        EMPTY_CONTEXT,
      );
      return {
        did: Boolean(found),
        detail: found ? "hover answered" : "the editor would show nothing here",
        data: found ?? null,
      };
    },

    completions: async (args) => {
      const where = positionFrom(workspace, args);
      if (!where) {
        return { did: false, detail: "nothing open, or no such word" };
      }

      const answer = await parts.providers.completion.provideCompletionItems(
        where.model,
        where.position,
        {
          triggerKind: args.trigger === undefined ? 0 : 1,
          triggerCharacter: args.trigger === undefined ? undefined : String(args.trigger),
        } as never,
        NO_CANCEL,
      );

      const items = answer?.suggestions ?? [];
      return {
        did: items.length > 0,
        detail: `${items.length} completion(s)`,
        data: items.map((one) => ({ label: one.label, kind: one.kind, detail: one.detail })),
      };
    },

    signature: async (args) => {
      const where = positionFrom(workspace, args);
      if (!where) {
        return { did: false, detail: "nothing open, or no such word" };
      }

      const answer = await parts.providers.signature.provideSignatureHelp(
        where.model,
        where.position,
        NO_CANCEL,
        { triggerKind: 1, isRetrigger: false } as never,
      );

      return {
        did: Boolean(answer),
        detail: answer ? "signature help answered" : "the editor would show nothing here",
        data: answer?.value ?? null,
      };
    },

    /**
     * The developer's code snippets (#256): the list, a new list, or one accepted in the editor.
     *
     * With nothing it answers the list. `set` takes a JSON array of `{keyword, description,
     * body}` and saves it under the rules the dialog saves by, refusing the whole list when one
     * entry breaks them. `accept` types a keyword at the caret, asks for the completion list,
     * and accepts the keyword's row, which is what a developer does: it answers `did: false`
     * when the list never offers that keyword, so a snippet that is stored and not offered
     * cannot pass. The dialog itself opens with `act("toolbar", {command: "openSnippets"})`.
     */
    snippets: async (args) => {
      if (args.set !== undefined) {
        let wanted: unknown;
        try {
          wanted = JSON.parse(String(args.set));
        } catch {
          return { did: false, detail: "set is not JSON" };
        }

        if (!Array.isArray(wanted)) {
          return { did: false, detail: "set is a JSON array of {keyword, description, body}" };
        }

        const next: Snippet[] = [];
        for (const one of wanted as Record<string, unknown>[]) {
          const snippet: Snippet = {
            keyword: String(one?.keyword ?? "").trim(),
            description: String(one?.description ?? "").trim(),
            body: String(one?.body ?? "").replace(/\r\n?/g, "\n"),
          };
          const wrong = snippetProblem(snippet, next);
          if (wrong) {
            return { did: false, detail: `${snippet.keyword || "(no keyword)"}: ${wrong}` };
          }
          next.push(snippet);
        }

        saveSnippets(next);
        return { did: true, detail: `${next.length} snippet(s) saved`, data: { snippets: next } };
      }

      if (args.accept !== undefined) {
        const keyword = String(args.accept);
        const editor = workspace.activeEditor();
        editor.focus();
        editor.trigger("keyboard", "type", { text: keyword });
        editor.trigger("api", "editor.action.triggerSuggest", {});

        // The list as it is drawn, because that is what a developer picks from.
        const focusedRow = (): string | null => {
          const row = editor
            .getContainerDomNode()
            .querySelector(".suggest-widget.visible .monaco-list-row.focused .label-name");
          return row?.textContent ?? null;
        };

        let focused: string | null = null;
        for (let waited = 0; waited < 3000 && focused !== keyword; waited += 50) {
          await new Promise((resolve) => setTimeout(resolve, 50));
          focused = focusedRow();
        }

        if (focused !== keyword) {
          editor.trigger("api", "hideSuggestWidget", {});
          return {
            did: false,
            detail:
              focused === null
                ? `the completion list did not open for ${keyword}`
                : `the completion list put ${focused} first, not ${keyword}`,
          };
        }

        editor.trigger("api", "acceptSelectedSuggestion", {});
        return { did: true, detail: `accepted the snippet ${keyword}` };
      }

      const list = snippets();
      return { did: true, detail: `${list.length} snippet(s)`, data: { snippets: list } };
    },

    /** The analyzer rule catalog as the RULES MODAL fetches it, through the same bridge call. */
    analysisRules: async () => {
      const answer = await bridge.requestAnalysisRules();
      if (!answer) {
        return { did: false, detail: "no catalog answer (engine down, or the request timed out)" };
      }

      return {
        did: true,
        detail: `${answer.rules.length} rule(s), ${Object.keys(answer.overrides).length} override(s)`,
        data: {
          offable: answer.rules.filter((rule) => rule.allowed.includes("off")).length,
          overrides: answer.overrides,
          sample: answer.rules.slice(0, 3).map((rule) => rule.code),
        },
      };
    },

    /**
     * The fixes the Problems pane's right-click carries for a finding - the same list the menu
     * builds, without the menu - and, with `title`, runs the one named. `module`, `project`,
     * `line` and `column` name the finding as its row does.
     */
    problemFixes: async (args) => {
      const module = String(args.module ?? "");
      const project = args.project ? String(args.project) : null;
      const fixes = await parts.problemFixes(
        module,
        project,
        Number(args.line ?? 0),
        Number(args.column ?? 1),
      );
      if (fixes === null) {
        return { did: false, detail: `the page holds no text for ${module}` };
      }
      const titles = fixes.map((one) => one.title);
      if (args.title) {
        const fix = fixes.find((one) => one.title === String(args.title));
        if (!fix) {
          return { did: false, detail: `no fix titled ${String(args.title)}`, data: titles };
        }
        fix.run();
        return { did: true, detail: `ran ${fix.title}`, data: titles };
      }
      return { did: fixes.length > 0, detail: `${fixes.length} fix(es)`, data: titles };
    },

    quickFixes: async (args) => {
      const where = positionFrom(workspace, args);
      if (!where) {
        return { did: false, detail: "nothing open, or no such word" };
      }

      // The whole word, so a fix attached to an identifier is offered from anywhere inside it,
      // which is what the lightbulb does for a caret sitting in the middle of one.
      const word = where.model.getWordAtPosition(where.position);
      const range = word
        ? new monacoApi.Range(
            where.position.lineNumber,
            word.startColumn,
            where.position.lineNumber,
            word.endColumn,
          )
        : new monacoApi.Range(
            where.position.lineNumber,
            where.position.column,
            where.position.lineNumber,
            where.position.column,
          );

      const answer = await parts.providers.codeAction.provideCodeActions(
        where.model,
        range,
        { trigger: 1, only: undefined } as never,
        NO_CANCEL,
      );

      const actions = answer?.actions ?? [];
      // THE REFACTORINGS THE LIGHTBULB DECIDED AGAINST, each with the planner's reason, beside the
      // entries it shows. An absence alone cannot tell a refusal from a verdict that never came
      // back, and a check built on absence alone passes on a broken round trip.
      const withheld =
        (answer as { withheld?: { title: string; refused: string }[] } | null | undefined)
          ?.withheld ?? [];
      return {
        did: actions.length > 0,
        detail:
          `${actions.length} quick fix(es)` +
          (withheld.length > 0 ? `, ${withheld.length} withheld` : ""),
        data: actions.map((one) => ({
          title: one.title,
          kind: one.kind,
          isPreferred: one.isPreferred,
        })),
        withheld,
      };
    },

    /**
     * A language feature timed INSIDE the page, which is the only place the number is honest.
     *
     * Everything else measures across the door, and the door collects a promise by polling - so
     * an async route carries a floor of tens of milliseconds whatever the feature cost. That
     * floor is most of every figure taken from outside, and it hid a whole scaling curve behind
     * a flat line until it was noticed (2026-08-08).
     *
     * This runs the provider n times here and reports the distribution, so one door round trip
     * covers every sample and the door's cost is amortised to nothing. What comes back is what
     * the developer waits for: the page's own work plus the shim and the analyzer behind it,
     * with nothing of the harness in it.
     */
    timeFeature: async (args) => {
      const which = String(args.what ?? "hover");
      const runs = Math.max(1, Math.min(50, Number(args.n ?? 10)));
      const where = positionFrom(workspace, args);
      if (!where) {
        return { did: false, detail: "nothing open, or no such word" };
      }

      const call = {
        hover: () =>
          parts.providers.hover.provideHover(where.model, where.position, NO_CANCEL, EMPTY_CONTEXT),
        completions: () =>
          parts.providers.completion.provideCompletionItems(
            where.model,
            where.position,
            { triggerKind: 0 } as never,
            NO_CANCEL,
          ),
        definition: () =>
          parts.providers.definition.provideDefinition(where.model, where.position, NO_CANCEL),
        signature: () =>
          parts.providers.signature.provideSignatureHelp(where.model, where.position, NO_CANCEL, {
            triggerKind: 1,
            isRetrigger: false,
          } as never),
        // The lightbulb, which asks the engine about every refactoring the caret raises before it
        // shows anything - timed, so the cost of that question is a number and not a claim. It
        // reads the editor's own caret and selection, as the bulb does: place them first.
        codeActions: () => {
          const word = where.model.getWordAtPosition(where.position);
          const range = word
            ? new monacoApi.Range(
                where.position.lineNumber,
                word.startColumn,
                where.position.lineNumber,
                word.endColumn,
              )
            : new monacoApi.Range(
                where.position.lineNumber,
                where.position.column,
                where.position.lineNumber,
                where.position.column,
              );
          return parts.providers.codeAction.provideCodeActions(
            where.model,
            range,
            { trigger: 1, only: undefined } as never,
            NO_CANCEL,
          );
        },
      }[which];

      if (!call) {
        return {
          did: false,
          detail: `what must be hover, completions, definition, signature or codeActions; got ${which}`,
        };
      }

      const samples: number[] = [];
      let answered = 0;

      for (let run = 0; run < runs; run++) {
        const began = performance.now();
        const answer = await call();
        samples.push(Math.round((performance.now() - began) * 100) / 100);
        if (answer) {
          answered++;
        }
      }

      const ordered = [...samples].sort((a, b) => a - b);
      return {
        did: true,
        detail: `${which} x${runs}, ${answered} answered`,
        data: {
          what: which,
          runs,
          answered,
          minMs: ordered[0],
          medianMs: ordered[ordered.length >> 1],
          p95Ms: ordered[Math.min(ordered.length - 1, Math.floor(ordered.length * 0.95))],
          maxMs: ordered[ordered.length - 1],
          samplesMs: samples,
        },
      };
    },

    /**
     * Find All References, as the dialog lists them.
     *
     * The dialog is opened by the same lookup, so this cannot show a different set from what the
     * developer sees - which is the point of there being one function rather than two.
     */
    references: async (args) => {
      const where = positionFrom(workspace, args);
      if (!where) {
        return { did: false, detail: "nothing open, or no such word" };
      }

      const at = { line: where.position.lineNumber, column: where.position.column };

      // open=1 LEAVES THE DIALOG STANDING, which is what Shift+F12 does and what the data-only
      // default does not: the dialog's rendering is the feature (it draws a module with no tab
      // open, which monaco's peek cannot), so a lookup that returns rows and shows nothing
      // exercises everything except the thing the feature exists for. Both forms share one
      // referencesAt lookup, so the dialog cannot list a set the data form would not.
      if (flag(args.open, false)) {
        const opened = await parts.openReferences(at);
        return opened
          ? { did: true, detail: `the references dialog is open at ${at.line}:${at.column}` }
          : {
              did: false,
              detail: "the editor would not answer here; the host-active module is another",
            };
      }

      const answer = await parts.referencesAt(at);
      if (!answer) {
        return {
          did: false,
          detail: "the editor would not answer here; the host-active module is another",
        };
      }

      return {
        did: answer.found.length > 0,
        detail: `${answer.found.length} reference(s) to ${answer.word}`,
        data: answer.found,
      };
    },

    /**
     * Go to Definition, through the provider F12 goes through.
     *
     * Answers the locations the editor would navigate to, so a probe can assert WHERE without
     * moving the caret - which matters because moving it is what cancels a symbol-navigation
     * request in the first place (lessons, finding 10).
     */
    definition: async (args) => {
      const where = positionFrom(workspace, args);
      if (!where) {
        return { did: false, detail: "nothing open, or no such word" };
      }

      const found = await parts.providers.definition.provideDefinition(
        where.model,
        where.position,
        NO_CANCEL,
      );

      const locations = Array.isArray(found) ? found : found ? [found] : [];
      return {
        did: locations.length > 0,
        detail: `${locations.length} definition(s)`,
        data: locations.map((one) => ({
          uri: String((one as monaco.languages.Location).uri ?? ""),
          range: (one as monaco.languages.Location).range,
        })),
      };
    },

    /**
     * RENAME, the flagship, and the one feature here that rewrites the developer's code.
     *
     * It had no api at all until now: a change that edits every module using a symbol, across a
     * project, with nothing able to drive it but a hand on F2. `newName` is required, and the
     * answer carries the provider's own refusal when it declines - which is what the rename box
     * shows the developer, word for word.
     *
     * This DOES change state. It is the same call F2 makes, so what it leaves behind is what the
     * developer would have: the host applies the edits and the surface republishes. Undo it with
     * `undoRename`, which is the same path the editor's own Undo Rename takes.
     */
    rename: async (args) => {
      const newName = String(args.newName ?? "");
      if (!newName) {
        return { did: false, detail: "newName is required" };
      }

      const where = positionFrom(workspace, args);
      if (!where) {
        return { did: false, detail: "nothing open, or no such word" };
      }

      const answer = await parts.providers.rename.provideRenameEdits(
        where.model,
        where.position,
        newName,
        NO_CANCEL,
      );

      const refused = (answer as { rejectReason?: string } | null)?.rejectReason;
      return {
        did: !refused,
        detail: refused ?? `renamed to ${newName}`,
        data: { refused: refused ?? null },
      };
    },

    /**
     * INTRODUCE PARAMETER: `{line, column}` or `{word}` names a local, which becomes a parameter
     * of its procedure, and every call site is given what it used to be assigned.
     */
    introduceParameter: async (args) => {
      const where = positionFrom(workspace, args);
      if (!where) {
        return { did: false, detail: "nothing open, or no such word" };
      }

      const word = where.model.getWordAtPosition(where.position);
      if (!word) {
        return { did: false, detail: "there is no name at that position" };
      }

      const answer = await bridge.requestIntroduceParameter(
        where.model.getOffsetAt({
          lineNumber: where.position.lineNumber,
          column: word.startColumn,
        }),
      );

      return {
        did: !answer.refused,
        detail:
          answer.refused ??
          `${answer.parameter} is a parameter of ${answer.procedure}; ${answer.callSites} call site(s) pass ${answer.value}`,
        data: {
          parameter: answer.parameter,
          value: answer.value,
          procedure: answer.procedure,
          modules: answer.modules,
          callSites: answer.callSites,
          refused: answer.refused,
        },
      };
    },

    /**
     * MOVE TO MODULE: `{targetModule}` and a position inside the procedure to move.
     *
     * Driven through the editor action the menu runs and the dialog it opens, so a passing check
     * has proved the menu path. The answer names every module rewritten and how many qualified
     * call sites followed the procedure.
     */
    moveToModule: async (args) => {
      const editor = workspace.activeEditor();
      const model = editor.getModel();
      if (!model) {
        return { did: false, detail: "nothing is open" };
      }

      const target = args.targetModule === undefined ? "" : String(args.targetModule);
      if (!target) {
        return { did: false, detail: "targetModule is required" };
      }

      const where = positionFrom(workspace, args);
      if (where) {
        editor.setPosition(where.position);
      }

      editor.focus();
      await editor.getAction("xlide.moveToModule")?.run();

      const dialog = await waitForExtractDialog();
      if (!dialog) {
        return { did: false, detail: "the move dialog did not open" };
      }

      dialog.type(target);
      dialog.press("extract");

      const until = Date.now() + 20000;
      while (Date.now() < until) {
        await new Promise((settle) => setTimeout(settle, 50));
        const now = extractDialogProbe();
        if (!now) {
          return { did: true, detail: `moved into ${target}` };
        }

        const state = now.state();
        if (!state.busy && state.refused) {
          now.press("cancel");
          return { did: false, detail: state.refused, data: { refused: state.refused } };
        }
      }

      return { did: false, detail: "the move did not settle within 20s" };
    },

    /**
     * INLINE VARIABLE: `{line, column}` or `{word}` puts the caret on a name and inlines it.
     *
     * No dialog and nothing to name - what the variable stands for is already in the code - so
     * the answer is the host's, in the words the notification shows.
     */
    inlineVariable: async (args) => {
      const where = positionFrom(workspace, args);
      if (!where) {
        return { did: false, detail: "nothing open, or no such word" };
      }

      const word = where.model.getWordAtPosition(where.position);
      if (!word) {
        return { did: false, detail: "there is no name at that position" };
      }

      const answer = await bridge.requestInlineVariable(
        where.model.getOffsetAt({
          lineNumber: where.position.lineNumber,
          column: word.startColumn,
        }),
      );

      return {
        did: !answer.refused,
        detail:
          answer.refused ??
          `${answer.variable} is now ${answer.value}, in ${answer.replaced} use(s)`,
        data: {
          variable: answer.variable,
          value: answer.value,
          replaced: answer.replaced,
          refused: answer.refused,
        },
      };
    },

    /**
     * EXTRACT VARIABLE, driven the way a developer drives it.
     *
     * `{startLine, startColumn, endLine, endColumn, name}` selects that range - columns, because an
     * expression is part of a line - runs the editor action the menu runs, types the name into the
     * dialog and presses Extract. Without a range it uses whatever is selected.
     *
     * The type and the `Set` in the answer are the ANALYZER's, which is the whole reason this
     * refactoring waited on xlide_vscode#61.
     */
    extractVariable: async (args) => {
      const editor = workspace.activeEditor();
      const model = editor.getModel();
      if (!model) {
        return { did: false, detail: "nothing is open" };
      }

      if (args.startLine !== undefined) {
        const startLine = Number(args.startLine);
        const startColumn = Number(args.startColumn ?? 1);
        const endLine = Number(args.endLine ?? startLine);
        const endColumn = Number(args.endColumn ?? model.getLineMaxColumn(endLine));
        if (![startLine, startColumn, endLine, endColumn].every(Number.isFinite)) {
          return { did: false, detail: "that is not a range of this module" };
        }

        editor.setSelection(new monacoApi.Range(startLine, startColumn, endLine, endColumn));
      }

      const at = editor.getSelection();
      if (!at || at.isEmpty()) {
        return { did: false, detail: "nothing is selected; pass startLine and startColumn" };
      }

      editor.focus();
      await editor.getAction("xlide.extractVariable")?.run();

      const dialog = await waitForExtractDialog();
      if (!dialog) {
        return { did: false, detail: "the extract dialog did not open" };
      }

      if (args.name !== undefined) {
        dialog.type(String(args.name));
      }

      const named = dialog.state().name;
      dialog.press("extract");

      const until = Date.now() + 20000;
      while (Date.now() < until) {
        await new Promise((settle) => setTimeout(settle, 50));
        const now = extractDialogProbe();
        if (!now) {
          return { did: true, detail: `extracted ${named}` };
        }

        const state = now.state();
        if (!state.busy && state.refused) {
          now.press("cancel");
          return { did: false, detail: state.refused, data: { refused: state.refused } };
        }
      }

      return { did: false, detail: "the extraction did not settle within 20s" };
    },

    /**
     * ENCAPSULATE FIELD: `{fieldName}` puts a property pair in front of that module variable.
     *
     * No dialog and nothing to name - the property takes the variable's own name, which is what
     * keeps every use of it working - so the answer is the host's, in the words the notification
     * shows.
     */
    encapsulateField: async (args) => {
      const name = args.fieldName === undefined ? "" : String(args.fieldName);
      if (!name) {
        return { did: false, detail: "fieldName is required" };
      }

      const answer = await bridge.requestEncapsulateField(name);
      return {
        did: !answer.refused,
        detail: answer.refused ?? `${answer.field} is now a property over ${answer.backingField}`,
        data: {
          field: answer.field,
          backingField: answer.backingField,
          accessors: answer.accessors,
          refused: answer.refused,
        },
      };
    },

    /**
     * IMPLEMENT INTERFACE, through the editor action the right-click menu runs.
     *
     * `{interfaceName}` narrows it to one of the interfaces the class declares; without it, every
     * one. There is no dialog because there is nothing to name - the members belong to the
     * interface - so the answer is the host's, in the words the notification shows.
     */
    implementInterface: async (args) => {
      const editor = workspace.activeEditor();
      if (!editor.getModel()) {
        return { did: false, detail: "nothing is open" };
      }

      const named = args.interfaceName === undefined ? undefined : String(args.interfaceName);
      const answer = await bridge.requestImplementInterface(named);
      return {
        did: !answer.refused,
        detail:
          answer.refused ??
          `implemented ${answer.added.length} member(s) of ${answer.interfaces.join(", ")}`,
        data: { interfaces: answer.interfaces, added: answer.added, refused: answer.refused },
      };
    },

    /**
     * EXTRACT METHOD, driven the way a developer drives it rather than around the outside.
     *
     * `{startLine, endLine, name}` selects those lines, runs the editor action the right-click
     * menu and the lightbulb both run, types the name into the dialog that opens, and presses
     * Extract. Every one of those is the real control, so a check that passes here has proved
     * the menu path works and not merely that the host can extract when asked directly.
     *
     * The lines default to whatever is selected, so a probe that has already made a selection
     * can just name the procedure. The answer carries the refusal in the dialog's own words when
     * the extraction declines, which is what a developer would be reading.
     */
    extractMethod: async (args) => {
      const editor = workspace.activeEditor();
      const model = editor.getModel();
      if (!model) {
        return { did: false, detail: "nothing is open" };
      }

      const startLine = args.startLine === undefined ? undefined : Number(args.startLine);
      const endLine = args.endLine === undefined ? undefined : Number(args.endLine);
      if (startLine !== undefined && endLine !== undefined) {
        if (
          !Number.isFinite(startLine) ||
          !Number.isFinite(endLine) ||
          startLine < 1 ||
          endLine < startLine
        ) {
          return { did: false, detail: `${startLine}-${endLine} is not a range of lines` };
        }

        editor.setSelection(
          new monacoApi.Range(startLine, 1, endLine, model.getLineMaxColumn(endLine)),
        );
      }

      if (editor.getSelection()?.isEmpty() !== false) {
        return { did: false, detail: "nothing is selected; pass startLine and endLine" };
      }

      editor.focus();
      await editor.getAction("xlide.extractMethod")?.run();

      const dialog = await waitForExtractDialog();
      if (!dialog) {
        return { did: false, detail: "the extract dialog did not open" };
      }

      if (args.name !== undefined) {
        dialog.type(String(args.name));
      }

      const named = dialog.state().name;
      dialog.press("extract");

      // Settled means the dialog closed (it worked) or it is showing why it did not. Polled
      // rather than slept: the host round trip is a write to a module and can take a moment.
      const until = Date.now() + 20000;
      while (Date.now() < until) {
        await new Promise((settle) => setTimeout(settle, 50));
        const now = extractDialogProbe();
        if (!now) {
          return { did: true, detail: `extracted ${named}` };
        }

        const state = now.state();
        if (!state.busy && state.refused) {
          now.press("cancel");
          return { did: false, detail: state.refused, data: { refused: state.refused } };
        }
      }

      return { did: false, detail: "the extraction did not settle within 20s" };
    },

    /**
     * The extract dialog on its own, for a check about the DIALOG rather than the refactoring:
     * `{type}` puts a name in the field, `{press}` clicks extract or cancel. `ui.extract` is the
     * read side.
     */
    extractDialog: (args) => {
      const dialog = extractDialogProbe();
      if (!dialog) {
        return { did: false, detail: "the extract dialog is not open" };
      }

      if (args.type !== undefined) {
        dialog.type(String(args.type));
        return { did: true, detail: `typed ${args.type}` };
      }

      if (args.press !== undefined) {
        const control = String(args.press);
        return dialog.press(control)
          ? { did: true, detail: `${control} pressed` }
          : { did: false, detail: `no control named ${control}; use extract or cancel` };
      }

      return { did: false, detail: "nothing asked; pass type=<name> or press=extract|cancel" };
    },
  };
}
