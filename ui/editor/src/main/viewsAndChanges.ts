import * as monaco from "monaco-editor/editor/editor.api.js";
import type { EditorBridge } from "../bridge.js";
import { DesignerView } from "../designerview.js";
import {
  docKeyOf,
  historyShortOf,
  historyUriOf,
  isDesignFace,
  isHistoryFace,
  namesTheSameProject,
  type DocumentId,
} from "../documents.js";
import { addZoomActions } from "../editorzoom.js";
import { syncHighlightOccurrences } from "../highlightOccurrences.js";
import { localizeHostMessage } from "../hostmessagei18n.js";
import { uiT } from "../i18n.js";
import type { EditorSettings } from "../settings.js";
import type { Shell } from "../shell.js";
import { VBA_LANGUAGE_ID } from "../vba.js";
import type { Workspace } from "../workspace.js";

/*
 * A PAST VERSION'S TAB: a module's text at a commit, read-only, in an editor of its own.
 *
 * Host-listed with the face `history:<short>`, the way a designer tab is listed with `design`,
 * so the strip, the `ui` route and the host agree about it and it survives every republish.
 * The body is built on demand the first time the tab is shown and disposed when the host's
 * list drops it, through the same retain callback the designer views use.
 *
 * NOT through wireEditor. That would attach breakpoint toggling, typing automation, bookmarks,
 * host actions and the margin menu to text that is not the module's - and the model wears a
 * scheme of its own so that nothing else in the page mistakes it for the live document.
 */
export interface HistoryView {
  root: HTMLElement;
  editor: monaco.editor.IStandaloneCodeEditor;
  model: monaco.editor.ITextModel;
  shown(): void;
  layout(): void;
  dispose(): void;
}

export interface ViewsAndChangesDeps {
  bridge: EditorBridge;
  editorOptions: monaco.editor.IStandaloneEditorConstructionOptions;
  getWorkspace: () => Workspace | undefined;
  getShell: () => Shell | undefined;
  hasAnyDirtyPqDrafts: () => boolean;
}

export interface ViewsAndChangesController {
  designerViews: Map<string, DesignerView>;
  historyViews: Map<string, HistoryView>;
  renameProjectViews(oldProject: string, newProject: string): void;
  designerViewFor(id: DocumentId): DesignerView;
  designerViewByModule(module: string, project: string | null): DesignerView | null;
  historyViewFor(id: DocumentId): HistoryView;
  saveDirtyDesigners(): Promise<{ saved: string[]; refused: string[] }>;
  retainViews(openKeys: Set<string>): void;
  showViewBody(body: HTMLElement): void;
  runDesignerCommand(id: DocumentId, command: "undo" | "redo"): boolean;
  updateHistoryEditorOptions(options: monaco.editor.IEditorOptions): void;
  layoutAllViews(): void;
  highlightChanges(
    module: string,
    project: string | null,
    reveal: boolean,
  ): Promise<{ added: number; removed: number } | null>;
}

export function createViewsAndChanges(deps: ViewsAndChangesDeps): ViewsAndChangesController {
  const { bridge, editorOptions, getWorkspace, getShell, hasAnyDirtyPqDrafts } = deps;

  // The designer views, one per form, living as long as their tab does. The workspace mounts
  // a view's root into whichever group shows its tab; membership comes back from the host's
  // list through designerRetain, which is what disposes a view - a move between groups never
  // touches the host's list, so a move can never be mistaken for a close.
  const designerViews = new Map<string, DesignerView>();

  /**
   * Applies and saves every designer document holding unwritten edits, answering who was
   * saved and who refused. The two consumers are sync's export flush - the dialog's wrapper
   * here and the xlide api's pre-step through the designerSaveDirty act - so both doors ship
   * what is on screen, never the last save (decision 15's sibling rule; the Run command keeps
   * the same one).
   */
  const saveDirtyDesigners = async (): Promise<{ saved: string[]; refused: string[] }> => {
    const saved: string[] = [];
    const refused: string[] = [];
    for (const view of designerViews.values()) {
      if (!view.isDirty()) {
        continue;
      }

      const outcome = await view.saveNow();
      if (outcome !== null && !outcome.ok) {
        const reason = outcome.refused
          ? localizeHostMessage(outcome.refused, uiT)
          : uiT("ui.vbide.designer.updateFailed");
        refused.push(`${view.id.module}: ${reason}`);
      } else {
        saved.push(view.id.module);
      }
    }

    return { saved, refused };
  };

  const designerViewFor = (id: DocumentId): DesignerView => {
    const key = docKeyOf(id.module, id.project, id.face);
    let view = designerViews.get(key);
    if (!view) {
      view = new DesignerView(id, {
        request: () => bridge.requestFormMarkup(id.module, id.project ?? null),
        watch: (listener) => bridge.onFormMarkup(id.module, id.project ?? null, listener),
        apply: (markup) => bridge.applyFormMarkup(id.module, id.project ?? null, markup),
        watchApplied: (listener) =>
          bridge.onFormMarkupApplied(id.module, id.project ?? null, listener),
        dirtyChanged: (dirty) => getWorkspace()?.setFaceDirty(id, dirty),
        lint: (markup) => bridge.lintFormMarkup(id.module, id.project ?? null, markup),
        watchLint: (listener) => bridge.onFormMarkupLint(id.module, id.project ?? null, listener),
        // The language's own vocabulary, not this form's: the module travels only so the host
        // can describe the Form itself from a live one.
        requestVocabulary: () => bridge.requestFormMarkupVocabulary(id.module, id.project ?? null),
        watchVocabulary: (listener) => bridge.onFormMarkupVocabulary(listener),
        // The RAW File Save - "saveOnly" skips the host's designer branch, which is what
        // asked this view to apply in the first place; "save" here would loop forever. F5
        // comes back through "runOnly", the launch alone: the native editor never saves on
        // Run, and the save that used to ride here raised Save As over a never-saved
        // project, wedged it behind the modal form, and cancelling that dialog after the
        // form closed could take the host down (the owner, 2026-08-27).
        saveOrRun: (run) => {
          if (!run && hasAnyDirtyPqDrafts()) {
            bridge.powerQueryApplySaveRequested?.("", null);
            return;
          }
          bridge.runCommand({
            id: run ? "runOnly" : "saveOnly",
            target: "host",
          });
        },
        watchApplySave: (listener) =>
          bridge.onDesignerApplySave(id.module, id.project ?? null, listener),
        eventStub: (control) => {
          // The gesture ends IN the code half, focused on the Sub (the owner, 2026-08-19).
          // Marked BEFORE the request, and the reveal happens when the host's own caret
          // arrives with the stub's real line - a placeholder navigate raced that caret and
          // whoever landed last won (measured: 5ms apart, either order).
          bridge.expectStubReveal(id.module, id.project ?? null);
          bridge.designerEventStub(id.module, id.project ?? null, control);
        },
        selection: (control) => bridge.designerSelection(id.module, id.project ?? null, control),
        showDraftProperties: (component, kind, properties) => {
          getShell()?.setProperties(component, kind, properties);
        },
        zorder: (control, front) =>
          bridge.designerZOrder(id.module, id.project ?? null, control, front),
        viewCode: () => bridge.activateModule(id.module, id.project ?? undefined),
        setProperty: (control, property, value) =>
          bridge.designerSetProperty(id.module, id.project ?? null, control, property, value),
        // One setting posted from the page, which is the call every control in the settings
        // dialog makes: the grid's switch on the canvas is one more of them.
        changeSetting: (key, value) =>
          bridge.changeSetting(key as keyof EditorSettings, value as never),
        // Read at CALL time, not captured: `shell` is built after the views' factory is
        // declared, so binding it here would bind the undefined it holds now.
        handlers: () => bridge.requestOutline(id.module, id.project ?? undefined),
        // The handler is in this form's OWN code half, so the navigation names the same module.
        // It lands on the code face because a navigation takes the slot from a designer tab -
        // which is the fix that made clicking a Sub in the tree work at all.
        openHandler: (line) => bridge.navigate(id.module, line, 1, true, id.project ?? undefined),
        autoSize: (control) =>
          bridge.requestDesignerAutoSize(id.module, id.project ?? null, control),
        notify: (text) => {
          getShell()?.notify(text);
        },
      });
      designerViews.set(key, view);
    }
    return view;
  };

  const designerViewByModule = (module: string, project: string | null): DesignerView | null => {
    for (const view of designerViews.values()) {
      if (
        view.id.module.toLowerCase() === module.toLowerCase() &&
        (project === null || namesTheSameProject(view.id.project, project))
      ) {
        return view;
      }
    }
    return null;
  };

  const historyViews = new Map<string, HistoryView>();

  const historyViewFor = (id: DocumentId): HistoryView => {
    const key = docKeyOf(id.module, id.project, id.face);
    let view = historyViews.get(key);
    if (view) {
      return view;
    }

    const short = historyShortOf(id.face);
    const root = document.createElement("div");
    root.className = "history-view";
    root.dataset.module = id.module;
    root.dataset.project = id.project ?? "";
    root.dataset.short = short;

    const host = document.createElement("div");
    host.className = "history-editor";
    root.appendChild(host);

    const model = monaco.editor.createModel(
      "",
      VBA_LANGUAGE_ID,
      historyUriOf(id.module, id.project, short),
    );
    const editor = monaco.editor.create(host, {
      ...editorOptions,
      model,
      readOnly: true,
      domReadOnly: true,
      readOnlyMessage: {
        value: uiT("ui.vbide.scm.historyPastVersionMessage", { module: id.module, short }),
      },
      glyphMargin: false,
    });
    addZoomActions(editor);

    // The text arrives from the host, which reads it out of the repository; until it does, the
    // tab is an empty read-only editor rather than a spinner nobody asked for.
    void bridge
      .requestScm({
        action: "show",
        module: id.module,
        ref: short,
        ...(id.project ? { project: id.project } : {}),
      })
      .then((answer) => {
        if (model.isDisposed()) {
          return;
        }

        const text = typeof answer.text === "string" ? answer.text : null;
        model.setValue(
          text ??
            `' ${typeof answer.error === "string" ? localizeHostMessage(answer.error, uiT) : uiT("ui.vbide.scm.historyLoadFailed")}`,
        );
      });

    view = {
      root,
      editor,
      model,
      shown: () => editor.layout(),
      layout: () => editor.layout(),
      dispose: () => {
        editor.dispose();
        model.dispose();
        root.remove();
      },
    };
    historyViews.set(key, view);
    return view;
  };

  const showViewBody = (body: HTMLElement): void => {
    for (const view of designerViews.values()) {
      if (view.root === body) {
        view.shown();
        return;
      }
    }
    for (const view of historyViews.values()) {
      if (view.root === body) {
        view.shown();
        return;
      }
    }
  };

  // One membership signal for both kinds of page-built body: the keys carry the face, so a
  // designer's and a history tab's never collide, and each map keeps only what is still open.
  const retainViews = (openKeys: Set<string>): void => {
    for (const [key, view] of [...designerViews]) {
      if (!openKeys.has(key)) {
        designerViews.delete(key);
        view.dispose();
      }
    }
    for (const [key, view] of [...historyViews]) {
      if (!openKeys.has(key)) {
        historyViews.delete(key);
        view.dispose();
      }
    }
  };

  const runDesignerCommand = (id: DocumentId, command: "undo" | "redo"): boolean => {
    const view = designerViews.get(docKeyOf(id.module, id.project, id.face));
    if (!view) {
      return false;
    }
    if (command === "undo") {
      view.undo();
    } else {
      view.redo();
    }
    return true;
  };

  const updateHistoryEditorOptions = (options: monaco.editor.IEditorOptions): void => {
    for (const view of historyViews.values()) {
      view.editor.updateOptions(options);
      if (typeof options.selectionHighlight === "boolean") {
        syncHighlightOccurrences(view.editor, options.selectionHighlight);
      }
    }
  };

  // Automatic layout rides ResizeObserver and tracks the window live; the settle here is
  // only the safety net for a final frame the observer missed. It waits for the resize to
  // pause - running it per event doubled every layout of a drag, which read as latency and
  // churn (2026-08-05) - and a measure that finds nothing changed costs nothing.
  //
  // The live-resize class is the minimap's peace: its canvas repaints a frame behind the
  // layout that moved it, so during a drag its blocks were alternately stale, clipped, and
  // redrawn - a flicker at the right edge. Faded out while events stream and back in at
  // the settle, the same deliberate quiet native apps keep during a live resize.
  const layoutAllViews = (): void => {
    getWorkspace()
      ?.editors()
      .forEach((editor) => editor.layout());
    designerViews.forEach((view) => view.layout());
    historyViews.forEach((view) => view.layout());
  };

  let resizeSettled: ReturnType<typeof setTimeout> | undefined;
  window.addEventListener("resize", () => {
    document.body.classList.add("live-resize");
    clearTimeout(resizeSettled);
    resizeSettled = setTimeout(() => {
      layoutAllViews();
      document.body.classList.remove("live-resize");
    }, 150);
  });

  /*
   * THE PANE'S WAY INTO THE EDITOR: a summary row's click opens the module and paints its
   * since-accept changes on the lines themselves - green where lines arrived or changed, a red
   * top edge where lines left. Lives here because monaco lives here; the pane only asks.
   *
   * The decorations belong to ONE module at a time - painting a second module takes the first
   * one's paint away, so the highlights read as "what I just asked about" rather than slowly
   * wallpapering every open tab. They ride the model, so they move with edits and go with the
   * tab; a repaint is one summary-row click away.
   */
  let changePaint: {
    model: monaco.editor.ITextModel;
    ids: string[];
    editor: monaco.editor.IStandaloneCodeEditor | null;
    zones: string[];
    disposables: monaco.IDisposable[];
  } | null = null;

  const takeDownPaint = (): void => {
    if (!changePaint) {
      return;
    }

    const current = changePaint;
    changePaint = null;

    for (const disposable of current.disposables) {
      disposable.dispose();
    }

    if (!current.model.isDisposed()) {
      current.model.deltaDecorations(current.ids, []);
    }

    const ghosts = current.zones;
    if (ghosts.length > 0 && current.editor !== null) {
      try {
        current.editor.changeViewZones((zoner) => {
          for (const id of ghosts) {
            zoner.removeZone(id);
          }
        });
      } catch {
        // An editor torn down since takes its zones with it.
      }
    }
  };

  let changePaintSeq = 0;

  const highlightChanges = async (
    module: string,
    project: string | null,
    reveal: boolean,
  ): Promise<{ added: number; removed: number } | null> => {
    const seq = ++changePaintSeq;
    const answer = await bridge.requestChanges({
      action: "diff",
      since: "accept",
      module,
      ...(project ? { project } : {}),
    });
    if (seq !== changePaintSeq) {
      return null;
    }

    const rows =
      (answer.rows as
        | {
            leftNumber: number | null;
            rightNumber: number | null;
            left: string | null;
            kind: string;
          }[]
        | undefined) ?? [];

    if (reveal) {
      bridge.navigate(module, 1, 1, false, project ?? undefined);
    }

    // The model may still be opening when revealing; the navigate above is what asks for it.
    // Waited on rather than assumed, and bounded: a module that never arrives answers null,
    // not a hang. A quiet repaint takes whichever open model carries the module and NAVIGATES
    // NOWHERE - a module no longer open just takes its old paint down.
    const arrived = await new Promise<monaco.editor.ITextModel | null>((settle) => {
      const began = Date.now();
      const look = (): void => {
        if (seq !== changePaintSeq) {
          settle(null);
          return;
        }

        const ws = getWorkspace();
        const model = reveal
          ? (ws?.activeEditor().getModel() ?? null)
          : bridge.documents.get(module, project);
        const identity = model ? bridge.documents.idOf(model) : null;
        if (
          model &&
          identity &&
          identity.module.toLowerCase() === module.toLowerCase() &&
          (!project || namesTheSameProject(identity.project, project))
        ) {
          settle(model);
          return;
        }

        if (!reveal || Date.now() - began > 5000) {
          settle(null);
          return;
        }

        setTimeout(look, 50);
      };
      look();
    });

    if (seq !== changePaintSeq) {
      return null;
    }

    if (!arrived || arrived.isDisposed()) {
      takeDownPaint();
      return null;
    }

    const paint: monaco.editor.IModelDeltaDecoration[] = [];
    // A deleted line's CONTENT, not just a mark where it was (the owner, 2026-08-30: "possible
    // to show phantom lines that were removed?"). Consecutive deletions share one ghost block,
    // anchored after the last line that still exists above them.
    const phantoms: { after: number; lines: { number: number | null; text: string }[] }[] = [];
    let added = 0;
    let removed = 0;
    let lastRight = 0;
    for (const row of rows) {
      if ((row.kind === "added" || row.kind === "changed") && row.rightNumber) {
        added += 1;
        paint.push({
          range: new monaco.Range(row.rightNumber, 1, row.rightNumber, 1),
          options: {
            isWholeLine: true,
            className: "changes-line-added",
            // The scrollbar carries the map: a change out of sight is still findable.
            overviewRuler: {
              color: "rgba(63, 185, 80, 0.7)",
              position: monaco.editor.OverviewRulerLane.Left,
            },
          },
        });
      }

      if (row.kind === "removed" || row.kind === "changed") {
        removed += 1;
        if (row.kind === "removed") {
          const ghost = { number: row.leftNumber, text: row.left ?? "" };
          const last = phantoms[phantoms.length - 1];
          if (last && last.after === lastRight) {
            last.lines.push(ghost);
          } else {
            phantoms.push({ after: lastRight, lines: [ghost] });
          }
        }
      }

      if (row.rightNumber !== null && row.rightNumber > 0) {
        lastRight = row.rightNumber;
      }
    }

    const showing = monaco.editor.getEditors().find((one) => one.getModel() === arrived) as
      monaco.editor.IStandaloneCodeEditor | undefined;
    takeDownPaint();

    // Zones are per EDITOR, and a background tab's model has none showing it: painting its
    // ghosts onto whichever editor is active would float deleted lines into another module.
    // Decorations ride the model and wait for their tab; the ghosts wait for a paint that can
    // see its editor.
    const zoneIds: string[] = [];
    if (showing) {
      // The ghost lines follow the conventions inline diffs have settled on: the deleted text
      // readable at full strength on a red tint - not struck through, not greyed, because the
      // point is READING what left - with the OLD line number in the gutter where a line number
      // goes, in the editor's own measured type, aligned to the content edge. aria-hidden,
      // because it is a picture of absent text: the accessible reading is the diff pane's rows.
      const viewLine = showing.getDomNode()?.querySelector(".view-line");
      const typeface = viewLine ? getComputedStyle(viewLine).font : "";
      const layout = showing.getLayoutInfo();
      showing.changeViewZones((zoner) => {
        for (const ghost of phantoms) {
          const dom = document.createElement("div");
          dom.className = "changes-phantom";
          dom.setAttribute("aria-hidden", "true");
          if (typeface) {
            dom.style.font = typeface;
          }

          for (const line of ghost.lines) {
            const row = document.createElement("div");
            row.className = "changes-phantom-line";

            const number = document.createElement("span");
            number.className = "changes-phantom-number";
            number.style.width = `${Math.max(layout.contentLeft - 8, 0)}px`;
            number.textContent = line.number === null ? "" : String(line.number);

            const text = document.createElement("span");
            text.className = "changes-phantom-text";
            text.textContent = line.text.length > 0 ? line.text : " ";

            row.append(number, text);
            dom.appendChild(row);
          }

          zoneIds.push(
            zoner.addZone({
              afterLineNumber: ghost.after,
              heightInLines: ghost.lines.length,
              domNode: dom,
            }),
          );

          // The scrollbar's red mark for the deletion, carried by a zero-width decoration on the
          // line the ghost hangs from, so removals register on the map like additions do.
          const anchor = Math.min(Math.max(ghost.after, 1), arrived.getLineCount());
          paint.push({
            range: new monaco.Range(anchor, 1, anchor, 1),
            options: {
              overviewRuler: {
                color: "rgba(248, 81, 73, 0.7)",
                position: monaco.editor.OverviewRulerLane.Left,
              },
            },
          });
        }
      });
    }

    const disposables: monaco.IDisposable[] = [arrived.onWillDispose(() => takeDownPaint())];
    if (showing) {
      disposables.push(
        showing.onDidChangeModel(() => {
          if (showing.getModel() !== arrived) {
            takeDownPaint();
          }
        }),
        showing.onDidDispose(() => takeDownPaint()),
      );
    }
    changePaint = {
      model: arrived,
      ids: arrived.deltaDecorations([], paint),
      editor: showing ?? null,
      zones: zoneIds,
      disposables,
    };
    return { added, removed };
  };

  const renameProjectViews = (oldProject: string, newProject: string): void => {
    const oldLow = oldProject.trim().toLowerCase();
    const nextTrimmed = newProject.trim();
    if (!oldLow || !nextTrimmed || oldLow === nextTrimmed.toLowerCase()) {
      return;
    }
    for (const [key, view] of [...designerViews]) {
      if ((view.id.project ?? "").toLowerCase() === oldLow) {
        designerViews.delete(key);
        view.id.project = nextTrimmed;
        view.root.dataset.project = nextTrimmed;
        designerViews.set(docKeyOf(view.id.module, nextTrimmed, view.id.face), view);
      }
    }
    const prefix = `${oldLow}\0`;
    const nextPrefix = `${nextTrimmed.toLowerCase()}\0`;
    for (const [key, view] of [...historyViews]) {
      if (key.startsWith(prefix)) {
        historyViews.delete(key);
        view.root.dataset.project = nextTrimmed;
        historyViews.set(`${nextPrefix}${key.slice(prefix.length)}`, view);
      }
    }
  };

  return {
    designerViews,
    historyViews,
    renameProjectViews,
    designerViewFor: (id) => {
      if (!isDesignFace(id)) {
        throw new Error(`Expected design face for ${id.module}`);
      }
      return designerViewFor(id);
    },
    designerViewByModule,
    historyViewFor: (id) => {
      if (!isHistoryFace(id)) {
        throw new Error(`Expected history face for ${id.module}`);
      }
      return historyViewFor(id);
    },
    saveDirtyDesigners,
    retainViews,
    showViewBody,
    runDesignerCommand,
    updateHistoryEditorOptions,
    layoutAllViews,
    highlightChanges,
  };
}
