import * as monaco from "monaco-editor/editor/editor.api.js";
import type { Blame } from "../blame.js";
import type { Bookmarks } from "../bookmarks.js";
import { BookmarksPane } from "../bookmarkspane.js";
import {
  BreakpointStore,
  compileVbaLogpointExpression,
  findAdjacentBreakpoint,
  isHitCountSatisfied,
  isTruthyVbaResult,
  sameBreakpointProject,
} from "../breakpoints.js";
import {
  parseJsonSafe,
  readUiPreference,
  watchUiPreference,
  writeUiPreference,
} from "../preferences.js";
import { BreakpointsPane } from "../breakpointspane.js";
import { CallStackStore, parseCallStackFrame } from "../callstack.js";
import { CallStackPane } from "../callstackpane.js";
import { CallHierarchyPane } from "../callhierarchypane.js";
import { ProfilerPane } from "../profilerpane.js";
import { createProductivityTools } from "../productivityTools.js";
import type { EditorBridge } from "../bridge.js";
import { ChangesPane } from "../changespane.js";
import { installDevSurface } from "../devsurface.js";
import { POWER_QUERY_FACE, namesTheSameProject, type DocumentStore } from "../documents.js";
import { onDidChangeUiLanguage, uiT } from "../i18n.js";
import { codeStyleWelcomeSnapshot } from "../codestylewelcome.js";
import { languageDialogSnapshot } from "../languagedialog.js";
import type { Lenses } from "../lenses.js";
import { referencesAt, showReferencesAt } from "../mainRefactorings.js";
import { getModelMParse } from "../powerquery/mLanguage.js";
import { RegionsPane, type RegionDocumentSource } from "../regionspane.js";
import { ScmPane } from "../scmpane.js";
import type { SearchWidget } from "../searchwidget.js";
import { currentSettings, type EditorSettings } from "../settings.js";
import type { Shell } from "../shell.js";
import { openSponsorDialog } from "../sponsordialog.js";
import { TagsPane } from "../tagspane.js";
import { TestsPane } from "../testspane.js";
import { openUpdateDialog, pressUpdateButton } from "../updatedialog.js";
import { nestOutlineSymbolsInRegions } from "../vbafolding.js";
import type { VimModeController } from "../vimmode.js";
import type { Workspace } from "../workspace.js";
import type { CodeStyleProblemsController } from "./codeStyleProblems.js";
import { toExplorerOutline, type PowerQueryRuntime } from "./powerQueryRuntime.js";
import type { VbaCodeActionsRegistration } from "./vbaCodeActions.js";
import type { VbaLanguageProvidersResult } from "./vbaLanguageProviders.js";
import type { ViewsAndChangesController } from "./viewsAndChanges.js";
import { sf } from "../sf.js";

export interface DragHandlers {
  dragProjectFromTree(project: string, start: PointerEvent, became: () => void): void;
  dragFromTree(
    payload: {
      module: string;
      project?: string;
      kind?: number;
      line?: number;
      member?: string;
      face?: string;
    },
    start: PointerEvent,
    became: () => void,
  ): void;
}

export function installTreeDragHandlers(deps: {
  bridge: EditorBridge;
  workspace: Workspace;
  getShell: () => Shell | undefined;
  pqRuntime: PowerQueryRuntime;
}): DragHandlers {
  const { bridge, workspace, getShell, pqRuntime } = deps;

  const buildProjectCopyTarget = (
    moduleName: string,
    sourceProject: string | undefined,
    kind: number | undefined,
    line: number | undefined,
  ) => {
    const canCopyToProject = line === undefined && (kind === 1 || kind === 2 || kind === 3);
    if (!canCopyToProject) {
      return undefined;
    }
    const targetProj = sourceProject ?? null;
    let hoveredCopyTarget: string | null = null;
    return {
      hover: (x: number, y: number): string | null => {
        hoveredCopyTarget = getShell()?.highlightProjectDropTarget(x, y, targetProj) ?? null;
        return hoveredCopyTarget ? `Copy ${moduleName} -> ${hoveredCopyTarget}` : null;
      },
      drop: (): boolean => {
        if (!hoveredCopyTarget) {
          return false;
        }
        const dest = hoveredCopyTarget;
        hoveredCopyTarget = null;
        bridge.copyComponentToProject(moduleName, sourceProject, dest);
        return true;
      },
      clear: (): void => {
        hoveredCopyTarget = null;
        getShell()?.clearProjectDropTarget();
      },
    };
  };

  let resumedProjectMapGhost: HTMLElement | null = null;
  const clearResumedProjectMapGhost = (): void => {
    resumedProjectMapGhost?.remove();
    resumedProjectMapGhost = null;
  };

  bridge.onResumeDocumentDrag = (payload) => {
    if (payload.isProjectMap) {
      if (payload.phase === "start") {
        clearResumedProjectMapGhost();
        resumedProjectMapGhost = document.createElement("div");
        resumedProjectMapGhost.className = "drag-ghost drag-ghost-copy";
        resumedProjectMapGhost.dataset.sf = sf("xl-drag-ghost");
        resumedProjectMapGhost.textContent = uiT("ui.vbide.shell.referenceMapDragGhost", {
          project: payload.project ?? "",
        });
        resumedProjectMapGhost.style.transform = `translate3d(${payload.clientX + 12}px, ${payload.clientY + 12}px, 0)`;
        document.body.appendChild(resumedProjectMapGhost);
      } else if (payload.phase === "move") {
        if (resumedProjectMapGhost) {
          resumedProjectMapGhost.style.transform = `translate3d(${payload.clientX + 12}px, ${payload.clientY + 12}px, 0)`;
        }
      } else {
        clearResumedProjectMapGhost();
      }
      return;
    }

    clearResumedProjectMapGhost();
    if (payload.phase === "start") {
      const customTarget = buildProjectCopyTarget(
        payload.module,
        payload.project,
        payload.kind,
        payload.line,
      );
      workspace.resumeDocumentDrag(
        { module: payload.module, project: payload.project ?? null },
        payload.member ? `${payload.module} - ${payload.member}` : payload.module,
        payload.clientX,
        payload.clientY,
        {
          ...(customTarget ? { customTarget } : {}),
          open:
            payload.line === undefined
              ? () => bridge.activateModule(payload.module, payload.project)
              : () => bridge.navigate(payload.module, payload.line!, 1, true, payload.project),
        },
      );
    } else if (payload.phase === "move") {
      workspace.updateResumedDrag(payload.clientX, payload.clientY);
    } else if (payload.phase === "drop") {
      workspace.completeResumedDrag(payload.clientX, payload.clientY);
    } else {
      workspace.cancelResumedDrag();
    }
  };

  return {
    dragProjectFromTree: (project, start, became) => {
      if (start.button !== 0) {
        return;
      }
      let moved = false;
      let ghost: HTMLElement | null = null;
      const cleanup = (): void => {
        window.removeEventListener("pointermove", onMove);
        window.removeEventListener("pointerup", cleanup);
        window.removeEventListener("pointercancel", cleanup);
        window.removeEventListener("blur", cleanup);
        document.documentElement.removeEventListener("pointerleave", onLeave);
        ghost?.remove();
        ghost = null;
      };
      const triggerExport = (): void => {
        if (!moved) {
          moved = true;
          became();
        }
        cleanup();
        bridge.dragProjectReferenceMap(project);
      };
      const onMove = (ev: PointerEvent): void => {
        if (ev.pointerId !== start.pointerId) return;
        if ((ev.buttons & 1) === 0) {
          cleanup();
          return;
        }
        if (
          !moved &&
          Math.abs(ev.clientX - start.clientX) < 5 &&
          Math.abs(ev.clientY - start.clientY) < 5
        ) {
          return;
        }
        if (
          ev.clientX <= 0 ||
          ev.clientY <= 0 ||
          ev.clientX >= window.innerWidth ||
          ev.clientY >= window.innerHeight
        ) {
          triggerExport();
          return;
        }
        if (!moved) {
          moved = true;
          became();
          ghost = document.createElement("div");
          ghost.className = "drag-ghost drag-ghost-copy";
          ghost.dataset.sf = sf("xl-drag-ghost");
          ghost.textContent = uiT("ui.vbide.shell.referenceMapDragGhost", { project });
          document.body.appendChild(ghost);
        }
        if (ghost) {
          ghost.style.transform = `translate3d(${ev.clientX + 12}px, ${ev.clientY + 12}px, 0)`;
        }
      };
      const onLeave = (ev: PointerEvent): void => {
        if (ev.pointerId !== start.pointerId || (ev.buttons & 1) === 0) return;
        triggerExport();
      };
      window.addEventListener("pointermove", onMove);
      window.addEventListener("pointerup", cleanup);
      window.addEventListener("pointercancel", cleanup);
      window.addEventListener("blur", cleanup);
      document.documentElement.addEventListener("pointerleave", onLeave);
    },
    dragFromTree: (payload, start, became) => {
      const isPq = payload.face === POWER_QUERY_FACE;
      const targetProj =
        isPq && payload.project
          ? pqRuntime.store.canonicalProject(payload.project)
          : (payload.project ?? null);
      const customTarget = isPq
        ? undefined
        : buildProjectCopyTarget(payload.module, payload.project, payload.kind, payload.line);
      workspace.beginDocumentDrag(
        {
          module: payload.module,
          project: targetProj,
          ...(isPq ? { face: POWER_QUERY_FACE } : {}),
        },
        payload.member
          ? `${payload.module} - ${payload.member}`
          : isPq
            ? `${payload.module} [PQ]`
            : payload.module,
        start,
        {
          became,
          ...(customTarget ? { customTarget } : {}),
          ...(!isPq
            ? {
                leftWindow: ({ shiftKey }: { shiftKey: boolean }) =>
                  bridge.dragExportComponent(
                    payload.module,
                    payload.project,
                    shiftKey,
                    payload.line,
                    payload.member,
                  ),
              }
            : {}),
          open: isPq
            ? () => {
                if (targetProj) {
                  pqRuntime.openCodeTab(targetProj, payload.module, payload.line);
                }
              }
            : payload.line === undefined
              ? () => bridge.activateModule(payload.module, payload.project)
              : () => bridge.navigate(payload.module, payload.line!, 1, true, payload.project),
        },
      );
    },
  };
}

export interface OutlineController {
  refreshNow(force?: boolean): void;
  scheduleRefresh(): void;
  setActive(module: string | null, project: string | null, face: string | null): void;
  renameProject(oldProject: string, newProject: string): void;
  handleDocumentTextChanged(module: string, project: string | null | undefined): void;
}

export function createOutlineController(deps: {
  bridge: EditorBridge;
  documents: DocumentStore;
  getWorkspace: () => Workspace | undefined;
  getShell: () => Shell | undefined;
  pqRuntime: PowerQueryRuntime;
}): OutlineController {
  const { bridge, documents, getWorkspace, getShell, pqRuntime } = deps;

  let outlineSeq = 0;
  let outlineRefreshTimer: ReturnType<typeof setTimeout> | undefined;
  let outlineModule: string | null = null;
  let outlineProject: string | null = null;
  let outlineFace: string | null = null;

  const refreshNow = (force = false): void => {
    const shell = getShell();
    clearTimeout(outlineRefreshTimer);
    const mod = outlineModule;
    const proj = outlineProject;
    const face = outlineFace;
    if (!mod) {
      shell?.setOutline(null, null, [], undefined, null);
      return;
    }
    if (!force && !shell?.isOutlineVisible()) {
      return;
    }
    if (face === POWER_QUERY_FACE) {
      const model = documents.get(mod, proj, POWER_QUERY_FACE);
      if (model) {
        const analysis = getModelMParse(model);
        const pos = getWorkspace()?.activeEditor().getPosition();
        shell?.setOutline(
          mod,
          proj,
          toExplorerOutline(analysis.outline),
          pos?.lineNumber,
          POWER_QUERY_FACE,
        );
      } else if (proj) {
        const analysis = pqRuntime.store.getAnalysis(proj, mod);
        shell?.setOutline(
          mod,
          proj,
          toExplorerOutline(analysis.outline),
          undefined,
          POWER_QUERY_FACE,
        );
      } else {
        shell?.setOutline(mod, proj, [], undefined, POWER_QUERY_FACE);
      }
      return;
    }
    const seq = ++outlineSeq;
    void bridge.requestOutlineSymbols(mod, proj ?? undefined).then((symbols) => {
      if (
        seq !== outlineSeq ||
        mod !== outlineModule ||
        proj !== outlineProject ||
        face !== outlineFace ||
        !symbols
      ) {
        return;
      }
      const model = documents.get(mod, proj, null);
      const grouped =
        model && !model.isDisposed()
          ? nestOutlineSymbolsInRegions(
              symbols,
              model.getLinesContent(),
              uiT("ui.vbide.regions.untitled"),
            )
          : symbols;
      const pos = getWorkspace()?.activeEditor().getPosition();
      getShell()?.setOutline(mod, proj, grouped, pos?.lineNumber, null);
    });
  };

  onDidChangeUiLanguage(() => {
    if (outlineModule && outlineFace !== POWER_QUERY_FACE) {
      refreshNow(false);
    }
  });

  const scheduleRefresh = (): void => {
    if (!getShell()?.isOutlineVisible()) {
      return;
    }
    clearTimeout(outlineRefreshTimer);
    outlineRefreshTimer = setTimeout(() => refreshNow(false), 250);
  };

  return {
    refreshNow,
    scheduleRefresh,
    setActive: (module, project, face) => {
      outlineModule = module;
      outlineProject = project;
      outlineFace = face;
      refreshNow(false);
    },
    renameProject: (oldProject, newProject) => {
      if (outlineProject && namesTheSameProject(outlineProject, oldProject)) {
        outlineProject = newProject.trim();
      }
    },
    handleDocumentTextChanged: (module, project) => {
      if (
        outlineModule &&
        outlineFace !== POWER_QUERY_FACE &&
        module.toLowerCase() === outlineModule.toLowerCase() &&
        ((!project && !outlineProject) || namesTheSameProject(project ?? "", outlineProject ?? ""))
      ) {
        scheduleRefresh();
      }
    },
  };
}

export interface PanesBundle {
  testsPane: TestsPane;
  bookmarksPane: BookmarksPane;
  regionsPane: RegionsPane;
  breakpointsPane: BreakpointsPane;
  callStackPane: CallStackPane;
  tagsPane: TagsPane;
  changesPane: ChangesPane;
  scmPane: ScmPane;
}

export function wireToolPanes(deps: {
  bridge: EditorBridge;
  workspace: Workspace;
  shell: Shell;
  bookmarks: Bookmarks;
  blame: Blame;
  lenses: Lenses;
  views: ViewsAndChangesController;
  pqRuntime: PowerQueryRuntime;
  outline: OutlineController;
  searchWidget?: SearchWidget;
  codeStyleProblems?: CodeStyleProblemsController;
}): PanesBundle {
  const {
    bridge,
    workspace,
    shell,
    bookmarks,
    blame,
    lenses,
    views,
    pqRuntime,
    outline,
    searchWidget,
    codeStyleProblems,
  } = deps;

  // The Tests pane: a projection of the host's setTests message, its gestures posted back
  // through the same channel the xlide api's tests route drives - one brain, two doors.
  const testsPane = new TestsPane(document.querySelector("#tests") as HTMLElement, {
    act: (action, test, file, tags, outcomes) =>
      bridge.testsAction(action, test, file, tags, outcomes),
    // The file goes with the module: two open files can each hold an InvoiceTests, and a
    // navigation that named only the module would open whichever answered first.
    navigate: (module, line, file) => bridge.navigate(module, line, 1, true, file),
    focusEditor: () => workspace.activeEditor().focus(),
  });
  bridge.testsChanged = (tests) => {
    testsPane.update(tests);
    // Which procedures are tests is the runner's list, so a Run lens follows it.
    lenses.testsMoved();
  };

  // The Bookmarks pane: every module's marks, drawn from the store whenever one moves.
  const bookmarksPane = new BookmarksPane(
    document.querySelector("#bookmarks") as HTMLElement,
    bookmarks,
    {
      navigate: (module, line, project) =>
        bridge.navigate(module, line, 1, false, project ?? undefined),
      projectName: (key) =>
        shell.allProjects().find((one) => namesTheSameProject(one.name, key))?.name ?? null,
      files: () =>
        shell
          .allProjects()
          .map((one) => one.name)
          .filter((name) => name.length > 0),
      badge: (count) => shell.setTabBadge("bookmarks", uiT("ui.vbide.pane.bookmarks"), count),
      focusEditor: () => workspace.activeEditor().focus(),
    },
  );

  // Custom VBA Regions pane ('@Region / '#region across open VBA modules, #550).
  interface MonacoFoldingModelLike {
    readonly textModel?: { uri: { toString(): string } };
    readonly regions: {
      readonly length: number;
      getStartLineNumber(index: number): number;
      isCollapsed(index: number): boolean;
      toRegion(index: number): unknown;
    };
    toggleCollapseState(toggledRegions: unknown[]): void;
  }
  interface MonacoFoldingControllerLike {
    getFoldingModel?(): Promise<MonacoFoldingModelLike | null>;
    foldingModel?: MonacoFoldingModelLike | null;
  }

  let cachedFoldModel: MonacoFoldingModelLike | null = null;
  let cachedFoldUri: string | null = null;

  const getFoldingController = (): MonacoFoldingControllerLike | null => {
    const editor = workspace.activeEditor();
    return (
      (editor.getContribution("editor.contrib.folding") as MonacoFoldingControllerLike | null) ??
      null
    );
  };

  const syncFoldingModelCache = (rerender: () => void): void => {
    const model = workspace.activeEditor().getModel();
    const uri = model ? model.uri.toString() : null;
    if (!uri) {
      cachedFoldModel = null;
      cachedFoldUri = null;
      return;
    }
    const ctrl = getFoldingController();
    if (!ctrl?.getFoldingModel) {
      return;
    }
    void ctrl.getFoldingModel().then((fm) => {
      const currentUri = workspace.activeEditor().getModel()?.uri.toString() ?? null;
      if (currentUri !== uri) {
        return;
      }
      const changed = fm !== cachedFoldModel || cachedFoldUri !== uri;
      cachedFoldModel = fm;
      cachedFoldUri = uri;
      if (changed) {
        rerender();
      }
    });
  };

  const regionsPane = new RegionsPane(document.querySelector("#regions") as HTMLElement, {
    documents: (): RegionDocumentSource[] => {
      const active = workspace.activeDocument();
      const activeIsVba = Boolean(active && !active.face);
      const out: RegionDocumentSource[] = [];
      for (const id of bridge.documents.all()) {
        if (id.face) {
          continue;
        }
        const model = bridge.documents.get(id.module, id.project, null);
        if (!model || model.isDisposed()) {
          continue;
        }
        const isActive =
          activeIsVba &&
          active !== null &&
          id.module.toLowerCase() === active.module.toLowerCase() &&
          ((!id.project && !active.project) ||
            namesTheSameProject(id.project ?? "", active.project ?? ""));
        out.push({
          module: id.module,
          project: id.project,
          lines: model.getLinesContent(),
          active: isActive,
        });
      }
      return out;
    },
    activeDocument: () => {
      const active = workspace.activeDocument();
      if (!active || active.face) {
        return null;
      }
      return { module: active.module, project: active.project };
    },
    files: () =>
      shell
        .currentProjects()
        .map((one) => one.name)
        .filter((name) => name.length > 0),
    navigate: (module, line, project) =>
      bridge.navigate(module, line, 1, false, project ?? undefined),
    isLineFolded: (startLine) => {
      const activeUri = workspace.activeEditor().getModel()?.uri.toString() ?? null;
      const ctrl = getFoldingController();
      const fm =
        ctrl?.foldingModel ?? (activeUri && activeUri === cachedFoldUri ? cachedFoldModel : null);
      if (fm) {
        for (let i = 0; i < fm.regions.length; i++) {
          if (fm.regions.getStartLineNumber(i) === startLine) {
            return fm.regions.isCollapsed(i);
          }
        }
      }
      const editor = workspace.activeEditor() as unknown as {
        _getViewModel?: () => {
          getHiddenAreas?: () => { startLineNumber: number; endLineNumber: number }[];
        } | null;
      };
      const hidden = editor._getViewModel?.()?.getHiddenAreas?.() ?? [];
      return hidden.some((r) => r.startLineNumber === startLine + 1);
    },
    toggleFoldAtLine: async (startLine) => {
      const editor = workspace.activeEditor();
      const ctrl = getFoldingController();
      const foldModel = ctrl?.getFoldingModel ? await ctrl.getFoldingModel() : ctrl?.foldingModel;
      if (foldModel) {
        cachedFoldModel = foldModel;
        cachedFoldUri = editor.getModel()?.uri.toString() ?? null;
        for (let i = 0; i < foldModel.regions.length; i++) {
          if (foldModel.regions.getStartLineNumber(i) === startLine) {
            foldModel.toggleCollapseState([foldModel.regions.toRegion(i)]);
            return;
          }
        }
      }
      editor.setPosition({ lineNumber: startLine, column: 1 });
      await editor.getAction("editor.toggleFold")?.run();
    },
    foldAllRegions: () => {
      void workspace.activeEditor().getAction("editor.foldAllMarkerRegions")?.run();
    },
    unfoldAllRegions: () => {
      void workspace.activeEditor().getAction("editor.unfoldAllMarkerRegions")?.run();
    },
    badge: (count) => shell.setTabBadge("regions", uiT("ui.vbide.pane.regions"), count),
    focusEditor: () => workspace.activeEditor().focus(),
  });

  monaco.editor.onDidCreateModel(() => {
    syncFoldingModelCache(() => regionsPane.schedule(40));
    regionsPane.schedule(80);
  });
  monaco.editor.onWillDisposeModel(() => regionsPane.schedule(80));

  // Project-wide Breakpoints pane: tracks active and disabled breakpoints across modules and sessions.
  const breakpointStore = new BreakpointStore();
  let suppressBpPersistenceWrite = false;
  let lastPersistedBpJson = readUiPreference("breakpoints") ?? "";
  const deferredHostArms = new Map<string, Set<number>>();
  const armKeyOf = (project: string | null, module: string): string =>
    `${(project ?? "").toLowerCase()}\u0000${module.toLowerCase()}`;

  const openProjectNames = (): string[] =>
    shell
      .currentProjects()
      .map((one) => one.name)
      .filter((name) => name.length > 0);

  const isCurrentlyHostActiveModule = (project: string | null, module: string): boolean => {
    const ha = bridge.waitingOn().hostActive;
    if (!ha || ha.face) {
      return false;
    }
    if (ha.module.toLowerCase() !== module.toLowerCase()) {
      return false;
    }
    return !project || !ha.project || sameBreakpointProject(ha.project, project);
  };

  const queueOrArmInHost = (project: string | null, module: string, line: number): void => {
    if (isCurrentlyHostActiveModule(project, module)) {
      bridge.toggleBreakpoint(line);
      return;
    }
    const key = armKeyOf(project, module);
    let bucket = deferredHostArms.get(key);
    if (!bucket) {
      bucket = new Set();
      deferredHostArms.set(key, bucket);
    }
    bucket.add(line);
  };

  const flushDeferredArmsForModule = (
    project: string | null,
    module: string,
    activeLines: readonly number[],
  ): void => {
    for (const [k, bucket] of [...deferredHostArms]) {
      const [kProj, kMod] = k.split("\u0000");
      if (
        kMod === module.toLowerCase() &&
        (!project || !kProj || sameBreakpointProject(kProj, project))
      ) {
        deferredHostArms.delete(k);
        const activeSet = new Set(activeLines);
        for (const line of [...bucket].sort((a, b) => a - b)) {
          if (
            !activeSet.has(line) &&
            breakpointStore.getAt(project, module, line)?.enabled !== false
          ) {
            bridge.toggleBreakpoint(line);
          }
        }
      }
    }
  };

  const hydrateBreakpointsFromRaw = (raw: string | null): void => {
    if (!raw) return;
    lastPersistedBpJson = raw;
    suppressBpPersistenceWrite = true;
    try {
      breakpointStore.hydratePersisted(parseJsonSafe(raw, null));
    } finally {
      suppressBpPersistenceWrite = false;
    }
  };
  hydrateBreakpointsFromRaw(lastPersistedBpJson || null);

  const toggleSingleBreakpointEnabled = (
    project: string | null,
    module: string,
    line: number,
  ): void => {
    const wasArmedInHost = breakpointStore.isArmedInHostAt(project, module, line);
    const wasTrackedInHost = breakpointStore.getAt(project, module, line) !== null;
    const currentlyEnabled = breakpointStore.isEnabledAt(project, module, line);
    const nextEnabled = !currentlyEnabled;
    if (!breakpointStore.setEnabled(project, module, line, nextEnabled)) {
      return;
    }
    // Unrestored persisted entries on unopened modules are not armed in VBE yet; only toggle VBE
    // when the module's breakpoints are already restored in `byModule` (or open it when enabling).
    if (!nextEnabled && !wasArmedInHost) {
      deferredHostArms.get(armKeyOf(project, module))?.delete(line);
      return;
    }
    if (nextEnabled && !wasTrackedInHost) {
      bridge.navigate(module, line, 1, false, project ?? undefined);
      return;
    }
    if (isCurrentlyHostActiveModule(project, module)) {
      bridge.toggleBreakpoint(line);
    } else {
      bridge.navigate(module, line, 1, false, project ?? undefined);
      bridge.toggleBreakpoint(line);
    }
  };

  const disarmEntryInHost = (project: string | null, module: string, line: number): void => {
    const key = armKeyOf(project, module);
    deferredHostArms.get(key)?.delete(line);
    if (isCurrentlyHostActiveModule(project, module)) {
      bridge.toggleBreakpoint(line);
    } else {
      bridge.navigate(module, line, 1, false, project ?? undefined);
      bridge.toggleBreakpoint(line);
    }
  };

  const toggleAllBreakpointsEnabled = (projectFilter?: string | null): void => {
    const openNames = openProjectNames();
    const shouldEnable = !breakpointStore.hasAnyEnabled(projectFilter, openNames);
    const flipped = breakpointStore.setAllEnabled(shouldEnable, projectFilter, openNames);
    if (flipped.length === 0) {
      return;
    }
    if (!shouldEnable) {
      if (!projectFilter) {
        deferredHostArms.clear();
        bridge.disarmAllHostBreakpointsForMute();
        return;
      }
      for (const entry of flipped) {
        if (entry.wasRestoredInHost) {
          disarmEntryInHost(entry.project, entry.module, entry.line);
        } else {
          deferredHostArms.get(armKeyOf(entry.project, entry.module))?.delete(entry.line);
        }
      }
      return;
    }
    for (const entry of flipped) {
      if (entry.wasRestoredInHost) {
        queueOrArmInHost(entry.project, entry.module, entry.line);
      }
    }
  };

  const clearBreakpointsForScope = (projectFilter?: string | null): void => {
    const openNames = openProjectNames();
    if (!projectFilter || openNames.length <= 1) {
      deferredHostArms.clear();
      breakpointStore.clearAll(projectFilter ? [projectFilter] : openNames);
      bridge.runCommand({
        id: "clearAllBreakpoints",
        target: "host",
      });
      return;
    }
    const armedInScope = breakpointStore
      .all([projectFilter])
      .filter((e) => breakpointStore.isArmedInHostAt(e.project, e.module, e.line));
    breakpointStore.clearAll([projectFilter]);
    for (const entry of armedInScope) {
      disarmEntryInHost(entry.project, entry.module, entry.line);
    }
  };

  const breakpointsPane = new BreakpointsPane(
    document.querySelector("#breakpoints") as HTMLElement,
    breakpointStore,
    {
      navigate: (module, line, project) =>
        bridge.navigate(module, line, 1, false, project ?? undefined),
      remove: (module, line, project) => {
        const wasArmedInHost = breakpointStore.isArmedInHostAt(project, module, line);
        breakpointStore.removeOne(project, module, line);
        if (wasArmedInHost) {
          disarmEntryInHost(project, module, line);
        } else {
          deferredHostArms.get(armKeyOf(project, module))?.delete(line);
        }
      },
      toggleEnabled: (module, line, project) =>
        toggleSingleBreakpointEnabled(project, module, line),
      toggleAllEnabled: (projectFilter) => toggleAllBreakpointsEnabled(projectFilter),
      clearAll: (projectFilter) => clearBreakpointsForScope(projectFilter),
      openProjects: openProjectNames,
      badge: (count) => shell.setTabBadge("breakpoints", uiT("ui.vbide.pane.breakpoints"), count),
      focusEditor: () => workspace.activeEditor().focus(),
    },
  );

  const reconcileModulePersisted = (
    project: string | null,
    module: string,
    model: monaco.editor.ITextModel | null,
    activeHostLines: readonly number[],
  ): void => {
    if (!model || model.isDisposed()) {
      return;
    }
    if (breakpointStore.hasUnrestoredPersistedForModule(project, module)) {
      const { linesToArm } = breakpointStore.reconcilePersistedForModule(
        project,
        module,
        model.getLinesContent(),
        activeHostLines,
      );
      for (const line of linesToArm) {
        queueOrArmInHost(project, module, line);
      }
    }
    if (isCurrentlyHostActiveModule(project, module)) {
      flushDeferredArmsForModule(project, module, activeHostLines);
    }
  };

  watchUiPreference("breakpoints", (raw) => {
    hydrateBreakpointsFromRaw(raw);
    const ha = bridge.waitingOn().hostActive;
    const activeModel = bridge.hostActiveCodeModel();
    if (ha && !ha.face && activeModel) {
      reconcileModulePersisted(ha.project, ha.module, activeModel, []);
    }
  });

  bridge.breakpointsChanged = (project, module, lines, model, lineShifts) => {
    const hadUnrestored = breakpointStore.hasUnrestoredPersistedForModule(project, module);
    if (hadUnrestored) {
      suppressBpPersistenceWrite = true;
    }
    try {
      breakpointStore.setForModule(
        project,
        module,
        lines,
        (line) =>
          model && !model.isDisposed() && line >= 1 && line <= model.getLineCount()
            ? model.getLineContent(line)
            : "",
        lineShifts,
      );
    } finally {
      if (hadUnrestored) {
        suppressBpPersistenceWrite = false;
      }
    }
    reconcileModulePersisted(project, module, model, lines);
  };
  bridge.breakpointLinesShifted = (project, module, model, lineShifts) => {
    breakpointStore.syncLineShiftsForModule(project, module, lineShifts, (line) =>
      !model.isDisposed() && line >= 1 && line <= model.getLineCount()
        ? model.getLineContent(line)
        : "",
    );
  };
  bridge.hostActiveChanged = (active) => {
    if (!active || active.face) {
      return;
    }
    const proj = active.project ?? null;
    const activeLines = bridge.activeHostBreakpointLines(proj, active.module);
    const activeModel = bridge.hostActiveCodeModel();
    if (activeModel) {
      reconcileModulePersisted(proj, active.module, activeModel, activeLines);
    } else {
      flushDeferredArmsForModule(proj, active.module, activeLines);
    }
  };
  bridge.projectRenamed = (oldProject, newProject) => {
    const oldLow = oldProject.trim().toLowerCase();
    const nextLow = newProject.trim().toLowerCase();
    if (oldLow && nextLow && oldLow !== nextLow) {
      const prefix = `${oldLow}\0`;
      const nextPrefix = `${nextLow}\0`;
      for (const [key, lines] of [...deferredHostArms.entries()]) {
        if (key.startsWith(prefix)) {
          deferredHostArms.delete(key);
          deferredHostArms.set(`${nextPrefix}${key.slice(prefix.length)}`, lines);
        }
      }
    }
    shell.explorerTree().renameProject(oldProject, newProject);
    shell.renameProject(oldProject, newProject);
    breakpointsPane.renameProject(oldProject, newProject);
    bookmarksPane.renameProject(oldProject, newProject);
    testsPane.renameProject(oldProject, newProject);
    tagsPane.renameProject(oldProject, newProject);
    changesPane.renameProject(oldProject, newProject);
    scmPane.renameProject(oldProject, newProject);
    breakpointStore.renameProject(oldProject, newProject);
    bookmarks.renameProject(oldProject, newProject);
    views.renameProjectViews(oldProject, newProject);
    pqRuntime.renameProject(oldProject, newProject);
    searchWidget?.renameProject(oldProject, newProject);
    outline.renameProject(oldProject, newProject);
    codeStyleProblems?.renameProject(oldProject, newProject);
  };
  bridge.breakpointsClearedAll = () => {
    deferredHostArms.clear();
    breakpointStore.clearAll(openProjectNames());
  };
  bridge.toggleBreakpointEnabledRequested = toggleSingleBreakpointEnabled;
  bridge.toggleAllBreakpointsEnabledRequested = toggleAllBreakpointsEnabled;
  bridge.breakpointSummaryLookup = () => {
    const list = breakpointStore.all(openProjectNames());
    return {
      total: list.length,
      anyEnabled: list.some((e) => e.enabled !== false),
    };
  };
  bridge.stepBreakpointRequested = (direction) => {
    const entries = breakpointStore.all(openProjectNames());
    const activeDoc = workspace.activeDocument();
    const pos = workspace.activeEditor().getPosition();
    const current =
      activeDoc && !activeDoc.face && pos
        ? { project: activeDoc.project ?? null, module: activeDoc.module, line: pos.lineNumber }
        : null;
    const next = findAdjacentBreakpoint(entries, current, direction);
    if (next) {
      bridge.navigate(next.module, next.line, 1, false, next.project ?? undefined);
    }
  };
  bridge.setBreakpointRuleHandlers(
    (project, module, line) => breakpointStore.getRuleAt(project, module, line),
    (project, module, line, initialFocus) =>
      breakpointsPane.openRuleEditorFor(project, module, line, initialFocus),
    (project, module) => breakpointStore.linesForModule(project, module),
    {
      entriesLookup: (project, module) => breakpointStore.entriesForModule(project, module),
      toggleEnabled: (project, module, line) =>
        toggleSingleBreakpointEnabled(project, module, line),
      removeDisabled: (project, module, line) => breakpointStore.removeOne(project, module, line),
    },
  );
  breakpointStore.onDidChange(() => {
    bridge.refreshBreakpointDecorations();
    if (!suppressBpPersistenceWrite) {
      const nextJson = JSON.stringify(breakpointStore.toPersistedObject());
      if (nextJson !== lastPersistedBpJson) {
        lastPersistedBpJson = nextJson;
        writeUiPreference("breakpoints", nextJson);
      }
    }
  });

  // Docked Call Stack pane: displays active Break-Mode stack frames with click-to-jump (#560).
  const callStackStore = new CallStackStore();
  const callStackPane = new CallStackPane(
    document.querySelector("#callstack") as HTMLElement,
    callStackStore,
    {
      navigate: (module, line, project) =>
        bridge.navigate(module, line, 1, false, project ?? undefined),
      selectFrame: (index) => bridge.selectCallStackFrame(index),
      changeMode: (mode) => bridge.changeSetting("callStackMode", mode),
      openNativeCallStack: () => {
        bridge.runCommand({
          id: "callStack",
          target: "host",
        });
      },
      badge: (count) => shell.setTabBadge("callstack", uiT("ui.vbide.pane.callstack"), count),
      focusEditor: () => workspace.activeEditor().focus(),
    },
  );
  bridge.callStackChanged = (stopped, frames, activeIndex, fullChain) => {
    callStackStore.setHostFrames(stopped, frames, activeIndex, fullChain);
  };
  let lastHandledBreakKey: string | null = null;
  let pendingResumeTimer: ReturnType<typeof setTimeout> | null = null;
  let pendingResumeDueAt = 0;
  let bpConditionEvalSeq = 0;
  const cancelPendingResume = (): void => {
    if (pendingResumeTimer !== null) {
      clearTimeout(pendingResumeTimer);
      pendingResumeTimer = null;
      pendingResumeDueAt = 0;
    }
  };
  const scheduleAutoResume = (delayMs = 90): void => {
    const now = Date.now();
    const targetDueAt = Math.max(pendingResumeDueAt, now + delayMs);
    const effectiveDelay = Math.max(15, targetDueAt - now);
    if (pendingResumeTimer !== null) {
      clearTimeout(pendingResumeTimer);
    }
    pendingResumeDueAt = now + effectiveDelay;
    pendingResumeTimer = setTimeout(() => {
      pendingResumeTimer = null;
      pendingResumeDueAt = 0;
      lastHandledBreakKey = null;
      if (bridge.isInBreakMode()) {
        bridge.runCommand({ id: "run", target: "host" });
      }
    }, effectiveDelay);
  };
  bridge.executionStepped = () => {
    shell.cancelActiveLocalEdit();
    if (pendingResumeTimer === null) {
      lastHandledBreakKey = null;
    }
  };
  bridge.breakContextChanged = (stopped, context, line) => {
    callStackStore.setFromBreakContext(stopped, context, line);
    if (!stopped) {
      cancelPendingResume();
      lastHandledBreakKey = null;
      breakpointStore.resetHitCounts();
      return;
    }
    if (line === null) return;
    // Do not fire or re-evaluate breakpoint rules while inspecting an outer caller frame in Call Stack.
    if (callStackStore.activeFrameIndex() > 0) {
      return;
    }
    const parsedFrame = context ? parseCallStackFrame(context, line) : null;
    const modName =
      (parsedFrame?.module || "").trim() ||
      bridge.waitingOn().hostActive?.module ||
      workspace.activeDocument()?.module ||
      "";
    if (!modName) return;
    const activeProj =
      bridge.waitingOn().hostActive?.project ?? workspace.activeDocument()?.project ?? null;
    const breakKey = `${(activeProj ?? "").toLowerCase()}\u0000${modName.toLowerCase()}:${line}`;
    // Avoid double-counting hits or re-evaluating conditions on duplicate Locals refreshes
    // while still paused at the exact same breakpoint line. When a background Locals read arrives
    // while an auto-resume is queued, settle briefly without shortening an existing longer timer.
    if (lastHandledBreakKey === breakKey) {
      if (pendingResumeTimer !== null) {
        scheduleAutoResume(30);
      }
      return;
    }
    lastHandledBreakKey = breakKey;

    const bp = breakpointStore.getAt(activeProj, modName, line);
    if (!bp) return;

    const hits = breakpointStore.recordHit(bp.project, bp.module, bp.line);
    if (!bp.condition && !bp.hitCount && !bp.logMessage) return;

    if (bp.hitCount && !isHitCountSatisfied(hits, bp.hitCount, bp.hitCountMode)) {
      scheduleAutoResume(90);
      return;
    }

    if (bp.logMessage && !bp.condition) {
      const compiled = compileVbaLogpointExpression(bp.logMessage);
      if (compiled) {
        bridge.evaluate(`Debug.Print ${compiled}`);
      }
      scheduleAutoResume(120);
      return;
    }

    if (bp.condition) {
      let handled = false;
      const evalTag = `__XLBP_${++bpConditionEvalSeq}__:`;
      shell.setImmediateInterceptor((resultLine, kind) => {
        if (handled) return false;
        if (kind === "failed") {
          handled = true;
          shell.setImmediateInterceptor(null);
          return false;
        }
        if (kind !== "result") return false;
        const trimmedLine = resultLine.trim();
        if (!trimmedLine.startsWith(evalTag)) {
          return false;
        }
        handled = true;
        shell.setImmediateInterceptor(null);
        const flagVal = trimmedLine.slice(evalTag.length).trim();
        if (!isTruthyVbaResult(flagVal)) {
          scheduleAutoResume(80);
        } else if (bp.logMessage) {
          const compiled = compileVbaLogpointExpression(bp.logMessage);
          if (compiled) {
            bridge.evaluate(`Debug.Print ${compiled}`);
          }
          scheduleAutoResume(120);
        }
        return true;
      });
      bridge.evaluate(`? "${evalTag}" & IIf((${bp.condition}), "1", "0")`);
      setTimeout(() => {
        if (!handled) {
          handled = true;
          shell.setImmediateInterceptor(null);
        }
      }, 1500);
    }
  };

  // Interactive Call Hierarchy & Procedure Profiler panes + productivity tools controller.
  let productivityApi: ReturnType<typeof createProductivityTools> | null = null;
  const callHierarchyPane = new CallHierarchyPane(
    document.querySelector("#callhierarchy") as HTMLElement,
    {
      navigate: (module, line, project) =>
        bridge.navigate(module, line, 1, false, project ?? undefined),
      getModules: () => productivityApi?.collectModules() ?? [],
      getProjectCallGraph: () =>
        productivityApi
          ? productivityApi.getProjectCallGraph()
          : Promise.resolve({ procedures: [], callSites: [] }),
      openInDependencyGraph: (module, procedure, project) => {
        void productivityApi?.openDependencyGraph(project ?? undefined, {
          tab: "procedures",
          focusProcedure: { module, procedure },
        });
      },
      focusEditor: () => workspace.activeEditor().focus(),
    },
  );
  const profilerPane = new ProfilerPane(document.querySelector("#profiler") as HTMLElement, {
    runProfile: async () => {
      await productivityApi?.profileActiveProcedure();
    },
    stopProfile: () => {
      productivityApi?.stopActiveProfile();
    },
    navigateToProcedure: (module, procedure) => {
      const targetDoc = bridge.documents
        .all()
        .find((d) => d.module.toLowerCase() === module.toLowerCase());
      let line = 1;
      const targetModel = targetDoc
        ? bridge.documents.get(targetDoc.module, targetDoc.project, targetDoc.face)
        : null;
      if (targetModel && !targetModel.isDisposed()) {
        const lines = targetModel.getValue().split(/\r?\n/);
        const re = new RegExp(
          `^\\s*(?:Static\\s+)?(?:(?:Public|Private|Friend|Global)\\s+)?(?:Static\\s+)?(?:Sub|Function|Property\\s+(?:Get|Let|Set))\\s+${procedure.replace(/[.*+?^${}()|[\]\\]/g, "\\$&")}(?![\\p{L}\\p{N}\\p{M}_])`,
          "iu",
        );
        const idx = lines.findIndex((l: string) => re.test(l));
        if (idx >= 0) line = idx + 1;
      }
      bridge.navigate(module, line, 1, false, targetDoc?.project ?? undefined);
    },
    focusEditor: () => workspace.activeEditor().focus(),
  });
  productivityApi = createProductivityTools({
    bridge,
    workspace,
    shell,
    callHierarchyPane,
    profilerPane,
    breakpointStore,
  });
  bridge.productivity = productivityApi;

  // The Tags pane: structured comment tags across open non-ignored projects (#352).
  const tagsPane = new TagsPane(document.querySelector("#tags") as HTMLElement, {
    navigate: (module, line, column, project) =>
      bridge.navigate(module, line, column, false, project ?? undefined),
    request: (refresh) => bridge.requestTags(refresh),
    files: () =>
      shell
        .currentProjects()
        .filter((one) => !one.ignored)
        .map((one) => one.name)
        .filter((name) => name.length > 0),
    badge: (count) => shell.setTabBadge("tags", uiT("ui.vbide.pane.tags"), count),
    focusEditor: () => workspace.activeEditor().focus(),
  });
  bridge.tagsChanged = (tags) => tagsPane.update(tags);

  const changesPane = new ChangesPane(
    document.querySelector("#changes") as HTMLElement,
    (args) => bridge.requestChanges(args),
    // The tree's own list of open files, and the one being looked at as the one to start on.
    // A file that closes leaves this list, which is what makes its changes drop out of the pane.
    () => ({
      names: shell.currentProjects().map((one) => one.name),
      current: workspace.activeDocument()?.project ?? null,
    }),
    views.highlightChanges,
    () => workspace.activeEditor().focus(),
  );

  // The host's tap on the shoulder when it records a change. It does NOT make the pane re-read -
  // the pane's counts are whole-text comparisons and are never taken on the write path - it only
  // lets the pane say that what it is showing has been overtaken.
  bridge.changesStamped = (stamp) => changesPane.stamped(stamp);

  // The Source Control pane: the same pull shape as the Changes pane, over git. Its Blame
  // button presses the editor layer's own toggle for the module on screen, so the button and
  // the context menu item and the api's act are one action.
  const scmPane = new ScmPane(
    document.querySelector("#scm") as HTMLElement,
    (args, body) => bridge.requestScm(args, body),
    () => ({
      names: shell.currentProjects().map((one) => one.name),
      current: workspace.activeDocument()?.project ?? null,
    }),
    {
      toggle: () => {
        const model = workspace.activeEditor().getModel();
        return model ? blame.toggle(model) : false;
      },
      on: () => {
        const model = workspace.activeEditor().getModel();
        return model ? blame.blameOn(model).on : false;
      },
    },
    () => workspace.activeEditor().focus(),
  );
  blame.onChanged = () => scmPane.blameChanged();
  blame.onError = (message) => scmPane.blameFailed(message);

  // The host's tap when the folder or the repository moved: a save exported, a commit landed,
  // a branch changed, a file was edited from outside. The pane and the blame layer follow a
  // moment later; neither is re-read on the write path.
  bridge.scmStamped = (stamp) => {
    scmPane.stamped(stamp);
    blame.stamped();
  };

  // Both panes' Current Module scope follows the same tab, and the shell is where every road
  // to a changed active module already meets - the host's own setActive and the workspace's
  // tab activation both land there. The Blame button follows the tab too, since it says whether
  // blame is on for the module NOW on screen.
  shell.activeModuleChanged = (module, project, face) => {
    outline.setActive(module, project, face ?? null);
    const vbaMod = face === POWER_QUERY_FACE ? null : module;
    const vbaProj = face === POWER_QUERY_FACE ? null : project;
    testsPane.setActiveModule(vbaMod, vbaProj);
    tagsPane.setActiveModule(vbaMod, vbaProj);
    syncFoldingModelCache(() => regionsPane.render());
    regionsPane.render();
    scmPane.blameChanged();
  };

  let lastPqProjectsKey: string | null = null;
  // Single-assignment callbacks: a third subscriber chains rather than replaces.
  shell.projectsChanged = () => {
    changesPane.filesChanged();
    scmPane.filesChanged();
    tagsPane.filesChanged();
    // Use allProjects() for lifecycle pruning and PQ tracking so hiding startup projects
    // ("explorerPersonalWorkbookMode": "hidden") never deletes persisted bookmarks, breakpoints,
    // blame state, or markers belonging to PERSONAL.XLSB / personal.xlsm / Normal.dotm (#566).
    const allOpen = shell.allProjects();
    const pqProjectsKey = allOpen
      .map((p) => p.name.toLowerCase())
      .sort()
      .join("\0");
    if (
      lastPqProjectsKey === null ||
      ((pqRuntime.store.isSupported() || !pqRuntime.store.getSnapshot().host) &&
        pqProjectsKey !== lastPqProjectsKey)
    ) {
      lastPqProjectsKey = pqProjectsKey;
      void pqRuntime.refreshList();
    }
    // Before the pane draws: the marks of a file that closed, or of a module removed or renamed.
    const isProjectOpen = (projectKey: string | null): boolean =>
      !projectKey || allOpen.some((one) => namesTheSameProject(one.name, projectKey));
    const moduleExists = (projectKey: string, module: string): boolean => {
      const project = allOpen.find((one) => namesTheSameProject(one.name, projectKey));
      return (
        project !== undefined &&
        (project.locked === true ||
          project.components.some((one) => one.name.toLowerCase() === module.toLowerCase()))
      );
    };
    bookmarks.prune(moduleExists);
    breakpointStore.reconcileOpenProjects(isProjectOpen, (project, module) =>
      moduleExists(project ?? "", module),
    );
    blame.prune(moduleExists);
    bridge.pruneMarkers(moduleExists);
    bookmarksPane.render();
    regionsPane.schedule(60);
    breakpointsPane.render();
  };

  // Asked once at boot, so a pane restored open by the saved layout holds its state - the
  // support chip included - without waiting for a run, a press, or the first analysis pass
  // to land (the owner: "doesn't show until test is run"). A boot before any project is open
  // answers nothing, and auto-rediscovery corrects the picture at the first pass.
  bridge.testsAction("refresh");
  bridge.requestTags(false);

  return {
    testsPane,
    bookmarksPane,
    regionsPane,
    breakpointsPane,
    callStackPane,
    tagsPane,
    changesPane,
    scmPane,
  };
}

export function wireDevSurface(deps: {
  workspace: Workspace;
  shell: Shell;
  bridge: EditorBridge;
  codeActions: VbaCodeActionsRegistration;
  views: ViewsAndChangesController;
  searchWidget: SearchWidget;
  bookmarks: Bookmarks;
  panes: PanesBundle;
  pqRuntime: PowerQueryRuntime;
  blame: Blame;
  lenses: Lenses;
  vimMode: VimModeController;
  providers: VbaLanguageProvidersResult;
  openLanguagePicker: () => void;
  openCodeStyle: () => void;
  openCodeStyleWelcome: () => void;
}): void {
  const {
    workspace,
    shell,
    bridge,
    codeActions,
    views,
    searchWidget,
    bookmarks,
    panes,
    pqRuntime,
    blame,
    lenses,
    vimMode,
    providers,
    openLanguagePicker,
    openCodeStyle,
    openCodeStyleWelcome,
  } = deps;

  // And the surface itself, as data and as actions: the xlide api's `ui` and `act` routes. See
  // devsurface.ts for why this is a module rather than a script written fresh per question.
  installDevSurface({
    workspace,
    explorer: shell.explorerTree(),
    bridge,
    problemFixes: codeActions.problemQuickFixes,
    designer: {
      viewFor: views.designerViewByModule,
      saveDirty: views.saveDirtyDesigners,
    },
    search: searchWidget,
    bookmarks,
    bookmarksPane: panes.bookmarksPane,
    breakpointsPane: panes.breakpointsPane,
    tagsPane: panes.tagsPane,
    powerQuery: pqRuntime.devSurfaceAdapter(),
    blame,
    lenses,
    vim: vimMode,
    providers: {
      hover: providers.hoverProvider,
      completion: providers.completionProvider,
      signature: providers.signatureProvider,
      codeAction: codeActions.codeActionProvider,
      definition: providers.definitionProvider,
      rename: providers.renameProvider,
    },
    referencesAt: async ({ line, column }) => {
      const editor = workspace.activeEditor();
      const model = editor.getModel();
      return model ? referencesAt(bridge, model, new monaco.Position(line, column)) : null;
    },
    openReferences: async ({ line, column }) => {
      const editor = workspace.activeEditor();
      const model = editor.getModel();
      return model ? showReferencesAt(bridge, model, new monaco.Position(line, column)) : false;
    },
    panes: shell.paneVisibility(),
    openSettings: () => bridge.openSettings?.(),
    openCodeStyle: () => openCodeStyle(),
    openCodeStyleWelcome: () => openCodeStyleWelcome(),
    codeStyleWelcomeState: () => codeStyleWelcomeSnapshot(),
    openLanguageDialog: () => openLanguagePicker(),
    languageDialogState: () => languageDialogSnapshot(),
    statusNotice: () => shell.currentNotice(),
    statusPosition: () => shell.currentPosition(),
    statusModule: () => shell.currentModule(),
    statusProcedure: () => shell.currentProcedure(),
    pressToolbar: (id) => shell.pressToolbarCommand(id),
    toolbarCommands: () => shell.toolbarCommandsShown(),
    openToolbarGroup: (name) => shell.openToolbarGroup(name),
    properties: () => shell.propertiesShown(),
    editProperty: (name, value) => shell.editPropertyByName(name, value),
    openSponsors: () =>
      openSponsorDialog({ openExternal: (url) => bridge.openExternal(url) }, () =>
        workspace.activeEditor().focus(),
      ),
    updateDialog: (button) => {
      if (button !== undefined) {
        return pressUpdateButton(button);
      }

      openUpdateDialog({ check: true }, () => workspace.activeEditor().focus());
      return { did: true, detail: "update dialog opened, asking the host to check" };
    },
    // The same call every control in the settings dialog makes: one field, posted to the host
    // from the page. Not the host's settings route, which never passes through the page.
    changeSetting: (key, value) => {
      const settings = currentSettings();
      if (!Object.hasOwn(settings, key)) {
        return false;
      }

      bridge.changeSetting(key as keyof EditorSettings, value as never);
      return true;
    },
  });
}
