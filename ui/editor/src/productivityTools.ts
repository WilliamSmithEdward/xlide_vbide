/*
 * Orchestrates high-level VBA productivity tools across the active workspace:
 *   - Interactive Call Hierarchy pane (Incoming / Outgoing)
 *   - Module Dependency Graph modal (interactive SVG + Mermaid export)
 *   - Project-wide Fix Missing Option Explicit
 *   - Non-destructive Procedure Profiler runner (snapshots module, instruments with Timer,
 *     executes in Excel Immediate, aggregates hotspots, and ALWAYS restores original source)
 */

import type { BreakpointRule, BreakpointStore } from "./breakpoints.js";
import type { EditorBridge } from "./bridge.js";
import {
  buildModuleDependencyGraph,
  buildModuleDependencyGraphFromReferenceMap,
  buildProjectCallGraph,
  buildProjectCallGraphFromReferenceMap,
  type CallGraphModuleInput,
  type ProjectCallGraph,
} from "./callgraph.js";
import type { CallHierarchyPane } from "./callhierarchypane.js";
import { analyzeProjectComplexity } from "./complexity.js";
import { openDepGraphDialog, type DepGraphTab, type NeighborhoodScope } from "./depgraphdialog.js";
import { parseProcedureAtLine } from "./doccomment.js";
import { isPowerQueryFace } from "./documents.js";
import { localizeHostMessage } from "./hostmessagei18n.js";
import "./i18nCatalog.js";
import { uiT, uiTPlural } from "./i18n.js";
import { openModuleTemplateDialog } from "./moduletemplatedialog.js";
import { VBA_PROC_END_RE } from "./procedureat.js";
import {
  buildProcedureDependencyGraph,
  buildProcedureDependencyGraphFromReferenceMap,
  type ProcedureDependencyGraph,
} from "./procgraph.js";
import {
  buildProfilerEvalCommand,
  instrumentModuleForProfiling,
  parseProfilerDoneLine,
  parseProfilerLine,
  parseProfilerMetaLine,
  profilerTimeoutLabelKey,
  type ProfilerSample,
} from "./profiler.js";
import type { ProfilerPane } from "./profilerpane.js";
import { openProjectReplaceDialog } from "./projectreplacedialog.js";
import { unreferencedProceduresOf } from "./referencemap.js";
import type { Shell } from "./shell.js";
import { ensureOptionExplicit } from "./vbarefactors.js";
import type { Workspace } from "./workspace.js";

export interface ProductivityToolsApi {
  collectModules(): CallGraphModuleInput[];
  getProjectCallGraph(project?: string): Promise<ProjectCallGraph>;
  showCallHierarchy(
    module?: string,
    procedure?: string,
    direction?: "incoming" | "outgoing",
  ): boolean;
  openDependencyGraph(
    project?: string,
    options?: {
      tab?: DepGraphTab;
      focusModule?: string;
      initialScope?: NeighborhoodScope;
      focusProcedure?: { module: string; procedure: string };
      focusCaretProcedure?: boolean;
      moduleFilter?: string;
    },
  ): Promise<void>;
  fixMissingOptionExplicit(): number;
  profileActiveProcedure(targetProc?: string): Promise<readonly ProfilerSample[]>;
  stopActiveProfile(): void;
  openWorkbookHealth(project?: string): void;
  openModuleTemplates(): void;
  openProjectReplace(): void;
  setBreakpointRule(module: string, line: number, rule: BreakpointRule): boolean;
}

export function createProductivityTools(deps: {
  bridge: EditorBridge;
  workspace: Workspace;
  shell: Shell;
  callHierarchyPane: CallHierarchyPane;
  profilerPane: ProfilerPane;
  breakpointStore: BreakpointStore;
}): ProductivityToolsApi {
  const { bridge, workspace, shell, callHierarchyPane, profilerPane, breakpointStore } = deps;

  const collectModules = (): CallGraphModuleInput[] => {
    const out: CallGraphModuleInput[] = [];
    for (const doc of bridge.documents.all()) {
      if (isPowerQueryFace(doc)) continue;
      const model = bridge.documents.get(doc.module, doc.project, doc.face);
      if (!model || model.isDisposed()) continue;
      out.push({
        project: doc.project,
        module: doc.module,
        source: model.getValue(),
      });
    }
    return out;
  };

  const navigate = (module: string, line: number, project: string | null): void => {
    bridge.navigate(module, line, 1, false, project ?? undefined);
  };

  const showCallHierarchy = (
    module?: string,
    procedure?: string,
    direction?: "incoming" | "outgoing",
  ): boolean => {
    if (module && procedure) {
      shell.showPane("callhierarchy");
      callHierarchyPane.inspect(module, procedure, direction);
      return true;
    }

    const editor = workspace.activeEditor();
    const model = editor.getModel();
    const doc = workspace.activeDocument();
    const pos = editor.getPosition();
    if (!model || !doc || !pos || isPowerQueryFace(doc)) {
      shell.notify(uiT("ui.vbide.callhierarchy.noProcedure"));
      return false;
    }

    const activeMod = doc.module;
    const lines = model.getValue().split(/\r?\n/);
    const word = model.getWordAtPosition(pos)?.word ?? "";
    let fallbackProc = "";
    for (let ln = pos.lineNumber; ln >= 1; ln--) {
      const parsed = parseProcedureAtLine(lines, ln);
      if (parsed) {
        fallbackProc = parsed.name;
        break;
      }
    }

    // Resolve against the full-project analyzer graph so calling a procedure in an unopened
    // module opens Call Hierarchy for that callee rather than falling back to the caller.
    shell.showPane("callhierarchy");
    void getProjectCallGraph().then((graph) => {
      let targetMod = activeMod;
      let targetProc = fallbackProc;
      if (word) {
        const matched =
          graph.procedures.find(
            (p) =>
              p.module.toLowerCase() === activeMod.toLowerCase() &&
              p.name.toLowerCase() === word.toLowerCase(),
          ) ?? graph.procedures.find((p) => p.name.toLowerCase() === word.toLowerCase());
        if (matched) {
          targetMod = matched.module;
          targetProc = matched.name;
        }
      }
      if (!targetProc) {
        shell.notify(uiT("ui.vbide.callhierarchy.noProcedure"));
        return;
      }
      callHierarchyPane.inspect(targetMod, targetProc, direction, graph);
    });
    return true;
  };

  const getProjectCallGraph = async (project?: string): Promise<ProjectCallGraph> => {
    const targetProject =
      project ??
      workspace.activeDocument()?.project ??
      shell.currentProjects()[0]?.name ??
      undefined;
    try {
      const answer = await bridge.requestReferenceMap(targetProject);
      if (answer.map && answer.map.modules.length > 0) {
        return buildProjectCallGraphFromReferenceMap(answer.map);
      }
    } catch {
      // Fall back to open editor models when the host reference map is unavailable.
    }
    return buildProjectCallGraph(collectModules());
  };

  const resolveActiveEditorProcedure = (): {
    module: string;
    procedure: string;
    word: string;
  } | null => {
    const editor = workspace.activeEditor();
    const model = editor.getModel();
    const doc = workspace.activeDocument();
    const pos = editor.getPosition();
    if (!model || !doc || !pos || isPowerQueryFace(doc)) return null;
    const lines = model.getValue().split(/\r?\n/);
    const word = model.getWordAtPosition(pos)?.word ?? "";
    for (let ln = pos.lineNumber; ln >= 1; ln--) {
      if (ln < pos.lineNumber && VBA_PROC_END_RE.test(lines[ln - 1] ?? "")) {
        break;
      }
      const parsed = parseProcedureAtLine(lines, ln);
      if (parsed) {
        return { module: doc.module, procedure: parsed.name, word };
      }
    }
    return word ? { module: doc.module, procedure: "", word } : null;
  };

  const fetchBothGraphs = async (
    targetProject?: string,
  ): Promise<{
    moduleGraph: ReturnType<typeof buildModuleDependencyGraph>;
    procGraph: ProcedureDependencyGraph;
  }> => {
    try {
      const answer = await bridge.requestReferenceMap(targetProject);
      if (answer.map && answer.map.modules.length > 0) {
        return {
          moduleGraph: buildModuleDependencyGraphFromReferenceMap(answer.map),
          procGraph: buildProcedureDependencyGraphFromReferenceMap(answer.map),
        };
      }
    } catch {
      // Fall back to open editor models when the host reference map is unavailable.
    }
    const modules = collectModules();
    const cg = buildProjectCallGraph(modules);
    return {
      moduleGraph: buildModuleDependencyGraph(modules, cg),
      procGraph: buildProcedureDependencyGraph(cg, targetProject ?? null),
    };
  };

  let depGraphRequestSeq = 0;

  const openDependencyGraph = async (
    project?: string,
    options?: {
      tab?: DepGraphTab;
      focusModule?: string;
      initialScope?: NeighborhoodScope;
      focusProcedure?: { module: string; procedure: string };
      focusCaretProcedure?: boolean;
      moduleFilter?: string;
    },
  ): Promise<void> => {
    const reqSeq = ++depGraphRequestSeq;
    const activeDoc = workspace.activeDocument();
    const targetProject =
      project ?? activeDoc?.project ?? shell.currentProjects()[0]?.name ?? undefined;
    const activeModule =
      activeDoc &&
      !isPowerQueryFace(activeDoc) &&
      (!targetProject || !activeDoc.project || activeDoc.project === targetProject)
        ? activeDoc.module
        : undefined;
    const caretCtx = activeModule && activeDoc ? resolveActiveEditorProcedure() : null;

    const { moduleGraph, procGraph } = await fetchBothGraphs(targetProject);
    if (reqSeq !== depGraphRequestSeq) {
      return;
    }

    // Resolve procedure at caret (or called callee word under cursor) when requested.
    let resolvedProcFocus = options?.focusProcedure;
    if (!resolvedProcFocus && options?.focusCaretProcedure && caretCtx) {
      if (caretCtx.word) {
        const matched =
          procGraph.nodes.find(
            (p) =>
              p.module.toLowerCase() === caretCtx.module.toLowerCase() &&
              p.name.toLowerCase() === caretCtx.word.toLowerCase(),
          ) ?? procGraph.nodes.find((p) => p.name.toLowerCase() === caretCtx.word.toLowerCase());
        if (matched) {
          resolvedProcFocus = { module: matched.module, procedure: matched.name };
        }
      }
      if (!resolvedProcFocus && caretCtx.procedure) {
        resolvedProcFocus = { module: caretCtx.module, procedure: caretCtx.procedure };
      }
    }

    const activeProcedure =
      caretCtx && caretCtx.procedure
        ? { module: caretCtx.module, procedure: caretCtx.procedure }
        : undefined;

    openDepGraphDialog(
      moduleGraph,
      {
        navigate,
        refresh: () => fetchBothGraphs(targetProject),
      },
      {
        procGraph,
        ...(options?.tab ? { initialTab: options.tab } : {}),
        ...(options?.focusModule ? { initialFocus: options.focusModule } : {}),
        ...(options?.initialScope ? { initialScope: options.initialScope } : {}),
        ...(resolvedProcFocus ? { initialProcFocus: resolvedProcFocus } : {}),
        ...(options?.moduleFilter ? { initialModuleFilter: options.moduleFilter } : {}),
        ...(activeModule ? { activeModule } : {}),
        ...(activeProcedure ? { activeProcedure } : {}),
      },
    );
  };

  const fixMissingOptionExplicit = (): number => {
    let fixed = 0;
    for (const doc of bridge.documents.all()) {
      if (isPowerQueryFace(doc)) continue;
      const model = bridge.documents.get(doc.module, doc.project, doc.face);
      if (!model || model.isDisposed()) continue;
      const current = model.getValue();
      const res = ensureOptionExplicit(current);
      if (res.changed) {
        const fullRange = model.getFullModelRange();
        model.pushEditOperations([], [{ range: fullRange, text: res.source }], () => null);
        fixed++;
      }
    }
    shell.notify(
      fixed > 0
        ? uiTPlural(
            "ui.vbide.refactor.optionExplicitFixedOne",
            "ui.vbide.refactor.optionExplicitFixed",
            fixed,
          )
        : uiT("ui.vbide.refactor.optionExplicitClean"),
    );
    return fixed;
  };

  let activeProfilerCancel: (() => void) | null = null;
  let pendingProfilerRestore: { module: string; dispose: () => void } | null = null;

  const formatProfilerElapsed = (elapsedMs: number): string => {
    const totalSeconds = Math.max(0, Math.floor(elapsedMs / 1000));
    if (totalSeconds < 60) {
      return uiT("ui.vbide.profiler.elapsedSeconds", { seconds: String(totalSeconds) });
    }
    const minutes = Math.floor(totalSeconds / 60);
    const seconds = totalSeconds % 60;
    return uiT("ui.vbide.profiler.elapsedMinutesSeconds", {
      minutes: String(minutes),
      seconds: String(seconds),
    });
  };

  const stopActiveProfile = (): void => {
    activeProfilerCancel?.();
  };

  const profileActiveProcedure = async (
    targetProc?: string,
  ): Promise<readonly ProfilerSample[]> => {
    if (activeProfilerCancel) {
      shell.notify(uiT("ui.vbide.profiler.alreadyRunning"));
      return [];
    }
    if (pendingProfilerRestore) {
      shell.notify(
        uiT("ui.vbide.profiler.pendingRestore", { module: pendingProfilerRestore.module }),
      );
      return [];
    }

    const editor = workspace.activeEditor();
    const model = editor.getModel();
    const doc = workspace.activeDocument();
    const pos = editor.getPosition();
    if (!model || !doc || isPowerQueryFace(doc)) {
      shell.notify(uiT("ui.vbide.profiler.noProcedure"));
      return [];
    }

    const originalSource = model.getValue();
    const lines = originalSource.split(/\r?\n/);
    let procName = targetProc ?? "";
    if (!procName && pos) {
      for (let ln = pos.lineNumber; ln >= 1; ln--) {
        const parsed = parseProcedureAtLine(lines, ln);
        if (parsed) {
          procName = parsed.name;
          break;
        }
      }
    }
    if (!procName) {
      // Fall back to first procedure in the module.
      for (let ln = 1; ln <= lines.length; ln++) {
        const parsed = parseProcedureAtLine(lines, ln);
        if (parsed) {
          procName = parsed.name;
          break;
        }
      }
    }
    if (!procName) {
      shell.notify(uiT("ui.vbide.profiler.noProcedure"));
      return [];
    }

    const fullProc = `${doc.module}.${procName}`;
    const timeoutMs = profilerPane.getTimeoutMs();
    const timeoutLabel = uiT(profilerTimeoutLabelKey(timeoutMs));
    const runId = `${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 7)}`;

    shell.showPane("profiler");
    profilerPane.setRunning(true, uiT("ui.vbide.profiler.runningProc", { procedure: fullProc }));

    const samples: ProfilerSample[] = [];
    let expectedSummaryCount: number | null = null;
    const instrumented = instrumentModuleForProfiling(originalSource, doc.module);
    let restored = false;

    const applyText = (text: string): void => {
      if (model.isDisposed()) return;
      const range = model.getFullModelRange();
      model.pushEditOperations([], [{ range, text }], () => null);
    };
    const restoreOriginalOnce = (): void => {
      if (restored) return;
      restored = true;
      applyText(originalSource);
    };

    type RunOutcome =
      | { kind: "done" }
      | { kind: "failed"; message: string }
      | { kind: "timedOut" }
      | { kind: "stopped" }
      | { kind: "modeReturned" };

    let settled = false;
    let resolveOutcome!: (outcome: RunOutcome) => void;
    const completion = new Promise<RunOutcome>((resolve) => {
      resolveOutcome = (outcome) => {
        if (settled) return;
        settled = true;
        resolve(outcome);
      };
    });

    const startedAt = Date.now();
    let sawNonDesignMode = false;
    let modeReturnTimer: ReturnType<typeof setTimeout> | null = null;
    let timeoutTimer: ReturnType<typeof setTimeout> | null = null;

    const updateProgress = (): void => {
      if (settled) return;
      const elapsedMs = Date.now() - startedAt;
      if (elapsedMs < 1000 && samples.length === 0) return;
      profilerPane.setRunning(
        true,
        uiT("ui.vbide.profiler.runningProgress", {
          procedure: fullProc,
          elapsed: formatProfilerElapsed(elapsedMs),
          samples: uiTPlural(
            "ui.vbide.profiler.sampleCountOne",
            "ui.vbide.profiler.sampleCountMany",
            samples.length,
          ),
        }),
      );
    };

    const unsubscribeMode = shell.onDebugModeChange((mode) => {
      if (mode !== "design") {
        sawNonDesignMode = true;
        if (modeReturnTimer !== null) {
          clearTimeout(modeReturnTimer);
          modeReturnTimer = null;
        }
        return;
      }
      if (sawNonDesignMode && !settled && modeReturnTimer === null) {
        // Give final Immediate output lines a brief window to flush before concluding VBA exited
        // (for example via an abrupt `End` or toolbar Reset).
        modeReturnTimer = setTimeout(() => {
          modeReturnTimer = null;
          resolveOutcome({ kind: "modeReturned" });
        }, 450);
      }
    });

    activeProfilerCancel = () => resolveOutcome({ kind: "stopped" });
    const progressTimer = setInterval(updateProgress, 1000);
    if (timeoutMs > 0) {
      timeoutTimer = setTimeout(() => resolveOutcome({ kind: "timedOut" }), timeoutMs);
    }

    let evalDispatched = false;
    let handedOffRestore = false;

    try {
      applyText(instrumented);
      shell.setImmediateInterceptor((line, kind) => {
        if (kind === "failed") {
          resolveOutcome({ kind: "failed", message: localizeHostMessage(line, uiT) });
          return false;
        }
        if (parseProfilerDoneLine(line) === runId) {
          resolveOutcome({ kind: "done" });
          return true;
        }
        const metaCount = parseProfilerMetaLine(line);
        if (metaCount !== null) {
          expectedSummaryCount = metaCount;
          return true;
        }
        const parsed = parseProfilerLine(line);
        if (parsed) {
          samples.push(parsed);
          return true;
        }
        return false;
      });

      // Allow host document sync to flush instrumented code before invoking.
      await new Promise((r) => setTimeout(r, 320));
      if (!settled) {
        evalDispatched = true;
        bridge.evaluate(buildProfilerEvalCommand(doc.module, procName, runId));
      }

      const outcome = await completion;

      if (outcome.kind === "done" || outcome.kind === "modeReturned") {
        if (samples.length > 0) {
          const truncatedWarning =
            expectedSummaryCount !== null && samples.length < expectedSummaryCount
              ? uiT("ui.vbide.profiler.incompleteResults", {
                  received: String(samples.length),
                  expected: String(expectedSummaryCount),
                })
              : "";
          profilerPane.setSamples(samples, truncatedWarning);
        } else {
          profilerPane.setSamples([], uiT("ui.vbide.profiler.noSamples", { procedure: fullProc }));
        }
        return samples;
      }

      if (outcome.kind === "failed") {
        const msg = uiT("ui.vbide.profiler.failed", { error: outcome.message });
        profilerPane.setSamples(samples, msg);
        shell.notify(msg);
        return samples;
      }

      // Timed out or stopped by user: report clearly and keep original source restoration safe
      // if the host macro is still executing (never write while VBA is in Run mode).
      const fullMsg =
        outcome.kind === "timedOut"
          ? uiT("ui.vbide.profiler.timedOut", { timeout: timeoutLabel, procedure: fullProc })
          : uiT("ui.vbide.profiler.stopped", { procedure: fullProc });
      const partialMsg =
        outcome.kind === "timedOut"
          ? uiT("ui.vbide.profiler.timedOutPartial", { timeout: timeoutLabel })
          : uiT("ui.vbide.profiler.stoppedPartial");
      profilerPane.setSamples(samples, samples.length > 0 ? partialMsg : fullMsg);
      shell.notify(fullMsg);

      // On a live WebView2 host, a tight VBA loop without DoEvents can block debug-mode polling
      // while Application.Run is still executing, so always defer restoration until the host emits
      // our completion sentinel, an error, or a return to design mode.
      const hasLiveHost =
        typeof window !== "undefined" &&
        Boolean((window as unknown as { chrome?: { webview?: unknown } }).chrome?.webview);
      if (
        evalDispatched &&
        (hasLiveHost || shell.getDebugMode() !== "design" || sawNonDesignMode)
      ) {
        handedOffRestore = true;
        let finishedDeferred = false;
        let deferredModeTimer: ReturnType<typeof setTimeout> | null = null;
        let deferredUnsub: (() => void) | null = null;
        const completeDeferredRestore = (): void => {
          if (finishedDeferred) return;
          finishedDeferred = true;
          if (deferredModeTimer !== null) {
            clearTimeout(deferredModeTimer);
            deferredModeTimer = null;
          }
          deferredUnsub?.();
          deferredUnsub = null;
          shell.setImmediateInterceptor(null);
          if (pendingProfilerRestore?.module === doc.module) {
            pendingProfilerRestore = null;
          }
          restoreOriginalOnce();
          if (samples.length > 0 && !activeProfilerCancel) {
            profilerPane.setSamples(samples);
          }
          shell.notify(uiT("ui.vbide.profiler.restoredAfterRun", { module: doc.module }));
        };

        shell.setImmediateInterceptor((line, kind) => {
          if (kind === "failed") {
            completeDeferredRestore();
            return false;
          }
          if (parseProfilerDoneLine(line) === runId) {
            completeDeferredRestore();
            return true;
          }
          const metaCount = parseProfilerMetaLine(line);
          if (metaCount !== null) {
            expectedSummaryCount = metaCount;
            return true;
          }
          const parsed = parseProfilerLine(line);
          if (parsed) {
            samples.push(parsed);
            return true;
          }
          return false;
        });

        deferredUnsub = shell.onDebugModeChange((mode) => {
          if (mode === "design" && deferredModeTimer === null) {
            deferredModeTimer = setTimeout(completeDeferredRestore, 250);
          } else if (mode !== "design" && deferredModeTimer !== null) {
            clearTimeout(deferredModeTimer);
            deferredModeTimer = null;
          }
        });

        pendingProfilerRestore = {
          module: doc.module,
          dispose: completeDeferredRestore,
        };
      }

      return samples;
    } finally {
      activeProfilerCancel = null;
      clearInterval(progressTimer);
      if (timeoutTimer !== null) clearTimeout(timeoutTimer);
      if (modeReturnTimer !== null) clearTimeout(modeReturnTimer);
      unsubscribeMode();
      if (!handedOffRestore) {
        shell.setImmediateInterceptor(null);
        restoreOriginalOnce();
      }
    }
  };

  const openWorkbookHealth = (project?: string): void => {
    const modules = collectModules();
    const userModules = modules.filter(
      (m) => !/^Xlide(Assert|TestDispatch|ImmediateScratch|Run\d*)$/i.test(m.module),
    );
    const complexityHotspots = analyzeProjectComplexity(userModules);
    const targetProject =
      project ??
      workspace.activeDocument()?.project ??
      shell.currentProjects()[0]?.name ??
      undefined;
    void bridge
      .requestReferenceMap(targetProject)
      .then((answer) => {
        const refOverrides = answer.map
          ? {
              moduleCount: Math.max(answer.map.modules.length, modules.length),
              procedureCount: answer.map.procedures.length,
              unreferencedCount: unreferencedProceduresOf(answer.map).length,
            }
          : undefined;
        shell.openWorkbookHealth(navigate, {
          fixMissingOptionExplicit,
          openDepGraph: () => {
            void openDependencyGraph(targetProject);
          },
          complexityHotspots,
          ...(refOverrides ? { refOverrides } : {}),
        });
      })
      .catch(() => {
        shell.openWorkbookHealth(navigate, {
          fixMissingOptionExplicit,
          openDepGraph: () => {
            void openDependencyGraph(targetProject);
          },
          complexityHotspots,
        });
      });
  };

  const openModuleTemplates = (): void => {
    openModuleTemplateDialog({
      insertTemplate: (kind, _name, source) => {
        const activeProject = workspace.activeDocument()?.project ?? undefined;
        const beforeDocs = new Set(
          bridge.documents
            .all()
            .map((d) => `${(d.project ?? "").toLowerCase()}\0${d.module.toLowerCase()}`),
        );
        bridge.insertComponent(kind, activeProject);
        void navigator.clipboard?.writeText(source).catch(() => {});

        // Wait up to 2.5s for the newly inserted component's model to appear and populate it
        // automatically so the user does not have to paste manually.
        const deadline = Date.now() + 2500;
        const pollNewDoc = (): void => {
          for (const d of bridge.documents.all()) {
            if (isPowerQueryFace(d)) continue;
            const key = `${(d.project ?? "").toLowerCase()}\0${d.module.toLowerCase()}`;
            if (beforeDocs.has(key)) continue;
            const model = bridge.documents.get(d.module, d.project, d.face);
            if (model && !model.isDisposed()) {
              model.pushEditOperations(
                [],
                [{ range: model.getFullModelRange(), text: source }],
                () => null,
              );
              shell.notify(uiT("ui.vbide.templates.createdNotice"));
              return;
            }
          }
          if (Date.now() < deadline) {
            setTimeout(pollNewDoc, 100);
          } else {
            shell.notify(uiT("ui.vbide.templates.createdNotice"));
          }
        };
        setTimeout(pollNewDoc, 150);
      },
      insertIntoActiveEditor: (source) => {
        const editor = workspace.activeEditor();
        const model = editor.getModel();
        if (!model || model.isDisposed()) return false;
        editor.executeEdits("xlide.newModuleFromTemplate", [
          { range: model.getFullModelRange(), text: source },
        ]);
        return true;
      },
    });
  };

  const openProjectReplace = (): void => {
    openProjectReplaceDialog({
      getModules: collectModules,
      applyReplacements: (updated) => {
        let count = 0;
        for (const item of updated) {
          const doc = bridge.documents
            .all()
            .find(
              (d) =>
                !isPowerQueryFace(d) &&
                d.module.toLowerCase() === item.module.toLowerCase() &&
                (item.project === null || d.project === item.project),
            );
          if (!doc) continue;
          const model = bridge.documents.get(doc.module, doc.project, doc.face);
          if (!model || model.isDisposed()) continue;
          model.pushEditOperations(
            [],
            [{ range: model.getFullModelRange(), text: item.source }],
            () => null,
          );
          count += item.replacedLines;
        }
        shell.notify(
          uiTPlural(
            "ui.vbide.projreplace.appliedNoticeOne",
            "ui.vbide.projreplace.appliedNotice",
            count,
          ),
        );
        return count;
      },
    });
  };

  const setBreakpointRule = (module: string, line: number, rule: BreakpointRule): boolean => {
    const bp = breakpointStore.getAt(null, module, line);
    if (!bp) return false;
    return breakpointStore.setRule(bp.project, bp.module, bp.line, rule);
  };

  return {
    collectModules,
    getProjectCallGraph,
    showCallHierarchy,
    openDependencyGraph,
    fixMissingOptionExplicit,
    profileActiveProcedure,
    stopActiveProfile,
    openWorkbookHealth,
    openModuleTemplates,
    openProjectReplace,
    setBreakpointRule,
  };
}
