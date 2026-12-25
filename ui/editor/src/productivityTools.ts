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
import { openDepGraphDialog } from "./depgraphdialog.js";
import { parseProcedureAtLine } from "./doccomment.js";
import { isPowerQueryFace } from "./documents.js";
import "./i18nCatalog.js";
import { uiT, uiTPlural } from "./i18n.js";
import { openModuleTemplateDialog } from "./moduletemplatedialog.js";
import {
  instrumentModuleForProfiling,
  parseProfilerLine,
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
  openDependencyGraph(project?: string): Promise<void>;
  fixMissingOptionExplicit(): number;
  profileActiveProcedure(targetProc?: string): Promise<readonly ProfilerSample[]>;
  openWorkbookHealth(): void;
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

  const openDependencyGraph = async (project?: string): Promise<void> => {
    const targetProject =
      project ??
      workspace.activeDocument()?.project ??
      shell.currentProjects()[0]?.name ??
      undefined;
    try {
      const answer = await bridge.requestReferenceMap(targetProject);
      if (answer.map && answer.map.modules.length > 0) {
        const depGraph = buildModuleDependencyGraphFromReferenceMap(answer.map);
        openDepGraphDialog(depGraph, { navigate });
        return;
      }
    } catch {
      // Fall back to open editor models when the host reference map is unavailable.
    }
    const modules = collectModules();
    const depGraph = buildModuleDependencyGraph(modules);
    openDepGraphDialog(depGraph, { navigate });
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

  const profileActiveProcedure = async (
    targetProc?: string,
  ): Promise<readonly ProfilerSample[]> => {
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

    shell.showPane("profiler");
    profilerPane.setRunning(
      true,
      uiT("ui.vbide.profiler.runningProc", { procedure: `${doc.module}.${procName}` }),
    );

    const samples: ProfilerSample[] = [];
    let lastSampleAt = 0;

    const instrumented = instrumentModuleForProfiling(originalSource, doc.module);
    const applyText = (text: string): void => {
      if (model.isDisposed()) return;
      const range = model.getFullModelRange();
      model.pushEditOperations([], [{ range, text }], () => null);
    };

    try {
      applyText(instrumented);
      shell.setImmediateInterceptor((line) => {
        const parsed = parseProfilerLine(line);
        if (parsed) {
          samples.push(parsed);
          lastSampleAt = Date.now();
          return true;
        }
        return false;
      });

      // Allow host document sync to flush instrumented code before invoking.
      await new Promise((r) => setTimeout(r, 320));
      bridge.evaluate(`${doc.module}.${procName}`);

      // Collect samples until 350ms of quiet after first sample or 2200ms overall timeout.
      const start = Date.now();
      while (Date.now() - start < 2200) {
        await new Promise((r) => setTimeout(r, 80));
        if (samples.length > 0 && Date.now() - lastSampleAt >= 350) {
          break;
        }
      }

      profilerPane.setSamples(samples);
      return samples;
    } finally {
      shell.setImmediateInterceptor(null);
      applyText(originalSource);
    }
  };

  const openWorkbookHealth = (): void => {
    const modules = collectModules();
    const userModules = modules.filter(
      (m) => !/^Xlide(Assert|TestDispatch|ImmediateScratch|Run\d*)$/i.test(m.module),
    );
    const complexityHotspots = analyzeProjectComplexity(userModules);
    const targetProject =
      workspace.activeDocument()?.project ?? shell.currentProjects()[0]?.name ?? undefined;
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
            void openDependencyGraph();
          },
          complexityHotspots,
          ...(refOverrides ? { refOverrides } : {}),
        });
      })
      .catch(() => {
        shell.openWorkbookHealth(navigate, {
          fixMissingOptionExplicit,
          openDepGraph: () => {
            void openDependencyGraph();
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
    openWorkbookHealth,
    openModuleTemplates,
    openProjectReplace,
    setBreakpointRule,
  };
}
