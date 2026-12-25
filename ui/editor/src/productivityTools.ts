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
  buildProjectCallGraph,
  type CallGraphModuleInput,
} from "./callgraph.js";
import type { CallHierarchyPane } from "./callhierarchypane.js";
import { analyzeProjectComplexity } from "./complexity.js";
import { openDepGraphDialog } from "./depgraphdialog.js";
import { parseProcedureAtLine } from "./doccomment.js";
import { isPowerQueryFace } from "./documents.js";
import "./i18nCatalog.js";
import { uiT } from "./i18n.js";
import { openModuleTemplateDialog } from "./moduletemplatedialog.js";
import {
  instrumentModuleForProfiling,
  parseProfilerLine,
  type ProfilerSample,
} from "./profiler.js";
import type { ProfilerPane } from "./profilerpane.js";
import { openProjectReplaceDialog } from "./projectreplacedialog.js";
import type { Shell } from "./shell.js";
import { ensureOptionExplicit } from "./vbarefactors.js";
import type { Workspace } from "./workspace.js";

export interface ProductivityToolsApi {
  collectModules(): CallGraphModuleInput[];
  showCallHierarchy(
    module?: string,
    procedure?: string,
    direction?: "incoming" | "outgoing",
  ): boolean;
  openDependencyGraph(): void;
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
    let modName = module;
    let procName = procedure;

    if (!modName || !procName) {
      const editor = workspace.activeEditor();
      const model = editor.getModel();
      const doc = workspace.activeDocument();
      const pos = editor.getPosition();
      if (!model || !doc || !pos || isPowerQueryFace(doc)) {
        shell.notify(uiT("ui.vbide.callhierarchy.noProcedure"));
        return false;
      }
      modName = doc.module;
      const lines = model.getValue().split(/\r?\n/);
      // Check word under caret first (if calling a procedure), otherwise enclosing procedure.
      const word = model.getWordAtPosition(pos);
      const graph = buildProjectCallGraph(collectModules());
      if (word && graph.procedures.some((p) => p.name.toLowerCase() === word.word.toLowerCase())) {
        const matched =
          graph.procedures.find(
            (p) =>
              p.module.toLowerCase() === modName!.toLowerCase() &&
              p.name.toLowerCase() === word.word.toLowerCase(),
          ) ?? graph.procedures.find((p) => p.name.toLowerCase() === word.word.toLowerCase());
        if (matched) {
          modName = matched.module;
          procName = matched.name;
        }
      }
      if (!procName) {
        // Walk upward from caret to find enclosing procedure header.
        for (let ln = pos.lineNumber; ln >= 1; ln--) {
          const parsed = parseProcedureAtLine(lines, ln);
          if (parsed) {
            procName = parsed.name;
            break;
          }
        }
      }
    }

    if (!modName || !procName) {
      shell.notify(uiT("ui.vbide.callhierarchy.noProcedure"));
      return false;
    }

    shell.showPane("callhierarchy");
    callHierarchyPane.inspect(modName, procName, direction);
    return true;
  };

  const openDependencyGraph = (): void => {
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
        ? uiT("ui.vbide.refactor.optionExplicitFixed", { count: String(fixed) })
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
    const complexityHotspots = analyzeProjectComplexity(modules);
    shell.openWorkbookHealth(navigate, {
      fixMissingOptionExplicit,
      openDepGraph: openDependencyGraph,
      complexityHotspots,
    });
  };

  const openModuleTemplates = (): void => {
    openModuleTemplateDialog({
      insertTemplate: (kind, _name, source) => {
        const activeProject = workspace.activeDocument()?.project ?? undefined;
        bridge.insertComponent(kind, activeProject);
        void navigator.clipboard?.writeText(source).catch(() => {});
        shell.notify(uiT("ui.vbide.templates.createdNotice"));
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
        shell.notify(uiT("ui.vbide.projreplace.appliedNotice", { count: String(count) }));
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
