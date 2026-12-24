/*
 * Orchestrates high-level VBA productivity tools across the active workspace:
 *   - Interactive Call Hierarchy pane (Incoming / Outgoing)
 *   - Module Dependency Graph modal (interactive SVG + Mermaid export)
 *   - Project-wide Fix Missing Option Explicit
 *   - Non-destructive Procedure Profiler runner (snapshots module, instruments with Timer,
 *     executes in Excel Immediate, aggregates hotspots, and ALWAYS restores original source)
 */

import type { EditorBridge } from "./bridge.js";
import {
  buildModuleDependencyGraph,
  buildProjectCallGraph,
  type CallGraphModuleInput,
} from "./callgraph.js";
import type { CallHierarchyPane } from "./callhierarchypane.js";
import { openDepGraphDialog } from "./depgraphdialog.js";
import { parseProcedureAtLine } from "./doccomment.js";
import { isPowerQueryFace } from "./documents.js";
import "./i18nCatalog.js";
import { uiT } from "./i18n.js";
import {
  instrumentModuleForProfiling,
  parseProfilerLine,
  type ProfilerSample,
} from "./profiler.js";
import type { ProfilerPane } from "./profilerpane.js";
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
}

export function createProductivityTools(deps: {
  bridge: EditorBridge;
  workspace: Workspace;
  shell: Shell;
  callHierarchyPane: CallHierarchyPane;
  profilerPane: ProfilerPane;
}): ProductivityToolsApi {
  const { bridge, workspace, shell, callHierarchyPane, profilerPane } = deps;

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
    shell.openWorkbookHealth(navigate, {
      fixMissingOptionExplicit,
      openDepGraph: openDependencyGraph,
    });
  };

  return {
    collectModules,
    showCallHierarchy,
    openDependencyGraph,
    fixMissingOptionExplicit,
    profileActiveProcedure,
    openWorkbookHealth,
  };
}
