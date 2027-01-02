/*
 * Live Code Style "Show in Problems" diagnostics (#673):
 * - Runs only when at least one enabled rule is opted into `autoStyle.problemRules`.
 * - Zero overhead (and clears markers/findings immediately) when `problemRules` is empty or
 *   Code Style is paused.
 * - Uses a dedicated Monaco marker owner (`xlide-codestyle`) at `MarkerSeverity.Info` so Code
 *   Style hints never collide with analyzer (`xlide`) or Power Query (`xlide-pq`) diagnostics.
 * - Provides surgical right-click actions: Fix rule in module, Suppress inline, and Hide from Problems.
 */

import * as monaco from "monaco-editor/editor/editor.api.js";
import type { EditorBridge } from "../bridge.js";
import {
  activeProblemRulesOf,
  cloneCodeStyleConfig,
  ensureCodeStyleNamesLoaded,
  formatVbaCodeStyle,
  isFullNamesTableLoaded,
} from "../codestyle/index.js";
import {
  docKeyOf,
  namesTheSameProject,
  type DocumentId,
  type DocumentStore,
} from "../documents.js";
import { markNotTyped, syncModelEolToOutput } from "../format.js";
import { uiT } from "../i18n.js";
import { currentSettings, onSettingsApplied } from "../settings.js";
import type { Shell } from "../shell.js";
import type { ShellFinding } from "../shellTypes.js";
import { VBA_LANGUAGE_ID } from "../vba.js";
import type { Workspace } from "../workspace.js";

export const CODE_STYLE_MARKER_OWNER = "xlide-codestyle";

const EDIT_SCAN_DEBOUNCE_MS = 220;

interface CachedDocResult {
  versionId: number;
  findings: ShellFinding[];
}

export interface CodeStyleProblemsDeps {
  documents: DocumentStore;
  getBridge: () => EditorBridge;
  getWorkspace: () => Workspace | undefined;
  getShell: () => Shell | undefined;
}

export interface CodeStyleProblemsController {
  scheduleAll(delayMs?: number): void;
  handleDocumentTextChanged(module: string, project: string | null): void;
  handleDocumentClosed(id: DocumentId, model: monaco.editor.ITextModel): void;
  handleClearAll(): void;
  renameProject(oldProject: string, newProject: string): void;
  suppressFindingInline(module: string, project: string | null, line: number, code: string): void;
  fixRuleInModule(module: string, project: string | null, code: string): void;
  hideRuleFromProblems(code: string): void;
  dispose(): void;
}

function isIgnoredProject(
  project: string | null | undefined,
  ignoredProjects: readonly string[],
): boolean {
  if (!project || ignoredProjects.length === 0) {
    return false;
  }
  return ignoredProjects.some((ignored) => namesTheSameProject(project, ignored));
}

function clampMarkerRange(
  model: monaco.editor.ITextModel,
  line: number,
  column: number,
  endLine: number,
  endColumn: number,
): { startLineNumber: number; startColumn: number; endLineNumber: number; endColumn: number } {
  const lineCount = Math.max(1, model.getLineCount());
  const startLineNumber = Math.min(Math.max(1, line), lineCount);
  const clampedEndLine = Math.min(Math.max(startLineNumber, endLine), lineCount);
  const startLineMax = model.getLineMaxColumn(startLineNumber);
  const endLineMax = model.getLineMaxColumn(clampedEndLine);
  let startColumn = Math.min(Math.max(1, column), startLineMax);
  let finalEndColumn = Math.min(Math.max(1, endColumn), endLineMax);
  if (clampedEndLine === startLineNumber && finalEndColumn <= startColumn) {
    if (startColumn < startLineMax) {
      finalEndColumn = startColumn + 1;
    } else if (startColumn > 1) {
      startColumn -= 1;
      finalEndColumn = startLineMax;
    }
  }
  return {
    startLineNumber,
    startColumn,
    endLineNumber: clampedEndLine,
    endColumn: finalEndColumn,
  };
}

export function createCodeStyleProblemsController(
  deps: CodeStyleProblemsDeps,
): CodeStyleProblemsController {
  const { documents, getBridge, getWorkspace, getShell } = deps;
  const cache = new Map<string, CachedDocResult>();
  const modelsWithMarkers = new Set<monaco.editor.ITextModel>();
  let timer: number | undefined;
  let lastSettingsSig = "";
  let namesLoadRequested = false;
  let disposed = false;

  const clearAllMarkersAndFindings = (): void => {
    for (const model of modelsWithMarkers) {
      if (!model.isDisposed()) {
        monaco.editor.setModelMarkers(model, CODE_STYLE_MARKER_OWNER, []);
      }
    }
    modelsWithMarkers.clear();
    for (const id of documents.all()) {
      if (id.face) continue;
      const model = documents.get(id.module, id.project);
      if (model && !model.isDisposed()) {
        monaco.editor.setModelMarkers(model, CODE_STYLE_MARKER_OWNER, []);
      }
    }
    cache.clear();
    getShell()?.setCodeStyleFindings([]);
    getWorkspace()?.setCodeStyleFindings([]);
  };

  const scanNow = (): void => {
    timer = undefined;
    if (disposed) return;

    const settings = currentSettings();
    const cs = settings.codeStyle;
    const problemRules = activeProblemRulesOf(cs);

    if (problemRules.size === 0) {
      lastSettingsSig = "";
      clearAllMarkersAndFindings();
      return;
    }

    if (
      !namesLoadRequested &&
      !isFullNamesTableLoaded() &&
      (problemRules.has("identifier-case") || problemRules.has("keyword-case"))
    ) {
      namesLoadRequested = true;
      void ensureCodeStyleNamesLoaded().then(() => {
        if (!disposed) {
          cache.clear();
          scheduleAll(0);
        }
      });
    }

    const sortedRules = [...problemRules].sort();
    const settingsSig = JSON.stringify([
      cs.enabled,
      cs.preset,
      cs.indentWidth,
      cs.indentStyle,
      cs.tabWidth,
      cs.lineEnding,
      cs.hosts,
      cs.rules,
      sortedRules,
      settings.ignoredProjects,
    ]);
    if (settingsSig !== lastSettingsSig) {
      lastSettingsSig = settingsSig;
      cache.clear();
    }

    const activeKeys = new Set<string>();
    const allFindings: ShellFinding[] = [];

    for (const id of documents.all()) {
      if (id.face) continue;
      const model = documents.get(id.module, id.project);
      if (!model || model.isDisposed() || model.getLanguageId() !== VBA_LANGUAGE_ID) {
        continue;
      }

      const key = docKeyOf(id.module, id.project);
      activeKeys.add(key);

      if (isIgnoredProject(id.project, settings.ignoredProjects)) {
        if (modelsWithMarkers.has(model)) {
          monaco.editor.setModelMarkers(model, CODE_STYLE_MARKER_OWNER, []);
          modelsWithMarkers.delete(model);
        }
        cache.delete(key);
        continue;
      }

      const versionId = model.getVersionId();
      const cached = cache.get(key);
      if (cached && cached.versionId === versionId) {
        for (const f of cached.findings) {
          allFindings.push(f);
        }
        continue;
      }

      const result = formatVbaCodeStyle(model.getValue(), cs, {
        forceSpaces: true,
        onlyRules: problemRules,
        collectViolations: true,
      });

      const docFindings: ShellFinding[] = [];
      const markers: monaco.editor.IMarkerData[] = [];

      if (!result.safetyRefused) {
        for (const v of result.violations) {
          docFindings.push({
            module: id.module,
            project: id.project,
            code: v.rule,
            message: v.message,
            severity: "info",
            line: v.line,
            column: v.column,
          });
          const range = clampMarkerRange(model, v.line, v.column, v.endLine, v.endColumn);
          markers.push({
            severity: monaco.MarkerSeverity.Info,
            code: v.rule,
            source: "XLIDE Code Style",
            message: v.message,
            ...range,
          });
        }
      }

      monaco.editor.setModelMarkers(model, CODE_STYLE_MARKER_OWNER, markers);
      if (markers.length > 0) {
        modelsWithMarkers.add(model);
      } else {
        modelsWithMarkers.delete(model);
      }

      cache.set(key, { versionId, findings: docFindings });
      for (const f of docFindings) {
        allFindings.push(f);
      }
    }

    for (const cachedKey of [...cache.keys()]) {
      if (!activeKeys.has(cachedKey)) {
        cache.delete(cachedKey);
      }
    }

    for (const model of [...modelsWithMarkers]) {
      if (model.isDisposed()) {
        modelsWithMarkers.delete(model);
      }
    }

    getShell()?.setCodeStyleFindings(allFindings);
    getWorkspace()?.setCodeStyleFindings(allFindings);
  };

  const scheduleAll = (delayMs = 0): void => {
    if (disposed) return;
    if (timer !== undefined) {
      window.clearTimeout(timer);
      timer = undefined;
    }
    if (delayMs <= 0) {
      scanNow();
      return;
    }
    timer = window.setTimeout(scanNow, delayMs);
  };

  const handleDocumentTextChanged = (module: string, project: string | null): void => {
    if (disposed) return;
    const cs = currentSettings().codeStyle;
    if (activeProblemRulesOf(cs).size === 0) {
      return;
    }
    cache.delete(docKeyOf(module, project));
    scheduleAll(EDIT_SCAN_DEBOUNCE_MS);
  };

  const handleDocumentClosed = (id: DocumentId, model: monaco.editor.ITextModel): void => {
    if (id.face) return;
    if (!model.isDisposed()) {
      monaco.editor.setModelMarkers(model, CODE_STYLE_MARKER_OWNER, []);
    }
    modelsWithMarkers.delete(model);
    const key = docKeyOf(id.module, id.project);
    if (cache.delete(key)) {
      scheduleAll(0);
    }
  };

  const handleClearAll = (): void => {
    if (timer !== undefined) {
      window.clearTimeout(timer);
      timer = undefined;
    }
    clearAllMarkersAndFindings();
  };

  const renameProject = (oldProject: string, newProject: string): void => {
    const oldLow = oldProject.trim().toLowerCase();
    const nextTrimmed = newProject.trim();
    const nextLow = nextTrimmed.toLowerCase();
    if (!oldLow || !nextLow || oldLow === nextLow) return;
    const prefix = `${oldLow}\0`;
    const nextPrefix = `${nextLow}\0`;
    for (const [key, entry] of [...cache.entries()]) {
      if (key.startsWith(prefix)) {
        cache.delete(key);
        cache.set(`${nextPrefix}${key.slice(prefix.length)}`, {
          versionId: entry.versionId,
          findings: entry.findings.map((f) => ({ ...f, project: nextTrimmed })),
        });
      }
    }
    scheduleAll(0);
  };

  const suppressFindingInline = (
    module: string,
    project: string | null,
    line: number,
    code: string,
  ): void => {
    const model = documents.get(module, project) ?? documents.get(module, null);
    if (!model || model.isDisposed() || model.getLanguageId() !== VBA_LANGUAGE_ID) {
      getBridge().navigate(module, line, 1, false, project ?? undefined);
      return;
    }
    const clampedLine = Math.min(Math.max(1, line), model.getLineCount());
    const indent = /^[ \t]*/.exec(model.getLineContent(clampedLine))?.[0] ?? "";
    const directive = `${indent}'@xlide-style-ignore-next-line: ${code}${model.getEOL()}`;
    markNotTyped(model);
    model.pushEditOperations(
      [],
      [
        {
          range: new monaco.Range(clampedLine, 1, clampedLine, 1),
          text: directive,
        },
      ],
      () => null,
    );
    cache.delete(docKeyOf(module, project));
    scheduleAll(0);
  };

  const fixRuleInModule = (module: string, project: string | null, code: string): void => {
    const runFix = (): void => {
      const model = documents.get(module, project) ?? documents.get(module, null);
      if (!model || model.isDisposed() || model.getLanguageId() !== VBA_LANGUAGE_ID) {
        getBridge().navigate(module, 1, 1, false, project ?? undefined);
        return;
      }
      const cs = currentSettings().codeStyle;
      const result = formatVbaCodeStyle(model.getValue(), cs, {
        forceSpaces: true,
        onlyRules: new Set([code]),
        collectViolations: false,
      });
      if (result.safetyRefused) {
        getShell()?.notify(
          uiT("ui.vbide.codestyle.safetyRefusedNotice", { reason: result.safetyRefused }),
        );
        return;
      }
      if (!result.changed) {
        scheduleAll(0);
        return;
      }
      const activeEd = getWorkspace()?.activeEditor();
      const isActiveModel = activeEd?.getModel() === model;
      const beforeSelections = isActiveModel ? (activeEd.getSelections() ?? []) : [];
      const outLines = result.output.split(/\r?\n/);
      const clampedSelections = beforeSelections.map((sel) => {
        const sLine = Math.min(Math.max(1, sel.selectionStartLineNumber), outLines.length);
        const eLine = Math.min(Math.max(1, sel.positionLineNumber), outLines.length);
        const sCol = Math.min(
          Math.max(1, sel.selectionStartColumn),
          (outLines[sLine - 1]?.length ?? 0) + 1,
        );
        const eCol = Math.min(
          Math.max(1, sel.positionColumn),
          (outLines[eLine - 1]?.length ?? 0) + 1,
        );
        return new monaco.Selection(sLine, sCol, eLine, eCol);
      });
      syncModelEolToOutput(model, result.output);
      if (model.getValue() !== result.output) {
        markNotTyped(model);
        model.pushEditOperations(
          beforeSelections,
          [{ range: model.getFullModelRange(), text: result.output }],
          () => clampedSelections,
        );
      }
      cache.delete(docKeyOf(module, project));
      scheduleAll(0);
    };

    if ((code === "identifier-case" || code === "keyword-case") && !isFullNamesTableLoaded()) {
      void ensureCodeStyleNamesLoaded().then(runFix);
      return;
    }
    runFix();
  };

  const hideRuleFromProblems = (code: string): void => {
    const next = cloneCodeStyleConfig(currentSettings().codeStyle);
    const filtered = (next.autoStyle.problemRules ?? []).filter((c) => c !== code);
    next.autoStyle = {
      ...next.autoStyle,
      problemRules: filtered,
    };
    getBridge().changeSetting("codeStyle", next);
  };

  const settingsSub = onSettingsApplied(() => {
    scheduleAll(0);
  });

  const dispose = (): void => {
    disposed = true;
    if (timer !== undefined) {
      window.clearTimeout(timer);
      timer = undefined;
    }
    settingsSub();
    clearAllMarkersAndFindings();
  };

  return {
    scheduleAll,
    handleDocumentTextChanged,
    handleDocumentClosed,
    handleClearAll,
    renameProject,
    suppressFindingInline,
    fixRuleInModule,
    hideRuleFromProblems,
    dispose,
  };
}
