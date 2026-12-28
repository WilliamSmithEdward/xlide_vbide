import type * as monaco from "monaco-editor/editor/editor.api.js";
import { showContextMenu } from "../contextmenu.js";
import { POWER_QUERY_FACE, isPowerQueryFace, type DocumentStore } from "../documents.js";
import { localizeHostMessage } from "../hostmessagei18n.js";
import { isImeComposing, uiT } from "../i18n.js";
import { openModal } from "../modal.js";
import { unquoteMIdentifier } from "../powerquery/mCatalog.js";
import { formatMDocument } from "../powerquery/mFormat.js";
import { POWER_QUERY_LANGUAGE_ID, getModelMParse } from "../powerquery/mLanguage.js";
import {
  computeRelatedQueryRewrites,
  findQueryReferences,
  rewriteQueryReferences,
} from "../powerquery/mLineage.js";
import { collectLocalBindingReferences, resolveIdentifierAtOffset } from "../powerquery/mParser.js";
import { confirmDeletePowerQuery } from "../powerquery/pqmodal.js";
import { openReferencesDialog } from "../referencesdialog.js";
import { currentSettings } from "../settings.js";
import type { Shell } from "../shell.js";
import type { Workspace } from "../workspace.js";
import type { PowerQueryRuntime } from "./powerQueryRuntime.js";

export interface PowerQueryMenusDeps {
  documents: DocumentStore;
  pqRuntime: PowerQueryRuntime;
  pqContextRefreshers: Set<() => void>;
  getWorkspace: () => Workspace | undefined;
  getShell: () => Shell | undefined;
}

export interface PowerQueryMenusController {
  promptNewPowerQuery(project: string): void;
  registerExplorerMenus(shell: Shell): void;
  editorActionHandlers(
    openLanguagePicker: () => void,
    openCodeStyle: () => void,
  ): {
    findPowerQueryReferences: (target: monaco.editor.ICodeEditor) => boolean;
    openPowerQueryExplorer: () => void;
    refreshAllPowerQueries: () => void;
    applyCurrentPowerQuery: () => void;
    discardCurrentPowerQuery: () => void;
    refreshCurrentPowerQuery: () => void;
    togglePowerQueryPreview: () => void;
    formatCurrentPowerQuery: (target: monaco.editor.ICodeEditor) => void;
    newPowerQuery: () => void;
    reloadPowerQueryList: () => void;
    isPowerQueryHost: () => boolean;
    registerHostContextRefresher: (fn: () => void) => () => void;
    openLanguagePicker: () => void;
    openCodeStyle: () => void;
  };
}

export function createPowerQueryMenus(deps: PowerQueryMenusDeps): PowerQueryMenusController {
  const { documents, pqRuntime, pqContextRefreshers, getWorkspace, getShell } = deps;
  const pqStore = pqRuntime.store;

  const openQuickPqPrompt = (
    title: string,
    label: string,
    initialValue: string,
    confirmText: string,
    onSubmit: (value: string) => Promise<void>,
  ): void => {
    const dlg = openModal({ backdropId: "pq-prompt-backdrop", cardId: "pq-prompt", label: title });
    const head = document.createElement("div");
    head.className = "modal-head";
    const h = document.createElement("h2");
    h.className = "modal-title";
    h.textContent = title;
    head.appendChild(h);

    const body = document.createElement("div");
    body.className = "pq-prompt-body";
    const lbl = document.createElement("label");
    lbl.textContent = label;
    lbl.htmlFor = "pq-prompt-input";
    const input = document.createElement("input");
    input.id = "pq-prompt-input";
    input.type = "text";
    input.className = "modal-text-input";
    input.value = initialValue;
    body.append(lbl, input);

    const buttons = document.createElement("div");
    buttons.className = "modal-buttons";
    const cancel = document.createElement("button");
    cancel.type = "button";
    cancel.className = "modal-button";
    cancel.textContent = uiT("ui.vbide.common.cancel");
    cancel.addEventListener("click", () => dlg.dismiss());
    const ok = document.createElement("button");
    ok.type = "button";
    ok.className = "modal-button primary";
    ok.textContent = confirmText;
    const submit = async (): Promise<void> => {
      dlg.dismiss();
      try {
        await onSubmit(input.value);
      } catch (err) {
        const message = err instanceof Error ? err.message : String(err);
        getShell()?.notify(uiT("ui.vbide.pq.actionFailed", { message }));
      }
    };
    ok.addEventListener("click", () => {
      void submit();
    });
    input.addEventListener("keydown", (e) => {
      if (isImeComposing(e)) return;
      if (e.key === "Enter") {
        e.preventDefault();
        void submit();
      }
    });
    buttons.append(cancel, ok);
    dlg.card.append(head, body, buttons);
    input.focus();
    input.select();
  };

  const uniquePqName = (project: string, base: string): string => {
    const wb = pqStore.findWorkbook(project);
    const existing = new Set((wb?.queries ?? []).map((q) => q.name.toLowerCase()));
    if (!existing.has(base.toLowerCase())) return base;
    const stem = base.replace(/\d+$/, "");
    let n = 1;
    while (existing.has(`${stem}${n}`.toLowerCase())) n++;
    return `${stem}${n}`;
  };

  const promptNewPowerQuery = (project: string): void => {
    const defName = uniquePqName(project, "Query1");
    openQuickPqPrompt(
      uiT("ui.vbide.pq.prompt.newQueryTitle"),
      uiT("ui.vbide.pq.prompt.queryName"),
      defName,
      uiT("ui.vbide.pq.prompt.create"),
      async (raw) => {
        const name = raw.trim();
        if (!name) return;
        const reply = await pqRuntime.createQuery(
          project,
          name,
          'let\r\n    Source = ""\r\nin\r\n    Source',
          "",
        );
        getShell()?.notify(
          reply.ok
            ? reply.detail
              ? localizeHostMessage(reply.detail, uiT)
              : uiT("ui.vbide.pq.createdNotice", { name })
            : reply.refusal
              ? localizeHostMessage(reply.refusal, uiT)
              : uiT("ui.vbide.pq.createFailed"),
        );
        if (reply.ok) pqRuntime.openCodeTab(project, name);
      },
    );
  };

  const registerExplorerMenus = (shell: Shell): void => {
    shell.setPowerQueryStore(pqStore, {
      openCode: (project, queryName, line) => pqRuntime.openCodeTab(project, queryName, line),
      openModal: (project, queryName) => pqRuntime.modal.open({ project, queryName }),
      newQuery: (project) => promptNewPowerQuery(project),
      sectionContext: (project, x, y) => {
        showContextMenu(x, y, [
          {
            label: uiT("ui.vbide.pq.menu.openWorkbench"),
            run: () => pqRuntime.modal.open({ project }),
          },
          {},
          {
            label: uiT("ui.vbide.pq.menu.newBlankQuery"),
            run: () => {
              const defName = uniquePqName(project, "Query1");
              openQuickPqPrompt(
                uiT("ui.vbide.pq.prompt.newQueryTitle"),
                uiT("ui.vbide.pq.prompt.queryName"),
                defName,
                uiT("ui.vbide.pq.prompt.create"),
                async (raw) => {
                  const name = raw.trim();
                  if (!name) return;
                  const reply = await pqRuntime.createQuery(
                    project,
                    name,
                    'let\r\n    Source = ""\r\nin\r\n    Source',
                    "",
                  );
                  getShell()?.notify(
                    reply.ok
                      ? reply.detail
                        ? localizeHostMessage(reply.detail, uiT)
                        : uiT("ui.vbide.pq.createdNotice", { name })
                      : reply.refusal
                        ? localizeHostMessage(reply.refusal, uiT)
                        : uiT("ui.vbide.pq.createFailed"),
                  );
                  if (reply.ok) pqRuntime.openCodeTab(project, name);
                },
              );
            },
          },
          {
            label: uiT("ui.vbide.pq.menu.newParameter"),
            run: () => {
              const defName = uniquePqName(project, "Param1");
              openQuickPqPrompt(
                uiT("ui.vbide.pq.prompt.newParamTitle"),
                uiT("ui.vbide.pq.prompt.paramName"),
                defName,
                uiT("ui.vbide.pq.prompt.create"),
                async (raw) => {
                  const name = raw.trim();
                  if (!name) return;
                  const formula =
                    '"Value" meta [IsParameterQuery=true, Type="Text", IsParameterQueryRequired=true]';
                  const reply = await pqRuntime.createQuery(
                    project,
                    name,
                    formula,
                    uiT("ui.vbide.pq.template.parameterDesc"),
                  );
                  getShell()?.notify(
                    reply.ok
                      ? reply.detail
                        ? localizeHostMessage(reply.detail, uiT)
                        : uiT("ui.vbide.pq.createdNotice", { name })
                      : reply.refusal
                        ? localizeHostMessage(reply.refusal, uiT)
                        : uiT("ui.vbide.pq.createFailed"),
                  );
                  if (reply.ok) pqRuntime.openCodeTab(project, name);
                },
              );
            },
          },
          {
            label: uiT("ui.vbide.pq.menu.newFunction"),
            run: () => {
              const defName = uniquePqName(project, "fnCustom1");
              openQuickPqPrompt(
                uiT("ui.vbide.pq.prompt.newFuncTitle"),
                uiT("ui.vbide.pq.prompt.funcName"),
                defName,
                uiT("ui.vbide.pq.prompt.create"),
                async (raw) => {
                  const name = raw.trim();
                  if (!name) return;
                  const formula =
                    "(input as text) as text =>\r\nlet\r\n    Result = Text.Trim(input)\r\nin\r\n    Result";
                  const reply = await pqRuntime.createQuery(
                    project,
                    name,
                    formula,
                    uiT("ui.vbide.pq.template.customFunctionDesc"),
                  );
                  getShell()?.notify(
                    reply.ok
                      ? reply.detail
                        ? localizeHostMessage(reply.detail, uiT)
                        : uiT("ui.vbide.pq.createdNotice", { name })
                      : reply.refusal
                        ? localizeHostMessage(reply.refusal, uiT)
                        : uiT("ui.vbide.pq.createFailed"),
                  );
                  if (reply.ok) pqRuntime.openCodeTab(project, name);
                },
              );
            },
          },
          {},
          {
            label: uiT("ui.vbide.pq.menu.refreshAll"),
            run: () => {
              void pqRuntime.refreshWithNotice(project);
            },
          },
          {
            label: uiT("ui.vbide.pq.menu.reloadFromExcel"),
            run: () => {
              void pqRuntime.refreshList();
            },
          },
        ]);
      },
      queryContext: (project, queryName, x, y) => {
        const found = pqStore.findQuery(project, queryName);
        showContextMenu(x, y, [
          {
            label: uiT("ui.vbide.pq.menu.openInCodeView"),
            run: () => pqRuntime.openCodeTab(project, queryName),
          },
          {
            label: uiT("ui.vbide.pq.menu.openInWorkbench"),
            run: () => pqRuntime.modal.open({ project, queryName }),
          },
          {},
          {
            label: uiT("ui.vbide.pq.menu.refreshQuery"),
            run: () => {
              void pqRuntime.refreshWithNotice(project, queryName);
            },
          },
          {
            label: uiT("ui.vbide.pq.menu.renameQuery"),
            run: () => {
              openQuickPqPrompt(
                uiT("ui.vbide.pq.prompt.renameTitle"),
                uiT("ui.vbide.pq.prompt.renameLabel"),
                queryName,
                uiT("ui.vbide.pq.prompt.rename"),
                async (raw) => {
                  const newName = raw.trim();
                  if (!newName || newName === queryName) return;
                  const wb = pqStore.findWorkbook(project);
                  const draft = pqStore.getDraft(project, queryName);
                  const currentFormula = pqStore.getEffectiveFormula(project, queryName);
                  const selfRewritten = rewriteQueryReferences(currentFormula, queryName, newName);
                  const formulaToSave =
                    selfRewritten.count > 0 ? selfRewritten.formula : currentFormula;

                  const relatedUpdates = computeRelatedQueryRewrites(
                    (wb?.queries ?? []).map((other) => ({
                      name: other.name,
                      formula: pqStore.getEffectiveFormula(project, other.name),
                    })),
                    queryName,
                    newName,
                  );
                  const canonProj = pqStore.canonicalProject(project);
                  const hadOpenTab = documents.get(queryName, canonProj, POWER_QUERY_FACE) !== null;
                  const reply = await pqRuntime.updateQuery(canonProj, queryName, {
                    newName,
                    ...(draft?.dirty || selfRewritten.count > 0 ? { formula: formulaToSave } : {}),
                    ...(draft ? { description: draft.description } : {}),
                    ...(relatedUpdates.length > 0 ? { relatedUpdates } : {}),
                  });
                  if (reply.ok) {
                    pqRuntime.clearDiagTimer(canonProj, queryName);
                    pqStore.clearDraft(canonProj, queryName);
                    for (const dep of relatedUpdates) {
                      pqRuntime.clearDiagTimer(canonProj, dep.name);
                      pqStore.clearDraft(canonProj, dep.name);
                      pqRuntime.syncOpenCodeModel(canonProj, dep.name, dep.formula);
                    }
                    pqRuntime.syncOpenCodeModel(canonProj, newName, formulaToSave);
                    if (hadOpenTab && newName !== queryName) {
                      pqRuntime.openCodeTab(canonProj, newName);
                    }
                  }
                  getShell()?.notify(
                    reply.ok
                      ? reply.detail
                        ? localizeHostMessage(reply.detail, uiT)
                        : uiT("ui.vbide.pq.renamedNotice", { oldName: queryName, newName })
                      : reply.refusal
                        ? localizeHostMessage(reply.refusal, uiT)
                        : uiT("ui.vbide.pq.renameFailed"),
                  );
                },
              );
            },
          },
          {
            label: uiT("ui.vbide.pq.menu.editDescription"),
            run: () => {
              openQuickPqPrompt(
                uiT("ui.vbide.pq.prompt.descTitle"),
                uiT("ui.vbide.pq.prompt.descLabel", { name: queryName }),
                found?.query.description ?? "",
                uiT("ui.vbide.themes.save"),
                async (desc) => {
                  const reply = await pqRuntime.updateQuery(project, queryName, {
                    description: desc,
                  });
                  getShell()?.notify(
                    reply.ok
                      ? uiT("ui.vbide.pq.updatedDescNotice", { name: queryName })
                      : reply.refusal
                        ? localizeHostMessage(reply.refusal, uiT)
                        : uiT("ui.vbide.pq.updateFailed"),
                  );
                },
              );
            },
          },
          {
            label: uiT("ui.vbide.pq.menu.duplicateQuery"),
            run: () => {
              const copyName = uniquePqName(project, `${queryName}_Copy`);
              const formula = pqStore.getEffectiveFormula(project, queryName);
              void pqRuntime
                .createQuery(project, copyName, formula, found?.query.description ?? "")
                .then((reply) => {
                  getShell()?.notify(
                    reply.ok
                      ? uiT("ui.vbide.pq.duplicatedNotice", { name: queryName, copyName })
                      : reply.refusal
                        ? localizeHostMessage(reply.refusal, uiT)
                        : uiT("ui.vbide.pq.duplicateFailed"),
                  );
                  if (reply.ok) pqRuntime.openCodeTab(project, copyName);
                });
            },
          },
          {
            label: uiT("ui.vbide.pq.menu.copyMFormula"),
            run: () => {
              void navigator.clipboard
                ?.writeText(pqStore.getEffectiveFormula(project, queryName))
                .catch(() => {});
              getShell()?.notify(uiT("ui.vbide.pq.copiedMNotice", { name: queryName }));
            },
          },
          {
            label: uiT("ui.vbide.hotkeys.cmd.findAllReferences"),
            run: () => {
              const wb = pqStore.findWorkbook(project);
              if (!wb) return;
              const refs = findQueryReferences(
                wb.queries.map((q) => ({
                  name: q.name,
                  formula: pqStore.getEffectiveFormula(project, q.name),
                })),
                queryName,
              );
              openReferencesDialog(
                queryName,
                refs.map((r) => ({
                  module: r.queryName,
                  project,
                  line: r.line,
                  column: r.column,
                  length: r.end - r.start,
                  preview: r.preview,
                })),
                { navigate: (mod, line) => pqRuntime.openCodeTab(project, mod, line) },
              );
            },
          },
          {},
          {
            label: uiT("ui.vbide.pq.menu.deleteQuery"),
            run: () => {
              void confirmDeletePowerQuery(pqStore, project, queryName).then((choice) => {
                if (!choice.confirmed) return;
                void pqRuntime
                  .deleteQuery(project, queryName, choice.deleteConnection)
                  .then((reply) => {
                    getShell()?.notify(
                      reply.ok
                        ? reply.detail
                          ? localizeHostMessage(reply.detail, uiT)
                          : uiT("ui.vbide.pq.deletedNotice", { name: queryName })
                        : reply.refusal
                          ? localizeHostMessage(reply.refusal, uiT)
                          : uiT("ui.vbide.pq.deleteFailed"),
                    );
                  });
              });
            },
          },
        ]);
      },
    });
  };

  const editorActionHandlers = (
    openLanguagePicker: () => void,
    openCodeStyle: () => void,
  ) => ({
    findPowerQueryReferences: (target: monaco.editor.ICodeEditor) => {
      const m = target.getModel();
      const pos = target.getPosition();
      if (!m || !pos || m.getLanguageId() !== "powerquery") return false;
      const docId = documents.idOf(m);
      const proj = docId?.project ?? pqStore.getSnapshot().workbooks[0]?.display ?? "";
      const word = unquoteMIdentifier(m.getWordAtPosition(pos)?.word ?? "");
      if (!word) return true;

      // Check local let-step / parameter bindings first so a local symbol sharing a name with
      // a workbook query resolves to its lexical scope instead of cross-query matches.
      if (docId) {
        const offset = m.getOffsetAt(pos);
        const analysis = getModelMParse(m);
        const binding = resolveIdentifierAtOffset(analysis, offset);
        if (binding && binding.name !== "_") {
          const lines = m.getLinesContent();
          const refs = collectLocalBindingReferences(analysis, binding);
          const hits = [binding.token, ...refs.map((r) => r.token)].map((tok) => ({
            module: docId.module,
            project: proj,
            line: tok.startLine,
            column: tok.startColumn,
            length: tok.end - tok.start,
            preview: (lines[tok.startLine - 1] ?? "").trim(),
          }));
          openReferencesDialog(binding.name, hits, {
            navigate: (mod, line, col) => pqRuntime.openCodeTab(proj, mod, line, col),
          });
          return true;
        }
      }

      const wb = pqStore.findWorkbook(proj);
      if (wb) {
        const matches = findQueryReferences(
          wb.queries.map((q) => ({
            name: q.name,
            formula: pqStore.getEffectiveFormula(proj, q.name),
          })),
          word,
        );
        if (matches.length > 0) {
          openReferencesDialog(
            word,
            matches.map((r) => ({
              module: r.queryName,
              project: proj,
              line: r.line,
              column: r.column,
              length: r.end - r.start,
              preview: r.preview,
            })),
            { navigate: (mod, line, col) => pqRuntime.openCodeTab(proj, mod, line, col) },
          );
          return true;
        }
      }
      return true;
    },
    openPowerQueryExplorer: () => {
      if (!pqStore.isSupported()) {
        getShell()?.notify(uiT("ui.vbide.pq.onlyInMicrosoftExcel"));
        return;
      }
      const activeDoc = getWorkspace()?.activeDocument();
      pqRuntime.modal.open({
        project: activeDoc?.project ?? undefined,
        queryName: activeDoc && isPowerQueryFace(activeDoc) ? activeDoc.module : undefined,
      });
    },
    refreshAllPowerQueries: () => {
      if (!pqStore.isSupported()) {
        getShell()?.notify(uiT("ui.vbide.pq.onlyInMicrosoftExcel"));
        return;
      }
      const proj =
        getWorkspace()?.activeDocument()?.project ?? pqStore.getSnapshot().workbooks[0]?.display;
      if (!proj) return;
      void pqRuntime.refreshWithNotice(proj);
    },
    applyCurrentPowerQuery: () => {
      const active = getWorkspace()?.activeDocument();
      if (!active || !isPowerQueryFace(active) || !active.project) return;
      if (!pqStore.isDirty(active.project, active.module)) {
        getShell()?.notify(uiT("ui.vbide.pq.noUnappliedChanges", { name: active.module }));
        return;
      }
      void pqRuntime.applyTabDraft(active.project, active.module, false);
    },
    discardCurrentPowerQuery: () => {
      const active = getWorkspace()?.activeDocument();
      if (!active || !isPowerQueryFace(active) || !active.project) return;
      pqRuntime.discardDraft(active.project, active.module);
    },
    refreshCurrentPowerQuery: () => {
      const active = getWorkspace()?.activeDocument();
      if (!active || !isPowerQueryFace(active) || !active.project) return;
      void pqRuntime.refreshWithNotice(active.project, active.module);
    },
    togglePowerQueryPreview: () => {
      getWorkspace()?.activePqBar()?.togglePreview();
    },
    formatCurrentPowerQuery: (target: monaco.editor.ICodeEditor) => {
      const m = target.getModel();
      if (!m || m.getLanguageId() !== POWER_QUERY_LANGUAGE_ID) return;
      const formatted = formatMDocument(
        m.getValue(),
        " ".repeat(currentSettings().formatIndentSize),
        m.getEOL(),
      );
      if (formatted !== m.getValue()) {
        m.pushEditOperations([], [{ range: m.getFullModelRange(), text: formatted }], () => null);
      }
    },
    newPowerQuery: () => {
      if (!pqStore.isSupported()) {
        getShell()?.notify(uiT("ui.vbide.pq.onlyInMicrosoftExcel"));
        return;
      }
      const proj =
        getWorkspace()?.activeDocument()?.project ?? pqStore.getSnapshot().workbooks[0]?.display;
      if (!proj) return;
      promptNewPowerQuery(proj);
    },
    reloadPowerQueryList: () => {
      if (!pqStore.isSupported()) return;
      void pqRuntime
        .refreshList()
        .then(() => getShell()?.notify(uiT("ui.vbide.pq.reloadedListNotice")));
    },
    isPowerQueryHost: () => pqStore.isSupported(),
    registerHostContextRefresher: (fn: () => void) => {
      pqContextRefreshers.add(fn);
      return () => pqContextRefreshers.delete(fn);
    },
    openLanguagePicker,
    openCodeStyle,
  });

  return {
    promptNewPowerQuery,
    registerExplorerMenus,
    editorActionHandlers,
  };
}
