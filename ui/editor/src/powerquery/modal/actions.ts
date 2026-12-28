import type * as monaco from "monaco-editor/editor/editor.api.js";
import { localizeHostMessage } from "../../hostmessagei18n.js";
import { uiT } from "../../i18n.js";
import { computeRelatedQueryRewrites, rewriteQueryReferences } from "../mLineage.js";
import type { PqPreviewPane } from "../pqpreview.js";
import type { PowerQueryItem, PowerQueryMutationReply, PowerQueryWorkbook } from "../pqStore.js";
import { TEMPLATES, confirmDeletePowerQuery, openDatabaseWizardModal } from "./dialogs.js";
import { uniqueNameInWorkbook } from "./tree.js";
import type { ModalDomRefs, PowerQueryLoadPayload, PowerQueryModalHost } from "./types.js";

export interface ModalActionContext {
  readonly host: PowerQueryModalHost;
  readonly isOpenWithSeq: (seq: number) => boolean;
  readonly getOpenSeq: () => number;
  readonly getDom: () => ModalDomRefs | null;
  readonly getModel: () => monaco.editor.ITextModel | null;
  readonly getPreviewPane: () => PqPreviewPane | null;
  readonly getSelectedProject: () => string;
  readonly getSelectedQuery: () => string;
  readonly setSelectedQuery: (queryName: string) => void;
  readonly setSuppressStoreSync: (suppressed: boolean) => void;
  readonly currentWorkbook: () => PowerQueryWorkbook | undefined;
  readonly currentQueryItem: () => PowerQueryItem | undefined;
  readonly setStatus: (text: string, isError?: boolean) => void;
  readonly runBusy: <T>(fn: () => Promise<T>) => Promise<T | undefined>;
  readonly syncWorkbooksDropdown: () => void;
  readonly renderTree: () => void;
  readonly loadSelectedIntoEditor: (autoLoadedPreview?: boolean) => void;
  readonly selectQueryInternal: (project: string, queryName: string) => void;
  readonly syncActionDisabled: () => void;
}

export async function applyCurrentQueryDraft(ctx: ModalActionContext): Promise<boolean> {
  let appliedOk = false;
  await ctx.runBusy(async () => {
    const wb = ctx.currentWorkbook();
    const q = ctx.currentQueryItem();
    const model = ctx.getModel();
    if (!wb || !q || !model) {
      appliedOk = true;
      return;
    }
    const proj = wb.display;
    const origName = q.name;
    const dom = ctx.getDom();

    const newFormula = model.getValue();
    const newDesc = dom?.descInput.value ?? q.description;
    const requestedName = (dom?.nameInput.value ?? origName).trim();
    if (!requestedName) {
      ctx.setStatus(uiT("ui.vbide.pq.dbWizard.emptyName"), true);
      return;
    }

    if (!ctx.host.store.isDirty(proj, origName)) {
      appliedOk = true;
      return;
    }

    const isRename = requestedName !== origName;
    let relatedUpdates: { name: string; formula: string }[] | undefined;
    if (isRename && dom?.renameRefsCheck.checked) {
      const otherQueries = wb.queries
        .filter((other) => other.name !== origName)
        .map((other) => ({
          name: other.name,
          formula: ctx.host.store.getEffectiveFormula(proj, other.name),
        }));
      relatedUpdates = computeRelatedQueryRewrites(otherQueries, origName, requestedName).map(
        ({ name, formula }) => ({ name, formula }),
      );
    }

    const selfRewritten = isRename
      ? rewriteQueryReferences(newFormula, origName, requestedName)
      : null;
    const formulaToSave =
      selfRewritten && selfRewritten.count > 0 ? selfRewritten.formula : newFormula;

    ctx.setStatus(uiT("ui.vbide.pq.status.applying", { name: requestedName, project: proj }));
    const mySeq = ctx.getOpenSeq();
    ctx.setSuppressStoreSync(true);
    let reply: PowerQueryMutationReply;
    try {
      reply = await ctx.host.updateQuery(proj, origName, {
        formula: formulaToSave,
        description: newDesc,
        ...(isRename ? { newName: requestedName } : {}),
        ...(relatedUpdates && relatedUpdates.length > 0 ? { relatedUpdates } : {}),
      });
    } finally {
      ctx.setSuppressStoreSync(false);
    }

    if (!ctx.isOpenWithSeq(mySeq)) return;
    if (!reply.ok) {
      ctx.setStatus(reply.refusal ?? uiT("ui.vbide.pq.status.updateFailed"), true);
      return;
    }

    appliedOk = true;
    const stillOnSameQuery =
      ctx.getSelectedProject().toLowerCase() === proj.toLowerCase() &&
      ctx.getSelectedQuery().toLowerCase() === origName.toLowerCase();
    const liveModel = ctx.getModel();
    const liveDom = ctx.getDom();
    const liveFormula =
      stillOnSameQuery && liveModel && !liveModel.isDisposed() ? liveModel.getValue() : newFormula;
    const liveDesc = stillOnSameQuery ? (liveDom?.descInput.value ?? newDesc) : newDesc;
    const liveName = stillOnSameQuery
      ? (liveDom?.nameInput.value ?? requestedName).trim()
      : requestedName;
    const editedWhileSaving =
      stillOnSameQuery &&
      (liveFormula !== newFormula || liveDesc !== newDesc || liveName !== requestedName);

    ctx.host.store.clearDraft(proj, origName);
    ctx.host.setCodeTabDirty?.(proj, origName, false);

    // Clear/sync downstream drafts and open Code View tabs that were updated on rename!
    if (relatedUpdates) {
      for (const dep of relatedUpdates) {
        ctx.host.store.clearDraft(proj, dep.name);
        ctx.host.syncOpenCodeModel(proj, dep.name, dep.formula);
        ctx.host.setCodeTabDirty?.(proj, dep.name, false);
      }
    }

    const finalName = isRename ? requestedName : origName;
    if (stillOnSameQuery && isRename) {
      ctx.setSelectedQuery(requestedName);
    }
    if (editedWhileSaving) {
      const stillDirty = ctx.host.store.setDraft(proj, finalName, liveFormula, liveDesc, liveName);
      ctx.host.syncOpenCodeModel(proj, finalName, liveFormula);
      ctx.host.setCodeTabDirty?.(proj, finalName, stillDirty);
    } else {
      ctx.host.syncOpenCodeModel(proj, finalName, formulaToSave);
      ctx.host.setCodeTabDirty?.(proj, finalName, false);
    }

    const refNote =
      reply.updatedReferences && reply.updatedReferences > 0
        ? reply.updatedReferences === 1
          ? uiT("ui.vbide.pq.status.updatedRefsOne")
          : uiT("ui.vbide.pq.status.updatedRefsMany", { count: reply.updatedReferences })
        : "";
    const baseStatus = reply.detail
      ? localizeHostMessage(reply.detail, uiT)
      : uiT("ui.vbide.pq.status.applied", { name: finalName });
    ctx.setStatus(`${baseStatus}${refNote}`);
    ctx.syncWorkbooksDropdown();
    ctx.renderTree();
    if (stillOnSameQuery && !editedWhileSaving) {
      ctx.loadSelectedIntoEditor(false);
    } else {
      ctx.syncActionDisabled();
    }
  });
  return appliedOk;
}

export function createQueryFromTemplate(ctx: ModalActionContext, templateId: string): void {
  void ctx.runBusy(async () => {
    const wb = ctx.currentWorkbook();
    if (!wb) {
      ctx.setStatus(uiT("ui.vbide.pq.tree.noWorkbook"), true);
      return;
    }
    const tpl = TEMPLATES.find((t) => t.id === templateId) ?? TEMPLATES[0]!;
    const proj = wb.display;
    const name = uniqueNameInWorkbook(wb, tpl.defaultName);
    ctx.setStatus(uiT("ui.vbide.pq.status.creating", { name }));
    const mySeq = ctx.getOpenSeq();
    ctx.setSuppressStoreSync(true);
    let reply: PowerQueryMutationReply;
    try {
      reply = await ctx.host.createQuery(
        proj,
        name,
        tpl.formula,
        tpl.descriptionKey ? uiT(tpl.descriptionKey) : "",
      );
    } finally {
      ctx.setSuppressStoreSync(false);
    }
    if (!ctx.isOpenWithSeq(mySeq)) return;
    if (!reply.ok) {
      ctx.setStatus(reply.refusal ?? uiT("ui.vbide.pq.status.createFailed"), true);
      return;
    }
    ctx.setStatus(reply.detail ?? uiT("ui.vbide.pq.status.created", { name }));
    ctx.syncWorkbooksDropdown();
    ctx.selectQueryInternal(proj, name);
    ctx.getDom()?.nameInput.focus();
    ctx.getDom()?.nameInput.select();
  });
}

export function createDatabaseQueryViaWizard(ctx: ModalActionContext): void {
  void ctx.runBusy(async () => {
    const mySeq = ctx.getOpenSeq();
    const wb = ctx.currentWorkbook();
    if (!wb) {
      ctx.setStatus(uiT("ui.vbide.pq.tree.noWorkbook"), true);
      return;
    }
    const existingNames = new Set(wb.queries.map((q) => q.name.toLowerCase()));
    const chosen = await openDatabaseWizardModal(
      (base) => uniqueNameInWorkbook(wb, base),
      existingNames,
    );
    if (!chosen || !ctx.isOpenWithSeq(mySeq)) return;
    const proj = wb.display;
    ctx.setStatus(uiT("ui.vbide.pq.status.creating", { name: chosen.name }));
    ctx.setSuppressStoreSync(true);
    let reply: PowerQueryMutationReply;
    try {
      reply = await ctx.host.createQuery(proj, chosen.name, chosen.formula, chosen.description);
    } finally {
      ctx.setSuppressStoreSync(false);
    }
    if (!ctx.isOpenWithSeq(mySeq)) return;
    if (!reply.ok) {
      ctx.setStatus(reply.refusal ?? uiT("ui.vbide.pq.status.createDbFailed"), true);
      return;
    }
    ctx.setStatus(reply.detail ?? uiT("ui.vbide.pq.status.created", { name: chosen.name }));
    ctx.syncWorkbooksDropdown();
    ctx.selectQueryInternal(proj, chosen.name);
  });
}

export function refreshAllWorkbookQueries(ctx: ModalActionContext): void {
  void ctx.runBusy(async () => {
    const mySeq = ctx.getOpenSeq();
    const wb = ctx.currentWorkbook();
    if (!wb) return;
    ctx.setStatus(uiT("ui.vbide.pq.status.refreshingAll", { project: wb.display }));
    const reply = await ctx.host.refreshAll(wb.display);
    if (reply.ok) {
      ctx.host.store.invalidatePreview(wb.display);
    }
    if (!ctx.isOpenWithSeq(mySeq)) return;
    ctx.setStatus(
      reply.ok
        ? (reply.detail ?? uiT("ui.vbide.pq.status.refreshedAll"))
        : (reply.refusal ?? uiT("ui.vbide.pq.status.refreshAllFailed")),
      !reply.ok,
    );
  });
}

export function reloadWorkbookQueries(ctx: ModalActionContext): void {
  void ctx.runBusy(async () => {
    const mySeq = ctx.getOpenSeq();
    ctx.setStatus(uiT("ui.vbide.pq.status.reloading"));
    await ctx.host.refreshList();
    if (!ctx.isOpenWithSeq(mySeq)) return;
    ctx.syncWorkbooksDropdown();
    ctx.renderTree();
    ctx.loadSelectedIntoEditor(false);
    ctx.setStatus(uiT("ui.vbide.pq.status.reloaded"));
  });
}

export function duplicateSelectedQuery(ctx: ModalActionContext): void {
  void ctx.runBusy(async () => {
    const wb = ctx.currentWorkbook();
    const q = ctx.currentQueryItem();
    if (!wb || !q) return;
    const proj = wb.display;
    const origName = q.name;
    const copyName = uniqueNameInWorkbook(wb, `${origName}_Copy`);
    const draft = ctx.host.store.getDraft(proj, origName);
    const formula = draft?.formula ?? q.formula;
    const description = draft?.description ?? q.description;
    const mySeq = ctx.getOpenSeq();
    ctx.setSuppressStoreSync(true);
    let reply: PowerQueryMutationReply;
    try {
      reply = await ctx.host.createQuery(proj, copyName, formula, description);
    } finally {
      ctx.setSuppressStoreSync(false);
    }
    if (!ctx.isOpenWithSeq(mySeq)) return;
    if (!reply.ok) {
      ctx.setStatus(reply.refusal ?? uiT("ui.vbide.pq.status.duplicateFailed"), true);
      return;
    }
    ctx.setStatus(uiT("ui.vbide.pq.status.duplicated", { source: origName, copy: copyName }));
    ctx.syncWorkbooksDropdown();
    ctx.selectQueryInternal(proj, copyName);
  });
}

export function deleteSelectedQuery(ctx: ModalActionContext): void {
  void ctx.runBusy(async () => {
    const wb = ctx.currentWorkbook();
    const q = ctx.currentQueryItem();
    if (!wb || !q) return;
    const proj = wb.display;
    const qName = q.name;
    const mySeq = ctx.getOpenSeq();
    const choice = await confirmDeletePowerQuery(ctx.host.store, proj, qName);
    if (!choice.confirmed || !ctx.isOpenWithSeq(mySeq)) return;
    ctx.setStatus(uiT("ui.vbide.pq.status.deleting", { name: qName }));
    ctx.setSuppressStoreSync(true);
    let reply: PowerQueryMutationReply;
    try {
      reply = await ctx.host.deleteQuery(proj, qName, choice.deleteConnection);
    } finally {
      ctx.setSuppressStoreSync(false);
    }
    if (!ctx.isOpenWithSeq(mySeq)) return;
    if (!reply.ok) {
      ctx.setStatus(reply.refusal ?? uiT("ui.vbide.pq.status.deleteFailed"), true);
      return;
    }
    ctx.setStatus(reply.detail ?? uiT("ui.vbide.pq.status.deleted", { name: qName }));
    ctx.syncWorkbooksDropdown();
    const deletedWasSelected =
      ctx.getSelectedProject().toLowerCase() === proj.toLowerCase() &&
      ctx.getSelectedQuery().toLowerCase() === qName.toLowerCase();
    if (deletedWasSelected || !ctx.currentQueryItem()) {
      const nextWb = ctx.currentWorkbook();
      ctx.setSelectedQuery(nextWb?.queries[0]?.name ?? "");
      ctx.renderTree();
      ctx.loadSelectedIntoEditor(true);
    } else {
      ctx.renderTree();
      ctx.syncActionDisabled();
    }
  });
}

export function refreshSelectedQuery(ctx: ModalActionContext): void {
  void ctx.runBusy(async () => {
    const mySeq = ctx.getOpenSeq();
    const q = ctx.currentQueryItem();
    const proj = ctx.getSelectedProject();
    const qName = ctx.getSelectedQuery();
    if (!proj || !qName || !q) return;
    const hasLoaded =
      q.connection.loadTarget === "worksheet" ||
      q.connection.loadTarget === "dataModel" ||
      q.connection.loadTarget === "worksheetAndModel";
    ctx.setStatus(uiT("ui.vbide.pq.status.refreshing", { name: qName }));
    const reply = await ctx.host.refreshQuery(proj, qName);
    if (reply.ok) {
      ctx.host.store.invalidatePreview(proj, qName);
    }
    if (!ctx.isOpenWithSeq(mySeq)) return;
    ctx.setStatus(
      reply.ok
        ? (reply.detail ?? uiT("ui.vbide.pq.status.refreshed", { name: qName }))
        : (reply.refusal ?? uiT("ui.vbide.pq.status.refreshFailed")),
      !reply.ok,
    );
    if (
      reply.ok &&
      ctx.getSelectedProject() === proj &&
      ctx.getSelectedQuery() === qName &&
      hasLoaded
    ) {
      void ctx.getPreviewPane()?.triggerPreview("loaded", null);
    }
  });
}

export function applyQueryLoadTarget(
  ctx: ModalActionContext,
  proj: string,
  qName: string,
  payload: PowerQueryLoadPayload,
): void {
  void ctx.runBusy(async () => {
    const mySeq = ctx.getOpenSeq();
    const targetLabel =
      payload.target === "connectionOnly"
        ? uiT("ui.vbide.pq.load.connectionOnly")
        : payload.target === "worksheet"
          ? uiT("ui.vbide.pq.load.worksheet")
          : payload.target === "dataModel"
            ? uiT("ui.vbide.pq.load.dataModel")
            : payload.target === "worksheetAndModel"
              ? uiT("ui.vbide.pq.load.sheetPlusModel")
              : payload.target;
    ctx.setStatus(uiT("ui.vbide.pq.status.loadingTo", { name: qName, target: targetLabel }));
    ctx.setSuppressStoreSync(true);
    let reply: PowerQueryMutationReply;
    try {
      reply = await ctx.host.loadQuery(proj, qName, payload);
    } finally {
      ctx.setSuppressStoreSync(false);
    }
    if (reply.ok) {
      ctx.host.store.invalidatePreview(proj, qName);
    }
    if (!ctx.isOpenWithSeq(mySeq)) return;
    ctx.setStatus(
      reply.ok
        ? (reply.detail ?? uiT("ui.vbide.pq.status.loadUpdated", { name: qName }))
        : (reply.refusal ?? uiT("ui.vbide.pq.status.loadFailed")),
      !reply.ok,
    );
    if (reply.ok) {
      ctx.renderTree();
      if (
        ctx.getSelectedProject().toLowerCase() === proj.toLowerCase() &&
        ctx.getSelectedQuery().toLowerCase() === qName.toLowerCase()
      ) {
        ctx.loadSelectedIntoEditor(false);
      } else {
        ctx.syncActionDisabled();
      }
    }
  });
}
